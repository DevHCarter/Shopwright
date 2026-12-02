"""Validate the TypeScript engine (web/src/engine) against shop.py.

Usage (from the repo root; needs Node and web/public/data/items.json):
    python scripts/validate_engine.py            # full run, 500 shops per scenario (~10 min)
    python scripts/validate_engine.py --n 100    # quicker, less statistical power
    python scripts/validate_engine.py --only exact

Two kinds of checks:

1. EXACT — deterministic functions must give identical output for every input:
   parse_given_cost, format_currency, apply_price_mod, parse_pipe_table.

2. DISTRIBUTION — the generators use different random number generators (Python's Mersenne
   Twister vs. a seeded sfc32), so individual shops differ. Instead we generate many shops
   per scenario on both sides and test whether they come from the same distribution
   (chi-square homogeneity tests on shop size, rarity mix, staple counts, quantities, and
   which items get picked; z-tests on mean market price).

   Python runs the *real* shop.py code: generate_shop_items plus the ShopApp methods
   _run_generate, _reroll and _reroll_single_item, called with a stand-in `self`.

   Approved changes from shop.py (Dec 2026) are applied to the Python reference here, so the
   comparison stays meaningful: whole-word vehicle matching, and staple markers only for the
   current shop type. Rerolls were redesigned (regular items only, no immediate repeats), so
   they're no longer compared with shop.py — web/src/engine/engine.test.ts covers them.

   With hundreds of tests, some small p-values are expected by chance (about 1% of tests
   below 0.01). The run fails only if a p-value is below 0.01 / number_of_tests
   (Bonferroni correction, family-wise error rate 1%).
"""

from __future__ import annotations

import argparse
import json
import math
import random
import re
import subprocess
import sys
import tempfile
import time
from collections import Counter
from pathlib import Path
from types import SimpleNamespace

REPO = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO))
import shop as S  # noqa: E402  (imports tkinter, but no window is created)

CLI = REPO / "web" / "scripts" / "engine-cli.ts"
DATA = REPO / "web" / "public" / "data"


# ══════════════════════════════════════════════════════════════════════════════
#  Statistics
# ══════════════════════════════════════════════════════════════════════════════
def gammaincc(a: float, x: float) -> float:
    """Regularized upper incomplete gamma Q(a, x) (Numerical Recipes 6.2)."""
    if x <= 0:
        return 1.0
    gln = math.lgamma(a)
    if x < a + 1:  # series for P, return 1 - P
        ap, s, d = a, 1.0 / a, 1.0 / a
        for _ in range(10_000):
            ap += 1
            d *= x / ap
            s += d
            if abs(d) < abs(s) * 1e-15:
                break
        return max(0.0, 1.0 - s * math.exp(-x + a * math.log(x) - gln))
    # continued fraction (modified Lentz)
    b, c, d = x + 1 - a, 1 / 1e-300, 1 / (x + 1 - a)
    h = d
    for i in range(1, 10_000):
        an = -i * (i - a)
        b += 2
        d = an * d + b
        d = 1e-300 if abs(d) < 1e-300 else d
        c = b + an / c
        c = 1e-300 if abs(c) < 1e-300 else c
        d = 1 / d
        h *= d * c
        if abs(d * c - 1) < 1e-15:
            break
    return math.exp(-x + a * math.log(x) - gln) * h


def chi2_homogeneity(a: Counter, b: Counter) -> tuple[float, int]:
    """Chi-square test that two samples of categories share one distribution.
    Categories with expected count < 5 on either side are pooled into one bucket."""
    na, nb = sum(a.values()), sum(b.values())
    if na == 0 or nb == 0:
        return 1.0, 0  # nothing to compare (how often a category occurs is tested elsewhere)
    cats = set(a) | set(b)
    big, pooled_a, pooled_b = [], 0, 0
    for c in cats:
        tot = a[c] + b[c]
        if tot * min(na, nb) / (na + nb) < 5:
            pooled_a += a[c]
            pooled_b += b[c]
        else:
            big.append((a[c], b[c]))
    if pooled_a + pooled_b:
        big.append((pooled_a, pooled_b))
    if len(big) < 2:
        return 1.0, 0
    stat = 0.0
    for oa, ob in big:
        tot = oa + ob
        ea, eb = tot * na / (na + nb), tot * nb / (na + nb)
        stat += (oa - ea) ** 2 / ea + (ob - eb) ** 2 / eb
    df = len(big) - 1
    return gammaincc(df / 2, stat / 2), df


def welch_p(xs: list[float], ys: list[float]) -> float:
    """Two-sided p-value for equal means (normal approximation; samples are large)."""
    if len(xs) < 2 or len(ys) < 2:
        return 1.0
    mx, my = sum(xs) / len(xs), sum(ys) / len(ys)
    vx = sum((x - mx) ** 2 for x in xs) / (len(xs) - 1)
    vy = sum((y - my) ** 2 for y in ys) / (len(ys) - 1)
    se = math.sqrt(vx / len(xs) + vy / len(ys))
    if se == 0:
        return 1.0 if mx == my else 0.0
    return math.erfc(abs(mx - my) / se / math.sqrt(2))


# ══════════════════════════════════════════════════════════════════════════════
#  Running shop.py with a stand-in ShopApp
# ══════════════════════════════════════════════════════════════════════════════
class Var:
    """Minimal tk.StringVar/IntVar/BooleanVar stand-in."""
    def __init__(self, v): self.v = v
    def get(self): return self.v
    def set(self, v): self.v = v


# Silence dialogs (e.g. "All weights are 0" warning)
for _name in ("showwarning", "showinfo", "showerror"):
    setattr(S.messagebox, _name, lambda *a, **k: None)
S.messagebox.askyesno = lambda *a, **k: True

# ── Approved behavior changes, applied to the Python reference ──────────────
_VEHICLE_RE = re.compile(r"\b(?:" + "|".join(sorted(S._VEHICLE_NAME_FRAGMENTS)) + r")s?\b", re.I)
S._is_vehicle = lambda name: bool(_VEHICLE_RE.search(name))


def staple_marker(shop_type: str):
    """Staple/semi marker relative to the current shop's pool (not any pool)."""
    pool_key = S.SHOP_TYPE_TO_POOL[shop_type]
    rows = S.ALL_ITEMS.get(shop_type, [])
    staples = {r["Name"] for r in rows if pool_key in S._pool_keys_from(r.get("Staple", ""))}
    semis = {r["Name"] for r in rows if pool_key in S._pool_keys_from(r.get("Semi-Staple", ""))}
    return lambda name: "staple" if name in staples else "semi" if name in semis else ""


def make_app(st: dict) -> SimpleNamespace:
    app = SimpleNamespace(
        current_shop_type=Var(st["shopType"]),
        city_size_var=Var(st["citySize"]),
        wealth_var=Var(st["wealth"]),
        mundane_only_var=Var(st["mundaneOnly"]),
        exclude_homebrew_var=Var(st["excludeHomebrew"]),
        rarity_sliders={r: Var(v) for r, v in st["rarityWeights"].items()},
        active_tag_filters=set(st["tagFilters"]),
        excluded_tag_filters=set(st["tagExcludes"]),
        current_items=[],
        status_var=Var(""),
        selected_row=None,
    )
    for stub in ("_populate_table", "_refresh_shop_info", "_autosave_draft", "_show_inspect"):
        setattr(app, stub, lambda *a, **k: None)
    app._get_item_count = lambda: S.ShopApp._get_item_count(app)
    app._get_rarity_weights = lambda: S.ShopApp._get_rarity_weights(app)
    return app


def py_rows(items: list[dict], marker) -> list:
    return [[i["name"], S.normalize_rarity(i["rarity"]), int(i["quantity"]), marker(i["name"]),
             int(i["market_price"]) if i.get("market_price") else None] for i in items]


def run_python(scenarios: list[dict]) -> dict:
    out = {}
    for sc in scenarios:
        random.seed(sc["seed"])
        runs = []
        for _ in range(sc["n"]):
            if sc["kind"] == "names":
                runs.append(S.generate_shop_name(sc["settings"]["shopType"]))
                continue
            if sc["kind"] == "shopkeeper":
                k = S.generate_shopkeeper()
                runs.append([k["name"], k["race"], k["personality"], k["appearance"], k["quirk"]])
                continue
            app = make_app(sc["settings"])
            S.ShopApp._run_generate(app)
            if sc["kind"] == "reroll":
                for idx, it in enumerate(app.current_items):
                    if idx < sc.get("lockFirst", 0):
                        it["locked"] = True
                for _ in range(sc.get("rerolls", 1)):
                    S.ShopApp._reroll(app)
            elif sc["kind"] == "single":
                for pos in sc.get("positions", [0]):
                    if pos < len(app.current_items):
                        S.ShopApp._reroll_single_item(app, app.current_items[pos])
            runs.append(py_rows(app.current_items, staple_marker(sc["settings"]["shopType"])))
        out[sc["id"]] = runs
    return out


def run_node(job: dict) -> dict:
    with tempfile.TemporaryDirectory() as tmp:
        jp, op = Path(tmp) / "job.json", Path(tmp) / "out.json"
        jp.write_text(json.dumps(job), encoding="utf-8")
        subprocess.run(["node", str(CLI), str(jp), str(op)], check=True)
        return json.loads(op.read_text(encoding="utf-8"))


# ══════════════════════════════════════════════════════════════════════════════
#  Exact checks
# ══════════════════════════════════════════════════════════════════════════════
def py_slider(start: dict, rarity: str, value: int) -> dict:
    """Run the real ShopApp._on_slider on a stand-in app; return the resulting weights."""
    app = SimpleNamespace(
        rarity_sliders={k: Var(v) for k, v in start.items()},
        slider_labels={k: Var("") for k in start},
        total_pct_var=Var(""),
        colors={"accent": ""},
    )
    S.ShopApp._on_slider(app, rarity, str(value))
    return {k: v.get() for k, v in app.rarity_sliders.items()}



def exact_checks() -> bool:
    items = json.loads((DATA / "items.json").read_text(encoding="utf-8"))
    texts = json.loads((DATA / "item-text.json").read_text(encoding="utf-8"))

    costs = sorted({i["value"] for i in items}) + [
        "", "—", "5 sp", "3 cp", "1.25 sp", "1,234.5 gp", "abc", "10gp", "2.675 gp",
        "0 gp", "0.5 cp", "12 GP", "7 Sp", "100,000 gp each", "1.005 gp",
    ]
    mods = list(range(50, 126, 5)) + [1, 33, 99, 101, 150, 200]
    r = random.Random(42)
    gp_values = ([i / 1000 for i in range(0, 3000, 7)]
                 + [0.005, 0.015, 0.025, 0.125, 0.135, 2.675, 1_000_000.5, 1_234_567.891, -1, 0.004, 0.0049999]
                 + [round(r.uniform(0, 100_000), r.randint(0, 4)) for _ in range(3000)])
    tables = [t["table"] for t in texts.values() if "table" in t]

    # Random slider moves from random starting mixes (sums from 0 to well over 100)
    rarities = ["common", "uncommon", "rare", "very rare", "legendary", "artifact"]
    sliders = []
    for _ in range(4000):
        start = {k: r.choice([0, 0, r.randint(0, 100), r.randint(0, 30)]) for k in rarities}
        sliders.append([start, r.choice(rarities), r.randint(0, 100)])

    py = {
        "parse": [S.parse_given_cost(c) for c in costs],
        "format": [S.format_currency(v) for v in gp_values],
        "priceMod": [[S.apply_price_mod(c, m) for m in mods] for c in costs],
        "tables": [S.parse_pipe_table(t) for t in tables],
        # Stackability weight per item (drives quantity); ALL_ITEMS_FLAT is in CSV order
        "weights": [S._get_item_weight(r, {t.strip() for t in r.get("Tags", "").split(",") if t.strip()})
                    for r in S.ALL_ITEMS_FLAT],
        "sliders": [py_slider(start, rar, val) for start, rar, val in sliders],
    }
    ts = run_node({"mode": "exact", "costs": costs, "mods": mods, "gpValues": gp_values, "tables": tables,
                   "sliders": sliders})

    inputs = {"parse": costs, "format": gp_values, "priceMod": costs, "tables": tables,
              "weights": [r["Name"] for r in S.ALL_ITEMS_FLAT], "sliders": sliders}
    ok = True
    for key in py:
        bad = [(i, a, b) for i, (a, b) in enumerate(zip(py[key], ts[key])) if a != b]
        status = "OK " if not bad and len(py[key]) == len(ts[key]) else "FAIL"
        print(f"  [{status}] {key:<9} {len(py[key]):>6} inputs, {len(bad)} mismatches")
        for i, a, b in bad[:5]:
            print(f"           input={str(inputs[key][i])[:60]!r}\n           python={str(a)[:120]}\n           ts    ={str(b)[:120]}")
        ok &= status == "OK "
    return ok


# ══════════════════════════════════════════════════════════════════════════════
#  Distribution checks
# ══════════════════════════════════════════════════════════════════════════════
def settings(shop_type, city, wealth, **kw) -> dict:
    st = {"shopType": shop_type, "citySize": city, "wealth": wealth,
          "rarityWeights": dict(S.WEALTH_DEFAULTS[wealth]), "tagFilters": [], "tagExcludes": [],
          "mundaneOnly": False, "excludeHomebrew": False}
    st.update(kw)
    return st


def build_scenarios(n: int) -> list[dict]:
    sc: list[dict] = []
    seed = iter(range(1000, 100_000))

    def add(id_, kind, st, nn=n, **kw):
        sc.append({"id": id_, "kind": kind, "n": nn, "seed": next(seed), "settings": st, **kw})

    # Every shop type × city size × wealth, default sliders
    for t in S.SHOP_TYPE_TO_POOL:
        for city in S.CITY_SIZE_RANGES:
            for w in S.WEALTH_DEFAULTS:
                add(f"gen | {t} | {city} | {w}", "generate", settings(t, city, w))

    zero = {k: 0 for k in S.WEALTH_DEFAULTS["Average"]}
    heavy = {"common": 50, "uncommon": 50, "rare": 50, "very rare": 30, "legendary": 20, "artifact": 5}
    arti = dict(S.WEALTH_DEFAULTS["Rich"], artifact=10)
    add("filter | no homebrew | Magic City Rich", "generate", settings("Magic", "City", "Rich", excludeHomebrew=True))
    add("filter | mundane only | General Store", "generate", settings("General Store", "Town", "Average", mundaneOnly=True))
    add("filter | mundane only | Magic", "generate", settings("Magic", "Town", "Average", mundaneOnly=True))
    add("filter | +Potion | Magic", "generate", settings("Magic", "City", "Average", tagFilters=["Potion"]))
    add("filter | +Potion +Oil | Alchemy", "generate", settings("Alchemy", "Metropolis", "Rich", tagFilters=["Potion", "Oil"]))
    add("filter | -Weapon | Blacksmith", "generate", settings("Blacksmith", "City", "Average", tagExcludes=["Weapon"]))
    add("filter | +Wand +Ring -Elven -Fiendish | Magic", "generate",
        settings("Magic", "Town", "Poor", tagFilters=["Wand", "Ring"], tagExcludes=["Elven", "Fiendish"]))
    add("weights | all zero (Average fallback)", "generate", settings("Magic", "Town", "Average", rarityWeights=zero))
    add("weights | sum > 100", "generate", settings("Magic", "Metropolis", "Rich", rarityWeights=heavy))
    add("weights | artifact 10", "generate", settings("Magic", "City", "Rich", rarityWeights=arti))

    for t in S.SHOP_TYPE_TO_POOL:
        add(f"names | {t}", "names", settings(t, "Town", "Average"), nn=n * 10)
    add("shopkeeper", "shopkeeper", settings("Magic", "Town", "Average"), nn=n * 10)
    return sc


def qty_bin(q: int) -> str:
    return str(q) if q <= 5 else "6-10" if q <= 10 else "11-20" if q <= 20 else "21+"


def name_shape(name: str) -> str:
    """Which of the six name patterns produced this name."""
    the = name.startswith("The ")
    if " & " in name:
        return "the_noun_and_noun" if the else "noun_and_noun"
    if "'s " in name:
        return "npc_'s"
    return "the_adj_noun" if the else "adj_trade"


def compare(sc: dict, py: list, ts: list) -> list[tuple[str, float, str]]:
    """Returns [(test name, p-value, summary)]. Tests with nothing to compare are dropped."""
    tests = []

    def chi(name, a, b, summary=""):
        p, df = chi2_homogeneity(a, b)
        if df > 0:
            tests.append((name, p, summary))

    if sc["kind"] == "names":
        # Almost every full name is unique, so test its parts instead.
        chi("pattern", Counter(map(name_shape, py)), Counter(map(name_shape, ts)))
        chi("first word", Counter(n.split()[0] for n in py), Counter(n.split()[0] for n in ts))
        chi("last word", Counter(n.split()[-1] for n in py), Counter(n.split()[-1] for n in ts))
        return tests
    if sc["kind"] == "shopkeeper":
        for i, field in enumerate(["name", "race", "personality", "appearance", "quirk"]):
            vals = (lambda r: r[i].split()) if field == "name" else (lambda r: [r[i]])
            chi(field, Counter(v for r in py for v in vals(r)), Counter(v for r in ts for v in vals(r)))
        return tests

    sizes_py, sizes_ts = [len(s) for s in py], [len(s) for s in ts]
    mean = lambda xs: sum(xs) / len(xs) if xs else 0  # noqa: E731
    chi("shop size", Counter(sizes_py), Counter(sizes_ts),
        f"mean size py {mean(sizes_py):.2f} / ts {mean(sizes_ts):.2f}")

    flat_py = [row for s in py for row in s]
    flat_ts = [row for s in ts for row in s]
    rar_py, rar_ts = Counter(r[1] for r in flat_py), Counter(r[1] for r in flat_ts)
    mix = lambda c: " ".join(f"{k[:4]}={c[k] / max(1, sum(c.values())):.0%}" for k in S.RARITY_ORDER if c[k])  # noqa: E731
    chi("rarity mix", rar_py, rar_ts, f"py {mix(rar_py)} | ts {mix(rar_ts)}")
    chi("staple types", Counter(r[3] or "regular" for r in flat_py), Counter(r[3] or "regular" for r in flat_ts))
    chi("item picks", Counter(r[0] for r in flat_py), Counter(r[0] for r in flat_ts))

    for rar in sorted(set(rar_py) | set(rar_ts)):
        q_py = Counter(qty_bin(r[2]) for r in flat_py if r[1] == rar)
        q_ts = Counter(qty_bin(r[2]) for r in flat_ts if r[1] == rar)
        chi(f"quantity [{rar}]", q_py, q_ts)
        m_py = [r[4] for r in flat_py if r[1] == rar and r[4] is not None]
        m_ts = [r[4] for r in flat_ts if r[1] == rar and r[4] is not None]
        if len(m_py) >= 2 and len(m_ts) >= 2:
            tests.append((f"market price [{rar}]", welch_p(m_py, m_ts), ""))
    return tests


def distribution_checks(n: int) -> bool:
    scenarios = build_scenarios(n)
    total_runs = sum(s["n"] for s in scenarios)
    print(f"  {len(scenarios)} scenarios, {total_runs:,} runs per side")

    t0 = time.perf_counter()
    ts = run_node({"mode": "sim", "scenarios": scenarios})
    t_ts = time.perf_counter() - t0
    print(f"  TypeScript: {t_ts:.1f}s")
    t0 = time.perf_counter()
    py = run_python(scenarios)
    t_py = time.perf_counter() - t0
    print(f"  Python:     {t_py:.1f}s\n")

    all_tests = []
    for sc in scenarios:
        tests = compare(sc, py[sc["id"]], ts[sc["id"]])
        all_tests += [(sc["id"], name, p, summ) for name, p, summ in tests]
        worst = min(tests, key=lambda t: t[1])
        info = next((s for _, _, s in tests if s.startswith("mean size")), "")
        print(f"  {sc['id']:<52} min p={worst[1]:.3f} ({worst[0]})  {info}")

    m = len(all_tests)
    threshold = 0.01 / m
    ps = [p for *_, p, _ in all_tests]
    print(f"\n  {m} tests. Bonferroni threshold p < {threshold:.1e}")
    print(f"  p < 0.05: {sum(p < 0.05 for p in ps):>4}  (≈{0.05 * m:.0f} expected by chance)")
    print(f"  p < 0.01: {sum(p < 0.01 for p in ps):>4}  (≈{0.01 * m:.1f} expected by chance)")
    print(f"  p < 0.001:{sum(p < 0.001 for p in ps):>4}  (≈{0.001 * m:.1f} expected by chance)")
    print("  p-value histogram (deciles; roughly flat = good):")
    hist = Counter(min(9, int(p * 10)) for p in ps)
    for d in range(10):
        print(f"    {d / 10:.1f}-{(d + 1) / 10:.1f} {'#' * round(hist[d] / max(1, m) * 200)} {hist[d]}")

    failures = [t for t in all_tests if t[2] < threshold]
    print("\n  Lowest p-values:")
    for sid, name, p, summ in sorted(all_tests, key=lambda t: t[2])[:8]:
        print(f"    {p:.2e}  {sid} :: {name}  {summ}")
    for sid, name, p, summ in failures:
        print(f"  [FAIL] {sid} :: {name}  p={p:.2e}  {summ}")
    return not failures


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--n", type=int, default=500, help="shops per scenario")
    ap.add_argument("--only", choices=["exact", "sim"])
    args = ap.parse_args()

    if not (DATA / "items.json").exists():
        print("Run scripts/build_items.py first.")
        return 1
    S.load_all_items()

    ok = True
    if args.only in (None, "exact"):
        print("\n== Exact checks ==")
        ok &= exact_checks()
    if args.only in (None, "sim"):
        print("\n== Distribution checks ==")
        ok &= distribution_checks(args.n)
    print("\nRESULT:", "PASS" if ok else "FAIL")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
