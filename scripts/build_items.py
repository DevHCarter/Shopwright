"""Convert Items.csv into JSON files for the Shopwright web app.

Usage (from the repo root):
    python scripts/build_items.py           # regenerate both files
    python scripts/build_items.py --check   # fail if the committed items.json is stale

Writes:
    web/public/data/items.json      — every field the generator/UI needs, no description text
                                      (plus a precomputed `sentient` flag derived from it).
                                      COMMITTED to git: the Cloudflare build serves it as-is.
    web/public/data/item-text.json  — { id: {"text": ..., "table": ...} } for items that have them.
                                      Gitignored and excluded from deploys (copyrighted text).

After editing Items.csv, rerun this script and commit the new items.json.

Fixes vs. shop.py:
    - shop.py read raw["Item ID"]; the CSV column is "ID". We read "ID".
    - shop.py read "Sane_Cost", which doesn't exist. We don't emit it.
"""

from __future__ import annotations

import csv
import json
import re
import sys
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
CSV_PATH = REPO / "Items.csv"
OUT_DIR = REPO / "web" / "public" / "data"

# CSV column -> JSON key (plain string fields, copied as-is after strip)
STRING_FIELDS = {
    "ID": "id",
    "Name": "name",
    "Source": "source",
    "Page": "page",
    "Rarity": "rarity",
    "Type": "type",
    "Attunement": "attunement",
    "Damage": "damage",
    "Properties": "properties",
    "Mastery": "mastery",
    "Weight": "weight",
    "Value": "value",
}

EXPECTED_RARITIES = {"mundane", "common", "uncommon", "rare", "very rare", "legendary", "artifact"}


def split_list(value: str, sep: str) -> list[str]:
    """Same parsing shop.py uses: split, strip, drop empties."""
    return [p.strip() for p in value.split(sep) if p.strip()]


def slug(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-")


def main() -> int:
    if not CSV_PATH.exists():
        print(f"[ERROR] {CSV_PATH} not found", file=sys.stderr)
        return 1

    items: list[dict] = []
    texts: dict[str, dict] = {}
    seen_ids: set[str] = set()
    warnings: list[str] = []

    with open(CSV_PATH, newline="", encoding="utf-8-sig") as f:
        for rec_no, row in enumerate(csv.DictReader(f), start=1):  # record #, not file line (Text spans lines)
            row = {k: (v.strip() if isinstance(v, str) else "") for k, v in row.items()}

            item = {key: row.get(col, "") for col, key in STRING_FIELDS.items()}

            if not item["id"]:
                item["id"] = f"#noid-{slug(item['name'])}"
                warnings.append(f"record {rec_no}: '{item['name']}' has no ID -> using {item['id']}")
            if item["id"] in seen_ids:
                warnings.append(f"record {rec_no}: duplicate ID {item['id']} ('{item['name']}')")
            seen_ids.add(item["id"])

            if item["rarity"] not in EXPECTED_RARITIES:
                warnings.append(f"record {rec_no}: unexpected rarity {item['rarity']!r} ('{item['name']}')")

            # List fields: Tags are comma-separated; Pools / Staple / Semi-Staple are pipe-separated.
            item["tags"] = split_list(row.get("Tags", ""), ",")
            item["pools"] = split_list(row.get("Pools", ""), "|")
            item["staple"] = split_list(row.get("Staple", ""), "|")
            item["semiStaple"] = split_list(row.get("Semi-Staple", ""), "|")

            text, table = row.get("Text", ""), row.get("Table", "")
            # shop.py's _get_item_weight checks `"sentient" in text.lower()` (sentient items
            # always have quantity 1). Precompute it so the generator never needs the
            # copyrighted description text.
            item["sentient"] = "sentient" in text.lower()
            items.append(item)

            if text or table:
                entry = {}
                if text:
                    entry["text"] = text
                if table:
                    entry["table"] = table  # raw pipe format; parsed in the app (parse_pipe_table port)
                texts[item["id"]] = entry

    items_path = OUT_DIR / "items.json"
    text_path = OUT_DIR / "item-text.json"
    # Compact separators: these files are downloaded by the browser, so smaller is better.
    items_json = json.dumps(items, ensure_ascii=False, separators=(",", ":"))

    if "--check" in sys.argv:
        # items.json is committed (the deploy uses it), so make sure it matches Items.csv.
        current = items_path.read_text(encoding="utf-8") if items_path.exists() else None
        if current != items_json:
            print("[ERROR] web/public/data/items.json is out of date with Items.csv. "
                  "Run `npm run data` (in web/) and commit the result.", file=sys.stderr)
            return 1
        print("[OK] items.json matches Items.csv")
        return 0

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    # newline="\n" keeps the file byte-identical on every OS (it's committed to git)
    items_path.write_text(items_json, encoding="utf-8", newline="\n")
    text_path.write_text(json.dumps(texts, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")

    for w in warnings:
        print(f"[WARN] {w}")
    print(f"[INFO] {len(items)} items -> {items_path.relative_to(REPO)} "
          f"({items_path.stat().st_size / 1024:.0f} KB)")
    print(f"[INFO] {len(texts)} descriptions -> {text_path.relative_to(REPO)} "
          f"({text_path.stat().st_size / 1024:.0f} KB)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
