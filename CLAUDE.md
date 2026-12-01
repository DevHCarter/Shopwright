# Shopwright — project context

Shopwright is a D&D 5e shop generator by DevHCarter. The original is a single-file
Python/Tkinter desktop app (`shop.py`, ~5,650 lines) with an item database (`Items.csv`,
6,437 items). We are rebuilding it as a **web app (installable PWA)** with cloud saves.
`shop.py` stays in the repo as the reference implementation until the web version replaces it.

## Decisions made (Dec 2026)

- **Platform:** installable PWA (website that installs like an app). Desktop-first; mobile
  layout is not a priority yet. A Tauri desktop build may come later from the same code.
- **Frontend:** React + TypeScript + Vite, plain CSS (no UI kit), `vite-plugin-pwa`.
- **Hosting:** Cloudflare Workers with static assets (`web/wrangler.jsonc`, SPA routing),
  auto-deploying from GitHub on push (Workers Builds: root `web`, build `npm run build`,
  deploy `npx wrangler deploy`). Worker name in wrangler.jsonc must match the dashboard.
- **Backend:** Supabase (Postgres + Auth + Row Level Security). Local-first: everything saves
  to browser storage (IndexedDB) instantly and works offline/signed-out; signed-in users sync
  to Supabase. Free-tier projects pause after 7 days of inactivity — local-first covers this.
- **Player share links:** read-only, live-updating view of one shop, served from Supabase.
- **Code location:** new web app lives in `web/` inside this repo.
- **Python stays for data:** `scripts/build_items.py` converts `Items.csv` → JSON for the app.

## Visual style — keep it

Pixelated / old-school fantasy look, matching the Tkinter app. Hard-edged pixel bevels
(stepped inset box-shadows), no rounded corners, pixel-style icons, no gradients.

**Fonts are deliberately chosen for readability — do not change them:**
- Title: **Jacquard 24** (Google Fonts) — only for the "Shopwright" wordmark / big titles.
- UI text: **Georgia** (sizes 7–17 used; most common 9, 10, bold 9/10/11).
- Item table rows: **Consolas** 9 (monospace).
- Note: Georgia/Consolas are Microsoft fonts, not on Android/Linux. Don't bundle them
  (license). A metric-compatible fallback (e.g. Gelasio for Georgia) is an open question
  for the user — ask before adding.

**Dark theme (default):** bg `#1a1a2e`, fg `#e0d8c0`, accent `#c9a84c`, sel `#2d2d4e`,
hdr `#0f0f1e`, button text = hdr, button active `#e6c06a`, rows odd `#1e1e30` / even
`#171725`, locked rows `#1e1e10` / `#17170d`, selected row `#2e2a14`,
danger `#8b0000` (active `#b22222`).

**Light theme:** bg `#E6E1D9`, fg `#2A1810`, accent `#C6974C`, sel/hdr `#D4BCA7`,
button text `#000000`, rows `#F8E6E0` / `#EDD8D2`, locked `#E8E8D8` / `#DDDDD0`,
selected `#D4BCA7`, button active `#A87B38`.

**Rarity colors** (dark / light): mundane `#999999`/`#A0A0A0`, common `#c8c8c8`/`#515151`,
uncommon `#1eff00`/`#17BB00`, rare `#0070dd`/`#005EBB`, very rare `#a335ee`/`#6D0FAC`,
legendary `#ff8000`/`#CE6700`, artifact `#cc1212`/`#AC0F0F`.

**Approved UI mockup:** https://claude.ai/artifact/VttGxHf8vQa8ixganoGfZf
- DM view: top bar (wordmark, shop name + reroll name, session #, sync status, account,
  settings) → tab bar → 3 columns: Stock Settings sidebar (moved out of its own tab) |
  inventory table + action bar (Generate, Reroll 10–30%, Add Item, Clear, Price Adjust
  50–125%, Share with players) | item inspector.
- Player view: read-only shop list with rarity colors, filter chips, "Ask to buy".

## How shop.py is organized (port source)

- Lines ~1–1135: pure logic + data — port this to `web/src/engine/` faithfully.
  - `generate_shop_items`: staples always added; semi-staples 50%; then fill `count`
    regular slots (locked items count against it) via `weighted_rarity_pick` with fallback
    order mundane→common→uncommon→rare→none→very rare→legendary; max `needed*20` attempts.
  - Filters: tag include/exclude, `culture_match` (items without a cultural tag are
    universal), mundane-only, exclude homebrew (TGS1–5 sources).
  - `generate_item_quantity`: `max(1, ceil(size_mod * weight + 1))`; `_SIZE_MOD_RANGES`
    by city size × rarity; `_get_item_weight` 0–3 (consumables stack, legendary/very rare/
    sentient/vehicles/generic variants = 0).
  - `CITY_SIZE_RANGES`, `WEALTH_DEFAULTS`, `RARITY_PRICE_RANGES`, `MARKET_PRICE_RANGES`,
    `SHOP_TYPE_TO_POOL`, `SOURCE_BOOKS`, `TAG_CATEGORIES`, `SHOP_NAME_PARTS` +
    `_NAME_PATTERNS`, shopkeeper pools, `SHOP_INFO`, `GENERAL_INFO`.
  - `format_currency`, `parse_given_cost`, `apply_price_mod`, `parse_pipe_table`
    (203 items have a `Table` column in pipe format).
- Lines ~1135–5656: `ShopApp(tk.Tk)` UI — reference for behavior only, do not port line
  by line. Tabs: Shop, Stock Settings, Sell Item, Campaigns & Saves, Item Gallery,
  Shopkeeper, Shop Info, Transaction Log, plus App Settings window. Features to keep:
  double-click lock, right-click menu (reroll item, lock, mark as sold → transaction log),
  sort by column, draft autosave + restore prompt, JSON import/export, keyboard shortcuts
  (Ctrl+G generate, Ctrl+R reroll), tab visibility toggles, sell buy-back % (default 80).
- SQLite schema (`init_db`): campaigns → towns → shops → shop_items, plus transactions,
  preferences. Mirror this in Supabase.

## Known bugs in shop.py (fix in the port)

- `_raw_to_shop_item` reads `raw.get("Item ID")` but the CSV column is `ID` → item_id
  always blank.
- Reads `Sane_Cost`, which doesn't exist in the CSV.
- README file structure is outdated (`Items_Beta_1.csv`, `data/` font that isn't present).
- Font registration is Windows-only (`ctypes.windll`); web version loads Jacquard 24 from
  Google Fonts instead.

## Copyright — resolve before public launch (Phase 5)

`Items.csv` `Text` holds full descriptions from WotC books (DMG'24 ~1,870 items, TCE, XGE,
etc.) and The Griffon's Saddlebag (TGS1–5, ~2,400 items, paid third-party). Don't deploy that
text publicly. Options: SRD 5.2 (CC-BY-4.0) text only; names/rarity/price/tags + book/page
reference without descriptions; or user-imported data. The generator does not depend on
description text. Local development with the full CSV is fine.

## Phases

- [ ] **0. Setup (user):** Node.js LTS installed; repo ready.
- [x] **1. Scaffold + data:** Vite/React/TS in `web/`; pixel theme CSS (dark first);
      `scripts/build_items.py` → JSON (fix ID bug). Milestone: `npm run dev` shows the shell.
- [x] **2. Engine port:** all logic above to TS with a **seeded RNG**. Validate against Python
      by generating thousands of shops in both and comparing distributions (rarity mix,
      counts, quantities).
- [ ] **3. Shop tab + local saves:** mockup layout, generate/reroll/lock/price mod/inspector/
      context menu, IndexedDB saves, draft autosave. Milestone: usable core app.
- [ ] **4. Remaining tabs:** Saves, Gallery, Sell, Shopkeeper, Shop Info, Transaction Log,
      App Settings; JSON import compatible with old exports; one-time `shops.db` importer.
- [ ] **5. Go live:** PWA manifest + offline; GitHub → Cloudflare Pages. Resolve copyright first.
- [ ] **6. Supabase:** schema + RLS + auth (consider Discord login) + sync.
- [ ] **7. Player share links:** read-only, live.
- [ ] **8. Polish:** light theme, README rewrite, feedback link, optional Tauri build.

## Working notes

- Commands (run in `web/`): `npm run data` (rebuild JSON from Items.csv), `npm run dev`
  (http://localhost:5173), `npm run build` (typecheck + production build).
- Data: `web/public/data/items.json` (generator fields; tags/pools/staple are arrays) and
  `item-text.json` (`{id: {text, table}}`, copyrighted, lazy-loaded). Both are gitignored
  and generated. Item "Thornpiercer" has no ID in the CSV → `#noid-thornpiercer`.
- CSS font sizes use `pt` to match the Tk sizes 1:1. Theme tokens: `web/src/styles/theme.css`.
- Engine: `web/src/engine/` (pure TS, every random function takes an `Rng` from `createRng(seed)`).
  `generate.ts` also holds pure versions of ShopApp's `_run_generate` (`generateShop`), `_reroll`
  (`rerollShop`), `_reroll_single_item` (`rerollSingleItem`). `tables.ts` was exported once from
  shop.py (names, shopkeepers, shop info, source books, tag categories).
- `npm test` = unit tests (synthetic data). `npm run validate` = `scripts/validate_engine.py`:
  exact-output checks + chi-square comparison of thousands of shops vs. the real shop.py code.
- The generator *does* read description text once: `"sentient" in Text` → qty 1. build_items.py
  precomputes this as `item.sentient`, so items.json alone is enough to generate shops.

## Approved changes from shop.py (user decision, Dec 2026)

1. Reroll swaps 10–30% of unlocked *regular* items only. Staples/semi-staples are untouched
   (no semi-staple re-flip), so shop size stays constant. shop.py grew shops on every reroll.
2. Culture filter removed from the app for now; the user will revisit it. Engine support stays
   (`culture` in `StockFilters`/`makeItemFilter`); `ShopSettings` doesn't carry it.
3. Vehicle check (qty 1) matches whole words, optionally plural. Still matched though not
   vehicles: "Sled Dog", "Ring of the Phantom Carriage", "…Ship in a Bottle".
4. Staple/semi markers only for the current shop type's pool.
5. No immediate repeats: Reroll Item can't return the item it replaces; a shop reroll can't
   bring back the items it just swapped out. No memory beyond the previous roll.

Still as in shop.py: items are deduplicated by name (24 names are shared, e.g. "Bolt").

- The user is a data-science student strong in Python, new to web dev and deployment —
  explain web-specific concepts briefly when they come up.
- Keep generation behavior identical to shop.py unless the user approves a change.
