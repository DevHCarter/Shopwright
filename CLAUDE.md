# Shopwright — project context

Shopwright is a D&D 5e shop generator by DevHCarter. The original is a single-file
Python/Tkinter desktop app (`shop.py`, ~5,650 lines) with an item database (`Items.csv`,
6,437 items). We are rebuilding it as a **web app (installable PWA)** with cloud saves.
`shop.py` stays in the repo as the reference implementation until the web version replaces it.

## Decisions made (Dec 2026)

- **Platform:** installable PWA (website that installs like an app). Desktop-first; mobile
  layout is not a priority yet. A Tauri desktop build may come later from the same code.
- **Frontend:** React + TypeScript + Vite, plain CSS (no UI kit), `vite-plugin-pwa`
  (replaced by a hand-written service worker in Phase 6; its workbox deps 404 on npm).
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

**Light theme (Phase 8 redesign, user-requested — "parchment and ink"):** the live values are
in `web/src/styles/theme.css` (all text ≥ 4.5:1 contrast; gold is a fill only, gold *text* uses
`--accent-ink`). The original shop.py light values, for reference: bg `#E6E1D9`, fg `#2A1810`, accent `#C6974C`, sel/hdr `#D4BCA7`,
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
  sort by column, tab visibility toggles, sell buy-back % (default 80). Desktop-only
  features that are replaced or dropped are listed under "Web app model" below — don't port them.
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

## Web app model (user decisions, Dec 2026) — replaces shop.py's file-based saving

Shopwright is a website now, so the desktop save model goes away. Saved shops live in the cloud
permanently and save themselves; the user never manages files, drafts or save slots.

**Accounts and saving**
- **Sign in to save.** Anyone can open the site and generate shops without an account, but keeping
  a shop (and campaigns, the transaction log, settings) requires signing in. No guest saves.
- **The working shop** (not yet saved) survives a page refresh via a silent local copy. No
  "Welcome back" prompt — the app just reopens what you were doing.
- **Saving a shop** is one action ("Save", requires sign-in). After that the shop is a cloud
  document that **autosaves every change** — no Save dialog, no Ctrl+S, no "unsaved changes" chip.
- **Campaign / town are optional folders**, not save requirements. New saves go to "Unsorted";
  the user can file or move them any time.
- **Generate on a shop that has items:**
  - Shop not saved yet → popup: "Save this shop before generating a new one?"
    [Save] / [Don't save] / [Cancel]. Signed out, [Save] prompts sign-in first.
  - Shop already saved → no popup: it's already safe in the cloud. Generate starts a new, unsaved
    working shop and the saved one stays in Campaigns & Saves.
- The app keeps a hidden local cache of the user's data so it opens instantly and works offline,
  syncing to Supabase automatically. The user never sees or manages it.

**Dropped or replaced from shop.py**
- Save dialog that requires campaign + town, draft vs. saved status, Welcome Back prompt,
  "Save & start fresh", Ctrl+S quick-save, Generate/Clear "unlinking" the save → all replaced by
  the model above. (Phase 3 built these; rework them.)
- JSON import/export and Ctrl+E as a backup/sharing tool → replaced by cloud sync + share links.
  Keep only: **"Import from desktop Shopwright"** (old JSON exports and `shops.db`, one-time
  migration) and **"Download all my data"** (backup, since Supabase Free has no user-facing backups).
- Per-browser preferences → settings belong to the account and sync (defaults, price mod, custom
  shopkeeper races, column/tab visibility, theme).
- App Settings "changes apply when you click Save" → settings apply instantly.
- "Gallery items per page" setting → gone; the web gallery scrolls all items (virtualized list).
- Global Session # in the top bar → **each campaign has its own current session number**.
  Transactions link to campaign + shop records, not free-text shop names.
- Deleting is now permanent everywhere → shops/campaigns/log entries go to a **Trash** with restore
  instead of only an "are you sure" box.

**Keyboard shortcuts** — none for now (user decision, Dec 2026). Never hijack browser
shortcuts (Ctrl+R reloads the page, Ctrl+G is find-next, Ctrl+S saves the web page). Arrow keys
still move the selection inside the item table (plain list navigation).

**Supabase free-tier caveat:** projects pause after 7 days with no activity (data is kept, sync
stops until restored in the dashboard). Fine during development; before other people rely on it,
add a scheduled keep-alive or move to a paid plan.

## Phases

- [x] **0. Setup (user):** Node.js LTS installed; repo ready.
- [x] **1. Scaffold + data:** Vite/React/TS in `web/`; pixel theme CSS (dark first);
      `scripts/build_items.py` → JSON (fix ID bug). Milestone: `npm run dev` shows the shell.
- [x] **2. Engine port:** all logic above to TS with a **seeded RNG**. Validate against Python
      by generating thousands of shops in both and comparing distributions (rarity mix,
      counts, quantities).
- [x] **3. Shop tab + local saves:** mockup layout, generate/reroll/lock/price mod/inspector/
      context menu, IndexedDB saves, draft autosave. Milestone: usable core app.
- [x] **Deploy pipeline (done early):** GitHub → Cloudflare Workers Builds, live behind
      Cloudflare Access (private). Text-free `items.json` committed; item-text stripped from builds.
- [x] **4. Accounts + cloud saving:** Supabase schema (campaigns, towns, shops, transactions,
      settings — UUIDs, `updated_at`, soft-delete for Trash) + RLS + sign-in (consider Discord).
      Rework Phase 3 saving into the Web app model above: Save action, autosave of saved shops,
      Generate popup, silent working-shop copy, local cache + sync, per-campaign session #.
      No keyboard shortcuts. *Built Dec 2026. User setup still needed: run
      `supabase/migrations/*.sql` in the Supabase SQL editor; set Auth → URL Configuration
      (Site URL + redirect URLs for localhost:5173 and the deployed domain); add
      `VITE_SUPABASE_URL` / `VITE_SUPABASE_PUBLISHABLE_KEY` as Cloudflare build variables;
      Discord provider optional (its button appears automatically once enabled).*
- [x] **5. Remaining tabs:** Campaigns & Saves (folders, Unsorted, move, Trash), Gallery
      (virtualized), Sell, Shopkeeper, Shop Info, Transaction Log (per campaign, CSV export),
      App Settings (synced, instant). "Import from desktop Shopwright" (`shops.db` + old JSON)
      and "Download all my data". *Built Dec 2026. User setup: run
      `supabase/migrations/20261202000000_phase5.sql` after the init migration.*
- [ ] **6. Go public:** PWA manifest + offline; resolve copyright (item text); remove Cloudflare
      Access; custom domain (user is choosing a name); Supabase keep-alive or paid plan.
      *Built Dec 2026: PWA (manifest, icons, hand-written service worker), copyright resolved
      by shipping NO item data (user decision: each user imports their own item CSV, kept in
      their browser only), daily Supabase keep-alive cron. Items.csv / items.json untracked
      (history not rewritten, user decision). Remaining user steps: custom domain
      shop-wright.app, remove Cloudflare Access, Supabase Auth URLs for the new domain.*
- [ ] **7. Player share links:** read-only, live. *Deferred (user decision, Dec 2026): no
      player-facing features for now — DM-facing only. The disabled "Share with players"
      button was removed. Design notes if revisited: mockup Player board (phone-width list,
      filter chips, Ask to buy); avoid serving imported (copyrighted) descriptions.*
- [x] **8. Polish:** light theme, README rewrite, feedback link, optional Tauri build.
      *Built Dec 2026: light theme redesigned + "Match device" option (no flash on load),
      README rewritten for the web app, App Settings → About (version, build commit, Send
      feedback → GitHub issue templates in `.github/ISSUE_TEMPLATE/`). Tauri skipped for now
      (optional; the installable PWA covers desktop).*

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

- App state: `web/src/state/shop.ts` (ShopState, reducer, slider rebalancing = shop.py
  `_on_slider`, exact-checked by validate_engine.py; `fingerprint()` is key-order-stable) +
  `useShopController.ts` (all Shop-tab actions; randomness lives here, never in the reducer) +
  `usePrefs.ts` (local copy, synced `settings` record when signed in). `App.tsx`: startup,
  silent working-shop copy (IndexedDB kv `draft`, 300 ms), saved-shop autosave (800 ms) and
  reconcile with newer cloud versions, Generate/Open "Save this shop?" guard.
- Storage: `web/src/storage/db.ts` (IndexedDB v2 via `idb`) = local cache of the signed-in
  user's records (campaigns, towns, shops, transactions, settings) + `outbox` of unsent edits
  + kv. Records: UUID, `updatedAt` (client, newest wins), `deletedAt` (Trash). Cache is wiped
  on sign-out / account switch (kv `cacheOwner`). v1 Phase 3 stores were dropped on upgrade.
- Cloud: `web/src/cloud/` — `client.ts` (Supabase client from env; magic-link email + Discord
  OAuth), `remote.ts` (record↔row mapping, SupabaseRemote, FakeRemote), `sync.ts` (pull by
  server `synced_at` cursor with 5 s overlap, then push outbox; status idle/syncing/offline/
  error), `useCloud.ts` (auth, engine lifecycle, campaign/shop lists). Schema + RLS:
  `supabase/migrations/20261201000000_init.sql`; trigger ignores updates older than the row.
- Phase 5 tabs: `web/src/tabs/` (Sell, Gallery, Shopkeeper, ShopInfo, Log, Saves) +
  `components/SettingsDialog.tsx`. Settings = `state/prefs.ts` (`sanitizePrefs`; startup
  defaults apply to a fresh shop when nothing is in progress; light theme via
  `html[data-theme]`). Gallery is virtualized by hand (fixed 26 px rows). Trash: `deletedAt`
  stamp, a campaign/town takes its towns/shops with it (same stamp) and restore brings exactly
  those back; "Delete forever" = `purgedAt` tombstone with contents wiped (syncs to devices).
  Transaction actions as in shop.py: sold, player_sold (Sell tab), bought, refunded, other.
- Saved-shop autosave is a three-way merge (`mergeContent` in state/shop.ts): only fields
  edited here are written; fields changed elsewhere (another device, or a move/rename in
  Campaigns & Saves while the shop is open) are merged into the open shop.
- Import from desktop: `data/importDesktop.ts` reads shops.db with sql.js (lazy-loaded wasm)
  or a single-shop JSON export; drops item descriptions; fixes blank item_id by name lookup;
  merges campaigns by name. Importing twice duplicates shops (by design, user is warned).
- Item list (Phase 6): the app ships with no items. Users import an Items.csv-format CSV
  (`data/itemsCsv.ts` = browser port of build_items.py, parity-tested against the real
  Items.csv in `itemsCsv.test.ts`); stored in IndexedDB kv `catalog:items|text|info`, per
  browser, never uploaded, not wiped on sign-out. `data/items.ts` `loadCatalog()`; in
  `npm run dev` only, the generated public/data/*.json stand in until something is imported
  (localStorage `shopwright:noBundledItems=1` hides them). Builds strip public/data/.
  Import UI: `components/ItemListImport.tsx` (empty Shop/Gallery/Sell tabs + Settings).
- PWA: `public/manifest.webmanifest`, `public/icons/`, service worker template
  `src/sw-template.js` → `dist/sw.js` by a plugin in vite.config.ts (precache list + version
  hash; wasm cached on first use; Google Fonts cached; Supabase untouched). Registered in
  main.tsx, production only. vite-plugin-pwa was planned but its workbox deps 404 on npm.
- Worker: `web/worker/index.ts` serves assets and runs a daily cron (wrangler.jsonc
  `triggers`) calling Supabase RPC `keepalive()` (migration `20261203000000_keepalive.sql`,
  security invoker, no table access). Supabase URL + publishable key are wrangler `vars`.
- Dev-only fake cloud: in `npm run dev`, localStorage `shopwright:fakeCloud` = `1` swaps
  Supabase for an in-browser fake with instant sign-in (`window.__fakeRemote.offline` to
  simulate offline). Browser tests use it; production builds never enable it.
- Theme: prefs.theme `dark|light|system`; `usePrefs` applies it (`html[data-theme]`, meta
  theme-color) and mirrors it to localStorage `shopwright:theme`, which an inline script in
  index.html applies before the app loads. Colour tokens only in theme.css: `--accent` = gold
  fill, `--accent-ink` = gold as text/outline, `--btn-shadow`, `--danger-fg`, `--backdrop`.
- Build constants `__APP_VERSION__` (package.json) and `__APP_COMMIT__` (Cloudflare's
  `WORKERS_CI_COMMIT_SHA`, else "local") via vite `define`; declared in `src/globals.d.ts`.
- Testing in a real browser: playwright-core + the installed Edge (`channel: 'msedge'`),
  installed in the scratchpad, not the project.
- Versioning (`storage/versions.ts`, Dec 2026, user-requested): every stored document has a
  version — `shops.data.v` (SHOP_DATA_VERSION), `settings.data.v`, kv `draft.v`, kv
  `catalog:info.v`; IndexedDB `DB_VERSION` with gated `if (oldVersion < N)` steps; cloud
  `public.schema_version()` (migration `20261204000000_schema_version.sql`, = 4) checked by
  SyncEngine against REQUIRED_SCHEMA_VERSION before syncing (too low → "Sync problem", edits wait
  in the outbox). Upgrades are lazy (`upgrade(kind, raw)` on read). Unknown shop fields ride in
  `ShopRecord.extra` and are written back; too-new contents can't be overwritten (`putLocal`
  throws OutdatedAppError) but metadata patches (name/folder/Trash/purge) are allowed. Update
  banner (`onUpdateNotice`): 'available' when a new service worker takes over (main.tsx, plus an
  hourly `reg.update()`), 'outdated' on too-new data or IndexedDB VersionError.
  **Deploy order: run a migration before pushing code that needs it; keep migrations additive.**
- Git Bash quirk: vitest sometimes fails with "Cannot read properties of undefined (reading
  'config')" / "no tests" from Bash. Run it from PowerShell instead — the code is fine.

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
