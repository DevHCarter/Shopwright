# Shopwright — project context

Shopwright is a D&D 5e shop generator by DevHCarter, live at <https://shop-wright.app>. It's an
installable web app (PWA): generate a shop from a shop type, city size and wealth, lock/reroll
items, and keep shops in campaign/town folders. It was ported from a Python/Tkinter desktop app
(`shop.py`, removed from the repo in Dec 2026; it's in git history). The repo is public.

The user is a data-science student, strong in Python and new to web dev and deployment: explain
web-specific concepts briefly when they come up.

## Standing rules

- **No secrets in git.** `web/.env.local` stays ignored. The Supabase URL and *publishable* key in
  `web/wrangler.jsonc` are public by design (Row Level Security protects data); never commit a
  secret/service-role key.
- **Item descriptions stay out of the repo and the build.** Item text is copyrighted (WotC books,
  The Griffon's Saddlebag). The app ships with no items; each user imports their own CSV, kept in
  their browser only. Never commit `Items.csv`, `web/public/data/` or `item-text.json`; builds
  strip `public/data/`. (Old commits still contain the CSV; the user chose not to rewrite history
  for now.)
- **Don't change the fonts:** Jacquard 24 (wordmark/big titles only, from Google Fonts), Georgia
  (UI), Consolas (item table). Don't bundle Georgia/Consolas (licence).
- **Migrations are append-only:** never edit or delete a file in `supabase/migrations/`; add a new
  one (see "Versioning" below). Run it in Supabase *before* pushing code that needs it.
- **Don't touch `todo/`** (personal notes, gitignored).
- **Generation behaviour is settled.** Don't change how shops are generated without asking.
- **No keyboard shortcuts** (user decision). Never hijack browser shortcuts. Arrow keys still move
  the selection in the item table.
- **No player-facing features for now** (share links were deferred; DM-facing only).
- Commit/push only when asked. `master` auto-deploys.

## Stack

- React + TypeScript + Vite, plain CSS (no UI kit), in `web/`.
- Local-first: everything saves to IndexedDB instantly and works offline/signed-out; signed-in
  users sync to Supabase (Postgres + Auth + RLS).
- Hosting: Cloudflare Workers with static assets (`web/wrangler.jsonc`, SPA routing). Workers
  Builds deploys every push to `master` (root `web`, build `npm run build`, deploy
  `npx wrangler deploy`). Build variables: `VITE_SUPABASE_URL`, `VITE_SUPABASE_PUBLISHABLE_KEY`.
  The Worker name in wrangler.jsonc must match the dashboard.
- Supabase Free pauses after 7 days idle; the Worker's daily cron calls RPC `keepalive()`.

## Folder layout

```text
docs/                       user-guide.md (for DMs), development.md (for developers)
scripts/build_items.py      Items.csv → web/public/data/*.json (local dev only)
supabase/migrations/        schema + RLS, append-only
web/src/engine/             generation: pure TS, every random function takes an Rng (createRng(seed))
web/src/state/              shop.ts (ShopState, reducer, mergeContent), useShopController.ts
                            (all Shop-tab actions; randomness lives here), prefs.ts + usePrefs.ts
web/src/storage/            db.ts (IndexedDB cache + outbox + kv), versions.ts (data versions)
web/src/cloud/              client.ts (auth), remote.ts (record↔row, Supabase + fake), sync.ts,
                            useCloud.ts
web/src/data/               item CSV import (itemsCsv.ts), loadCatalog (items.ts), desktop import
                            (importDesktop.ts, sql.js), download.ts
web/src/tabs/, components/  UI. App.tsx: startup, working-shop copy, saved-shop autosave
web/src/styles/             theme.css (colour tokens, fonts, buttons), app.css (layout)
web/src/sw-template.js      service worker → dist/sw.js (plugin in vite.config.ts)
web/worker/index.ts         serves assets + daily keep-alive cron
```

## Commands (in `web/`)

`npm run dev` (<http://localhost:5173>) · `npm test` · `npm run build` (typecheck + build) ·
`npm run preview` · `npm run data` (local item JSON from `../Items.csv`).

- Git Bash quirk: vitest sometimes fails with "Cannot read properties of undefined (reading
  'config')" from Bash. Run it from PowerShell.
- Browser testing: playwright-core + installed Edge (`channel: 'msedge'`), installed in the
  scratchpad, not the project. Dev-only fake cloud: localStorage `shopwright:fakeCloud` = `1`
  swaps Supabase for an in-browser fake with instant sign-in (`window.__fakeRemote`).
- In `npm run dev` only, generated `public/data/*.json` stand in for an imported item list
  (localStorage `shopwright:noBundledItems=1` hides them).

## How saving works

- Anyone can generate shops; keeping them needs sign-in. The unsaved working shop survives refresh
  silently (kv `draft`). "Save" makes it a cloud document that autosaves every change; campaign/
  town are optional folders (default "Unsorted"). Each campaign has its own session number.
- Generate on an unsaved shop with items asks "Save this shop before generating a new one?";
  on a saved shop it just starts a new working shop.
- Deleting goes to Trash (`deletedAt`; a campaign/town takes its towns/shops along). "Delete
  forever" leaves a wiped `purgedAt` tombstone so it syncs.
- Sync: pull each table by server `synced_at` cursor (5 s overlap), then push the outbox. Newest
  `updatedAt` wins (a server trigger ignores older writes). The open saved shop merges field by
  field (`mergeContent`). The cache is wiped on sign-out/account switch (kv `cacheOwner`); the
  imported item list (kv `catalog:*`) is not.
- Settings belong to the account and apply instantly; theme is mirrored to localStorage
  `shopwright:theme` so index.html can apply it before load.

## Versioning

Every stored document has a version: `shops.data.v`, `settings.data.v`, kv `draft.v`,
`catalog:info.v`; IndexedDB `DB_VERSION` with gated `if (oldVersion < N)` steps; cloud
`public.schema_version()` checked against `REQUIRED_SCHEMA_VERSION` before syncing. Upgrades are
lazy (`upgrade(kind, raw)` on read); unknown shop fields ride in `ShopRecord.extra`; too-new
contents can't be overwritten (metadata patches still allowed); an update banner asks to reload.
Rules for changing any of these: `docs/development.md`.

## Visual style — keep it

Pixelated old-school fantasy look: hard-edged pixel bevels (stepped inset box-shadows), no rounded
corners, no gradients, pixel-style icons. Colours live only in `web/src/styles/theme.css`
(dark default, light "parchment and ink", plus "Match device"). `--accent` is a gold fill;
gold text/outlines use `--accent-ink`. CSS font sizes use `pt`. Rarity colours: mundane grey,
common light grey, uncommon green, rare blue, very rare purple, legendary orange, artifact red.

## Generation (approved differences from the desktop app)

1. Reroll swaps 10–30% of unlocked *regular* items only; staples/semi-staples untouched.
2. Culture filter hidden in the app (engine support stays).
3. Vehicle check (qty 1) matches whole words, optionally plural.
4. Staple/semi markers only for the current shop type's pool.
5. No immediate repeats on Reroll Item / shop reroll (memory of the previous roll only).

Items are deduplicated by name. Sentient items (precomputed `item.sentient`) get quantity 1.
