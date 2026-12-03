# Developing Shopwright

## Stack

| | |
|---|---|
| App | React + TypeScript + Vite, plain CSS (`web/`) |
| Data & sync | IndexedDB in the browser (works offline); Supabase (Postgres + Auth + Row Level Security) for accounts |
| Hosting | Cloudflare Workers static assets; every push to `master` builds and deploys |
| Offline | `web/src/sw-template.js` service worker, generated into the build |

## Folder layout

```text
docs/                       user guide and these notes
scripts/build_items.py      Items.csv → web/public/data/*.json (local dev only, never committed)
supabase/migrations/        database schema, run in order in the Supabase SQL editor
web/src/engine/             shop generation (pure TypeScript, seeded RNG)
web/src/state/              app state and Shop tab logic
web/src/storage/, cloud/    local database, versioning, sync, sign-in
web/src/data/               item list import, desktop import, data download
web/src/tabs/, components/  the UI
web/src/styles/             theme.css (colours, fonts, buttons) and app.css (layout)
web/worker/                 Cloudflare Worker (serves the app, daily Supabase keep-alive)
```

## Running it

In `web/`:

```sh
npm install
npm run dev        # http://localhost:5173
npm test           # unit tests
npm run build      # typecheck + production build (output in web/dist/)
npm run preview    # serve the production build locally
```

Shopwright ships without item data. To start the dev server with items, put your own `Items.csv`
in the repo root and run `npm run data` (needs Python); otherwise import a CSV in the app.

Accounts are optional locally. To enable them, copy `web/.env.example` to `web/.env.local` and add
your Supabase project URL and publishable key.

## Deploying

Pushing to `master` deploys: Cloudflare Workers Builds runs `npm run build` in `web/` and then
`npx wrangler deploy`. The build needs `VITE_SUPABASE_URL` and `VITE_SUPABASE_PUBLISHABLE_KEY` as
Cloudflare build variables. The Worker's own Supabase settings are in `web/wrangler.jsonc`.

## Changing stored data or the database

Saved data outlives the code that wrote it, and an open tab can keep running an older build after
a deploy, so everything stored is versioned (`web/src/storage/versions.ts` explains the rules):

- **Shop contents / settings** (`shops.data`, `settings.data`, plus the local working shop and item
  list): bump the version in `versions.ts` and add an upgrade step from the previous version.
  Older copies are upgraded when read; fields a build doesn't know are kept, not dropped.
- **Local database layout** (IndexedDB): bump `DB_VERSION` in `storage/db.ts` and add an
  `if (oldVersion < N)` step.
- **Cloud database:** add a *new* migration in `supabase/migrations/` (never edit an old one) that
  also raises `public.schema_version()`, raise `REQUIRED_SCHEMA_VERSION` to match, and **run the
  migration before pushing the code**. Keep migrations additive so tabs still on the old build keep
  working.
