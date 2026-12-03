<div align="center">
  <img src="assets/shopwright_24px.png" alt="Shopwright" />
  <p><em>A Dungeons &amp; Dragons 5e shop generator for Dungeon Masters</em></p>
  <p><a href="https://shop-wright.app"><strong>shop-wright.app</strong></a></p>
</div>

---
#### `>>>` DevHCarter
---

Shopwright stocks a fantasy shop in one click: pick a shop type, a town size and how wealthy the
town is, and it fills the shelves with items, quantities and prices. Lock the items you like,
reroll the rest, haggle with the price slider, and keep every shop you make, organised by
campaign and town.

It runs in your browser, installs like an app, and works offline.

## Contents

- [Getting started](#getting-started)
- [Your item list](#your-item-list)
- [Features](#features)
- [How generation works](#how-generation-works)
- [Desktop version](#desktop-version)
- [Development](#development)
- [Roadmap and feedback](#roadmap-and-feedback)

---

## Getting started

1. Open **[shop-wright.app](https://shop-wright.app)**.
2. Import your item list (see [below](#your-item-list)). You only do this once per browser.
3. Choose a **Shop Type**, **City Size** and **Wealth** in Stock Settings, then press **Generate Shop**.
4. **Sign in** (with an email link) when you want to keep a shop. Saved shops save every change
   automatically and sync between your devices.

**Install it as an app:** in Chrome or Edge, use the install icon in the address bar (or the
browser menu → *Install Shopwright*). It then opens in its own window and works without an
internet connection; changes sync when you're back online.

## Your item list

Shopwright doesn't ship with any items: most item descriptions come from copyrighted books, so
you bring your own list. Import it from the welcome panel or **⚙ App Settings → Item List**.

- If you used desktop Shopwright, choose its **`Items.csv`**: it's already in the right format.
- Otherwise download the **blank template** from the same place and fill it in.

The list is read and stored **in your browser only**; it is never uploaded. On another device or
browser, import it there too.

| Column | |
|---|---|
| `Name`, `Rarity` | Required. Rarity is mundane, common, uncommon, rare, very rare, legendary or artifact. |
| `ID`, `Source`, `Page` | Optional; source + page are shown in the inspector. |
| `Type`, `Attunement`, `Damage`, `Properties`, `Mastery`, `Weight` | Optional details. |
| `Value` | The list price, e.g. `50 gp`. |
| `Tags` | Comma-separated (see [Tags](#tags)). |
| `Pools`, `Staple`, `Semi-Staple` | Shop pools the item belongs to, separated with `\|` (e.g. `magic\|alchemy`). |
| `Text`, `Table` | Optional description and table, shown in the item inspector. |

## Features

- **Shop** — generate, reroll 10–30% of the unlocked items, add any item by hand, lock items
  (double-click), adjust prices 50–125%, and right-click an item to reroll it, mark it sold or
  remove it. The inspector shows the selected item's details.
- **Campaigns & Saves** — every saved shop, in optional campaign and town folders (new saves land
  in *Unsorted*). Move, rename, and delete to a **Trash** you can restore from.
- **Sell Item** — a player sells something to the shop: look it up and get an offer at the shop's
  buy cut (80% by default).
- **Item Gallery** — browse and filter your whole item list by name, rarity, source and tags.
- **Shopkeeper** — generate an NPC to run the shop (races are customisable), plus shop notes.
- **Shop Info** — services, prices and tips for each kind of shop.
- **Transaction Log** — sales and purchases per campaign and session; export to CSV.
- **App Settings** — startup defaults, display options, light/dark theme, which tabs to show.
  When signed in, settings follow your account.
- **Your data** — *Download all my data* (a full JSON backup) and *Import from desktop Shopwright*
  (your old `shops.db` or a shop's `.json` export).

## How generation works

### Shop types

Alchemy · Armory · Blacksmith · Fletcher · General Store · Jeweler & Curiosities · Magic ·
Scribe & Scroll · Stables & Outfitter

### City size

Controls how many items appear, and how many of each:

| Size | Item count |
|---|---|
| Village | 10–15 |
| Town | 15–25 |
| City | 25–35 |
| Metropolis | 35–60 |

### Wealth → rarity mix

The starting mix for each wealth level; the sliders in Stock Settings fine-tune it.

| Wealth | Common | Uncommon | Rare | Very Rare | Legendary | Artifact |
|---|---|---|---|---|---|---|
| Poor | 55% | 30% | 15% | 0% | 0% | 0% |
| Average | 40% | 30% | 24% | 5% | 1% | 0% |
| Rich | 30% | 25% | 20% | 15% | 10% | 0% |

### Staples and semi-staples

Some items belong in every shop of a type (a fletcher always has a longbow). **Staples** (✦)
always appear; **semi-staples** (✧) have a 50% chance. Neither counts against the item count.
General Stores are mostly staples and semi-staples, so they're predictable while still varying.

### Quantities

Each item gets `ceiling(size_mod × weight + 1)`:

- `size_mod` is a random number from the city size × rarity table below.
- `weight` (0–3) comes from the item: consumables stack the most; legendary, very rare and
  sentient items, vehicles and generic variants are always single.

| Rarity | Village | Town | City | Metropolis |
|---|---|---|---|---|
| Mundane | 0 – 5 | 0 – 10 | 2 – 15 | 5 – 30 |
| Common | 0 – 2 | 0 – 4 | 1 – 5 | 3 – 15 |
| Uncommon | 0 | 0 – 2 | 1 – 4 | 2 – 6 |
| Rare | 0 | 0 | 0 – 3 | 0 – 5 |
| Very Rare | 0 | 0 | 0 – 1 | 0 – 1 |
| Legendary | 0 | 0 | 0 | 0 |

### Rerolls and locks

**Reroll** swaps 10–30% of the unlocked regular items for new ones (staples are left alone, so the
shop keeps its size, and the items just swapped out can't come straight back). **Locked** items
survive rerolls and new shops.

### Tags

Include or exclude items by tag (Stock Settings → *Edit tags*). With any tag included, items need at
least one included tag.

- **Race/Creature:** Drow, Draconic, Dwarven, Elven, Fey, Fiendish, Giant
- **Damage/Element:** Acid, Fire, Force, Ice/Cold, Lightning, Necrotic, Poison, Psychic, Radiant,
  Thunder, Slashing, Piercing, Bludgeoning
- **Item Slot/Form:** Adventuring Gear, Ammunition, Artisans, Tools, Amulet/Necklace, Belt,
  Book/Tome, Boots/Footwear, Card/Deck, Cloak, Dust/Powder, Figurine, Food/Drink, Gloves/Bracers,
  Headwear, Instrument, Potion, Ring, Rod, Scroll, Staff, Tattoo, Wand, Other, Trade Good,
  Spellcasting Focus
- **Weapon & Armor:** Armor, Finesse, Generic Variant, Heavy/Medium/Light Armor, Heavy/Light Weapon,
  Melee, Ranged Weapon, Shield, Thrown, Two-Handed, Versatile, Weapon
- **Rarity:** Mundane, Common, Uncommon, Rare, Very Rare, Legendary, Artifact

## Desktop version

The original Python/Tkinter app, `shop.py`, is still in this repository as the reference the web
app was ported from. It needs Python 3.12+ and an `Items.csv` next to it (the item database isn't
included in this repository). Run `python shop.py`. Its saves (`data/shops.db`) can be brought into
the web app with *Import from desktop Shopwright*.

## Development

| | |
|---|---|
| App | React + TypeScript + Vite, plain CSS (`web/`) |
| Data & sync | IndexedDB in the browser (works offline); Supabase (Postgres + Auth + Row Level Security) for accounts |
| Hosting | Cloudflare Workers static assets; every push to `master` builds and deploys |
| Offline | `web/src/sw-template.js` service worker, generated into the build |

```
shop.py                   desktop app (reference implementation)
scripts/build_items.py    Items.csv → web/public/data/*.json (local dev only)
scripts/validate_engine.py  compares the TS engine with shop.py over thousands of shops
supabase/migrations/      database schema (run in order in the Supabase SQL editor)
web/src/engine/           shop generation, ported from shop.py (seeded RNG)
web/src/state/            app state and Shop tab logic
web/src/storage/, cloud/  local database, sync, sign-in
web/src/tabs/, components/  the UI
web/worker/               Cloudflare Worker (serves the app, daily Supabase keep-alive)
```

In `web/`:

```sh
npm install
npm run data       # optional: build local item files from ../Items.csv, so dev starts with items
npm run dev        # http://localhost:5173
npm test           # unit tests
npm run validate   # engine vs shop.py (needs Python and Items.csv)
npm run build      # typecheck + production build
```

Copy `web/.env.example` to `web/.env.local` and add your Supabase project URL and publishable key
to enable accounts locally.

### Changing stored data or the database

Saved data outlives the code that wrote it, and an open tab can keep running an older build after
a deploy, so everything stored is versioned (`web/src/storage/versions.ts` explains the rules):

- **Shop contents / settings** (`shops.data`, `settings.data`, plus the local working shop and item
  list): bump the version in `versions.ts` and add an upgrade step from the previous version.
  Older copies are upgraded when read; fields a build doesn't know are kept, not dropped.
- **Local database layout** (IndexedDB): bump `DB_VERSION` in `storage/db.ts` and add an
  `if (oldVersion < N)` step.
- **Cloud database:** add a migration in `supabase/migrations/` that also raises
  `public.schema_version()`, raise `REQUIRED_SCHEMA_VERSION` to match, and **run the migration
  before pushing the code**. Keep migrations additive so tabs still on the old build keep working.

## Roadmap and feedback

- [x] Web app with cloud saves, offline support and installable app
- [ ] Shop Info tab update
- [ ] Spell scroll / enspelled item randomiser
- [ ] Loot generator
- [ ] Player-viewable shop page (on hold)
- [ ] Desktop app build

Found a bug or have an idea? **[Open an issue](https://github.com/DevHCarter/Shopwright/issues/new/choose)**
(there's also a *Send feedback* link in App Settings). Suggestions are very welcome.
