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

It runs in your browser, installs like an app, and works offline. Sign in to keep your shops and
sync them between devices.

**Use it at [shop-wright.app](https://shop-wright.app).** Shopwright doesn't ship with any items,
so you import your own item list the first time; the [user guide](docs/user-guide.md) explains the
format and everything else.

## Run it locally

You need [Node.js](https://nodejs.org) (LTS).

```sh
cd web
npm install
npm run dev        # http://localhost:5173
```

`npm test` runs the unit tests and `npm run build` makes a production build. Accounts and item
data are optional locally; see [docs/development.md](docs/development.md) for those, the folder
layout and how deploys work.

## Feedback

Found a bug or have an idea? **[Open an issue](https://github.com/DevHCarter/Shopwright/issues/new/choose)**
(there's also a *Send feedback* link in App Settings).
