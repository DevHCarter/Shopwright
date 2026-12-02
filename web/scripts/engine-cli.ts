// Command-line driver for the engine, used by scripts/validate_engine.py to compare the
// TypeScript port against shop.py. Runs directly on Node (which strips TS types natively):
//
//   node scripts/engine-cli.ts <job.json> <out.json>
//
// job.mode = "exact": run deterministic functions over given inputs.
// job.mode = "sim":   run randomized scenarios, output every generated shop.

import { readFileSync, writeFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import {
  applyPriceMod,
  createItemDb,
  createRng,
  formatCurrency,
  generateShop,
  generateShopName,
  generateShopkeeper,
  getItemWeight,
  normalizeRarity,
  parseGivenCost,
  parsePipeTable,
  rerollShop,
  rerollSingleItem,
  type Item,
  type ShopItem,
  type ShopSettings,
} from '../src/engine/index.ts'
import { setSliderValue } from '../src/state/shop.ts'

interface Scenario {
  id: string
  kind: 'generate' | 'reroll' | 'single' | 'names' | 'shopkeeper'
  n: number
  seed: number
  settings: ShopSettings
  /** reroll: lock this many items (from the top) before rerolling */
  lockFirst?: number
  /** reroll: how many rerolls in a row */
  rerolls?: number
  /** single: reroll the items at these positions, one after another */
  positions?: number[]
}

type Row = [name: string, rarity: string, qty: number, stapleType: string, marketPrice: number | null]
const toRows = (items: ShopItem[]): Row[] =>
  items.map((i) => [i.name, normalizeRarity(i.rarity), i.quantity, i.stapleType, i.marketPrice])

function loadItems(): Item[] {
  const itemsPath = fileURLToPath(new URL('../public/data/items.json', import.meta.url))
  return JSON.parse(readFileSync(itemsPath, 'utf-8')) as Item[]
}

const [jobPath, outPath] = process.argv.slice(2)
const job = JSON.parse(readFileSync(jobPath, 'utf-8'))

if (job.mode === 'exact') {
  const out = {
    parse: (job.costs as string[]).map((c) => parseGivenCost(c)),
    format: (job.gpValues as number[]).map((v) => formatCurrency(v)),
    priceMod: (job.costs as string[]).map((c) => (job.mods as number[]).map((m) => applyPriceMod(c, m))),
    tables: (job.tables as string[]).map((t) => parsePipeTable(t)),
    // Stackability weight for every item, in items.json (= CSV) order
    weights: loadItems().map((i) => getItemWeight(i)),
    // Rarity slider rebalancing (shop.py ShopApp._on_slider)
    sliders: (job.sliders as [Record<string, number>, string, number][]).map(([w, r, v]) =>
      setSliderValue(w as never, r as never, v),
    ),
  }
  writeFileSync(outPath, JSON.stringify(out))
} else if (job.mode === 'sim') {
  const db = createItemDb(loadItems())
  const results: Record<string, unknown[]> = {}

  for (const sc of job.scenarios as Scenario[]) {
    const rng = createRng(sc.seed)
    const runs: unknown[] = []
    for (let k = 0; k < sc.n; k++) {
      if (sc.kind === 'names') {
        runs.push(generateShopName(sc.settings.shopType, rng))
        continue
      }
      if (sc.kind === 'shopkeeper') {
        const s = generateShopkeeper(rng)
        runs.push([s.name, s.race, s.personality, s.appearance, s.quirk])
        continue
      }
      let items = generateShop(db, sc.settings, rng)
      if (sc.kind === 'reroll') {
        items = items.map((it, idx) => (idx < (sc.lockFirst ?? 0) ? { ...it, locked: true } : it))
        for (let r = 0; r < (sc.rerolls ?? 1); r++) {
          items = rerollShop(db, items, sc.settings, rng)?.items ?? items
        }
      } else if (sc.kind === 'single') {
        for (const pos of sc.positions ?? [0]) {
          if (pos >= items.length) continue
          items = rerollSingleItem(db, items, items[pos], sc.settings, rng)?.items ?? items
        }
      }
      runs.push(toRows(items))
    }
    results[sc.id] = runs
  }
  writeFileSync(outPath, JSON.stringify(results))
} else {
  throw new Error(`Unknown mode ${job.mode}`)
}
