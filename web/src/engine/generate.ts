// Shop generation, ported from shop.py:
//   generate_shop_items, weighted_rarity_pick, culture_match, _raw_to_shop_item
// plus the pure parts of ShopApp's _get_item_count, _get_rarity_weights, _run_generate,
// _reroll and _reroll_single_item.

import {
  CITY_SIZE_RANGES,
  CULTURAL_TAGS,
  SHOP_TYPE_TO_POOL,
  TGS_SOURCES,
  WEALTH_DEFAULTS,
  normalizeRarity,
  type CitySize,
  type RarityWeights,
  type ShopType,
  type Wealth,
} from './constants.ts'
import { generateItemQuantity, generateMarketPrice } from './quantity.ts'
import type { Rng } from './rng.ts'
import type { Item, ShopItem, StapleType } from './types.ts'

// ── Item database ───────────────────────────────────────────────────────────

export interface ItemDb {
  all: Item[]
  /** Pool key (e.g. "magic") → items in that pool, in CSV order. */
  byPool: Map<string, Item[]>
}

export function createItemDb(items: Item[]): ItemDb {
  const byPool = new Map<string, Item[]>()
  for (const pool of Object.values(SHOP_TYPE_TO_POOL)) byPool.set(pool, [])
  for (const item of items) {
    for (const pool of item.pools) byPool.get(pool)?.push(item) // unknown pools are ignored
  }
  return { all: items, byPool }
}

function poolFor(db: ItemDb, shopType: string): { poolKey: string; items: Item[] } {
  const poolKey = SHOP_TYPE_TO_POOL[shopType as ShopType] ?? ''
  return { poolKey, items: db.byPool.get(poolKey) ?? [] }
}

// ── Filters ─────────────────────────────────────────────────────────────────

export interface StockFilters {
  /** Item must have at least one of these tags (empty = no filter). */
  tagFilters?: Iterable<string> | null
  /** Item must have none of these tags. */
  tagExcludes?: Iterable<string> | null
  /** Active culture (e.g. "Elven"); items with no cultural tag always pass. */
  culture?: string | null
  /** Only mundane/common items. */
  mundaneOnly?: boolean
  /** Skip The Griffon's Saddlebag (TGS1–5). */
  excludeHomebrew?: boolean
}

export function cultureMatch(item: Item, activeCulture: string | null | undefined): boolean {
  if (!activeCulture) return true
  const cultures = item.tags.filter((t) => CULTURAL_TAGS.has(t))
  if (cultures.length === 0) return true // no cultural tag = universal
  return cultures.includes(activeCulture)
}

const MUNDANE_ONLY_RARITIES = new Set(['mundane', 'none', 'common', ''])

/** Builds the `tag_match` predicate from generate_shop_items. */
export function makeItemFilter(filters: StockFilters): (item: Item) => boolean {
  const include = new Set(filters.tagFilters ?? [])
  const exclude = new Set(filters.tagExcludes ?? [])
  const { culture, mundaneOnly, excludeHomebrew } = filters
  return (item) => {
    if (exclude.size && item.tags.some((t) => exclude.has(t))) return false
    if (include.size && !item.tags.some((t) => include.has(t))) return false
    if (!cultureMatch(item, culture)) return false
    if (mundaneOnly && !MUNDANE_ONLY_RARITIES.has(normalizeRarity(item.rarity))) return false
    if (excludeHomebrew && TGS_SOURCES.has(item.source)) return false
    return true
  }
}

// ── Building shop items ─────────────────────────────────────────────────────

/**
 * shop.py `_raw_to_shop_item`. `poolKey` is the current shop's pool: an item is only marked
 * staple/semi-staple if it's one *for this shop type*. (Changed from shop.py, which marked it
 * if it was a staple for any shop type.)
 */
export function toShopItem(raw: Item, citySize: string, rng: Rng, poolKey: string): ShopItem {
  const marketPrice = generateMarketPrice(raw.rarity, rng) // drawn before quantity, as in shop.py
  const stapleType: StapleType = raw.staple.includes(poolKey)
    ? 'staple'
    : raw.semiStaple.includes(poolKey)
      ? 'semi'
      : ''
  return {
    itemId: raw.id,
    name: raw.name,
    rarity: raw.rarity,
    itemType: raw.type,
    source: raw.source,
    page: raw.page,
    costGiven: raw.value,
    quantity: generateItemQuantity(raw, citySize, rng),
    locked: false,
    attunement: raw.attunement,
    damage: raw.damage,
    properties: raw.properties,
    mastery: raw.mastery,
    weight: raw.weight,
    tags: raw.tags,
    marketPrice,
    stapleType,
  }
}

/**
 * Picks a rarity: each rarity gets `pct` tickets out of (at least) 100; any shortfall below
 * 100 is filled with "common" tickets. Weights summing over 100 just make a bigger pool.
 */
export function weightedRarityPick(weights: Partial<Record<string, number>>, rng: Rng): string {
  const pool: string[] = []
  for (const [rarity, pct] of Object.entries(weights)) {
    for (let i = 0; i < (pct ?? 0); i++) pool.push(rarity)
  }
  while (pool.length < 100) pool.push('common')
  return rng.choice(pool)
}

/** If the picked rarity has nothing left, try these in order. */
const FALLBACK_ORDER = ['mundane', 'common', 'uncommon', 'rare', 'none', 'very rare', 'legendary']

export interface GenerateOptions extends StockFilters {
  shopType: string
  /** Regular slots to fill. Kept regular items count against it; staples never do. */
  count: number
  rarityWeights: Partial<Record<string, number>>
  /** Items kept as-is (locked, or kept during a reroll). They come first in the result. */
  existingLocked?: ShopItem[]
  /** Names that may not be picked this run (but aren't added to the shop). */
  excludeNames?: Iterable<string>
  /** Run steps 1–2 (staples, semi-staple coin flips). Default true; rerolls turn it off. */
  includeStaples?: boolean
  citySize: string
}

/**
 * shop.py `generate_shop_items`:
 *  1. staples — always added
 *  2. semi-staples — 50% chance each
 *  3. regular items — fill `count` minus kept regular items, via weighted rarity pick +
 *     fallback, giving up after `needed * 20` attempts.
 *
 * Changed from shop.py: only kept *regular* items count against `count` (shop.py counted
 * every kept item, staples included).
 */
export function generateShopItems(db: ItemDb, opts: GenerateOptions, rng: Rng): ShopItem[] {
  const { poolKey, items: sourceItems } = poolFor(db, opts.shopType)
  if (sourceItems.length === 0) return []

  const matches = makeItemFilter(opts)

  const staplePool = sourceItems.filter((i) => i.staple.includes(poolKey))
  const semiStaplePool = sourceItems.filter((i) => i.semiStaple.includes(poolKey))
  const stapleNames = new Set([...staplePool, ...semiStaplePool].map((i) => i.name))
  const regularPool = sourceItems.filter((i) => !stapleNames.has(i.name))

  const locked = opts.existingLocked ?? []
  const result: ShopItem[] = [...locked]
  const existingNames = new Set(locked.map((i) => i.name))
  const blocked = new Set([...existingNames, ...(opts.excludeNames ?? [])])

  const includeStaples = opts.includeStaples ?? true

  // 1. Staples
  for (const raw of includeStaples ? staplePool : []) {
    if (!blocked.has(raw.name) && matches(raw)) {
      result.push({ ...toShopItem(raw, opts.citySize, rng, poolKey), stapleType: 'staple' })
      blocked.add(raw.name)
    }
  }

  // 2. Semi-staples (the coin flip only happens for items that pass the checks, like Python's `and`)
  for (const raw of includeStaples ? semiStaplePool : []) {
    if (!blocked.has(raw.name) && matches(raw) && rng.random() < 0.5) {
      result.push({ ...toShopItem(raw, opts.citySize, rng, poolKey), stapleType: 'semi' })
      blocked.add(raw.name)
    }
  }

  // 3. Regular items. The filter result never changes during a run, so apply it once per
  // bucket up front (shop.py re-ran it on every attempt; same outcome, much faster).
  const needed = Math.max(0, opts.count - locked.filter((i) => i.stapleType === '').length)
  const buckets = new Map<string, Item[]>()
  for (const item of regularPool) {
    if (!matches(item)) continue
    const r = normalizeRarity(item.rarity)
    if (!buckets.has(r)) buckets.set(r, [])
    buckets.get(r)!.push(item)
  }

  let added = 0
  let attempts = 0
  while (added < needed && attempts < needed * 20) {
    attempts++
    const rarity = weightedRarityPick(opts.rarityWeights, rng)
    let chosen: Item | null = null
    for (const r of [rarity, ...FALLBACK_ORDER.filter((x) => x !== rarity)]) {
      const available = (buckets.get(r) ?? []).filter((x) => !blocked.has(x.name))
      if (available.length) {
        chosen = rng.choice(available)
        break
      }
    }
    if (!chosen) continue
    result.push(toShopItem(chosen, opts.citySize, rng, poolKey))
    blocked.add(chosen.name)
    added++
  }

  return result
}

// ── App-level operations (pure versions of ShopApp methods) ────────────────

/** Everything from the Stock Settings sidebar that affects generation. */
export interface ShopSettings {
  shopType: ShopType
  citySize: CitySize
  wealth: Wealth
  /** Slider values. */
  rarityWeights: RarityWeights
  tagFilters: string[]
  tagExcludes: string[]
  mundaneOnly: boolean
  excludeHomebrew: boolean
  // Culture filter: removed from the app for now (shop.py never applied it either), but kept
  // in the engine — generateShopItems/makeItemFilter accept `culture`. To bring it back, add
  // `culture` here and pass it through in filtersOf().
}

/** shop.py `_get_item_count`: random slot count for the city size. */
export function pickItemCount(citySize: string, rng: Rng): number {
  const [lo, hi] = CITY_SIZE_RANGES[citySize as CitySize] ?? [15, 25]
  return rng.int(lo, hi)
}

/** shop.py `_get_rarity_weights`: "mundane only" overrides the sliders. */
export function effectiveRarityWeights(settings: Pick<ShopSettings, 'rarityWeights' | 'mundaneOnly'>): RarityWeights {
  if (settings.mundaneOnly) {
    return { common: 60, uncommon: 0, rare: 0, 'very rare': 0, legendary: 0, artifact: 0 }
  }
  return { ...settings.rarityWeights }
}

function filtersOf(s: ShopSettings) {
  return {
    tagFilters: s.tagFilters,
    tagExcludes: s.tagExcludes,
    citySize: s.citySize,
    mundaneOnly: s.mundaneOnly,
    excludeHomebrew: s.excludeHomebrew,
  }
}

/** shop.py `_run_generate`. If every weight is 0, falls back to Average defaults. */
export function generateShop(db: ItemDb, settings: ShopSettings, rng: Rng): ShopItem[] {
  const count = pickItemCount(settings.citySize, rng)
  let weights: RarityWeights = effectiveRarityWeights(settings)
  if (Object.values(weights).reduce((a, b) => a + b, 0) === 0) {
    weights = { ...WEALTH_DEFAULTS.Average }
  }
  return generateShopItems(
    db,
    { shopType: settings.shopType, count, rarityWeights: weights, ...filtersOf(settings) },
    rng,
  )
}

export interface RerollResult {
  items: ShopItem[]
  /** Fraction picked for this reroll, 0.10–0.30. */
  pct: number
  /** How many unlocked items were swapped out. */
  rerolled: number
}

/**
 * shop.py `_reroll`, with fixes: swaps out 10–30% (at least 1) of the unlocked *regular*
 * items. Staples and semi-staples stay put, so the shop keeps its size. The items swapped
 * out can't come straight back in this reroll (they can in later ones). Returns null when
 * the shop is empty.
 */
export function rerollShop(db: ItemDb, current: ShopItem[], settings: ShopSettings, rng: Rng): RerollResult | null {
  if (current.length === 0) return null
  const pct = rng.int(10, 30) / 100
  const isRegular = (i: ShopItem) => i.stapleType === ''
  const candidates = current.filter((i) => !i.locked && isRegular(i))
  const rerolled = candidates.length ? Math.max(1, Math.trunc(candidates.length * pct)) : 0
  const keep = new Set(rng.sample(candidates, candidates.length - rerolled))
  const dropped = candidates.filter((i) => !keep.has(i)).map((i) => i.name)
  const kept = current.filter((i) => !candidates.includes(i) || keep.has(i)) // original order
  const items = generateShopItems(
    db,
    {
      shopType: settings.shopType,
      count: current.filter(isRegular).length,
      rarityWeights: effectiveRarityWeights(settings),
      existingLocked: kept,
      excludeNames: dropped,
      includeStaples: false, // don't re-flip semi-staples each reroll (shop would slowly grow)
      ...filtersOf(settings),
    },
    rng,
  )
  return { items, pct, rerolled }
}

/**
 * shop.py `_reroll_single_item`: replace one unlocked item with a random item of the same
 * rarity (any rarity if none are left), in the same position. Returns the new list and the
 * new item, or null if the item is locked or nothing qualifies.
 *
 * Changed from shop.py: the item being replaced can't roll itself again. Only that one item
 * is excluded — there's no memory of earlier rolls.
 */
export function rerollSingleItem(
  db: ItemDb,
  current: ShopItem[],
  target: ShopItem,
  settings: ShopSettings,
  rng: Rng,
): { items: ShopItem[]; newItem: ShopItem } | null {
  if (target.locked) return null
  const { poolKey, items: sourceItems } = poolFor(db, settings.shopType)
  if (sourceItems.length === 0) return null

  const targetRarity = normalizeRarity(target.rarity)
  const existingNames = new Set(current.map((i) => i.name)) // includes target: no self-reroll
  const matches = makeItemFilter({
    tagFilters: settings.tagFilters,
    tagExcludes: settings.tagExcludes,
    mundaneOnly: settings.mundaneOnly,
    excludeHomebrew: settings.excludeHomebrew,
  })
  const ok = (x: Item) => !existingNames.has(x.name) && matches(x)

  let pool = sourceItems.filter((x) => normalizeRarity(x.rarity) === targetRarity && ok(x))
  if (pool.length === 0) pool = sourceItems.filter(ok)
  if (pool.length === 0) return null

  const newItem = toShopItem(rng.choice(pool), settings.citySize, rng, poolKey)
  const idx = current.findIndex((i) => i.name === target.name)
  const items = current.slice()
  if (idx >= 0) items[idx] = newItem
  return { items, newItem }
}
