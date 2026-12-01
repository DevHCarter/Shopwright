// Stock quantity generation, ported from shop.py:
//   qty = max(1, ceil(sizeMod * weight + 1))
// sizeMod: random float from the city-size × rarity range table.
// weight:  0–3 "stackability". 0 always gives quantity 1.

import { MARKET_PRICE_RANGES, TGS_SOURCES, normalizeRarity, type CitySize } from './constants.ts'
import type { Rng } from './rng.ts'
import type { Item } from './types.ts'

export const SIZE_MOD_RANGES: Record<CitySize, Record<string, readonly [number, number]>> = {
  Village: { mundane: [0, 5], common: [0, 2], uncommon: [0, 0], rare: [0, 0], 'very rare': [0, 0], legendary: [0, 0] },
  Town: { mundane: [0, 10], common: [0, 4], uncommon: [0, 2], rare: [0, 0], 'very rare': [0, 0], legendary: [0, 0] },
  City: { mundane: [2, 15], common: [1, 5], uncommon: [1, 4], rare: [0, 3], 'very rare': [0, 1], legendary: [0, 0] },
  Metropolis: { mundane: [5, 30], common: [3, 15], uncommon: [2, 6], rare: [0, 5], 'very rare': [0, 1], legendary: [0, 0] },
}

const VEHICLE_WORDS = [
  'ship', 'galley', 'longship', 'keelboat', 'rowboat', 'warship',
  'whaleboat', 'carriage', 'wagon', 'cart', 'sled', 'dogsled', 'chariot',
]
// Whole words only (optionally plural). Changed from shop.py, which matched substrings, so
// "Showmanship" and "Cartographer's Tools" counted as vehicles.
const VEHICLE_RE = new RegExp(`\\b(?:${VEHICLE_WORDS.join('|')})s?\\b`, 'i')

const CONSUMABLE_TAGS: ReadonlySet<string> = new Set([
  'Potion', 'Scroll', 'Ammunition', 'Oil', 'Dust/Powder', 'Food/Drink',
])

export function isVehicle(name: string): boolean {
  return VEHICLE_RE.test(name)
}

/** shop.py checks `"Generic Variant" in item["Tags"]` (a substring of the raw tag string). */
export function isGenericVariant(item: Item): boolean {
  return item.tags.join(', ').includes('Generic Variant') || item.type.includes('Generic Variant')
}

export function getSizeMod(citySize: string, rarity: string, rng: Rng): number {
  let key = normalizeRarity(rarity)
  if (key === 'none' || key === '') key = 'mundane'
  if (key === 'artifact' || key === 'varies' || key === 'unknown') return 0
  const table = SIZE_MOD_RANGES[citySize as CitySize] ?? SIZE_MOD_RANGES.Town
  const [lo, hi] = table[key] ?? [0, 0]
  return hi > 0 ? rng.uniform(lo, hi) : 0 // no random draw when hi is 0, same as Python
}

/** Stackability 0–3. (shop.py also honoured a "Quantity" column, which Items.csv doesn't have.) */
export function getItemWeight(item: Item): number {
  const rarity = normalizeRarity(item.rarity)
  const source = item.source.trim()

  if (rarity === 'legendary' || rarity === 'artifact') return 0
  if (rarity === 'very rare') return 0
  if (TGS_SOURCES.has(source) && rarity === 'rare') return 0
  if (item.sentient) return 0
  if (isGenericVariant(item)) return 0
  if (isVehicle(item.name)) return 0

  if (item.tags.some((t) => CONSUMABLE_TAGS.has(t))) {
    if (rarity === 'mundane' || rarity === 'none' || rarity === 'common') return 3
    if (rarity === 'uncommon') return 2
    return 1 // rare consumables still stack a little
  }

  if (rarity === 'mundane' || rarity === 'none') return 2
  if (rarity === 'common') return 1
  if (rarity === 'uncommon') return 1
  return 0
}

export function generateItemQuantity(item: Item, citySize: string, rng: Rng): number {
  const weight = getItemWeight(item)
  const sizeMod = getSizeMod(citySize, item.rarity, rng)
  return Math.max(1, Math.ceil(sizeMod * weight + 1))
}

/** Random integer price in the DMG range for the rarity, or null for mundane/artifact/etc. */
export function generateMarketPrice(rarity: string, rng: Rng): number | null {
  const range = MARKET_PRICE_RANGES[normalizeRarity(rarity)]
  if (!range) return null
  return rng.int(range[0], range[1])
}
