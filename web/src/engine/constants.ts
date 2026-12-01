// Numeric/lookup tables ported from shop.py. Large word lists live in tables.ts.

export const SHOP_TYPE_TO_POOL = {
  Alchemy: 'alchemy',
  Blacksmith: 'blacksmith',
  Fletcher: 'fletcher_bowyer',
  'General Store': 'general_store',
  'Jeweler & Curiosities': 'jeweler',
  Magic: 'magic',
  'Scribe & Scroll': 'scribe_scroll',
  'Stables & Outfitter': 'stables',
} as const

export type ShopType = keyof typeof SHOP_TYPE_TO_POOL
export const SHOP_TYPES = Object.keys(SHOP_TYPE_TO_POOL) as ShopType[]

/** City size → [min, max] number of regular item slots. */
export const CITY_SIZE_RANGES = {
  Village: [10, 15],
  Town: [15, 25],
  City: [25, 35],
  Metropolis: [35, 60],
} as const satisfies Record<string, readonly [number, number]>

export type CitySize = keyof typeof CITY_SIZE_RANGES
export const CITY_SIZES = Object.keys(CITY_SIZE_RANGES) as CitySize[]

export const RARITIES = [
  'mundane',
  'common',
  'uncommon',
  'rare',
  'very rare',
  'legendary',
  'artifact',
] as const
export type Rarity = (typeof RARITIES)[number]

/** Rarities that have a weight slider (mundane only appears via fallback/staples). */
export type WeightedRarity = Exclude<Rarity, 'mundane'>
export type RarityWeights = Record<WeightedRarity, number>

/** Wealth → default rarity weights (percent). */
export const WEALTH_DEFAULTS = {
  Poor: { common: 55, uncommon: 30, rare: 15, 'very rare': 0, legendary: 0, artifact: 0 },
  Average: { common: 40, uncommon: 30, rare: 24, 'very rare': 5, legendary: 1, artifact: 0 },
  Rich: { common: 30, uncommon: 25, rare: 20, 'very rare': 15, legendary: 10, artifact: 0 },
} as const satisfies Record<string, RarityWeights>

export type Wealth = keyof typeof WEALTH_DEFAULTS
export const WEALTHS = Object.keys(WEALTH_DEFAULTS) as Wealth[]

/** Sort order for rarities; unknown values sort last (99). */
export const RARITY_ORDER: Record<string, number> = {
  mundane: 0,
  none: 0,
  common: 1,
  uncommon: 2,
  rare: 3,
  'very rare': 4,
  legendary: 5,
  artifact: 6,
  varies: 7,
  unknown: 8,
  'unknown (magic)': 9,
}

/** DMG price ranges by rarity, in gp. */
export const RARITY_PRICE_RANGES: Record<string, readonly [number, number]> = {
  mundane: [1, 50],
  none: [1, 50],
  common: [50, 100],
  uncommon: [101, 500],
  rare: [501, 5000],
  'very rare': [5001, 50000],
  legendary: [50001, 500000],
  artifact: [100000, 1000000],
  varies: [10, 500],
  unknown: [10, 100],
  'unknown (magic)': [50, 500],
}

/** Ranges for the random "DMG Price Range" column. Only these rarities get one. */
export const MARKET_PRICE_RANGES: Record<string, readonly [number, number]> = {
  common: [50, 100],
  uncommon: [101, 500],
  rare: [501, 5000],
  'very rare': [5001, 50000],
  legendary: [50001, 500000],
}

/** The Griffon's Saddlebag books — treated as homebrew. */
export const TGS_SOURCES: ReadonlySet<string> = new Set(['TGS1', 'TGS2', 'TGS3', 'TGS4', 'TGS5'])

/** Tags that make an item culturally specific. Items with none of these are universal. */
export const CULTURAL_TAGS: ReadonlySet<string> = new Set([
  'Draconic',
  'Drow',
  'Dwarven',
  'Elven',
  'Fey',
  'Fiendish',
  'Giant',
])

export function normalizeRarity(r: string | null | undefined): string {
  return (r ?? '').trim().toLowerCase()
}

export function rarityRank(r: string): number {
  return RARITY_ORDER[normalizeRarity(r)] ?? 99
}

/** CSS class for a rarity's text color, e.g. "very rare" → "r-very-rare". */
export function rarityClass(rarity: string): string {
  return 'r-' + normalizeRarity(rarity).replace(/\s+/g, '-')
}
