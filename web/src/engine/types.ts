/** One row of Items.csv as produced by scripts/build_items.py (no description text). */
export interface Item {
  id: string
  name: string
  source: string
  page: string
  rarity: string
  type: string
  attunement: string
  damage: string
  properties: string
  mastery: string
  weight: string
  value: string
  tags: string[]
  pools: string[]
  /** Pool keys this item is a staple for (always stocked). */
  staple: string[]
  /** Pool keys this item is a semi-staple for (50% chance). */
  semiStaple: string[]
  /** Description mentions "sentient" (precomputed; such items always have quantity 1). */
  sentient: boolean
}

export type StapleType = '' | 'staple' | 'semi'

/**
 * An item in a generated shop. Mirrors the dict from shop.py's `_raw_to_shop_item`,
 * minus description/table text (look those up by `itemId` when needed).
 */
export interface ShopItem {
  itemId: string
  name: string
  rarity: string
  itemType: string
  source: string
  page: string
  /** Book price string, e.g. "1,500 gp". Price modifier is applied at display time. */
  costGiven: string
  quantity: number
  locked: boolean
  attunement: string
  damage: string
  properties: string
  mastery: string
  weight: string
  tags: string[]
  /** Random price within the DMG range for the rarity ("DMG Price Range" column), or null. */
  marketPrice: number | null
  stapleType: StapleType
}
