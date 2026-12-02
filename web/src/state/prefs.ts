// App settings (shop.py's App Settings window + preferences table). Synced to the account
// when signed in (usePrefs.ts); they apply instantly, there is no Save button.

import {
  CITY_SIZES,
  SHOPKEEPER_POOLS,
  SHOP_TYPES,
  WEALTHS,
  type CitySize,
  type ShopType,
  type Wealth,
} from '../engine/index.ts'

/** Tabs that can be hidden (Shop and Campaigns & Saves are always shown, as in shop.py). */
export const HIDEABLE_TABS = ['Sell Item', 'Item Gallery', 'Shopkeeper', 'Shop Info', 'Transaction Log'] as const
export type HideableTab = (typeof HIDEABLE_TABS)[number]

export interface Prefs {
  // Startup defaults: used for a fresh shop
  defaultShopType: ShopType
  defaultCitySize: CitySize
  defaultWealth: Wealth
  /** Percent, 50â€“125 (the Price Adjust range). */
  defaultPriceMod: number
  defaultExcludeHomebrew: boolean
  // Behaviour
  /** Changing the shop type picks a new random name. */
  autoNameOnTypeChange: boolean
  /** Sell Item tab: what the shop pays, as % of the item's price (shop.py default 80). */
  sellPercent: number
  /** Races a random shopkeeper can be. */
  shopkeeperRaces: string[]
  // Table display
  showStapleIndicators: boolean
  showQuantityColumn: boolean
  showMarketColumn: boolean
  // Appearance
  /** 'system' follows the device's light/dark setting. */
  theme: 'dark' | 'light' | 'system'
  hiddenTabs: HideableTab[]
}

export const DEFAULT_PREFS: Prefs = {
  defaultShopType: 'Magic',
  defaultCitySize: 'Town',
  defaultWealth: 'Average',
  defaultPriceMod: 100,
  defaultExcludeHomebrew: true,
  autoNameOnTypeChange: true,
  sellPercent: 80,
  shopkeeperRaces: [...SHOPKEEPER_POOLS.races],
  showStapleIndicators: true,
  showQuantityColumn: true,
  showMarketColumn: true,
  theme: 'dark',
  hiddenTabs: [],
}

const clamp = (v: unknown, lo: number, hi: number, d: number) =>
  typeof v === 'number' && Number.isFinite(v) ? Math.max(lo, Math.min(hi, Math.round(v))) : d
const bool = (v: unknown, d: boolean) => (typeof v === 'boolean' ? v : d)
const oneOf = <T extends string>(v: unknown, list: readonly T[], d: T): T => (list.includes(v as T) ? (v as T) : d)

/** Settings come from storage or another device (maybe an older app version): validate each field. */
export function sanitizePrefs(raw: unknown): Prefs {
  const r = (raw && typeof raw === 'object' ? raw : {}) as Record<string, unknown>
  const d = DEFAULT_PREFS
  const races = Array.isArray(r.shopkeeperRaces) ? r.shopkeeperRaces.filter((x): x is string => typeof x === 'string' && !!x.trim()) : []
  return {
    defaultShopType: oneOf(r.defaultShopType, SHOP_TYPES, d.defaultShopType),
    defaultCitySize: oneOf(r.defaultCitySize, CITY_SIZES, d.defaultCitySize),
    defaultWealth: oneOf(r.defaultWealth, WEALTHS, d.defaultWealth),
    defaultPriceMod: clamp(r.defaultPriceMod, 50, 125, d.defaultPriceMod),
    defaultExcludeHomebrew: bool(r.defaultExcludeHomebrew, d.defaultExcludeHomebrew),
    autoNameOnTypeChange: bool(r.autoNameOnTypeChange, d.autoNameOnTypeChange),
    sellPercent: clamp(r.sellPercent, 10, 100, d.sellPercent),
    shopkeeperRaces: races.length ? races : [...d.shopkeeperRaces],
    showStapleIndicators: bool(r.showStapleIndicators, d.showStapleIndicators),
    showQuantityColumn: bool(r.showQuantityColumn, d.showQuantityColumn),
    showMarketColumn: bool(r.showMarketColumn, d.showMarketColumn),
    theme: oneOf(r.theme, ['dark', 'light', 'system'] as const, d.theme),
    hiddenTabs: Array.isArray(r.hiddenTabs) ? r.hiddenTabs.filter((t): t is HideableTab => HIDEABLE_TABS.includes(t as HideableTab)) : [],
  }
}
