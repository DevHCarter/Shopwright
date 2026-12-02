// State of the shop being edited, and the pure functions that change it.
// Random generation happens in the controller (useShopController), never in the reducer —
// reducers must be deterministic.

import {
  CITY_SIZES,
  SHOP_TYPES,
  WEALTH_DEFAULTS,
  WEALTHS,
  parseGivenCost,
  rarityRank,
  roundHalfEven,
  type RarityWeights,
  type ShopItem,
  type ShopSettings,
  type Shopkeeper,
  type Wealth,
  type WeightedRarity,
} from '../engine/index.ts'
import type { ShopRecord, SyncFields } from '../storage/db.ts'
import type { Prefs } from './prefs.ts'

export interface ShopState {
  name: string
  settings: ShopSettings
  /** Price adjustment in percent (50–125). */
  priceMod: number
  items: ShopItem[]
  notes: string
  shopkeeper: Shopkeeper | null
  /** Optional folders (null = "Unsorted"). Kept when a new shop is generated. */
  campaignId: string | null
  townId: string | null
  /** Id of the saved (cloud) shop this is. Once saved, every change autosaves to it. */
  savedShopId: string | null
  /** updatedAt of the saved version this state is based on (to spot newer cloud edits). */
  savedAt: string | null
}

/** Everything that gets saved, as a string — equal fingerprints mean nothing changed. */
export function fingerprint(s: ShopState): string {
  return stableStringify([s.name, s.settings, s.priceMod, s.items, s.notes, s.shopkeeper, s.campaignId, s.townId])
}

/** JSON with object keys sorted, so the same data always gives the same string
 * (the cloud database stores JSON with its own key order). */
export function stableStringify(v: unknown): string {
  return JSON.stringify(v, (_k, val: unknown) =>
    val && typeof val === 'object' && !Array.isArray(val)
      ? Object.fromEntries(Object.entries(val as Record<string, unknown>).sort(([x], [y]) => (x < y ? -1 : x > y ? 1 : 0)))
      : val,
  )
}

export type ShopContent = Omit<ShopRecord, keyof SyncFields | 'purgedAt'>

/** A saved shop's record contents, from the shop state. */
export function shopContent(s: ShopState): ShopContent {
  return {
    campaignId: s.campaignId,
    townId: s.townId,
    name: s.name,
    settings: s.settings,
    priceMod: s.priceMod,
    items: s.items,
    notes: s.notes,
    shopkeeper: s.shopkeeper,
  }
}

/** Fields whose values differ between two versions of a shop's contents. */
export function changedFields(a: ShopContent, b: ShopContent): (keyof ShopContent)[] {
  return (Object.keys(a) as (keyof ShopContent)[]).filter((k) => stableStringify(a[k]) !== stableStringify(b[k]))
}

/**
 * Three-way merge for a saved shop that changed both here and elsewhere (another device, or
 * Campaigns & Saves moving/renaming the open shop). `base` = the version both started from.
 * Fields changed only elsewhere come from `theirs`; fields changed here are kept.
 */
export function mergeContent(base: ShopContent, mine: ShopContent, theirs: ShopContent): ShopContent {
  const out = { ...mine } as Record<string, unknown>
  const mineChanged = new Set(changedFields(base, mine))
  for (const k of changedFields(base, theirs)) if (!mineChanged.has(k)) out[k] = theirs[k]
  return out as unknown as ShopContent
}

/** Open a saved shop: its record as shop state (validated, since it may come from anywhere). */
export function stateFromRecord(r: ShopRecord): ShopState {
  return { ...sanitizeState({ ...r }), savedShopId: r.id, savedAt: r.updatedAt }
}

export const WEIGHTED_RARITIES: WeightedRarity[] = ['common', 'uncommon', 'rare', 'very rare', 'legendary', 'artifact']

export function defaultSettings(): ShopSettings {
  return {
    shopType: 'Magic',
    citySize: 'Town',
    wealth: 'Average',
    rarityWeights: { ...WEALTH_DEFAULTS.Average },
    tagFilters: [],
    tagExcludes: [],
    mundaneOnly: false,
    excludeHomebrew: true, // shop.py default (include_homebrew pref defaults to "0")
  }
}

export function initialShopState(): ShopState {
  return {
    name: '',
    settings: defaultSettings(),
    priceMod: 100,
    items: [],
    notes: '',
    shopkeeper: null,
    campaignId: null,
    townId: null,
    savedShopId: null,
    savedAt: null,
  }
}

/** A new, empty shop using the App Settings startup defaults. */
export function freshShopState(prefs: Prefs): ShopState {
  const s = initialShopState()
  return {
    ...s,
    settings: {
      ...s.settings,
      shopType: prefs.defaultShopType,
      citySize: prefs.defaultCitySize,
      wealth: prefs.defaultWealth,
      rarityWeights: { ...WEALTH_DEFAULTS[prefs.defaultWealth] },
      excludeHomebrew: prefs.defaultExcludeHomebrew,
    },
    priceMod: prefs.defaultPriceMod,
  }
}

/** Is there anything here worth keeping (asked about before it's replaced)? */
export function isMeaningful(s: ShopState): boolean {
  const sk = s.shopkeeper
  return s.items.length > 0 || !!(sk && (sk.name || sk.race || sk.personality || sk.appearance))
}

// ── Rarity sliders ──────────────────────────────────────────────────────────

/**
 * shop.py `_on_slider`: set one slider. If the total would exceed 100%, take the excess
 * from the other sliders in proportion to their values (never below 0). Totals under 100
 * are allowed — the shortfall becomes "common" when generating.
 */
export function setSliderValue(weights: RarityWeights, rarity: WeightedRarity, value: number): RarityWeights {
  const w = { ...weights }
  const newVal = Math.trunc(value)
  w[rarity] = newVal
  const others = WEIGHTED_RARITIES.filter((r) => r !== rarity)
  const othersSum = others.reduce((s, r) => s + w[r], 0)
  if (newVal + othersSum <= 100) return w

  const excess = newVal + othersSum - 100
  const reducible = others.filter((r) => w[r] > 0).map((r) => [r, w[r]] as const)
  const reducibleSum = reducible.reduce((s, [, v]) => s + v, 0)
  if (reducibleSum > 0) {
    for (const [r, v] of reducible) {
      const cut = Math.min(v, roundHalfEven((excess * v) / reducibleSum))
      w[r] = Math.max(0, v - cut)
    }
    // Rounding leftovers come off the largest slider
    const remaining = others.reduce((s, r) => s + w[r], 0) + newVal - 100
    if (remaining > 0) {
      for (const [r] of [...reducible].sort((a, b) => b[1] - a[1])) {
        if (w[r] > 0) {
          w[r] = Math.max(0, w[r] - remaining)
          break
        }
      }
    }
  } else {
    w[rarity] = 100 - othersSum // nothing else to take from: clamp this one
  }
  return w
}

export function weightTotal(w: RarityWeights): number {
  return WEIGHTED_RARITIES.reduce((s, r) => s + w[r], 0)
}

// ── Tags ────────────────────────────────────────────────────────────────────

/** 0 = neutral, 1 = include, 2 = exclude (shop.py's 3-state tag buttons). */
export type TagState = 0 | 1 | 2

export type TagFilters = Pick<ShopSettings, 'tagFilters' | 'tagExcludes'>

export function tagState(settings: TagFilters, tag: string): TagState {
  if (settings.tagFilters.includes(tag)) return 1
  if (settings.tagExcludes.includes(tag)) return 2
  return 0
}

export function withTagState<T extends TagFilters>(settings: T, tag: string, state: TagState): T {
  const tagFilters = settings.tagFilters.filter((t) => t !== tag)
  const tagExcludes = settings.tagExcludes.filter((t) => t !== tag)
  if (state === 1) tagFilters.push(tag)
  if (state === 2) tagExcludes.push(tag)
  return { ...settings, tagFilters, tagExcludes }
}

// ── Sorting (shop.py `_sorted_items`) ───────────────────────────────────────

export type SortColumn = 'name' | 'rarity' | 'cost' | 'market' | 'quantity' | 'locked'
export interface SortState {
  column: SortColumn
  ascending: boolean
}

export function sortItems(items: ShopItem[], sort: SortState): ShopItem[] {
  const dir = sort.ascending ? 1 : -1
  const cmp = (a: number | string, b: number | string) => (a < b ? -1 : a > b ? 1 : 0)
  const key = (i: ShopItem): number | string => {
    switch (sort.column) {
      case 'name':
        return i.name.toLowerCase()
      case 'cost':
        return parseGivenCost(i.costGiven) ?? 0
      case 'market':
        return i.marketPrice ?? 0 // shop.py sorted this column by a missing field (no-op)
      case 'quantity':
        return i.quantity
      case 'locked':
        return i.locked ? 1 : 0
      default:
        return 0
    }
  }
  return [...items].sort((a, b) => {
    if (sort.column === 'rarity') {
      return dir * (cmp(rarityRank(a.rarity), rarityRank(b.rarity)) || cmp(a.name.toLowerCase(), b.name.toLowerCase()))
    }
    return dir * cmp(key(a), key(b))
  })
}

/** shop.py's table search: name, rarity or type contains the query. */
export function filterItems(items: ShopItem[], query: string): ShopItem[] {
  const q = query.trim().toLowerCase()
  if (!q) return items
  return items.filter(
    (i) => i.name.toLowerCase().includes(q) || i.rarity.toLowerCase().includes(q) || i.itemType.toLowerCase().includes(q),
  )
}

// ── Reducer ─────────────────────────────────────────────────────────────────

export type ShopAction =
  | { type: 'setName'; name: string }
  | { type: 'setSettings'; patch: Partial<ShopSettings> }
  | { type: 'setWealth'; wealth: Wealth }
  | { type: 'setSlider'; rarity: WeightedRarity; value: number }
  | { type: 'resetSliders' }
  | { type: 'setTag'; tag: string; state: TagState }
  | { type: 'setTags'; tagFilters: string[]; tagExcludes: string[] }
  | { type: 'setPriceMod'; value: number }
  /** Replace the whole inventory. `newShop` = a fresh, unsaved shop (the saved one stays saved). */
  | { type: 'setItems'; items: ShopItem[]; newShop?: boolean }
  | { type: 'updateItem'; name: string; patch: Partial<ShopItem> }
  | { type: 'removeItem'; name: string }
  | { type: 'toggleLock'; name: string }
  | { type: 'addItem'; item: ShopItem }
  | { type: 'markSaved'; shopId: string; savedAt: string }
  /** Forget the saved-shop link (signed out, or the saved shop is gone). */
  | { type: 'markUnsaved' }
  | { type: 'setFolder'; campaignId: string | null; townId: string | null }
  | { type: 'setShopkeeper'; shopkeeper: Shopkeeper | null }
  | { type: 'setNotes'; notes: string }
  | { type: 'restore'; state: ShopState }

export function shopReducer(state: ShopState, action: ShopAction): ShopState {
  switch (action.type) {
    case 'setName':
      return { ...state, name: action.name }
    case 'setSettings':
      return { ...state, settings: { ...state.settings, ...action.patch } }
    case 'setWealth': // shop.py: picking a wealth level resets the sliders to its preset
      return { ...state, settings: { ...state.settings, wealth: action.wealth, rarityWeights: { ...WEALTH_DEFAULTS[action.wealth] } } }
    case 'setSlider':
      return {
        ...state,
        settings: {
          ...state.settings,
          rarityWeights: setSliderValue(state.settings.rarityWeights, action.rarity, Math.max(0, Math.min(100, action.value))),
        },
      }
    case 'resetSliders':
      return { ...state, settings: { ...state.settings, rarityWeights: { ...WEALTH_DEFAULTS[state.settings.wealth] } } }
    case 'setTag':
      return { ...state, settings: withTagState(state.settings, action.tag, action.state) }
    case 'setTags':
      return { ...state, settings: { ...state.settings, tagFilters: action.tagFilters, tagExcludes: action.tagExcludes } }
    case 'setPriceMod':
      return { ...state, priceMod: Math.round(action.value) }
    case 'setItems':
      return { ...state, items: action.items, ...(action.newShop ? { savedShopId: null, savedAt: null } : {}) }
    case 'updateItem':
      return { ...state, items: state.items.map((i) => (i.name === action.name ? { ...i, ...action.patch } : i)) }
    case 'removeItem':
      return { ...state, items: state.items.filter((i) => i.name !== action.name) }
    case 'toggleLock':
      return { ...state, items: state.items.map((i) => (i.name === action.name ? { ...i, locked: !i.locked } : i)) }
    case 'addItem':
      if (state.items.some((i) => i.name === action.item.name)) return state
      return { ...state, items: [...state.items, action.item] }
    case 'markSaved':
      return { ...state, savedShopId: action.shopId, savedAt: action.savedAt }
    case 'markUnsaved':
      return state.savedShopId ? { ...state, savedShopId: null, savedAt: null } : state
    case 'setFolder':
      return { ...state, campaignId: action.campaignId, townId: action.townId }
    case 'setShopkeeper':
      return { ...state, shopkeeper: action.shopkeeper }
    case 'setNotes':
      return { ...state, notes: action.notes }
    case 'restore':
      return action.state
  }
}

// ── Draft validation ────────────────────────────────────────────────────────

/**
 * Drafts come from storage and may be from an older version of the app, so rebuild a
 * valid state from whatever is there, falling back to defaults field by field.
 */
export function sanitizeState(raw: unknown): ShopState {
  const base = initialShopState()
  if (!raw || typeof raw !== 'object') return base
  const r = raw as Partial<ShopState>
  const s = (r.settings ?? {}) as Partial<ShopSettings>
  const settings: ShopSettings = {
    shopType: SHOP_TYPES.includes(s.shopType as never) ? s.shopType! : base.settings.shopType,
    citySize: CITY_SIZES.includes(s.citySize as never) ? s.citySize! : base.settings.citySize,
    wealth: WEALTHS.includes(s.wealth as never) ? s.wealth! : base.settings.wealth,
    rarityWeights: { ...base.settings.rarityWeights },
    tagFilters: Array.isArray(s.tagFilters) ? s.tagFilters.filter((t) => typeof t === 'string') : [],
    tagExcludes: Array.isArray(s.tagExcludes) ? s.tagExcludes.filter((t) => typeof t === 'string') : [],
    mundaneOnly: !!s.mundaneOnly,
    excludeHomebrew: s.excludeHomebrew ?? base.settings.excludeHomebrew,
  }
  for (const rar of WEIGHTED_RARITIES) {
    const v = s.rarityWeights?.[rar]
    if (typeof v === 'number' && v >= 0 && v <= 100) settings.rarityWeights[rar] = Math.trunc(v)
  }
  return {
    name: typeof r.name === 'string' ? r.name : '',
    settings,
    priceMod: typeof r.priceMod === 'number' ? Math.max(50, Math.min(125, r.priceMod)) : 100,
    items: Array.isArray(r.items) ? r.items.filter((i) => i && typeof i.name === 'string') : [],
    notes: typeof r.notes === 'string' ? r.notes : '',
    shopkeeper: r.shopkeeper ?? null,
    campaignId: typeof r.campaignId === 'string' ? r.campaignId : null,
    townId: typeof r.townId === 'string' ? r.townId : null,
    savedShopId: typeof r.savedShopId === 'string' ? r.savedShopId : null,
    savedAt: typeof r.savedAt === 'string' ? r.savedAt : null,
  }
}
