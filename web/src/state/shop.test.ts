import { describe, expect, it } from 'vitest'
import { WEALTH_DEFAULTS, type ShopItem } from '../engine/index.ts'
import {
  changedFields,
  filterItems,
  mergeContent,
  shopContent,
  fingerprint,
  initialShopState,
  isMeaningful,
  sanitizeState,
  setSliderValue,
  shopReducer,
  sortItems,
  weightTotal,
} from './shop.ts'

function shopItem(name: string, over: Partial<ShopItem> = {}): ShopItem {
  return {
    itemId: '#' + name, name, rarity: 'common', itemType: 'Wondrous', source: 'DMG', page: '1',
    costGiven: '50 gp', quantity: 1, locked: false, attunement: '', damage: '', properties: '',
    mastery: '', weight: '', tags: [], marketPrice: null, stapleType: '', ...over,
  }
}

describe('setSliderValue (shop.py _on_slider; exact match checked by validate_engine.py)', () => {
  it('takes the excess from other sliders proportionally', () => {
    const w = setSliderValue({ ...WEALTH_DEFAULTS.Average }, 'legendary', 21)
    expect(weightTotal(w)).toBe(100)
    expect(w.legendary).toBe(21)
  })
  it('allows totals under 100', () => {
    const w = setSliderValue({ ...WEALTH_DEFAULTS.Average }, 'common', 0)
    expect(weightTotal(w)).toBe(60)
  })
})

describe('shopReducer', () => {
  const s0 = { ...initialShopState(), items: [shopItem('A'), shopItem('B', { locked: true })] }

  it('toggles locks and removes items by name', () => {
    expect(shopReducer(s0, { type: 'toggleLock', name: 'A' }).items[0].locked).toBe(true)
    expect(shopReducer(s0, { type: 'removeItem', name: 'B' }).items.map((i) => i.name)).toEqual(['A'])
  })
  it("won't add a duplicate name", () => {
    expect(shopReducer(s0, { type: 'addItem', item: shopItem('A') })).toBe(s0)
  })
  it('wealth resets the sliders to its preset', () => {
    const s = shopReducer(s0, { type: 'setSlider', rarity: 'rare', value: 90 })
    const r = shopReducer(s, { type: 'setWealth', wealth: 'Rich' })
    expect(r.settings.rarityWeights).toEqual(WEALTH_DEFAULTS.Rich)
  })
  it('tags cycle between include / exclude / off', () => {
    let s = shopReducer(s0, { type: 'setTag', tag: 'Elven', state: 1 })
    expect(s.settings.tagFilters).toEqual(['Elven'])
    s = shopReducer(s, { type: 'setTag', tag: 'Elven', state: 2 })
    expect([s.settings.tagFilters, s.settings.tagExcludes]).toEqual([[], ['Elven']])
    s = shopReducer(s, { type: 'setTag', tag: 'Elven', state: 0 })
    expect([s.settings.tagFilters, s.settings.tagExcludes]).toEqual([[], []])
  })
  it('a new shop forgets its saved-shop link but keeps its campaign', () => {
    const filed = shopReducer(s0, { type: 'setFolder', campaignId: 'c1', townId: null })
    const saved = shopReducer(filed, { type: 'markSaved', shopId: 'x', savedAt: '2026-12-01T00:00:00.000Z' })
    expect(saved.savedShopId).toBe('x')
    const fresh = shopReducer(saved, { type: 'setItems', items: [], newShop: true })
    expect([fresh.savedShopId, fresh.savedAt, fresh.campaignId]).toEqual([null, null, 'c1'])
    expect(shopReducer(saved, { type: 'markUnsaved' }).savedShopId).toBeNull()
  })
  it('fingerprint ignores object key order (cloud JSON comes back reordered)', () => {
    const a = { ...s0, settings: { ...s0.settings } }
    const reordered = { ...s0, settings: Object.fromEntries(Object.entries(s0.settings).reverse()) as typeof s0.settings }
    expect(fingerprint(reordered)).toBe(fingerprint(a))
    expect(fingerprint({ ...a, name: 'Other' })).not.toBe(fingerprint(a))
  })
})

describe('sorting and filtering', () => {
  const items = [
    shopItem('Zeta', { rarity: 'rare', costGiven: '500 gp', quantity: 2 }),
    shopItem('alpha', { rarity: 'rare', costGiven: '5 sp', quantity: 9 }),
    shopItem('Mid', { rarity: 'common', costGiven: '1,000 gp', itemType: 'Potion' }),
  ]
  it('default rarity sort is by rarity rank, then name', () => {
    expect(sortItems(items, { column: 'rarity', ascending: true }).map((i) => i.name)).toEqual(['Mid', 'alpha', 'Zeta'])
    expect(sortItems(items, { column: 'rarity', ascending: false }).map((i) => i.name)).toEqual(['Zeta', 'alpha', 'Mid'])
  })
  it('cost sorts by parsed gp value', () => {
    expect(sortItems(items, { column: 'cost', ascending: true }).map((i) => i.name)).toEqual(['alpha', 'Zeta', 'Mid'])
  })
  it('filter matches name, rarity or type', () => {
    expect(filterItems(items, 'potion').map((i) => i.name)).toEqual(['Mid'])
    expect(filterItems(items, 'RARE').length).toBe(2)
  })
})

describe('working shop copy', () => {
  it('an empty shop is not worth asking about', () => {
    expect(isMeaningful(initialShopState())).toBe(false)
    expect(isMeaningful({ ...initialShopState(), items: [shopItem('A')] })).toBe(true)
  })
  it('sanitizeState repairs junk and old shapes field by field', () => {
    const s = sanitizeState({ name: 'X', settings: { shopType: 'Nope', citySize: 'City', rarityWeights: { rare: 500, common: 10 } }, priceMod: 999 })
    expect(s.name).toBe('X')
    expect(s.settings.shopType).toBe('Magic')
    expect(s.settings.citySize).toBe('City')
    expect(s.settings.rarityWeights.rare).toBe(WEALTH_DEFAULTS.Average.rare) // 500 rejected
    expect(s.settings.rarityWeights.common).toBe(10)
    expect(s.priceMod).toBe(125)
    expect(sanitizeState(null)).toEqual(initialShopState())
  })
})

describe('merging a saved shop changed in two places', () => {
  const base = shopContent({ ...initialShopState(), name: 'Inn', items: [shopItem('A')] })
  it('keeps edits made here and takes fields changed elsewhere', () => {
    const mine = { ...base, items: [shopItem('A'), shopItem('B')] } // added an item here
    const theirs = { ...base, campaignId: 'c1', name: 'Renamed' } // moved + renamed elsewhere
    const m = mergeContent(base, mine, theirs)
    expect([m.campaignId, m.name, m.items.length]).toEqual(['c1', 'Renamed', 2])
    expect(changedFields(base, m).sort()).toEqual(['campaignId', 'items', 'name'])
  })
  it('a field changed in both places keeps the local edit', () => {
    expect(mergeContent(base, { ...base, name: 'Mine' }, { ...base, name: 'Theirs' }).name).toBe('Mine')
  })
})
