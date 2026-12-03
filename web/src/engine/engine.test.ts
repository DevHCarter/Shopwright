// Unit tests for the engine (run: npm test). These use a tiny synthetic item list so they
// don't need the generated data files. (The port was also checked statistically against the
// original Python app before it was removed from the repo.)

import { describe, expect, it } from 'vitest'
import {
  applyPriceMod,
  createItemDb,
  createRng,
  formatCurrency,
  generateItemQuantity,
  generateShopItems,
  generateShopName,
  getItemWeight,
  isVehicle,
  parseGivenCost,
  parsePipeTable,
  rerollShop,
  rerollSingleItem,
  WEALTH_DEFAULTS,
  type Item,
  type ShopSettings,
} from './index.ts'

function item(name: string, over: Partial<Item> = {}): Item {
  return {
    id: '#' + name,
    name,
    source: 'DMG\'24',
    page: '1',
    rarity: 'common',
    type: 'Wondrous',
    attunement: '',
    damage: '',
    properties: '',
    mastery: '',
    weight: '',
    value: '50 gp',
    tags: [],
    pools: ['magic'],
    staple: [],
    semiStaple: [],
    sentient: false,
    ...over,
  }
}

const RARITY_LIST = ['mundane', 'common', 'uncommon', 'rare', 'very rare', 'legendary']
const ITEMS: Item[] = [
  item('Staple Torch', { rarity: 'mundane', staple: ['magic'] }),
  item('Semi Rope', { rarity: 'mundane', semiStaple: ['magic'] }),
  ...Array.from({ length: 120 }, (_, i) =>
    item(`Thing ${i}`, {
      rarity: RARITY_LIST[i % RARITY_LIST.length],
      tags: i % 2 ? ['Potion'] : ['Weapon'],
      source: i % 10 === 0 ? 'TGS1' : 'DMG\'24',
    }),
  ),
  item('Forge Hammer', { pools: ['blacksmith'] }),
  // A general-store staple that's also stocked by magic shops as a regular item
  item('Lantern', { pools: ['magic', 'general_store'], staple: ['general_store'] }),
]
const db = createItemDb(ITEMS)

const SETTINGS: ShopSettings = {
  shopType: 'Magic',
  citySize: 'Town',
  wealth: 'Average',
  rarityWeights: { ...WEALTH_DEFAULTS.Average },
  tagFilters: [],
  tagExcludes: [],
  mundaneOnly: false,
  excludeHomebrew: false,
}

describe('rng', () => {
  it('is reproducible from a seed', () => {
    const a = createRng(123)
    const b = createRng(123)
    expect(Array.from({ length: 5 }, () => a.random())).toEqual(Array.from({ length: 5 }, () => b.random()))
  })
  it('int() is inclusive on both ends', () => {
    const rng = createRng(1)
    const seen = new Set(Array.from({ length: 2000 }, () => rng.int(10, 15)))
    expect([...seen].sort()).toEqual([10, 11, 12, 13, 14, 15])
  })
  it('sample() returns distinct elements', () => {
    const s = createRng(9).sample([1, 2, 3, 4, 5, 6, 7], 4)
    expect(new Set(s).size).toBe(4)
  })
  it('choice() of an empty array throws, like Python', () => {
    expect(() => createRng(1).choice([])).toThrow()
  })
})

describe('currency', () => {
  it.each([
    [15, '15 gp'],
    [1.5, '1 gp 5 sp'],
    [0.5, '5 sp'],
    [0.07, '7 cp'],
    [12.34, '12 gp 3 sp 4 cp'],
    [1234567, '1,234,567 gp'],
    [0, '—'],
    [null, '—'],
  ])('formatCurrency(%s) = %s', (v, out) => expect(formatCurrency(v)).toBe(out))

  it('parses gp/sp/cp', () => {
    expect(parseGivenCost('1,500 gp')).toBe(1500)
    expect(parseGivenCost('5 sp')).toBe(0.5)
    expect(parseGivenCost('3 cp')).toBe(0.03)
    expect(parseGivenCost('priceless')).toBeNull()
    expect(parseGivenCost('2.675 gp')).toBe(2.67) // Python round() semantics
    expect(parseGivenCost('1.25 sp')).toBe(0.12) // tie → even
  })

  it('applies price modifiers with a 1 cp floor', () => {
    expect(applyPriceMod('100 gp', 110)).toBe('110 gp')
    expect(applyPriceMod('100 gp', 100)).toBe('100 gp')
    expect(applyPriceMod('1 cp', 50)).toBe('1 cp')
    expect(applyPriceMod('', 80)).toBe('—')
    expect(applyPriceMod('Varies', 80)).toBe('Varies')
  })
})

describe('parsePipeTable', () => {
  it('splits tables on blank lines', () => {
    expect(parsePipeTable('d6 | Effect\n1 | Fire\n2 | Ice\n\nA|B\nx|y')).toEqual([
      { headers: ['d6', 'Effect'], rows: [['1', 'Fire'], ['2', 'Ice']] },
      { headers: ['A', 'B'], rows: [['x', 'y']] },
    ])
    expect(parsePipeTable('  ')).toEqual([])
  })
})

describe('quantity', () => {
  it('weights follow shop.py rules', () => {
    expect(getItemWeight(item('x', { rarity: 'legendary' }))).toBe(0)
    expect(getItemWeight(item('x', { rarity: 'common', tags: ['Potion'] }))).toBe(3)
    expect(getItemWeight(item('x', { rarity: 'uncommon', tags: ['Scroll'] }))).toBe(2)
    expect(getItemWeight(item('x', { rarity: 'mundane' }))).toBe(2)
    expect(getItemWeight(item('x', { rarity: 'rare', source: 'TGS2' }))).toBe(0)
    expect(getItemWeight(item('x', { rarity: 'common', sentient: true }))).toBe(0)
    expect(getItemWeight(item('Rowboat', { rarity: 'mundane' }))).toBe(0)
  })
  it('vehicles match whole words only', () => {
    expect(isVehicle('Covered Wagon')).toBe(true)
    expect(isVehicle('Sailing Ship')).toBe(true)
    expect(isVehicle('Wagons')).toBe(true)
    expect(isVehicle('Dagger of Showmanship')).toBe(false)
    expect(isVehicle("Cartographer's Tools")).toBe(false)
    expect(isVehicle('Sledgehammer')).toBe(false)
  })
  it('weight 0 always gives quantity 1', () => {
    const rng = createRng(5)
    for (let i = 0; i < 50; i++) {
      expect(generateItemQuantity(item('x', { rarity: 'very rare' }), 'Metropolis', rng)).toBe(1)
    }
  })
})

describe('generateShopItems', () => {
  const gen = (over: object = {}, seed = 42) =>
    generateShopItems(db, { shopType: 'Magic', count: 20, rarityWeights: SETTINGS.rarityWeights, citySize: 'Town', ...over }, createRng(seed))

  it('always includes staples, fills `count` regular slots, no duplicates', () => {
    for (let seed = 0; seed < 20; seed++) {
      const items = gen({}, seed)
      expect(items.find((i) => i.name === 'Staple Torch')?.stapleType).toBe('staple')
      expect(items.filter((i) => i.stapleType === '').length).toBe(20)
      expect(new Set(items.map((i) => i.name)).size).toBe(items.length)
    }
  })

  it("only marks staples for the current shop type", () => {
    const lantern = gen({ count: 200 }).find((i) => i.name === 'Lantern')
    expect(lantern?.stapleType).toBe('')
  })

  it('only uses items from the shop type pool', () => {
    expect(gen({ count: 200 }).some((i) => i.name === 'Forge Hammer')).toBe(false)
  })

  it('is deterministic for a seed', () => {
    expect(gen({}, 7)).toEqual(gen({}, 7))
  })

  it('keeps locked items first and counts them against `count`', () => {
    const locked = gen().slice(-3).map((i) => ({ ...i, locked: true }))
    const items = gen({ existingLocked: locked }, 99)
    expect(items.slice(0, 3)).toEqual(locked)
    expect(items.filter((i) => i.stapleType === '' && !i.locked).length).toBe(17)
  })

  it('applies tag and homebrew filters', () => {
    const items = gen({ tagFilters: ['Potion'], excludeHomebrew: true, count: 40 })
    expect(items.some((i) => i.name === 'Staple Torch')).toBe(false) // filters apply to staples too
    expect(items.every((i) => i.tags.includes('Potion'))).toBe(true)
    expect(items.every((i) => i.source !== 'TGS1')).toBe(true)
  })
})

describe('rerolls', () => {
  const base = generateShopItems(db, { shopType: 'Magic', count: 20, rarityWeights: SETTINGS.rarityWeights, citySize: 'Town' }, createRng(1))
    .map((i, idx) => (idx < 2 ? { ...i, locked: true } : i))

  it('rerollShop keeps locked items and swaps at least one', () => {
    const res = rerollShop(db, base, SETTINGS, createRng(2))!
    expect(res.items.slice(0, 2)).toEqual(base.slice(0, 2))
    expect(res.rerolled).toBeGreaterThanOrEqual(1)
    expect(res.pct).toBeGreaterThanOrEqual(0.1)
    expect(res.pct).toBeLessThanOrEqual(0.3)
  })

  it('rerollShop keeps the shop size and staples stable over many rerolls', () => {
    const rng = createRng(4)
    let items = base
    const staples = base.filter((i) => i.stapleType !== '').map((i) => i.name)
    for (let k = 0; k < 25; k++) {
      items = rerollShop(db, items, SETTINGS, rng)!.items
      expect(items.length).toBe(base.length)
      expect(items.filter((i) => i.stapleType !== '').map((i) => i.name)).toEqual(staples)
    }
  })

  it("rerollShop doesn't bring back the items it just swapped out", () => {
    for (let seed = 0; seed < 30; seed++) {
      const res = rerollShop(db, base, SETTINGS, createRng(seed))!
      const after = new Set(res.items.map((i) => i.name))
      const dropped = base.filter((i) => !after.has(i.name))
      expect(dropped.length).toBe(res.rerolled)
      const added = res.items.filter((i) => !base.some((b) => b.name === i.name))
      expect(added.length).toBe(res.rerolled)
    }
  })

  it('rerollSingleItem never rolls the same item', () => {
    for (let seed = 0; seed < 50; seed++) {
      const res = rerollSingleItem(db, base, base[5], SETTINGS, createRng(seed))!
      expect(res.newItem.name).not.toBe(base[5].name)
    }
  })

  it('rerollSingleItem replaces in place and refuses locked items', () => {
    const target = base[5]
    const res = rerollSingleItem(db, base, target, SETTINGS, createRng(3))!
    expect(res.items[5]).toBe(res.newItem)
    expect(res.items.length).toBe(base.length)
    expect(rerollSingleItem(db, base, base[0], SETTINGS, createRng(3))).toBeNull()
  })
})

describe('generateShopName', () => {
  it('produces a name for every shop type, and a fallback for unknown types', () => {
    const rng = createRng(11)
    expect(generateShopName('Magic', rng).length).toBeGreaterThan(3)
    expect(generateShopName('Bakery', rng)).toBe('The Bakery Shop')
  })
})
