import { existsSync, readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { describe, expect, it } from 'vitest'
import { blankTemplate, parseCsv, parseItemList } from './itemsCsv.ts'

describe('parseCsv', () => {
  it('handles quotes, commas, newlines, CRLF, BOM and blank lines', () => {
    const csv = '﻿a,b,c\r\n"x, y","line1\r\nline2","say ""hi"""\r\n\r\nplain,in"side,\n'
    expect(parseCsv(csv)).toEqual([
      ['a', 'b', 'c'],
      ['x, y', 'line1\r\nline2', 'say "hi"'],
      ['plain', 'in"side', ''],
    ])
  })
  it('reads a last line without a newline', () => {
    expect(parseCsv('a,b\n1,2')).toEqual([['a', 'b'], ['1', '2']])
  })
})

describe('parseItemList', () => {
  it('maps columns like build_items.py', () => {
    const csv = [
      'Name,Rarity,Tags,Pools,Staple,Semi-Staple,Value,Text,Table',
      'Lantern,Mundane, light , ,general|blacksmith,general,5 gp,"",',
      '"Sword, Talking",Rare,weapon,arcana,,,500 gp,"A sentient blade.","|a|b|"',
    ].join('\n')
    const { items, text, warnings } = parseItemList(csv)
    expect(items[0]).toMatchObject({ id: '#noid-lantern', name: 'Lantern', rarity: 'mundane', tags: ['light'], pools: [], staple: ['general', 'blacksmith'], semiStaple: ['general'], value: '5 gp', sentient: false })
    expect(items[1]).toMatchObject({ id: '#noid-sword-talking', rarity: 'rare', sentient: true, source: '', page: '' })
    expect(text).toEqual({ '#noid-sword-talking': { text: 'A sentient blade.', table: '|a|b|' } })
    expect(warnings).toHaveLength(2) // the two missing IDs
  })
  it('rejects files that are not item lists', () => {
    expect(() => parseItemList('')).toThrow(/empty/)
    expect(() => parseItemList('foo,bar\n1,2')).toThrow(/Name or Rarity/)
    expect(() => parseItemList('Name,Rarity\n')).toThrow(/no items/)
  })
  it('accepts its own blank template once rows are added', () => {
    expect(parseItemList(blankTemplate() + 'X1,Rope,PHB,1,common').items[0]).toMatchObject({ id: 'X1', name: 'Rope', source: 'PHB', rarity: 'common' })
  })
})

// Local only (Items.csv and the generated JSON aren't in git): importing the real Items.csv in
// the browser must give exactly what scripts/build_items.py writes.
const root = resolve(__dirname, '../../..')
const csvPath = resolve(root, 'Items.csv')
const itemsPath = resolve(root, 'web/public/data/items.json')
const textPath = resolve(root, 'web/public/data/item-text.json')
describe.skipIf(!existsSync(csvPath) || !existsSync(itemsPath) || !existsSync(textPath))('Items.csv parity', () => {
  it('matches build_items.py output', () => {
    const parsed = parseItemList(readFileSync(csvPath, 'utf8'))
    expect(parsed.items).toEqual(JSON.parse(readFileSync(itemsPath, 'utf8')))
    expect(parsed.text).toEqual(JSON.parse(readFileSync(textPath, 'utf8')))
  })
})
