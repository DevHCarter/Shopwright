// Reads an item list CSV (the Items.csv format desktop Shopwright uses) into the app's item
// data. A browser port of scripts/build_items.py: same columns, same list splitting, same
// `#noid-…` ids and `sentient` flag, so an imported Items.csv gives exactly the items.json
// that script writes (checked in itemsCsv.test.ts).

import type { Item } from '../engine/types.ts'
import type { ItemText } from './items.ts'

/** Column order of Items.csv (also the blank template's header). */
export const CSV_COLUMNS = [
  'ID', 'Name', 'Source', 'Page', 'Rarity', 'Type', 'Attunement', 'Damage', 'Properties', 'Mastery',
  'Weight', 'Value', 'Tags', 'Pools', 'Staple', 'Semi-Staple', 'Text', 'Table',
] as const

/** Columns an import can't do without. Every other column may be missing (treated as blank). */
export const REQUIRED_COLUMNS = ['Name', 'Rarity'] as const

const STRING_FIELDS = {
  ID: 'id', Name: 'name', Source: 'source', Page: 'page', Rarity: 'rarity', Type: 'type',
  Attunement: 'attunement', Damage: 'damage', Properties: 'properties', Mastery: 'mastery',
  Weight: 'weight', Value: 'value',
} as const

const EXPECTED_RARITIES = new Set(['mundane', 'common', 'uncommon', 'rare', 'very rare', 'legendary', 'artifact'])

export interface ParsedItemList {
  items: Item[]
  /** Descriptions and tables, by item id (only items that have them). */
  text: Record<string, ItemText>
  warnings: string[]
}

/**
 * Split CSV text into records of fields. Follows Python's csv module (default dialect):
 * quoted fields may hold commas, newlines and doubled quotes; a quote inside an unquoted
 * field is a plain character; blank lines are skipped.
 */
export function parseCsv(input: string): string[][] {
  const s = input.charCodeAt(0) === 0xfeff ? input.slice(1) : input
  const rows: string[][] = []
  let row: string[] = []
  let field = ''
  let quoted = false // inside a quoted section
  let i = 0
  const endRow = () => {
    row.push(field)
    field = ''
    // A blank line is one empty field: Python's csv.reader yields [] and DictReader skips it.
    if (!(row.length === 1 && row[0] === '')) rows.push(row)
    row = []
  }
  while (i < s.length) {
    const c = s[i]
    if (quoted) {
      if (c === '"') {
        if (s[i + 1] === '"') {
          field += '"'
          i += 2
          continue
        }
        quoted = false
      } else {
        field += c
      }
      i++
    } else if (c === '"' && field === '') {
      quoted = true
      i++
    } else if (c === ',') {
      row.push(field)
      field = ''
      i++
    } else if (c === '\r' || c === '\n') {
      endRow()
      i += c === '\r' && s[i + 1] === '\n' ? 2 : 1
    } else {
      field += c
      i++
    }
  }
  if (field !== '' || row.length) endRow()
  return rows
}

const splitList = (value: string, sep: string) => value.split(sep).map((p) => p.trim()).filter(Boolean)
const slug = (name: string) => name.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '')

/** Parse an item list CSV. Throws if it isn't one (no header with Name and Rarity, or no items). */
export function parseItemList(csvText: string): ParsedItemList {
  const records = parseCsv(csvText)
  if (!records.length) throw new Error('The file is empty.')
  // Match headers loosely (case, spaces), but report them as written.
  const norm = (h: string) => h.trim().toLowerCase().replace(/[\s_]+/g, '-')
  const header = records[0].map(norm)
  const missing = REQUIRED_COLUMNS.filter((c) => !header.includes(norm(c)))
  if (missing.length) {
    throw new Error(`It has no ${missing.join(' or ')} column. The first row must name the columns (${CSV_COLUMNS.join(', ')}).`)
  }
  const col = (name: string) => header.indexOf(norm(name))
  const index = Object.fromEntries(CSV_COLUMNS.map((c) => [c, col(c)])) as Record<(typeof CSV_COLUMNS)[number], number>

  const items: Item[] = []
  const text: Record<string, ItemText> = {}
  const warnings: string[] = []
  const seen = new Set<string>()

  records.slice(1).forEach((rec, n) => {
    const recNo = n + 1 // record number, not file line (descriptions span lines)
    const get = (c: (typeof CSV_COLUMNS)[number]) => (index[c] >= 0 ? (rec[index[c]] ?? '').trim() : '')
    const item = Object.fromEntries(Object.entries(STRING_FIELDS).map(([c, key]) => [key, get(c as keyof typeof STRING_FIELDS)])) as Record<
      (typeof STRING_FIELDS)[keyof typeof STRING_FIELDS],
      string
    >
    // Rarity is matched in lower case everywhere; Items.csv already is, other lists may not be.
    item.rarity = item.rarity.toLowerCase()
    if (!item.id) {
      item.id = `#noid-${slug(item.name)}`
      warnings.push(`record ${recNo}: '${item.name}' has no ID -> using ${item.id}`)
    }
    if (seen.has(item.id)) warnings.push(`record ${recNo}: duplicate ID ${item.id} ('${item.name}')`)
    seen.add(item.id)
    if (!EXPECTED_RARITIES.has(item.rarity)) warnings.push(`record ${recNo}: unexpected rarity '${item.rarity}' ('${item.name}')`)

    const desc = get('Text')
    const table = get('Table')
    items.push({
      ...item,
      tags: splitList(get('Tags'), ','),
      pools: splitList(get('Pools'), '|'),
      staple: splitList(get('Staple'), '|'),
      semiStaple: splitList(get('Semi-Staple'), '|'),
      // Sentient items always have quantity 1 (shop.py checks the description).
      sentient: desc.toLowerCase().includes('sentient'),
    })
    if (desc || table) text[item.id] = { ...(desc && { text: desc }), ...(table && { table }) }
  })

  if (!items.length) throw new Error('It has a header row but no items.')
  return { items, text, warnings }
}

/** A blank item list: the header row, for people building their own. */
export function blankTemplate(): string {
  return CSV_COLUMNS.join(',') + '\r\n'
}
