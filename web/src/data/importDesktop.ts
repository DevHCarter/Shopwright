// "Import from desktop Shopwright": a one-time move of data from the old Python app.
//
// Reads either the desktop app's database file (shops.db, SQLite) or a single-shop JSON
// export, and turns it into this app's records (campaigns, towns, shops, transactions,
// settings). Item descriptions in old saves are dropped: shops only keep item stats, and
// descriptions are looked up from the item database.
//
// sql.js (SQLite compiled to WebAssembly) reads shops.db in the browser. It's ~700 KB, so it
// is only downloaded when someone actually imports a database.

import type { Database, SqlJsStatic } from 'sql.js'
import {
  CITY_SIZES,
  SHOP_TYPES,
  WEALTH_DEFAULTS,
  WEALTHS,
  type Item,
  type ShopItem,
  type ShopSettings,
  type StapleType,
} from '../engine/index.ts'
import { defaultSettings } from '../state/shop.ts'
import type { Prefs } from '../state/prefs.ts'
import {
  TRANSACTION_ACTIONS,
  listRecords,
  newId,
  nowIso,
  putLocal,
  type CampaignRecord,
  type ShopRecord,
  type TownRecord,
  type TransactionAction,
  type TransactionRecord,
} from '../storage/db.ts'

export interface DesktopImport {
  campaigns: CampaignRecord[]
  towns: TownRecord[]
  shops: ShopRecord[]
  transactions: TransactionRecord[]
  /** Desktop preferences that still mean something here. */
  prefs: Partial<Prefs>
}

type Row = Record<string, unknown>
const str = (v: unknown) => (v == null ? '' : String(v))
const oneOf = <T extends string>(v: unknown, list: readonly T[], d: T): T => (list.includes(v as T) ? (v as T) : d)

/** SQLite's datetime('now') ("2025-03-01 18:22:05", UTC) → ISO. Falls back to now. */
export function sqliteTime(v: unknown): string {
  const s = str(v).trim()
  if (!s) return nowIso()
  const d = new Date(/^\d{4}-\d\d-\d\d \d\d:\d\d(:\d\d)?$/.test(s) ? s.replace(' ', 'T') + 'Z' : s)
  return Number.isNaN(d.getTime()) ? nowIso() : d.toISOString()
}

/** One saved desktop item → ShopItem. Fixes shop.py's blank item_id by looking the name up. */
export function desktopItem(r: Row, byName: Map<string, Item>): ShopItem {
  const name = str(r.name)
  const ref = byName.get(name.toLowerCase())
  const mkt = parseInt(str(r.market_price), 10)
  const st = str(r.staple_type)
  return {
    itemId: str(r.item_id) || ref?.id || '',
    name,
    rarity: str(r.rarity) || ref?.rarity || '',
    itemType: str(r.item_type),
    source: str(r.source),
    page: str(r.page),
    costGiven: str(r.cost_given),
    quantity: Math.max(1, parseInt(str(r.quantity), 10) || 1),
    locked: !!r.locked && r.locked !== '0' && r.locked !== 'false',
    attunement: str(r.attunement),
    damage: str(r.damage),
    properties: str(r.properties),
    mastery: str(r.mastery),
    weight: str(r.weight),
    tags: Array.isArray(r.tags) ? r.tags.map(str) : str(r.tags).split(/[,;]/).map((t) => t.trim()).filter(Boolean),
    marketPrice: Number.isFinite(mkt) ? mkt : null,
    stapleType: (st === 'staple' || st === 'semi' ? st : '') as StapleType,
  }
}

function desktopSettings(shopType: unknown, wealth: unknown, citySize: unknown): ShopSettings {
  const base = defaultSettings()
  const w = oneOf(wealth, WEALTHS, base.wealth)
  return {
    ...base,
    shopType: oneOf(shopType, SHOP_TYPES, base.shopType),
    citySize: oneOf(citySize, CITY_SIZES, base.citySize),
    wealth: w,
    rarityWeights: { ...WEALTH_DEFAULTS[w] },
  }
}

function shopkeeperOf(r: Row) {
  const sk = {
    name: str(r.shopkeeper_name),
    race: str(r.shopkeeper_race),
    personality: str(r.shopkeeper_personality),
    appearance: str(r.shopkeeper_appearance),
    quirk: '',
  }
  return sk.name || sk.race || sk.personality || sk.appearance ? sk : null
}

function rows(db: Database, sql: string, params: (string | number)[] = []): Row[] {
  try {
    const stmt = db.prepare(sql)
    stmt.bind(params)
    const out: Row[] = []
    while (stmt.step()) out.push(stmt.getAsObject() as Row)
    stmt.free()
    return out
  } catch {
    return [] // table missing in an older database
  }
}

/** Read a desktop shops.db. */
export function readDesktopDb(SQL: SqlJsStatic, bytes: Uint8Array, items: Item[]): DesktopImport {
  const db = new SQL.Database(bytes)
  try {
    const byName = new Map(items.map((i) => [i.name.toLowerCase(), i]))
    const prefsRows = rows(db, 'SELECT key, value FROM preferences')
    const pref = new Map(prefsRows.map((r) => [str(r.key), str(r.value)]))
    const session = parseInt(pref.get('session') ?? '', 10)

    const campId = new Map<number, string>()
    const campaigns: CampaignRecord[] = rows(db, 'SELECT * FROM campaigns').map((r) => {
      const id = newId()
      campId.set(Number(r.id), id)
      const ts = sqliteTime(r.created_at)
      return { id, name: str(r.name).trim() || 'Imported campaign', sessionNumber: Number.isFinite(session) ? session : 1, createdAt: ts, updatedAt: nowIso(), deletedAt: null, purgedAt: null }
    })

    const townId = new Map<number, TownRecord>()
    const towns: TownRecord[] = rows(db, 'SELECT * FROM towns').map((r) => {
      const ts = sqliteTime(r.created_at)
      const t: TownRecord = {
        id: newId(),
        campaignId: campId.get(Number(r.campaign_id)) ?? null,
        name: str(r.name).trim() || 'Imported town',
        citySize: str(r.city_size),
        createdAt: ts,
        updatedAt: nowIso(),
        deletedAt: null,
        purgedAt: null,
      }
      townId.set(Number(r.id), t)
      return t
    })

    const shopId = new Map<number, ShopRecord>()
    const shops: ShopRecord[] = rows(db, 'SELECT * FROM shops').map((r) => {
      const town = townId.get(Number(r.town_id))
      const items = rows(db, 'SELECT * FROM shop_items WHERE shop_id = ?', [Number(r.id)]).map((i) => desktopItem(i, byName))
      const created = sqliteTime(r.created_at)
      const s: ShopRecord = {
        id: newId(),
        campaignId: town?.campaignId ?? null,
        townId: town?.campaignId ? town.id : null,
        name: str(r.name),
        settings: desktopSettings(r.shop_type, r.wealth, town?.citySize),
        priceMod: 100,
        items: dedupeByName(items),
        notes: str(r.notes),
        shopkeeper: shopkeeperOf(r),
        createdAt: created,
        updatedAt: nowIso(),
        deletedAt: null,
        purgedAt: null,
      }
      shopId.set(Number(r.id), s)
      return s
    })

    const transactions: TransactionRecord[] = rows(db, 'SELECT * FROM transactions').map((r) => {
      const shop = shopId.get(Number(r.shop_id))
      const n = parseInt(str(r.session_tag).replace(/\D+/g, ''), 10)
      const ts = sqliteTime(r.timestamp)
      return {
        id: newId(),
        campaignId: shop?.campaignId ?? null,
        shopId: shop?.id ?? null,
        shopName: str(r.shop_name),
        itemName: str(r.item_name) || '(unnamed)',
        rarity: str(r.rarity),
        quantity: Math.max(1, parseInt(str(r.quantity), 10) || 1),
        price: str(r.price),
        sessionNumber: Number.isFinite(n) ? n : null,
        action: oneOf(r.action, TRANSACTION_ACTIONS, 'other') as TransactionAction,
        createdAt: ts,
        updatedAt: nowIso(),
        deletedAt: null,
        purgedAt: null,
      }
    })

    const prefs: Partial<Prefs> = {}
    if (pref.has('theme')) prefs.theme = pref.get('theme') === 'light' ? 'light' : 'dark'
    if (pref.has('include_homebrew')) prefs.defaultExcludeHomebrew = pref.get('include_homebrew') === '0'
    if (pref.has('show_staple_indicators')) prefs.showStapleIndicators = pref.get('show_staple_indicators') === '1'

    return { campaigns, towns, shops, transactions, prefs }
  } finally {
    db.close()
  }
}

/** Read a desktop single-shop JSON export ({shop, items}). It lands in Unsorted. */
export function readDesktopJson(raw: unknown, items: Item[]): DesktopImport {
  const data = raw as { shop?: Row; items?: unknown }
  if (!data || typeof data !== 'object' || !Array.isArray(data.items) || !data.shop || typeof data.shop !== 'object') {
    throw new Error('This doesn’t look like a desktop Shopwright shop export (expected “shop” and “items”).')
  }
  const byName = new Map(items.map((i) => [i.name.toLowerCase(), i]))
  const s = data.shop
  const ts = nowIso()
  const shop: ShopRecord = {
    id: newId(),
    campaignId: null,
    townId: null,
    name: str(s.name) || 'Imported Shop',
    settings: desktopSettings(s.shop_type, s.wealth, undefined),
    priceMod: 100,
    items: dedupeByName((data.items as Row[]).filter((i) => i && typeof i === 'object').map((i) => desktopItem(i, byName))),
    notes: str(s.notes),
    shopkeeper: shopkeeperOf(s),
    createdAt: s.created_at ? sqliteTime(s.created_at) : ts,
    updatedAt: ts,
    deletedAt: null,
    purgedAt: null,
  }
  return { campaigns: [], towns: [], shops: [shop], transactions: [], prefs: {} }
}

/** The app keys items by name inside a shop (shop.py dedupes by name too). */
function dedupeByName(items: ShopItem[]): ShopItem[] {
  const seen = new Set<string>()
  return items.filter((i) => i.name && !seen.has(i.name) && (seen.add(i.name), true))
}

/**
 * Write an import into the account. Campaigns with the same name as an existing one are
 * merged into it (so importing into an account that already has "Curse of Strahd" doesn't
 * make a second one). Returns counts for the summary.
 */
export async function commitImport(imp: DesktopImport): Promise<{ campaigns: number; towns: number; shops: number; transactions: number }> {
  const existing = new Map((await listRecords('campaigns')).map((c) => [c.name.trim().toLowerCase(), c.id]))
  const remap = new Map<string, string>()
  let newCampaigns = 0
  for (const c of imp.campaigns) {
    const hit = existing.get(c.name.trim().toLowerCase())
    if (hit) remap.set(c.id, hit)
    else {
      await putLocal('campaigns', c)
      existing.set(c.name.trim().toLowerCase(), c.id)
      newCampaigns++
    }
  }
  const camp = (id: string | null) => (id ? (remap.get(id) ?? id) : null)
  for (const t of imp.towns) await putLocal('towns', { ...t, campaignId: camp(t.campaignId) })
  for (const s of imp.shops) await putLocal('shops', { ...s, campaignId: camp(s.campaignId) })
  for (const t of imp.transactions) await putLocal('transactions', { ...t, campaignId: camp(t.campaignId) })
  return { campaigns: newCampaigns, towns: imp.towns.length, shops: imp.shops.length, transactions: imp.transactions.length }
}

/** Load sql.js in the browser (its .wasm file is served by Vite as a separate asset). */
export async function loadSqlJs(): Promise<SqlJsStatic> {
  const [{ default: initSqlJs }, { default: wasmUrl }] = await Promise.all([import('sql.js'), import('sql.js/dist/sql-wasm.wasm?url')])
  return initSqlJs({ locateFile: () => wasmUrl })
}

/** Is this file a SQLite database? (They start with "SQLite format 3\0".) */
export function isSqlite(bytes: Uint8Array): boolean {
  const magic = 'SQLite format 3'
  return bytes.length > 16 && [...magic].every((ch, i) => bytes[i] === ch.charCodeAt(0))
}
