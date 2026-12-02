// The importer against a database built with desktop shop.py's own schema (init_db).
import 'fake-indexeddb/auto'
import { IDBFactory } from 'fake-indexeddb'
import initSqlJs from 'sql.js'
import { beforeEach, describe, expect, it } from 'vitest'
import type { Item } from '../engine/index.ts'
import { createCampaign, listRecords, resetDbForTests } from '../storage/db.ts'
import { toCsv } from './download.ts'
import { commitImport, isSqlite, readDesktopDb, readDesktopJson, sqliteTime } from './importDesktop.ts'

beforeEach(() => {
  globalThis.indexedDB = new IDBFactory()
  resetDbForTests()
})

// From shop.py init_db (the tables plus the ALTER TABLE columns it adds over time).
const SCHEMA = `
CREATE TABLE campaigns (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE, created_at TEXT DEFAULT (datetime('now')));
CREATE TABLE towns (id INTEGER PRIMARY KEY AUTOINCREMENT, campaign_id INTEGER, name TEXT NOT NULL, city_size TEXT, created_at TEXT DEFAULT (datetime('now')));
CREATE TABLE shops (id INTEGER PRIMARY KEY AUTOINCREMENT, town_id INTEGER, name TEXT NOT NULL, shop_type TEXT, wealth TEXT, last_restocked TEXT,
  created_at TEXT DEFAULT (datetime('now')), notes TEXT DEFAULT '', shopkeeper_name TEXT DEFAULT '', shopkeeper_race TEXT DEFAULT '',
  shopkeeper_personality TEXT DEFAULT '', shopkeeper_appearance TEXT DEFAULT '');
CREATE TABLE shop_items (id INTEGER PRIMARY KEY AUTOINCREMENT, shop_id INTEGER, item_id TEXT, name TEXT, rarity TEXT, item_type TEXT, source TEXT,
  page TEXT, cost_given TEXT, quantity TEXT, locked INTEGER DEFAULT 0, attunement TEXT, damage TEXT, properties TEXT, mastery TEXT, weight TEXT,
  tags TEXT, description TEXT, table_data TEXT DEFAULT '', sane_cost TEXT DEFAULT '', market_price TEXT DEFAULT '', staple_type TEXT DEFAULT '');
CREATE TABLE transactions (id INTEGER PRIMARY KEY AUTOINCREMENT, shop_id INTEGER, shop_name TEXT, item_name TEXT NOT NULL, rarity TEXT,
  quantity INTEGER DEFAULT 1, price TEXT, session_tag TEXT DEFAULT '', action TEXT DEFAULT 'sold', timestamp TEXT DEFAULT (datetime('now')));
CREATE TABLE preferences (key TEXT PRIMARY KEY, value TEXT NOT NULL);
INSERT INTO campaigns (name, created_at) VALUES ('Curse of Strahd', '2025-03-01 18:22:05');
INSERT INTO towns (campaign_id, name, city_size) VALUES (1, 'Vallaki', 'City');
INSERT INTO shops (town_id, name, shop_type, wealth, notes, shopkeeper_name) VALUES (1, 'Blue Water Inn', 'Blacksmith', 'Rich', 'owes 5 gp', 'Urwin');
INSERT INTO shop_items (shop_id, item_id, name, rarity, item_type, cost_given, quantity, locked, tags, description, market_price, staple_type)
  VALUES (1, '', 'Rope of Climbing', 'Uncommon', 'Wondrous Item', '2,000 gp', '2', 1, 'Utility, Exploration', 'COPYRIGHTED TEXT', '450', 'semi');
INSERT INTO transactions (shop_id, shop_name, item_name, rarity, quantity, price, session_tag, action, timestamp)
  VALUES (1, 'Blue Water Inn', 'Rope of Climbing', 'Uncommon', 1, '2,000 gp', 'Session 4', 'player_sold', '2025-03-02 20:00:00');
INSERT INTO preferences VALUES ('theme', 'light'), ('session', '7'), ('include_homebrew', '1');
`

const ITEMS = [{ id: '#rope1', name: 'Rope of Climbing', rarity: 'uncommon' } as Item]

async function makeDb(): Promise<Uint8Array> {
  const SQL = await initSqlJs()
  const db = new SQL.Database()
  db.run(SCHEMA)
  const bytes = db.export()
  db.close()
  return bytes
}

describe('import from desktop Shopwright', () => {
  it('reads shops.db: folders, shop, items (no descriptions), log, preferences', async () => {
    const bytes = await makeDb()
    expect(isSqlite(bytes)).toBe(true)
    const imp = readDesktopDb(await initSqlJs(), bytes, ITEMS)
    expect(imp.campaigns.map((c) => [c.name, c.sessionNumber, c.createdAt])).toEqual([['Curse of Strahd', 7, '2025-03-01T18:22:05.000Z']])
    expect(imp.towns[0]).toMatchObject({ name: 'Vallaki', campaignId: imp.campaigns[0].id, citySize: 'City' })
    const s = imp.shops[0]
    expect(s).toMatchObject({ name: 'Blue Water Inn', campaignId: imp.campaigns[0].id, townId: imp.towns[0].id, notes: 'owes 5 gp' })
    expect(s.settings).toMatchObject({ shopType: 'Blacksmith', wealth: 'Rich', citySize: 'City' })
    expect(s.shopkeeper?.name).toBe('Urwin')
    expect(s.items[0]).toMatchObject({ itemId: '#rope1', quantity: 2, locked: true, tags: ['Utility', 'Exploration'], marketPrice: 450, stapleType: 'semi' })
    expect(JSON.stringify(s)).not.toContain('COPYRIGHTED')
    expect(imp.transactions[0]).toMatchObject({ shopId: s.id, campaignId: imp.campaigns[0].id, sessionNumber: 4, action: 'player_sold' })
    expect(imp.prefs).toEqual({ theme: 'light', defaultExcludeHomebrew: false })
  })

  it('merges campaigns with the same name into the existing one', async () => {
    const existing = await createCampaign('curse of strahd')
    const imp = readDesktopDb(await initSqlJs(), await makeDb(), ITEMS)
    const n = await commitImport(imp)
    expect(n).toEqual({ campaigns: 0, towns: 1, shops: 1, transactions: 1 })
    expect((await listRecords('campaigns')).length).toBe(1)
    expect((await listRecords('shops'))[0].campaignId).toBe(existing.id)
    expect((await listRecords('transactions'))[0].campaignId).toBe(existing.id)
  })

  it('reads a single-shop JSON export into Unsorted', () => {
    const imp = readDesktopJson({ shop: { name: 'Exported', shop_type: 'Magic', wealth: 'Poor' }, items: [{ name: 'Rope of Climbing', quantity: '3' }] }, ITEMS)
    expect(imp.shops[0]).toMatchObject({ name: 'Exported', campaignId: null })
    expect(imp.shops[0].items[0]).toMatchObject({ itemId: '#rope1', quantity: 3 })
    expect(() => readDesktopJson({ nope: 1 }, ITEMS)).toThrow()
  })

  it('parses SQLite timestamps', () => {
    expect(sqliteTime('2025-03-01 18:22:05')).toBe('2025-03-01T18:22:05.000Z')
  })
})

describe('CSV export', () => {
  it('quotes, escapes, and defuses spreadsheet formulas', () => {
    const csv = toCsv([['a,b', 'say "hi"', '=SUM(A1)', -5, '-3.5', null]])
    expect(csv).toBe('﻿"a,b","say ""hi""",' + "'=SUM(A1),-5,-3.5," + '\r\n')
  })
})
