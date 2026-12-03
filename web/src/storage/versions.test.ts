// Versioning and upgrade paths: stored documents, the local database layout, the cloud schema.
import 'fake-indexeddb/auto'
import { IDBFactory } from 'fake-indexeddb'
import { openDB } from 'idb'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { FakeRemote, fromRow, toRow, type Row } from '../cloud/remote.ts'
import { SyncEngine } from '../cloud/sync.ts'
import { loadCatalog } from '../data/items.ts'
import { defaultSettings } from '../state/shop.ts'
import { DB_VERSION, applyRemote, getRecord, kvGet, kvSet, listOutbox, patchLocal, purge, putLocal, resetDbForTests, type ShopRecord } from './db.ts'
import { CATALOG_VERSION, OutdatedAppError, REQUIRED_SCHEMA_VERSION, SHOP_DATA_VERSION, onUpdateNotice, upgrade, versionOf } from './versions.ts'

function newDevice() {
  globalThis.indexedDB = new IDBFactory()
  resetDbForTests()
}
beforeEach(newDevice)

let notices: string[] = []
let off = () => {}
beforeEach(() => {
  notices = []
  off = onUpdateNotice((r) => notices.push(r))
})
afterEach(() => off())

const shop = (over: Partial<ShopRecord> = {}): ShopRecord => ({
  id: crypto.randomUUID(),
  campaignId: null,
  townId: null,
  name: 'Shop',
  settings: defaultSettings(),
  priceMod: 100,
  items: [],
  notes: '',
  shopkeeper: null,
  createdAt: '2026-12-01T10:00:00.000Z',
  updatedAt: '2026-12-01T10:00:00.000Z',
  deletedAt: null,
  purgedAt: null,
  ...over,
})
const row = (data: unknown): Row => ({
  id: crypto.randomUUID(),
  created_at: '2026-12-01T10:00:00.000Z',
  updated_at: '2026-12-01T10:00:00.000Z',
  deleted_at: null,
  purged_at: null,
  campaign_id: null,
  town_id: null,
  name: 'Row',
  data,
})

describe('upgrade()', () => {
  it('stamps documents saved before versioning (no v = 0)', () => {
    expect(versionOf({ a: 1 })).toBe(0)
    expect(versionOf({ v: 3 })).toBe(3)
    expect(versionOf(null)).toBe(0)
    expect(upgrade('shop', { notes: 'x' })).toEqual({ doc: { notes: 'x', v: SHOP_DATA_VERSION }, from: 0, tooNew: false })
  })

  it('runs every missing step in order', () => {
    const steps = {
      1: (d: Record<string, unknown>) => ({ ...d, log: [...((d.log as string[]) ?? []), 'one'] }),
      2: (d: Record<string, unknown>) => ({ ...d, log: [...(d.log as string[]), 'two'], renamed: d.old, old: undefined }),
      3: (d: Record<string, unknown>) => ({ ...d, log: [...(d.log as string[]), 'three'] }),
    }
    expect(upgrade('shop', { old: 5 }, steps, 3).doc).toMatchObject({ log: ['one', 'two', 'three'], renamed: 5, v: 3 })
    expect(upgrade('shop', { v: 2, log: [] }, steps, 3).doc).toMatchObject({ log: ['three'], v: 3 })
    expect(upgrade('shop', { v: 3, log: [] }, steps, 3).doc.log).toEqual([])
  })

  it('leaves documents from a newer build untouched and flags them', () => {
    const r = upgrade('shop', { v: SHOP_DATA_VERSION + 1, newField: 1 })
    expect(r).toMatchObject({ tooNew: true, from: SHOP_DATA_VERSION + 1, doc: { newField: 1, v: SHOP_DATA_VERSION + 1 } })
  })

  it('a missing step is a bug, not silent data loss', () => {
    expect(() => upgrade('shop', {}, {}, 1)).toThrow(/No upgrade step/)
  })
})

describe('shops.data', () => {
  it('a row saved before versioning reads as the current version', () => {
    const rec = fromRow('shops', row({ settings: defaultSettings(), priceMod: 90, items: [], notes: 'old' }))
    expect(rec).toMatchObject({ dataVersion: SHOP_DATA_VERSION, priceMod: 90, notes: 'old' })
    expect(rec.extra).toBeUndefined()
    expect(toRow('shops', rec).data).toMatchObject({ v: SHOP_DATA_VERSION })
  })

  it('fields this build does not know survive a read → edit → write', () => {
    const rec = fromRow('shops', row({ v: SHOP_DATA_VERSION, items: [], notes: '', haggleLog: [1, 2] }))
    expect(rec.extra).toEqual({ haggleLog: [1, 2] })
    const back = toRow('shops', { ...rec, notes: 'edited' }).data as Record<string, unknown>
    expect(back).toMatchObject({ haggleLog: [1, 2], notes: 'edited', v: SHOP_DATA_VERSION })
  })

  it('contents from a newer build keep their version and cannot be overwritten here', async () => {
    const newer = SHOP_DATA_VERSION + 1
    const rec = fromRow('shops', row({ v: newer, items: [], notes: 'from the future', priceMod: 100, future: true }))
    expect(rec.dataVersion).toBe(newer)
    expect(toRow('shops', rec).data).toMatchObject({ v: newer, future: true })

    await expect(putLocal('shops', { ...rec, notes: 'old tab edit' })).rejects.toBeInstanceOf(OutdatedAppError)
    expect(notices).toContain('outdated')
    expect(await getRecord('shops', rec.id)).toBeUndefined()
    expect(await listOutbox()).toEqual([])
  })

  it('renaming, moving and trashing a newer shop is allowed and keeps its contents', async () => {
    const newer = shop({ dataVersion: SHOP_DATA_VERSION + 1, extra: { future: true }, notes: 'keep' })
    await applyRemote('shops', newer) // downloaded from the cloud
    await patchLocal('shops', newer.id, { name: 'Renamed', campaignId: null })
    await patchLocal('shops', newer.id, { deletedAt: '2026-12-02T00:00:00.000Z' })
    const rec = (await getRecord('shops', newer.id))!
    expect(rec).toMatchObject({ name: 'Renamed', notes: 'keep', extra: { future: true }, dataVersion: SHOP_DATA_VERSION + 1 })
    // Delete forever wipes it, unknown fields included
    await purge('shops', newer.id)
    const gone = (await getRecord('shops', newer.id))!
    expect(gone.extra).toBeUndefined()
    expect(gone.notes).toBe('')
    expect(notices).toEqual([])
  })
})

describe('settings.data', () => {
  it('stamps v on read and refuses to overwrite newer settings', async () => {
    const r = { ...row({ theme: 'light' }), id: crypto.randomUUID() }
    expect(fromRow('settings', r).data).toEqual({ theme: 'light', v: 1 })
    const newer = fromRow('settings', { ...r, data: { theme: 'light', v: 99, newPref: 1 } })
    expect(newer.data).toEqual({ theme: 'light', v: 99, newPref: 1 })
    await expect(putLocal('settings', newer)).rejects.toBeInstanceOf(OutdatedAppError)
  })
})

describe('local database layout', () => {
  it('upgrades a v1 (Phase 3) database, keeping the working shop', async () => {
    const v1 = await openDB('shopwright', 1, {
      upgrade(db) {
        db.createObjectStore('kv')
        db.createObjectStore('shops', { keyPath: 'id' })
      },
    })
    await v1.put('kv', { name: 'working' }, 'draft')
    v1.close()
    expect(await kvGet('draft')).toEqual({ name: 'working' })
    await putLocal('shops', shop())
    expect((await listOutbox()).length).toBe(1)
  })

  it('reopening at the current version runs no steps (data kept)', async () => {
    await putLocal('shops', shop({ name: 'Kept' }))
    resetDbForTests()
    expect((await listOutbox()).length).toBe(1)
  })

  it('a database already upgraded by a newer build asks this tab to reload', async () => {
    const future = await openDB('shopwright', DB_VERSION + 1, { upgrade: (db) => void db.createObjectStore('kv') })
    future.close()
    await expect(kvSet('x', 1)).rejects.toMatchObject({ name: 'VersionError' })
    expect(notices).toContain('outdated')
  })
})

describe('cloud schema version', () => {
  it('does not sync against a cloud database missing migrations; edits wait on the device', async () => {
    const cloud = new FakeRemote()
    cloud.schema = REQUIRED_SCHEMA_VERSION - 1
    const engine = new SyncEngine(cloud)
    await putLocal('shops', shop())
    await engine.syncNow()
    expect(engine.getState()).toMatchObject({ kind: 'error', pending: 1 })
    expect((engine.getState() as { message: string }).message).toMatch(/out of date/)
    expect(cloud.tables.size).toBe(0)

    cloud.schema = REQUIRED_SCHEMA_VERSION
    await engine.syncNow()
    expect(engine.getState()).toMatchObject({ kind: 'idle', pending: 0 })
    expect(cloud.tables.get('shops')?.size).toBe(1)
  })
})

describe('imported item list', () => {
  it('a list stored before versioning is stamped on load', async () => {
    await kvSet('catalog:items', [{ name: 'Rope' }])
    await kvSet('catalog:text', {})
    await kvSet('catalog:info', { fileName: 'Items.csv', importedAt: '2026-12-01T00:00:00.000Z', items: 1, descriptions: 0 })
    const c = await loadCatalog()
    expect(c?.items).toEqual([{ name: 'Rope' }])
    expect(c?.info?.v).toBe(CATALOG_VERSION)
    expect(((await kvGet('catalog:info')) as { v: number }).v).toBe(CATALOG_VERSION)
  })
})
