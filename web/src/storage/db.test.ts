// Local cache + sync tests, against fake-indexeddb (an in-memory IndexedDB for Node) and
// FakeRemote (an in-memory stand-in for the Supabase tables, incl. the "older edit loses" trigger).
import 'fake-indexeddb/auto'
import { IDBFactory } from 'fake-indexeddb'
import { beforeEach, describe, expect, it } from 'vitest'
import { FakeRemote, fromRow, toRow } from '../cloud/remote.ts'
import { SyncEngine } from '../cloud/sync.ts'
import { defaultSettings } from '../state/shop.ts'
import {
  addTransaction,
  applyRemote,
  clearAccountData,
  createCampaign,
  createTown,
  getRecord,
  kvDelete,
  kvGet,
  kvSet,
  laterThan,
  listOutbox,
  listRecords,
  listTransactions,
  listTrash,
  moveToTrash,
  patchLocal,
  purge,
  putLocal,
  resetDbForTests,
  restoreFromTrash,
  type ShopRecord,
} from './db.ts'

/** A fresh, empty browser database ("device"). */
function newDevice() {
  globalThis.indexedDB = new IDBFactory()
  resetDbForTests()
}
/** Switch between two devices' databases. */
function useDevice(factory: IDBFactory) {
  globalThis.indexedDB = factory
  resetDbForTests()
}

beforeEach(newDevice)

const shop = (name: string, over: Partial<ShopRecord> = {}): ShopRecord => ({
  id: crypto.randomUUID(),
  campaignId: null,
  townId: null,
  name,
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

describe('kv store', () => {
  it('round-trips and deletes values', async () => {
    await kvSet('draft', { a: 1 })
    expect(await kvGet('draft')).toEqual({ a: 1 })
    await kvDelete('draft')
    expect(await kvGet('draft')).toBeUndefined()
  })
})

describe('local records', () => {
  it('local writes are queued for upload; trashed records are hidden from lists', async () => {
    const c = await createCampaign(' Curse ')
    expect(c.name).toBe('Curse')
    expect((await listOutbox()).map((e) => e.table)).toEqual(['campaigns'])
    await patchLocal('campaigns', c.id, { deletedAt: new Date().toISOString() })
    expect(await listRecords('campaigns')).toEqual([])
    expect((await listRecords('campaigns', { includeDeleted: true })).length).toBe(1)
  })

  it('an edit is always newer than what it edits, even with a clock behind', () => {
    const future = '2099-01-01T00:00:00.000Z'
    expect(laterThan(future) > future).toBe(true)
    expect(laterThan(null) <= new Date().toISOString()).toBe(true)
  })

  it('a downloaded record replaces an older local one, but not a newer one', async () => {
    const local = shop('Local', { updatedAt: '2026-12-01T12:00:00.000Z' })
    await putLocal('shops', local)
    expect(await applyRemote('shops', { ...local, name: 'Older', updatedAt: '2026-12-01T11:00:00.000Z' })).toBe(false)
    expect((await getRecord('shops', local.id))?.name).toBe('Local')
    expect((await listOutbox()).length).toBe(1) // still waiting to upload
    expect(await applyRemote('shops', { ...local, name: 'Newer', updatedAt: '2026-12-01T13:00:00.000Z' })).toBe(true)
    expect((await getRecord('shops', local.id))?.name).toBe('Newer')
    expect((await listOutbox()).length).toBe(0) // superseded, nothing to upload
  })

  it('transactions are listed oldest first', async () => {
    const base = { campaignId: null, shopId: null, shopName: 'S', rarity: 'rare', quantity: 1, price: '1 gp', sessionNumber: 2, action: 'sold' as const }
    await addTransaction({ ...base, itemName: 'First' })
    await new Promise((r) => setTimeout(r, 5))
    await addTransaction({ ...base, itemName: 'Second' })
    expect((await listTransactions()).map((t) => t.itemName)).toEqual(['First', 'Second'])
  })

  it('clearAccountData empties the cache but keeps the working shop', async () => {
    await createCampaign('C')
    await kvSet('draft', { name: 'working' })
    await clearAccountData()
    expect(await listRecords('campaigns')).toEqual([])
    expect(await listOutbox()).toEqual([])
    expect(await kvGet('draft')).toEqual({ name: 'working' })
  })
})

describe('record ↔ row conversion', () => {
  it('round-trips every table', () => {
    const s = shop('Round', { items: [{ name: 'Rope' } as never], notes: 'n', campaignId: crypto.randomUUID() })
    expect(fromRow('shops', toRow('shops', s))).toEqual({ ...s, dataVersion: 1 })
    const row = toRow('shops', s)
    expect(row.data).toMatchObject({ notes: 'n', priceMod: 100, v: 1 })
    // Postgres timestamp format comes back normalised
    expect(fromRow('shops', { ...row, updated_at: '2026-12-01T10:00:00+00:00' }).updatedAt).toBe(s.updatedAt)
  })
})

describe('sync between two devices', () => {
  it('uploads, downloads, and the newest edit wins', async () => {
    const cloud = new FakeRemote()
    const a = new IDBFactory()
    const b = new IDBFactory()

    // Device A: a campaign and a shop in it
    useDevice(a)
    const c = await createCampaign('Strahd')
    const s = shop('Blue Water Inn', { campaignId: c.id })
    await putLocal('shops', s)
    await new SyncEngine(cloud).syncNow()
    expect(await listOutbox()).toEqual([])

    // Device B: gets both
    useDevice(b)
    const eb = new SyncEngine(cloud)
    await eb.syncNow()
    expect((await listRecords('campaigns')).map((r) => r.name)).toEqual(['Strahd'])
    expect((await getRecord('shops', s.id))?.campaignId).toBe(c.id)
    expect(eb.getState().kind).toBe('idle')

    // B renames the shop (later), A edits it from a stale copy (earlier timestamp)
    await patchLocal('shops', s.id, { name: 'Renamed on B' })
    await eb.syncNow()
    useDevice(a)
    await putLocal('shops', { ...s, name: 'Stale edit on A', updatedAt: '2026-12-01T10:00:00.500Z' })
    await new SyncEngine(cloud).syncNow()
    expect((await getRecord('shops', s.id))?.name).toBe('Renamed on B')
    expect(await listOutbox()).toEqual([])
  })

  it('offline: changes wait in the outbox and upload later', async () => {
    const cloud = new FakeRemote()
    cloud.offline = true
    const engine = new SyncEngine(cloud)
    await createCampaign('Offline campaign')
    await engine.syncNow()
    expect(engine.getState().kind).toBe('offline')
    expect(engine.getState().pending).toBe(1)
    cloud.offline = false
    await engine.syncNow()
    expect(engine.getState()).toMatchObject({ kind: 'idle', pending: 0 })
    expect(cloud.tables.get('campaigns')?.size).toBe(1)
  })
})

describe('Trash', () => {
  it('a campaign takes its towns and shops with it, and brings them back', async () => {
    const c = await createCampaign('Strahd')
    const t = await createTown(c.id, 'Vallaki')
    await putLocal('shops', shop('In town', { campaignId: c.id, townId: t.id }))
    await putLocal('shops', shop('Elsewhere'))
    await moveToTrash('campaigns', c.id)
    expect((await listRecords('shops')).map((s) => s.name)).toEqual(['Elsewhere'])
    expect((await listTrash()).map((e) => e.table).sort()).toEqual(['campaigns', 'shops', 'towns'])
    await restoreFromTrash('campaigns', c.id)
    expect((await listRecords('shops')).length).toBe(2)
    expect((await listRecords('towns')).length).toBe(1)
    expect(await listTrash()).toEqual([])
  })

  it('a restored shop whose campaign is still trashed goes to Unsorted', async () => {
    const c = await createCampaign('Gone')
    const s = shop('Orphan', { campaignId: c.id })
    await putLocal('shops', s)
    await moveToTrash('campaigns', c.id)
    await restoreFromTrash('shops', s.id)
    expect((await getRecord('shops', s.id))?.campaignId).toBeNull()
  })

  it('delete forever leaves a wiped tombstone that syncs', async () => {
    const s = shop('Secret', { items: [{ name: 'Rope' } as never], notes: 'x' })
    await putLocal('shops', s)
    await moveToTrash('shops', s.id)
    await purge('shops', s.id)
    const rec = await getRecord('shops', s.id)
    expect(rec?.purgedAt).toBeTruthy()
    expect([rec?.items, rec?.notes]).toEqual([[], ''])
    expect(await listTrash()).toEqual([])
    expect(fromRow('shops', toRow('shops', rec!)).purgedAt).toBe(rec?.purgedAt)
  })
})
