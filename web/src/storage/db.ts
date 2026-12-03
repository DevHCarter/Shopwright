// Local cache in the browser's IndexedDB (a small database built into every browser).
//
// Local-first: the app reads and writes here instantly (works offline), and the sync
// engine (cloud/sync.ts) copies changes to and from Supabase in the background. Every
// local change is also noted in the `outbox` store until it has been uploaded.
//
// The cache only ever holds the signed-in user's data (cloud/useCloud.ts wipes it when a
// different account signs in, and on sign-out). The `kv` store holds things that aren't
// account data: the working-shop copy, local preferences, sync cursors.

import { openDB, type DBSchema, type IDBPDatabase } from 'idb'
import type { ShopSettings } from '../engine/generate.ts'
import type { Shopkeeper } from '../engine/names.ts'
import type { ShopItem } from '../engine/types.ts'
import { OutdatedAppError, SETTINGS_DATA_VERSION, SHOP_DATA_VERSION, notifyUpdate, versionOf } from './versions.ts'

/** Fields every synced record has. Timestamps are ISO strings. */
export interface SyncFields {
  id: string
  createdAt: string
  /** Set on every local change; the newer edit wins when devices disagree. */
  updatedAt: string
  /** Non-null = in the Trash. */
  deletedAt: string | null
  /** Non-null = deleted forever (a tombstone with its contents wiped, kept so other devices learn of it). */
  purgedAt?: string | null
}

export interface CampaignRecord extends SyncFields {
  name: string
  /** Each campaign has its own current session number (used to tag transactions). */
  sessionNumber: number
}

export interface TownRecord extends SyncFields {
  campaignId: string | null
  name: string
  citySize: string
}

export interface ShopRecord extends SyncFields {
  /** Optional folders; both null = "Unsorted". */
  campaignId: string | null
  townId: string | null
  name: string
  settings: ShopSettings
  priceMod: number
  items: ShopItem[]
  notes: string
  shopkeeper: Shopkeeper | null
  /** Version of the contents (shops.data `v`, see storage/versions.ts). Missing = current. */
  dataVersion?: number
  /** Fields in shops.data this build doesn't know (from a newer build): kept, written back as-is. */
  extra?: Record<string, unknown>
}

export interface TransactionRecord extends SyncFields {
  campaignId: string | null
  /** Saved shop this happened in (null if the shop wasn't saved). */
  shopId: string | null
  shopName: string
  itemName: string
  rarity: string
  quantity: number
  /** Price as displayed/entered, e.g. "1,500 gp". */
  price: string
  sessionNumber: number | null
  action: TransactionAction
}

/** As in desktop Shopwright: "sold" = the shop sold to the players, "player_sold" = a player
 * sold to the shop (Sell Item tab); the rest are manual log entries. */
export type TransactionAction = 'sold' | 'bought' | 'player_sold' | 'refunded' | 'other'
export const TRANSACTION_ACTIONS: TransactionAction[] = ['sold', 'player_sold', 'bought', 'refunded', 'other']
export const ACTION_LABELS: Record<TransactionAction, string> = {
  sold: 'Sold',
  player_sold: 'Player sold',
  bought: 'Bought',
  refunded: 'Refunded',
  other: 'Other',
}

/** Account-wide app settings; one record per user, id = user id. `data.v` = its version. */
export interface SettingsRecord extends SyncFields {
  data: Record<string, unknown>
}

export interface TableRecords {
  campaigns: CampaignRecord
  towns: TownRecord
  shops: ShopRecord
  transactions: TransactionRecord
  settings: SettingsRecord
}
export type TableName = keyof TableRecords
/** Upload order matters: parents before the records that point to them. */
export const TABLES: TableName[] = ['campaigns', 'towns', 'shops', 'transactions', 'settings']

export interface OutboxEntry {
  table: TableName
  id: string
  /** updatedAt of the version waiting to upload (a newer edit replaces the entry). */
  updatedAt: string
}

interface ShopwrightDB extends DBSchema {
  kv: { key: string; value: unknown }
  campaigns: { key: string; value: CampaignRecord }
  towns: { key: string; value: TownRecord }
  shops: { key: string; value: ShopRecord }
  transactions: { key: string; value: TransactionRecord }
  settings: { key: string; value: SettingsRecord }
  outbox: { key: string; value: OutboxEntry }
}

const DB_NAME = 'shopwright'
/**
 * Layout version of the local database. To change it: bump this and add an
 * `if (oldVersion < N)` step at the end of `upgrade` below. The browser runs every step the
 * device hasn't had yet, in order, when the new build first opens the database.
 *   v1 = Phase 3 browser-only saves (never deployed)
 *   v2 = local cache for cloud sync (records, outbox, kv)
 */
export const DB_VERSION = 2

let dbPromise: Promise<IDBPDatabase<ShopwrightDB>> | null = null

export function getDb(): Promise<IDBPDatabase<ShopwrightDB>> {
  dbPromise ??= openDB<ShopwrightDB>(DB_NAME, DB_VERSION, {
    upgrade(db, oldVersion) {
      // Each step runs once per device, oldest first. Steps must keep account data and the
      // outbox (unsent edits): add or reshape stores, never just drop them.
      if (oldVersion < 1) db.createObjectStore('kv')
      if (oldVersion < 2) {
        // Phase 3's local-only stores had a different shape and weren't tied to an account;
        // drop them (the kv store with the working shop and preferences is kept).
        for (const name of ['campaigns', 'towns', 'shops', 'transactions'] as const) {
          if (db.objectStoreNames.contains(name)) db.deleteObjectStore(name)
        }
        for (const name of TABLES) db.createObjectStore(name, { keyPath: 'id' })
        db.createObjectStore('outbox')
      }
      // if (oldVersion < 3) { … }
    },
    blocking() {
      // A newer build in another tab is upgrading the database: let it, and reconnect on
      // next use (which fails with VersionError below, prompting a reload).
      void dbPromise?.then((d) => d.close())
      dbPromise = null
    },
  }).catch((e: unknown) => {
    dbPromise = null
    // The database is already at a newer version (a newer build ran in another tab).
    if (e instanceof Error && e.name === 'VersionError') notifyUpdate('outdated')
    throw e
  })
  return dbPromise
}

/** For tests: forget the open connection so a fresh fake database can be used. */
export function resetDbForTests(): void {
  dbPromise = null
}

export const nowIso = () => new Date().toISOString()
export const newId = () => crypto.randomUUID()
const outboxKey = (table: TableName, id: string) => `${table}/${id}`

// ── Change notifications ────────────────────────────────────────────────────
// Lets the sync engine upload soon after a local edit, and lists refresh after a download.

export type ChangeSource = 'local' | 'remote'
type ChangeListener = (tables: Set<TableName>, source: ChangeSource) => void
const listeners = new Set<ChangeListener>()

export function onDataChange(fn: ChangeListener): () => void {
  listeners.add(fn)
  return () => listeners.delete(fn)
}

export function emitDataChange(tables: Iterable<TableName>, source: ChangeSource): void {
  const set = new Set(tables)
  if (set.size) for (const fn of listeners) fn(set, source)
}

// ── Key/value (working shop, local preferences, sync cursors) ───────────────

export async function kvGet<T>(key: string): Promise<T | undefined> {
  return (await (await getDb()).get('kv', key)) as T | undefined
}

export async function kvSet(key: string, value: unknown): Promise<void> {
  await (await getDb()).put('kv', value, key)
}

export async function kvDelete(key: string): Promise<void> {
  await (await getDb()).delete('kv', key)
}

// ── Records ─────────────────────────────────────────────────────────────────

export async function getRecord<T extends TableName>(table: T, id: string): Promise<TableRecords[T] | undefined> {
  return (await (await getDb()).get(table, id)) as TableRecords[T] | undefined
}

/** All records of a table. Trashed ones are left out unless asked for. */
export async function listRecords<T extends TableName>(table: T, opts: { includeDeleted?: boolean } = {}): Promise<TableRecords[T][]> {
  const all = (await (await getDb()).getAll(table)) as TableRecords[T][]
  return opts.includeDeleted ? all : all.filter((r) => !r.deletedAt)
}

/**
 * Contents written by a newer build than this one must not be overwritten here (this build
 * might drop or misread fields it doesn't know). Metadata-only changes are fine: name, folder,
 * Trash and the like live outside the versioned contents, which are written back untouched.
 */
function assertWritable(table: TableName, record: unknown): void {
  let tooNew = false
  if (table === 'shops') tooNew = ((record as ShopRecord).dataVersion ?? SHOP_DATA_VERSION) > SHOP_DATA_VERSION
  if (table === 'settings') tooNew = versionOf((record as SettingsRecord).data) > SETTINGS_DATA_VERSION
  if (tooNew) {
    notifyUpdate('outdated')
    throw new OutdatedAppError(table === 'shops' ? 'This shop' : 'Your settings')
  }
}

/** Write a record changed on this device and queue it for upload. */
export async function putLocal<T extends TableName>(table: T, record: TableRecords[T]): Promise<void> {
  assertWritable(table, record)
  await writeLocal(table, record)
}

async function writeLocal<T extends TableName>(table: T, record: TableRecords[T]): Promise<void> {
  const db = await getDb()
  const tx = db.transaction([table, 'outbox'], 'readwrite')
  await tx.objectStore(table).put(record as never)
  await tx.objectStore('outbox').put({ table, id: record.id, updatedAt: record.updatedAt }, outboxKey(table, record.id))
  await tx.done
  emitDataChange([table], 'local')
}

/** Fields outside a record's versioned contents (see assertWritable). */
const METADATA_FIELDS = new Set(['name', 'campaignId', 'townId', 'sessionNumber', 'deletedAt', 'purgedAt', 'updatedAt'])

/** Change some fields of a record (bumping updatedAt) and queue it for upload. */
export async function patchLocal<T extends TableName>(
  table: T,
  id: string,
  patch: Partial<Omit<TableRecords[T], 'id' | 'createdAt'>>,
): Promise<TableRecords[T] | undefined> {
  const cur = await getRecord(table, id)
  if (!cur) return undefined
  const next = { ...cur, ...patch, updatedAt: laterThan(cur.updatedAt) } as TableRecords[T]
  // "Delete forever" wipes the contents whatever their version, so it's allowed too.
  const purging = !!(patch as { purgedAt?: string | null }).purgedAt
  if (purging || Object.keys(patch).every((k) => METADATA_FIELDS.has(k))) await writeLocal(table, next)
  else await putLocal(table, next)
  return next
}

/**
 * "Now", but strictly after `prev` — so an edit always counts as newer than the version it
 * edits, even if this device's clock is behind the one that wrote `prev`.
 */
export function laterThan(prev: string | null | undefined): string {
  const now = Date.now()
  const p = prev ? Date.parse(prev) : NaN
  return new Date(Number.isFinite(p) && p >= now ? p + 1 : now).toISOString()
}

/**
 * Apply a record downloaded from the cloud. The newer version wins; on a tie the cloud
 * wins. Returns true if the local cache changed.
 */
export async function applyRemote<T extends TableName>(table: T, remote: TableRecords[T]): Promise<boolean> {
  const db = await getDb()
  const tx = db.transaction([table, 'outbox'], 'readwrite')
  const store = tx.objectStore(table)
  const local = (await store.get(remote.id)) as TableRecords[T] | undefined
  let changed = false
  if (!local || remote.updatedAt >= local.updatedAt) {
    if (!local || JSON.stringify(local) !== JSON.stringify(remote)) {
      await store.put(remote as never)
      changed = true
    }
    const key = outboxKey(table, remote.id)
    const pending = await tx.objectStore('outbox').get(key)
    if (pending && pending.updatedAt <= remote.updatedAt) await tx.objectStore('outbox').delete(key)
  }
  await tx.done
  return changed
}

// ── Outbox ──────────────────────────────────────────────────────────────────

export async function listOutbox(): Promise<OutboxEntry[]> {
  return (await getDb()).getAll('outbox')
}

/** Remove uploaded entries — unless the record was edited again while uploading. */
export async function clearOutbox(done: OutboxEntry[]): Promise<void> {
  const db = await getDb()
  const tx = db.transaction('outbox', 'readwrite')
  for (const e of done) {
    const key = outboxKey(e.table, e.id)
    const cur = await tx.store.get(key)
    if (cur && cur.updatedAt === e.updatedAt) await tx.store.delete(key)
  }
  await tx.done
}

// ── Whole-cache operations ──────────────────────────────────────────────────

const CURSOR_PREFIX = 'syncCursor:'
export const cursorKey = (table: TableName) => CURSOR_PREFIX + table

/** Forget all account data on this device (sign-out / a different account signs in). */
export async function clearAccountData(): Promise<void> {
  const db = await getDb()
  const stores: (TableName | 'outbox' | 'kv')[] = [...TABLES, 'outbox', 'kv']
  const tx = db.transaction(stores, 'readwrite')
  for (const t of TABLES) await tx.objectStore(t).clear()
  await tx.objectStore('outbox').clear()
  for (const t of TABLES) await tx.objectStore('kv').delete(cursorKey(t))
  await tx.done
  emitDataChange(TABLES, 'remote')
}

// ── Convenience writers ─────────────────────────────────────────────────────

export async function createCampaign(name: string): Promise<CampaignRecord> {
  const ts = nowIso()
  const rec: CampaignRecord = { id: newId(), name: name.trim(), sessionNumber: 1, createdAt: ts, updatedAt: ts, deletedAt: null, purgedAt: null }
  if (!rec.name) throw new Error('Enter a campaign name.')
  await putLocal('campaigns', rec)
  return rec
}

export async function addTransaction(
  t: Omit<TransactionRecord, keyof SyncFields | 'purgedAt'>,
): Promise<TransactionRecord> {
  const ts = nowIso()
  const rec: TransactionRecord = { ...t, id: newId(), createdAt: ts, updatedAt: ts, deletedAt: null, purgedAt: null }
  await putLocal('transactions', rec)
  return rec
}

export async function listTransactions(): Promise<TransactionRecord[]> {
  return (await listRecords('transactions')).sort((a, b) => a.createdAt.localeCompare(b.createdAt))
}

export async function createTown(campaignId: string, name: string, citySize = ''): Promise<TownRecord> {
  const ts = nowIso()
  const rec: TownRecord = { id: newId(), campaignId, name: name.trim(), citySize, createdAt: ts, updatedAt: ts, deletedAt: null, purgedAt: null }
  if (!rec.name) throw new Error('Enter a town name.')
  await putLocal('towns', rec)
  return rec
}

// ── Trash ───────────────────────────────────────────────────────────────────
// Moving something to the Trash stamps deletedAt. A campaign takes its towns and shops with
// it (same stamp), a town takes its shops, and restoring brings back exactly those.

export type TrashTable = 'campaigns' | 'towns' | 'shops' | 'transactions'

export async function moveToTrash(table: TrashTable, id: string): Promise<void> {
  const ts = nowIso()
  const rec = await getRecord(table, id)
  if (!rec || rec.deletedAt) return
  await patchLocal(table, id, { deletedAt: ts } as never)
  if (table === 'campaigns') {
    for (const t of await listRecords('towns')) if (t.campaignId === id) await patchLocal('towns', t.id, { deletedAt: ts })
    for (const s of await listRecords('shops')) if (s.campaignId === id) await patchLocal('shops', s.id, { deletedAt: ts })
  } else if (table === 'towns') {
    for (const s of await listRecords('shops')) if (s.townId === id) await patchLocal('shops', s.id, { deletedAt: ts })
  }
}

export async function restoreFromTrash(table: TrashTable, id: string): Promise<void> {
  const rec = await getRecord(table, id)
  if (!rec?.deletedAt || rec.purgedAt) return
  const stamp = rec.deletedAt
  if (table === 'shops') {
    // Its folder may still be in the Trash (or gone): then it comes back to Unsorted.
    const s = rec as ShopRecord
    const camp = s.campaignId ? await getRecord('campaigns', s.campaignId) : undefined
    const town = s.townId ? await getRecord('towns', s.townId) : undefined
    const campOk = !!camp && !camp.deletedAt
    await patchLocal('shops', id, {
      deletedAt: null,
      campaignId: campOk ? s.campaignId : null,
      townId: campOk && town && !town.deletedAt ? s.townId : null,
    })
    return
  }
  if (table === 'towns') {
    const t = rec as TownRecord
    const camp = t.campaignId ? await getRecord('campaigns', t.campaignId) : undefined
    if (camp?.deletedAt && !camp.purgedAt) await patchLocal('campaigns', camp.id, { deletedAt: null }) // a town needs its campaign
    await patchLocal('towns', id, { deletedAt: null })
    for (const s of await listRecords('shops', { includeDeleted: true }))
      if (s.townId === id && s.deletedAt === stamp && !s.purgedAt) await patchLocal('shops', s.id, { deletedAt: null })
    return
  }
  await patchLocal(table, id, { deletedAt: null } as never)
  if (table === 'campaigns') {
    for (const t of await listRecords('towns', { includeDeleted: true }))
      if (t.campaignId === id && t.deletedAt === stamp && !t.purgedAt) await patchLocal('towns', t.id, { deletedAt: null })
    for (const s of await listRecords('shops', { includeDeleted: true }))
      if (s.campaignId === id && s.deletedAt === stamp && !s.purgedAt) await patchLocal('shops', s.id, { deletedAt: null })
  }
}

/** Delete forever: keep a tombstone with the contents wiped. */
export async function purge(table: TrashTable, id: string): Promise<void> {
  const rec = await getRecord(table, id)
  if (!rec || rec.purgedAt) return
  const ts = nowIso()
  const wipe: Record<string, unknown> = { deletedAt: rec.deletedAt ?? ts, purgedAt: ts }
  if (table === 'shops') Object.assign(wipe, { items: [], notes: '', shopkeeper: null, extra: undefined })
  await patchLocal(table, id, wipe as never)
  if (table === 'campaigns' || table === 'towns') {
    // Everything that went to the Trash with it goes too.
    const key = table === 'campaigns' ? 'campaignId' : 'townId'
    for (const s of await listRecords('shops', { includeDeleted: true }))
      if (s[key] === id && s.deletedAt === rec.deletedAt && !s.purgedAt) await purge('shops', s.id)
    if (table === 'campaigns')
      for (const t of await listRecords('towns', { includeDeleted: true }))
        if (t.campaignId === id && t.deletedAt === rec.deletedAt && !t.purgedAt) await purge('towns', t.id)
  }
}

export interface TrashEntry {
  table: TrashTable
  record: TableRecords[TrashTable]
}

/** Everything in the Trash (not deleted forever), newest first. */
export async function listTrash(): Promise<TrashEntry[]> {
  const out: TrashEntry[] = []
  for (const table of ['campaigns', 'towns', 'shops', 'transactions'] as const) {
    for (const r of await listRecords(table, { includeDeleted: true })) if (r.deletedAt && !r.purgedAt) out.push({ table, record: r })
  }
  return out.sort((a, b) => (b.record.deletedAt ?? '').localeCompare(a.record.deletedAt ?? ''))
}

/** Every record of every table, Trash included (for "Download all my data"). */
export async function exportAll(): Promise<Record<TableName, unknown[]>> {
  const out = {} as Record<TableName, unknown[]>
  for (const t of TABLES) out[t] = (await listRecords(t, { includeDeleted: true })).filter((r) => !r.purgedAt)
  return out
}
