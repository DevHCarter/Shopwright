// Keeps the local cache (IndexedDB) and the cloud (Supabase) in step.
//
// One sync = download what changed in the cloud since last time (per table, by the
// server's synced_at), merging it into the cache (newer edit wins), then upload everything
// in the outbox. Runs on sign-in, shortly after local edits, when the browser comes back
// online, when the tab regains focus, and every minute while the tab is visible.

import {
  TABLES,
  applyRemote,
  clearOutbox,
  cursorKey,
  emitDataChange,
  getRecord,
  kvGet,
  kvSet,
  listOutbox,
  type OutboxEntry,
  type TableName,
} from '../storage/db.ts'
import { SchemaMissingError, fromRow, toRow, type Remote, type Row } from './remote.ts'
import { REQUIRED_SCHEMA_VERSION } from '../storage/versions.ts'

export type SyncState =
  | { kind: 'idle'; lastSynced: string | null; pending: number }
  | { kind: 'syncing'; lastSynced: string | null; pending: number }
  | { kind: 'offline'; lastSynced: string | null; pending: number }
  | { kind: 'error'; lastSynced: string | null; pending: number; message: string }

type Listener = (s: SyncState) => void

export class SyncEngine {
  private state: SyncState = { kind: 'idle', lastSynced: null, pending: 0 }
  private listeners = new Set<Listener>()
  private running: Promise<void> | null = null
  private again = false
  private timer: ReturnType<typeof setTimeout> | null = null
  private stopped = false
  private schemaOk = false

  constructor(private remote: Remote) {}

  getState(): SyncState {
    return this.state
  }

  subscribe(fn: Listener): () => void {
    this.listeners.add(fn)
    fn(this.state)
    return () => this.listeners.delete(fn)
  }

  private set(s: SyncState) {
    this.state = s
    for (const fn of this.listeners) fn(s)
  }

  /** Sync after a short pause (edits in quick succession upload together). */
  schedule(delayMs = 1000): void {
    if (this.stopped) return
    if (this.timer) clearTimeout(this.timer)
    this.timer = setTimeout(() => {
      this.timer = null
      void this.syncNow()
    }, delayMs)
    void listOutbox().then((o) => this.state.kind !== 'syncing' && this.set({ ...this.state, pending: o.length }))
  }

  /** Run a sync now; if one is already running, run another right after it. */
  syncNow(): Promise<void> {
    if (this.stopped) return Promise.resolve()
    if (this.running) {
      this.again = true
      return this.running
    }
    this.running = (async () => {
      do {
        this.again = false
        await this.runOnce()
      } while (this.again && !this.stopped)
    })().finally(() => (this.running = null))
    return this.running
  }

  stop(): void {
    this.stopped = true
    if (this.timer) clearTimeout(this.timer)
    this.listeners.clear()
  }

  private async runOnce(): Promise<void> {
    const { lastSynced } = this.state
    this.set({ kind: 'syncing', lastSynced, pending: this.state.pending })
    try {
      await this.checkSchema()
      await this.pullAll()
      await this.pushAll()
      if (this.stopped) return
      this.set({ kind: 'idle', lastSynced: new Date().toISOString(), pending: (await listOutbox()).length })
    } catch (e) {
      if (this.stopped) return
      const pending = (await listOutbox().catch(() => [])).length
      if (e instanceof SchemaMissingError) this.set({ kind: 'error', lastSynced, pending, message: e.message })
      else if (isNetworkError(e)) this.set({ kind: 'offline', lastSynced, pending })
      else this.set({ kind: 'error', lastSynced, pending, message: e instanceof Error ? e.message : String(e) })
    }
  }

  /** Refuse to sync against a cloud database that is missing migrations this build needs. */
  private async checkSchema(): Promise<void> {
    if (this.schemaOk) return
    const have = await this.remote.schemaVersion()
    if (have < REQUIRED_SCHEMA_VERSION) {
      throw new SchemaMissingError(
        `The cloud database is out of date (schema ${have}, this version of Shopwright needs ${REQUIRED_SCHEMA_VERSION}). ` +
          'Run the newest files in supabase/migrations. Your changes are kept on this device until then.',
      )
    }
    this.schemaOk = true
  }

  private async pullAll(): Promise<void> {
    const changed = new Set<TableName>()
    for (const table of TABLES) {
      const since = (await kvGet<string>(cursorKey(table))) ?? null
      const rows = await this.remote.pull(table, since)
      if (this.stopped) return
      let cursor = since
      for (const row of rows) {
        if (await applyRemote(table, fromRow(table, row))) changed.add(table)
        if (row.synced_at && (!cursor || String(row.synced_at) > cursor)) cursor = String(row.synced_at)
      }
      if (cursor && cursor !== since) await kvSet(cursorKey(table), cursor)
    }
    emitDataChange(changed, 'remote')
  }

  private async pushAll(): Promise<void> {
    const outbox = await listOutbox()
    for (const table of TABLES) {
      const entries = outbox.filter((e) => e.table === table)
      if (!entries.length) continue
      const rows: Row[] = []
      const sent: OutboxEntry[] = []
      for (const e of entries) {
        const rec = await getRecord(table, e.id)
        if (!rec) {
          sent.push(e) // record no longer in the cache (shouldn't happen): drop the entry
          continue
        }
        rows.push(toRow(table, rec))
        sent.push({ ...e, updatedAt: rec.updatedAt })
      }
      if (this.stopped) return
      if (rows.length) await this.remote.push(table, rows)
      await clearOutbox(sent)
    }
  }
}

function isNetworkError(e: unknown): boolean {
  if (typeof navigator !== 'undefined' && navigator.onLine === false) return true
  const msg = e instanceof Error ? e.message : String(e)
  return e instanceof TypeError || /fetch|network|load failed/i.test(msg)
}
