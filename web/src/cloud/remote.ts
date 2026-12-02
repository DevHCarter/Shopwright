// The cloud side of sync, behind a small interface so tests (and the dev-only fake cloud)
// can stand in for Supabase.
//
// Supabase rows use snake_case columns; the app's records use camelCase. Shops keep their
// contents (settings, items, …) in one JSON column, `data`.

import type { SupabaseClient } from '@supabase/supabase-js'
import { TRANSACTION_ACTIONS, type TableName, type TableRecords } from '../storage/db.ts'

export type Row = Record<string, unknown> & { id: string; synced_at?: string }

export interface Remote {
  /** Rows changed since `since` (server time; null = everything), oldest change first. */
  pull(table: TableName, since: string | null): Promise<Row[]>
  /** Insert or update rows. The server keeps its own copy if it is newer. */
  push(table: TableName, rows: Row[]): Promise<void>
}

/** Thrown when the cloud database is reachable but not set up (migration not run). */
export class SchemaMissingError extends Error {}

// ── Record ↔ row ────────────────────────────────────────────────────────────

const base = (r: { id: string; createdAt: string; updatedAt: string; deletedAt: string | null; purgedAt?: string | null }) => ({
  id: r.id,
  created_at: r.createdAt,
  updated_at: r.updatedAt,
  deleted_at: r.deletedAt,
  purged_at: r.purgedAt ?? null,
})
const baseBack = (row: Row) => ({
  id: row.id,
  createdAt: iso(row.created_at),
  updatedAt: iso(row.updated_at),
  deletedAt: row.deleted_at ? iso(row.deleted_at) : null,
  purgedAt: row.purged_at ? iso(row.purged_at) : null,
})
/** Postgres returns "2026-12-01T10:00:00+00:00"; the app compares ISO strings, so normalise. */
const iso = (v: unknown) => new Date(String(v)).toISOString()
const str = (v: unknown) => (typeof v === 'string' ? v : '')
const idOrNull = (v: unknown) => (typeof v === 'string' && v ? v : null)

export function toRow<T extends TableName>(table: T, rec: TableRecords[T]): Row {
  switch (table) {
    case 'campaigns': {
      const r = rec as TableRecords['campaigns']
      return { ...base(r), name: r.name, session_number: r.sessionNumber }
    }
    case 'towns': {
      const r = rec as TableRecords['towns']
      return { ...base(r), campaign_id: r.campaignId, name: r.name, city_size: r.citySize }
    }
    case 'shops': {
      const r = rec as TableRecords['shops']
      return {
        ...base(r),
        campaign_id: r.campaignId,
        town_id: r.townId,
        name: r.name,
        data: { settings: r.settings, priceMod: r.priceMod, items: r.items, notes: r.notes, shopkeeper: r.shopkeeper },
      }
    }
    case 'transactions': {
      const r = rec as TableRecords['transactions']
      return {
        ...base(r),
        campaign_id: r.campaignId,
        shop_id: r.shopId,
        shop_name: r.shopName,
        item_name: r.itemName,
        rarity: r.rarity,
        quantity: r.quantity,
        price: r.price,
        session_number: r.sessionNumber,
        action: r.action,
      }
    }
    case 'settings': {
      const r = rec as TableRecords['settings']
      return { ...base(r), data: r.data }
    }
  }
  throw new Error(`Unknown table ${String(table)}`)
}

export function fromRow<T extends TableName>(table: T, row: Row): TableRecords[T] {
  const b = baseBack(row)
  const out = (() => {
    switch (table) {
      case 'campaigns':
        return { ...b, name: str(row.name), sessionNumber: Number(row.session_number ?? 1) }
      case 'towns':
        return { ...b, campaignId: idOrNull(row.campaign_id), name: str(row.name), citySize: str(row.city_size) }
      case 'shops': {
        const d = (row.data ?? {}) as Record<string, unknown>
        return {
          ...b,
          campaignId: idOrNull(row.campaign_id),
          townId: idOrNull(row.town_id),
          name: str(row.name),
          settings: d.settings,
          priceMod: typeof d.priceMod === 'number' ? d.priceMod : 100,
          items: Array.isArray(d.items) ? d.items : [],
          notes: str(d.notes),
          shopkeeper: d.shopkeeper ?? null,
        }
      }
      case 'transactions':
        return {
          ...b,
          campaignId: idOrNull(row.campaign_id),
          shopId: idOrNull(row.shop_id),
          shopName: str(row.shop_name),
          itemName: str(row.item_name),
          rarity: str(row.rarity),
          quantity: Number(row.quantity ?? 1),
          price: str(row.price),
          sessionNumber: row.session_number == null ? null : Number(row.session_number),
          action: (TRANSACTION_ACTIONS as string[]).includes(String(row.action)) ? row.action : 'other',
        }
      case 'settings':
        return { ...b, data: (row.data ?? {}) as Record<string, unknown> }
    }
  })()
  return out as TableRecords[T]
}

// ── Supabase ────────────────────────────────────────────────────────────────

const PAGE = 1000
/** Re-read a few seconds before the cursor: writes that commit out of order aren't missed. */
const OVERLAP_MS = 5000

export class SupabaseRemote implements Remote {
  constructor(private client: SupabaseClient) {}

  async pull(table: TableName, since: string | null): Promise<Row[]> {
    const out: Row[] = []
    const from = since ? new Date(Date.parse(since) - OVERLAP_MS).toISOString() : null
    for (let offset = 0; ; offset += PAGE) {
      let q = this.client.from(table).select('*').order('synced_at').order('id').range(offset, offset + PAGE - 1)
      if (from) q = q.gt('synced_at', from)
      const { data, error } = await q
      if (error) throw toError(error)
      out.push(...((data ?? []) as Row[]))
      if (!data || data.length < PAGE) return out
    }
  }

  async push(table: TableName, rows: Row[]): Promise<void> {
    for (let i = 0; i < rows.length; i += PAGE) {
      const { error } = await this.client.from(table).upsert(rows.slice(i, i + PAGE), { onConflict: 'id' })
      if (error) throw toError(error)
    }
  }
}

function toError(e: { code?: string; message: string }): Error {
  // PGRST205 = table not in the API schema cache; 42P01 = relation does not exist
  if (e.code === 'PGRST205' || e.code === '42P01') {
    return new SchemaMissingError('The cloud database isn’t set up yet (run supabase/migrations in the Supabase SQL editor).')
  }
  return new Error(e.message)
}

// ── In-memory fake (tests, and the dev-only fake cloud) ─────────────────────

/** Behaves like the Supabase tables + trigger: older updates are ignored, synced_at is server time. */
export class FakeRemote implements Remote {
  tables = new Map<TableName, Map<string, Row>>()
  private clock = 0
  /** Set to make every call fail as if offline. */
  offline = false

  constructor(private persistKey?: string) {
    if (persistKey && typeof localStorage !== 'undefined') {
      const raw = localStorage.getItem(persistKey)
      if (raw) {
        const saved = JSON.parse(raw) as { clock: number; tables: [TableName, [string, Row][]][] }
        this.clock = saved.clock
        this.tables = new Map(saved.tables.map(([t, rows]) => [t, new Map(rows)]))
      }
    }
  }

  private save() {
    if (this.persistKey && typeof localStorage !== 'undefined') {
      const tables = [...this.tables].map(([t, m]) => [t, [...m]])
      localStorage.setItem(this.persistKey, JSON.stringify({ clock: this.clock, tables }))
    }
  }

  private check() {
    if (this.offline) throw new TypeError('Failed to fetch')
  }

  async pull(table: TableName, since: string | null): Promise<Row[]> {
    this.check()
    const rows = [...(this.tables.get(table)?.values() ?? [])]
    return rows
      .filter((r) => !since || String(r.synced_at) > since)
      .sort((a, b) => String(a.synced_at).localeCompare(String(b.synced_at)))
      .map((r) => structuredClone(r))
  }

  async push(table: TableName, rows: Row[]): Promise<void> {
    this.check()
    let m = this.tables.get(table)
    if (!m) this.tables.set(table, (m = new Map()))
    for (const row of rows) {
      const old = m.get(row.id)
      if (old && String(row.updated_at) < String(old.updated_at)) continue
      // Server time: strictly increasing, like clock_timestamp()
      this.clock = Math.max(this.clock + 1, Date.now())
      m.set(row.id, { ...structuredClone(row), created_at: old?.created_at ?? row.created_at, synced_at: new Date(this.clock).toISOString() })
    }
    this.save()
  }
}
