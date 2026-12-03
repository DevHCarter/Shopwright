// Versions of everything Shopwright stores, and how to upgrade older copies.
//
// Data outlives code: a shop saved today is read by every future build, and an open tab can
// keep running an older build after a deploy. So every stored document carries a version:
//
//   what                              where                         constant
//   shop contents                     shops.data (cloud) / cache    SHOP_DATA_VERSION
//   account settings                  settings.data / kv 'prefs'    SETTINGS_DATA_VERSION
//   working shop (not yet saved)      kv 'draft'                    WORKING_COPY_VERSION
//   imported item list                kv 'catalog:*'                CATALOG_VERSION
//   local database layout             IndexedDB version             DB_VERSION (storage/db.ts)
//   cloud database layout             public.schema_version()       REQUIRED_SCHEMA_VERSION
//
// To change a document's shape: bump its version and add a step to its STEPS table that turns
// version N-1 into N. Steps run in order on read ("lazy migration"); the upgraded copy is
// written back the next time the record is saved. Never edit an old step.
//
// A copy newer than this build understands ("too new") is read as best it can but never
// written: the app asks the user to reload instead, so an old tab can't damage newer data.

export const SHOP_DATA_VERSION = 1
export const SETTINGS_DATA_VERSION = 1
export const WORKING_COPY_VERSION = 1
export const CATALOG_VERSION = 1

/**
 * The cloud schema this build needs: the number returned by public.schema_version(), which
 * each migration in supabase/migrations that the app depends on sets. Run migrations BEFORE
 * deploying code that needs them; keep them additive so the previous build still works.
 */
export const REQUIRED_SCHEMA_VERSION = 4

export type Doc = Record<string, unknown>
export type Step = (doc: Doc) => Doc
export type Kind = 'shop' | 'settings' | 'working' | 'catalog'

/** Upgrade steps: STEPS[kind][n] turns a version n-1 document into version n. */
const STEPS: Record<Kind, Record<number, Step>> = {
  // 0 → 1: documents saved before versioning existed. Same shape; the step just stamps v.
  shop: { 1: (d) => d },
  settings: { 1: (d) => d },
  working: { 1: (d) => d },
  catalog: { 1: (d) => d },
}

export const CURRENT: Record<Kind, number> = {
  shop: SHOP_DATA_VERSION,
  settings: SETTINGS_DATA_VERSION,
  working: WORKING_COPY_VERSION,
  catalog: CATALOG_VERSION,
}

/** The version a document says it is (no `v` = saved before versioning = 0). */
export function versionOf(doc: unknown): number {
  const v = doc && typeof doc === 'object' ? (doc as Doc).v : undefined
  return typeof v === 'number' && Number.isInteger(v) && v >= 0 ? v : 0
}

export interface Upgraded {
  /** The document at the current version (or untouched, if too new). Includes `v`. */
  doc: Doc
  /** Version it had when read. */
  from: number
  /** Written by a newer build than this one: read-only here. */
  tooNew: boolean
}

/** Bring a stored document up to this build's version. */
export function upgrade(kind: Kind, raw: unknown, steps: Record<number, Step> = STEPS[kind], current = CURRENT[kind]): Upgraded {
  const from = versionOf(raw)
  let doc: Doc = raw && typeof raw === 'object' && !Array.isArray(raw) ? { ...(raw as Doc) } : {}
  if (from > current) return { doc, from, tooNew: true }
  for (let n = from + 1; n <= current; n++) {
    const step = steps[n]
    if (!step) throw new Error(`No upgrade step for ${kind} data version ${n}`)
    doc = { ...step(doc), v: n }
  }
  return { doc: { ...doc, v: current }, from, tooNew: false }
}

// ── "This build is out of date" ─────────────────────────────────────────────
// Raised when a write would touch data from a newer build, or the local database was
// upgraded by a newer tab. The app shows a "reload to update" banner.

export class OutdatedAppError extends Error {
  constructor(what: string) {
    super(`${what} was saved by a newer version of Shopwright. Reload the page to update.`)
    this.name = 'OutdatedAppError'
  }
}

const updateListeners = new Set<(reason: 'outdated' | 'available') => void>()

/** 'outdated' = this tab must reload to keep saving; 'available' = a new build is ready. */
export function onUpdateNotice(fn: (reason: 'outdated' | 'available') => void): () => void {
  updateListeners.add(fn)
  return () => updateListeners.delete(fn)
}

export function notifyUpdate(reason: 'outdated' | 'available'): void {
  for (const fn of updateListeners) fn(reason)
}
