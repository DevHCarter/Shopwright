// The item list ("catalog"). Shopwright ships without item data (copyright): each user imports
// an item list CSV (data/itemsCsv.ts), which is kept in this browser's IndexedDB — it's never
// uploaded. In `npm run dev` only, the locally generated web/public/data/*.json (made by
// `npm run data` from Items.csv) stand in until something is imported. Production builds
// contain no item files at all (vite.config.ts strips public/data/).

import type { Item } from '../engine/types.ts'
import { kvDelete, kvGet, kvSet } from '../storage/db.ts'
import { parseItemList } from './itemsCsv.ts'

export type { Item }

export interface ItemText {
  text?: string
  /** Raw pipe-format table(s); parse with the parse_pipe_table port. */
  table?: string
}

export interface CatalogInfo {
  fileName: string
  importedAt: string
  items: number
  descriptions: number
}

export interface Catalog {
  items: Item[]
  /** About the imported file; null = the dev-only bundled files. */
  info: CatalogInfo | null
}

const K_ITEMS = 'catalog:items'
const K_TEXT = 'catalog:text'
const K_INFO = 'catalog:info'
/** Dev/test switch: localStorage key that hides the dev-only bundled item files. */
export const NO_BUNDLED_ITEMS_KEY = 'shopwright:noBundledItems'

let textPromise: Promise<Record<string, ItemText>> | null = null
const changes = new EventTarget()

/** Called after an item list is imported or removed. */
export function onCatalogChange(cb: () => void): () => void {
  changes.addEventListener('change', cb)
  return () => changes.removeEventListener('change', cb)
}

async function fetchJson<T>(path: string): Promise<T> {
  const res = await fetch(path)
  // A missing file doesn't always 404: single-page-app hosting answers unknown paths with
  // index.html. So also check that we actually got JSON.
  const isJson = res.headers.get('content-type')?.includes('json')
  if (!res.ok || !isJson) throw new Error(`Couldn't load ${path}`)
  return res.json() as Promise<T>
}

function bundledAllowed(): boolean {
  if (!import.meta.env.DEV) return false
  try {
    return !localStorage.getItem(NO_BUNDLED_ITEMS_KEY)
  } catch {
    return true
  }
}

/** The item list, or null if none has been imported yet. */
export async function loadCatalog(): Promise<Catalog | null> {
  const items = await kvGet<Item[]>(K_ITEMS).catch(() => undefined)
  if (items?.length) return { items, info: (await kvGet<CatalogInfo>(K_INFO).catch(() => undefined)) ?? null }
  if (bundledAllowed()) {
    try {
      return { items: await fetchJson<Item[]>('/data/items.json'), info: null }
    } catch {
      return null
    }
  }
  return null
}

/** Descriptions/tables by item id. Rejects when there are none (callers show a note). */
export function loadItemText(): Promise<Record<string, ItemText>> {
  textPromise ??= (async () => {
    if (await kvGet<CatalogInfo>(K_INFO)) return (await kvGet<Record<string, ItemText>>(K_TEXT)) ?? {}
    if (bundledAllowed()) return fetchJson<Record<string, ItemText>>('/data/item-text.json')
    throw new Error('No item list imported')
  })()
  textPromise.catch(() => (textPromise = null))
  return textPromise
}

/** Read an item list CSV and keep it in this browser, replacing any earlier one. */
export async function importItemList(file: File): Promise<{ info: CatalogInfo; warnings: string[] }> {
  const parsed = parseItemList(await file.text())
  const info: CatalogInfo = {
    fileName: file.name,
    importedAt: new Date().toISOString(),
    items: parsed.items.length,
    descriptions: Object.keys(parsed.text).length,
  }
  await kvSet(K_ITEMS, parsed.items)
  await kvSet(K_TEXT, parsed.text)
  await kvSet(K_INFO, info)
  textPromise = null
  changes.dispatchEvent(new Event('change'))
  return { info, warnings: parsed.warnings }
}

/** Forget the imported item list (saved shops keep their items). */
export async function removeItemList(): Promise<void> {
  await kvDelete(K_INFO)
  await kvDelete(K_ITEMS)
  await kvDelete(K_TEXT)
  textPromise = null
  changes.dispatchEvent(new Event('change'))
}
