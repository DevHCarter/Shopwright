// Item data produced by scripts/build_items.py (run `npm run data`).
// Files live in web/public/data/, which Vite serves as-is at /data/…

import type { Item } from '../engine/types.ts'

export type { Item }

export interface ItemText {
  text?: string
  /** Raw pipe-format table(s); parse with the parse_pipe_table port. */
  table?: string
}

let itemsPromise: Promise<Item[]> | null = null
let textPromise: Promise<Record<string, ItemText>> | null = null

async function fetchJson<T>(path: string): Promise<T> {
  const res = await fetch(path)
  if (!res.ok) {
    throw new Error(`Couldn't load ${path} (${res.status}). Did you run "npm run data"?`)
  }
  return res.json() as Promise<T>
}

/** Loads the item list once and caches it for the rest of the session. */
export function loadItems(): Promise<Item[]> {
  itemsPromise ??= fetchJson<Item[]>('/data/items.json')
  return itemsPromise
}

/** Description text is large (~6 MB), so it's a separate, lazy download. */
export function loadItemText(): Promise<Record<string, ItemText>> {
  textPromise ??= fetchJson<Record<string, ItemText>>('/data/item-text.json')
  return textPromise
}
