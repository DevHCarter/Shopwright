// App preferences. Signed out: kept in this browser. Signed in: they belong to the account
// (the `settings` record, id = user id) and sync between devices; the browser copy is just
// the starting point until the account's settings arrive. Changes apply instantly.

import { useCallback, useEffect, useRef, useState } from 'react'
import type { CloudUser } from '../cloud/client.ts'
import { getRecord, kvGet, kvSet, laterThan, nowIso, putLocal } from '../storage/db.ts'
import { SETTINGS_DATA_VERSION, upgrade, versionOf } from '../storage/versions.ts'
import { DEFAULT_PREFS, sanitizePrefs, type Prefs } from './prefs.ts'

const PREFS_KEY = 'prefs'
/** localStorage copy of the theme preference, read by the inline script in index.html. */
const THEME_KEY = 'shopwright:theme'

function applyTheme(theme: 'dark' | 'light') {
  document.documentElement.dataset.theme = theme
  // Browser/OS chrome colour (title bar of the installed app, mobile address bar)
  document.querySelector('meta[name="theme-color"]')?.setAttribute('content', theme === 'light' ? '#d8c49c' : '#0f0f1e')
}

/** Read the browser's copy directly (startup needs the defaults before React state settles). */
export async function readLocalPrefs(): Promise<Prefs> {
  return sanitizePrefs(upgrade('settings', await kvGet<unknown>(PREFS_KEY).catch(() => undefined)).doc)
}

export function usePrefs(user: CloudUser | null, cacheVersion: number): [Prefs, (patch: Partial<Prefs>) => void] {
  const [prefs, setPrefs] = useState<Prefs>(DEFAULT_PREFS)
  const loaded = useRef(false)
  /** JSON of the account settings last applied/written, to skip no-op updates. */
  const lastAccountJson = useRef<string | null>(null)

  useEffect(() => {
    readLocalPrefs()
      .then((p) => setPrefs(p))
      .finally(() => (loaded.current = true))
  }, [])

  useEffect(() => {
    if (loaded.current) void kvSet(PREFS_KEY, { ...prefs, v: SETTINGS_DATA_VERSION }).catch(() => {})
  }, [prefs])

  // Theme: apply it, follow the device setting for 'system', and remember it for the next
  // page load (index.html reads that before the app starts, so there's no dark flash).
  useEffect(() => {
    try {
      localStorage.setItem(THEME_KEY, prefs.theme)
    } catch {
      /* storage blocked: fine, just a flash on load */
    }
    const media = window.matchMedia?.('(prefers-color-scheme: light)')
    const apply = () => applyTheme(prefs.theme === 'system' ? (media?.matches ? 'light' : 'dark') : prefs.theme)
    apply()
    if (prefs.theme !== 'system' || !media) return
    media.addEventListener('change', apply)
    return () => media.removeEventListener('change', apply)
  }, [prefs.theme])

  // Apply the account's settings when they arrive or change on another device.
  useEffect(() => {
    if (!user) {
      lastAccountJson.current = null
      return
    }
    void getRecord('settings', user.id).then((rec) => {
      if (!rec) return
      const next = sanitizePrefs(upgrade('settings', rec.data).doc)
      const json = JSON.stringify(next)
      if (json === lastAccountJson.current) return
      lastAccountJson.current = json
      setPrefs(next)
    })
  }, [user, cacheVersion])

  const update = useCallback(
    (patch: Partial<Prefs>) => {
      setPrefs((p) => {
        const next = sanitizePrefs({ ...p, ...patch })
        if (user) {
          lastAccountJson.current = JSON.stringify(next)
          void getRecord('settings', user.id)
            .then((rec) =>
              putLocal('settings', {
                id: user.id,
                // Keep settings this build doesn't know (saved by a newer build) as they are.
                // If the stored copy is newer than this build, putLocal refuses the write and the
                // app asks for a reload; the change still applies in this tab.
                data: { ...rec?.data, ...next, v: Math.max(versionOf(rec?.data), SETTINGS_DATA_VERSION) },
                createdAt: rec?.createdAt ?? nowIso(),
                updatedAt: laterThan(rec?.updatedAt),
                deletedAt: null,
                purgedAt: null,
              }),
            )
            .catch(() => {})
        }
        return next
      })
    },
    [user],
  )

  return [prefs, update]
}
