// App preferences. Signed out: kept in this browser. Signed in: they belong to the account
// (the `settings` record, id = user id) and sync between devices; the browser copy is just
// the starting point until the account's settings arrive.

import { useCallback, useEffect, useRef, useState } from 'react'
import type { CloudUser } from '../cloud/client.ts'
import { getRecord, kvGet, kvSet, laterThan, nowIso, putLocal } from '../storage/db.ts'
import { DEFAULT_PREFS, type Prefs } from './useShopController.ts'

const PREFS_KEY = 'prefs'

export function usePrefs(user: CloudUser | null, cacheVersion: number): [Prefs, (patch: Partial<Prefs>) => void] {
  const [prefs, setPrefs] = useState<Prefs>(DEFAULT_PREFS)
  const loaded = useRef(false)
  /** JSON of the account settings last applied/written, to skip no-op updates. */
  const lastAccountJson = useRef<string | null>(null)

  useEffect(() => {
    kvGet<Partial<Prefs>>(PREFS_KEY)
      .then((stored) => setPrefs((p) => ({ ...p, ...stored })))
      .catch(() => {})
      .finally(() => (loaded.current = true))
  }, [])

  useEffect(() => {
    if (loaded.current) void kvSet(PREFS_KEY, prefs).catch(() => {})
  }, [prefs])

  // Apply the account's settings when they arrive or change on another device.
  useEffect(() => {
    if (!user) return
    void getRecord('settings', user.id).then((rec) => {
      if (!rec) return
      const json = JSON.stringify(rec.data)
      if (json === lastAccountJson.current) return
      lastAccountJson.current = json
      setPrefs((p) => ({ ...p, ...(rec.data as Partial<Prefs>) }))
    })
  }, [user, cacheVersion])

  const update = useCallback(
    (patch: Partial<Prefs>) => {
      setPrefs((p) => {
        const next = { ...p, ...patch }
        if (user) {
          lastAccountJson.current = JSON.stringify(next)
          void getRecord('settings', user.id).then((rec) =>
            putLocal('settings', {
              id: user.id,
              data: { ...next },
              createdAt: rec?.createdAt ?? nowIso(),
              updatedAt: laterThan(rec?.updatedAt),
              deletedAt: null,
            }),
          )
        }
        return next
      })
    },
    [user],
  )

  return [prefs, update]
}
