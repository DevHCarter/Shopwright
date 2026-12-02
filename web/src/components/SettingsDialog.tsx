// App Settings (shop.py `_open_app_settings_window`). Changes apply instantly and, when
// signed in, sync to the account. Also holds "Your data": download everything, and the
// one-time import from desktop Shopwright.

import { useEffect, useState } from 'react'
import { CITY_SIZES, SHOPKEEPER_POOLS, SHOP_TYPES, WEALTHS, type CitySize, type Item, type ShopType, type Wealth } from '../engine/index.ts'
import { HIDEABLE_TABS, type HideableTab, type Prefs } from '../state/prefs.ts'
import { downloadFile, todayStamp } from '../data/download.ts'
import { commitImport, isSqlite, loadSqlJs, readDesktopDb, readDesktopJson } from '../data/importDesktop.ts'
import { exportAll } from '../storage/db.ts'
import type { CatalogInfo } from '../data/items.ts'
import { ItemListSettings } from './ItemListImport.tsx'
import { Modal } from './Modal.tsx'

const SOURCE_URL = 'https://github.com/DevHCarter/Shopwright'
const FEEDBACK_URL = `${SOURCE_URL}/issues/new/choose`

interface SettingsDialogProps {
  open: boolean
  onClose: () => void
  prefs: Prefs
  onChange: (patch: Partial<Prefs>) => void
  signedIn: boolean
  onSignIn: () => void
  /** The item database (the importer looks up item ids by name). */
  items: Item[] | null
  /** The imported item list (null with the dev-only bundled files or none). */
  catalogInfo: CatalogInfo | null
  /** Number of items loaded (null = none). */
  catalogCount: number | null
}

export function SettingsDialog({ open, onClose, prefs, onChange, signedIn, onSignIn, items, catalogInfo, catalogCount }: SettingsDialogProps) {
  const [races, setRaces] = useState(prefs.shopkeeperRaces.join('\n'))
  const [importMsg, setImportMsg] = useState('')
  const [busy, setBusy] = useState(false)

  useEffect(() => {
    if (open) {
      setRaces(prefs.shopkeeperRaces.join('\n'))
      setImportMsg('')
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open])

  const check = (key: keyof Prefs, label: string) => (
    <label className="checkbox">
      <input type="checkbox" checked={prefs[key] as boolean} onChange={(e) => onChange({ [key]: e.target.checked })} />
      {label}
    </label>
  )

  const commitRaces = (text: string) => {
    const list = text.split('\n').map((r) => r.trim()).filter(Boolean)
    onChange({ shopkeeperRaces: list.length ? list : [...SHOPKEEPER_POOLS.races] })
  }

  const download = async () => {
    const data = await exportAll()
    downloadFile(
      `shopwright-data-${todayStamp()}.json`,
      JSON.stringify({ app: 'Shopwright', format: 1, exportedAt: new Date().toISOString(), ...data }, null, 2),
      'application/json',
    )
  }

  const importFile = async (file: File) => {
    if (!items) return setImportMsg('Import your item list first (Item List, above) — the importer uses it to match up items.')
    setBusy(true)
    setImportMsg('Reading…')
    try {
      const bytes = new Uint8Array(await file.arrayBuffer())
      const imp = isSqlite(bytes) ? readDesktopDb(await loadSqlJs(), bytes, items) : readDesktopJson(JSON.parse(new TextDecoder().decode(bytes)), items)
      const n = await commitImport(imp)
      if (Object.keys(imp.prefs).length) onChange(imp.prefs)
      setImportMsg(
        `✔ Imported ${n.shops} shop${n.shops === 1 ? '' : 's'}` +
          (n.campaigns || n.towns ? `, ${n.campaigns} new campaign${n.campaigns === 1 ? '' : 's'}, ${n.towns} town${n.towns === 1 ? '' : 's'}` : '') +
          (n.transactions ? `, ${n.transactions} log entr${n.transactions === 1 ? 'y' : 'ies'}` : '') +
          '. Find them in Campaigns & Saves.',
      )
    } catch (e) {
      setImportMsg(`⚠ Couldn’t import that file: ${e instanceof SyntaxError ? 'it isn’t a shops.db file or a shop .json export.' : e instanceof Error ? e.message : String(e)}`)
    } finally {
      setBusy(false)
    }
  }

  return (
    <Modal
      open={open}
      title="⚙ App Settings"
      onClose={onClose}
      width={560}
      footer={
        <>
          <span className="muted small">{signedIn ? 'Changes apply instantly and sync to your account.' : 'Changes apply instantly (this browser only — sign in to sync them).'}</span>
          <button className="btn btn--sm" onClick={onClose}>
            Done
          </button>
        </>
      }
    >
      <div className="settings">
        <section>
          <h3 className="settings__h">Item List</h3>
          <ItemListSettings info={catalogInfo} loaded={catalogCount} />
        </section>

        <section>
          <h3 className="settings__h">Startup Defaults</h3>
          <p className="muted small">Used for a fresh shop when you open Shopwright with nothing in progress.</p>
          <div className="settings__grid">
            <label className="form__row">
              Shop type
              <select className="field" value={prefs.defaultShopType} onChange={(e) => onChange({ defaultShopType: e.target.value as ShopType })}>
                {SHOP_TYPES.map((t) => (
                  <option key={t}>{t}</option>
                ))}
              </select>
            </label>
            <label className="form__row">
              City size
              <select className="field" value={prefs.defaultCitySize} onChange={(e) => onChange({ defaultCitySize: e.target.value as CitySize })}>
                {CITY_SIZES.map((t) => (
                  <option key={t}>{t}</option>
                ))}
              </select>
            </label>
            <label className="form__row">
              Wealth
              <select className="field" value={prefs.defaultWealth} onChange={(e) => onChange({ defaultWealth: e.target.value as Wealth })}>
                {WEALTHS.map((t) => (
                  <option key={t}>{t}</option>
                ))}
              </select>
            </label>
            <label className="form__row">
              Price adjust (%)
              <input
                className="field"
                type="number"
                min={50}
                max={125}
                value={prefs.defaultPriceMod}
                onChange={(e) => e.target.value && onChange({ defaultPriceMod: Number(e.target.value) })}
              />
            </label>
          </div>
          {check('defaultExcludeHomebrew', 'Exclude homebrew items (The Griffon’s Saddlebag 1–5)')}
        </section>

        <section>
          <h3 className="settings__h">Behaviour</h3>
          {check('autoNameOnTypeChange', 'New random shop name when the shop type changes')}
          <label className="form__row settings__inline">
            <span>
              Sell Item: shop’s buy cut <span className="accent bold">{prefs.sellPercent}%</span>
            </span>
            <input type="range" min={10} max={100} value={prefs.sellPercent} aria-label="Default buy cut" onChange={(e) => onChange({ sellPercent: Number(e.target.value) })} />
          </label>
        </section>

        <section>
          <h3 className="settings__h">Shopkeeper Races</h3>
          <p className="muted small">Races a random shopkeeper can be. One per line.</p>
          <textarea className="field settings__races" rows={7} value={races} aria-label="Shopkeeper races" onChange={(e) => setRaces(e.target.value)} onBlur={(e) => commitRaces(e.target.value)} />
          <button
            className="btn btn--secondary btn--sm"
            onClick={() => {
              setRaces(SHOPKEEPER_POOLS.races.join('\n'))
              commitRaces(SHOPKEEPER_POOLS.races.join('\n'))
            }}
          >
            ↺ Reset to defaults
          </button>
        </section>

        <section>
          <h3 className="settings__h">Table Display</h3>
          {check('showQuantityColumn', 'Show Quantity column')}
          {check('showMarketColumn', 'Show DMG Price Range column')}
          {check('showStapleIndicators', 'Show staple indicators (✦ / ✧)')}
        </section>

        <section>
          <h3 className="settings__h">Appearance</h3>
          <div className="seg seg--3" role="group" aria-label="Theme">
            {(
              [
                ['dark', 'Dark'],
                ['light', 'Light'],
                ['system', 'Match device'],
              ] as const
            ).map(([value, label]) => (
              <button key={value} type="button" aria-pressed={prefs.theme === value} onClick={() => onChange({ theme: value })}>
                {label}
              </button>
            ))}
          </div>
        </section>

        <section>
          <h3 className="settings__h">Tab Visibility</h3>
          <p className="muted small">Shop and Campaigns &amp; Saves are always shown.</p>
          {HIDEABLE_TABS.map((t) => (
            <label key={t} className="checkbox">
              <input
                type="checkbox"
                checked={!prefs.hiddenTabs.includes(t)}
                onChange={(e) =>
                  onChange({ hiddenTabs: e.target.checked ? prefs.hiddenTabs.filter((x) => x !== t) : [...prefs.hiddenTabs, t as HideableTab] })
                }
              />
              {t}
            </label>
          ))}
        </section>

        <section>
          <h3 className="settings__h">About</h3>
          <p className="small">
            Shopwright {__APP_VERSION__} <span className="muted">(build {__APP_COMMIT__})</span> · a D&amp;D 5e shop generator by DevHCarter.
          </p>
          <div className="row-gap">
            <a className="btn btn--secondary btn--sm" href={FEEDBACK_URL} target="_blank" rel="noreferrer">
              ✉ Send feedback
            </a>
            <a className="btn btn--secondary btn--sm" href={SOURCE_URL} target="_blank" rel="noreferrer">
              Source code
            </a>
          </div>
          <p className="muted small">Report a bug or suggest a feature on GitHub (needs a free GitHub account).</p>
        </section>

        <section>
          <h3 className="settings__h">Your Data</h3>
          {signedIn ? (
            <>
              <div className="row-gap">
                <button className="btn btn--secondary btn--sm" onClick={() => void download()}>
                  ⬇ Download all my data
                </button>
              </div>
              <p className="muted small">A JSON backup of all your campaigns, towns, shops, transaction log and settings (Trash included).</p>
              <div className="row-gap">
                <label className={'btn btn--secondary btn--sm' + (busy ? ' btn--disabled' : '')}>
                  ⬆ Import from desktop Shopwright…
                  <input
                    type="file"
                    accept=".db,.sqlite,.json,application/json"
                    hidden
                    disabled={busy}
                    aria-label="Import from desktop Shopwright"
                    onChange={(e) => {
                      const f = e.target.files?.[0]
                      e.target.value = ''
                      if (f) void importFile(f)
                    }}
                  />
                </label>
              </div>
              <p className="muted small">
                Choose the desktop app’s <b>shops.db</b> (next to shop.py) to bring over all campaigns, towns, shops and the
                transaction log, or a single shop’s <b>.json</b> export. Importing the same file twice makes copies.
              </p>
              {importMsg && <p className="small" role="status">{importMsg}</p>}
            </>
          ) : (
            <>
              <p className="muted small">Sign in to download your data or import from desktop Shopwright.</p>
              <button className="btn btn--sm" onClick={onSignIn}>
                Sign in
              </button>
            </>
          )}
        </section>
      </div>
    </Modal>
  )
}
