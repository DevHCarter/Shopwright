// Import an item list CSV. Shopwright has no items of its own; this is how a user brings
// theirs (e.g. the Items.csv from desktop Shopwright). The list stays in this browser.

import { useState } from 'react'
import { downloadFile } from '../data/download.ts'
import { importItemList, removeItemList, type CatalogInfo } from '../data/items.ts'
import { blankTemplate, CSV_COLUMNS, REQUIRED_COLUMNS } from '../data/itemsCsv.ts'

type Msg = { kind: 'ok' | 'error'; text: string; warnings?: string[] } | null

function ImportButton({ label, onDone }: { label: string; onDone: (m: Msg) => void }) {
  const [busy, setBusy] = useState(false)
  const run = async (file: File) => {
    setBusy(true)
    onDone(null)
    try {
      const { info, warnings } = await importItemList(file)
      onDone({
        kind: 'ok',
        text: `✔ Imported ${info.items.toLocaleString()} items` + (info.descriptions ? ` (${info.descriptions.toLocaleString()} with descriptions)` : '') + '.',
        warnings,
      })
    } catch (e) {
      onDone({ kind: 'error', text: `⚠ Couldn’t import ${file.name}: ${e instanceof Error ? e.message : String(e)}` })
    } finally {
      setBusy(false)
    }
  }
  return (
    <label className={'btn btn--sm' + (busy ? ' btn--disabled' : '')}>
      {busy ? 'Reading…' : label}
      <input
        type="file"
        accept=".csv,text/csv"
        hidden
        disabled={busy}
        aria-label="Import item list CSV"
        onChange={(e) => {
          const f = e.target.files?.[0]
          e.target.value = ''
          if (f) void run(f)
        }}
      />
    </label>
  )
}

function Message({ msg }: { msg: Msg }) {
  if (!msg) return null
  return (
    <div className="small" role="status">
      <p className={msg.kind === 'error' ? 'warn' : undefined}>{msg.text}</p>
      {!!msg.warnings?.length && (
        <details>
          <summary className="muted">
            {msg.warnings.length} warning{msg.warnings.length === 1 ? '' : 's'}
          </summary>
          <ul className="item-import__warnings">
            {msg.warnings.slice(0, 200).map((w) => (
              <li key={w}>{w}</li>
            ))}
            {msg.warnings.length > 200 && <li>…and {msg.warnings.length - 200} more</li>}
          </ul>
        </details>
      )}
    </div>
  )
}

function TemplateButton() {
  return (
    <button className="btn btn--secondary btn--sm" onClick={() => downloadFile('shopwright-items-template.csv', blankTemplate(), 'text/csv')}>
      ⬇ Blank template
    </button>
  )
}

function FormatHelp() {
  return (
    <details className="small item-import__help">
      <summary className="muted">What goes in the CSV?</summary>
      <p>
        One item per row, with a header row naming the columns. Desktop Shopwright’s <b>Items.csv</b> already has this format. Columns:
      </p>
      <p className="mono">{CSV_COLUMNS.join(', ')}</p>
      <ul>
        <li>Only {REQUIRED_COLUMNS.join(' and ')} are required; any other column can be left out.</li>
        <li>Rarity: mundane, common, uncommon, rare, very rare, legendary or artifact.</li>
        <li>Value: a price such as “50 gp”. Tags are comma-separated; Pools, Staple and Semi-Staple are separated with “|”.</li>
        <li>Text and Table are optional descriptions shown in the item inspector.</li>
      </ul>
    </details>
  )
}

/** Full panel, shown where items are needed but none have been imported. */
export function ItemListWelcome() {
  const [msg, setMsg] = useState<Msg>(null)
  return (
    <div className="item-import px">
      <h2 className="item-import__title">Import your item list</h2>
      <p>
        Shopwright doesn’t come with items. Bring your own list as a CSV file. If you use desktop Shopwright, choose its{' '}
        <b>Items.csv</b>.
      </p>
      <p className="muted small">
        The list stays in this browser and is never uploaded. On another device or browser, import it there too.
      </p>
      <div className="row-gap">
        <ImportButton label="⬆ Import item list (CSV)…" onDone={setMsg} />
        <TemplateButton />
      </div>
      <Message msg={msg} />
      <FormatHelp />
    </div>
  )
}

/** Settings section: what's imported, replace or remove it. */
export function ItemListSettings({ info, loaded }: { info: CatalogInfo | null; loaded: number | null }) {
  const [msg, setMsg] = useState<Msg>(null)
  return (
    <>
      <p className="small">
        {info ? (
          <>
            <b>{info.fileName}</b> · {info.items.toLocaleString()} items · {info.descriptions.toLocaleString()} with descriptions · imported{' '}
            {new Date(info.importedAt).toLocaleDateString()}
          </>
        ) : loaded ? (
          <>Using the local development item files ({loaded.toLocaleString()} items).</>
        ) : (
          <>No item list imported.</>
        )}
      </p>
      <p className="muted small">Kept in this browser only and never uploaded. Saved shops keep their items either way.</p>
      <div className="row-gap">
        <ImportButton label={info ? '⬆ Replace item list…' : '⬆ Import item list (CSV)…'} onDone={setMsg} />
        <TemplateButton />
        {info && (
          <button
            className="btn btn--danger btn--sm"
            onClick={() =>
              void removeItemList().then(() => setMsg({ kind: 'ok', text: 'Item list removed from this browser.' }))
            }
          >
            ✖ Remove
          </button>
        )}
      </div>
      <Message msg={msg} />
      <FormatHelp />
    </>
  )
}
