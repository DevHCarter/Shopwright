import { useMemo, useState } from 'react'
import { AddItemDialog } from '../components/AddItemDialog.tsx'
import { ContextMenu } from '../components/ContextMenu.tsx'
import { ConfirmDialog, MarkSoldDialog } from '../components/Dialogs.tsx'
import { Icon } from '../components/Icon.tsx'
import { Inspector } from '../components/Inspector.tsx'
import { ItemListWelcome } from '../components/ItemListImport.tsx'
import { ItemTable } from '../components/ItemTable.tsx'
import { StockSettings } from '../components/StockSettings.tsx'
import type { ItemDb } from '../engine/index.ts'
import { filterItems, sortItems, type SortColumn, type SortState } from '../state/shop.ts'
import type { Prefs } from '../state/prefs.ts'
import type { ShopController } from '../state/useShopController.ts'

interface ShopTabProps {
  ctl: ShopController
  db: ItemDb | null
  /** No item list imported: generating isn't possible until one is. */
  noItemList: boolean
  prefs: Prefs
  /** Generate, asking to save the current shop first if it isn't saved. */
  onGenerate: () => void
  onSave: () => void
  /** Note in the Mark as Sold dialog about where the sale is recorded. */
  soldLogNote: string
}

export function ShopTab({ ctl, db, noItemList, prefs, onGenerate, onSave, soldLogNote }: ShopTabProps) {
  const { state } = ctl
  const { settings, items } = state
  const [sort, setSort] = useState<SortState>({ column: 'rarity', ascending: true })
  const [query, setQuery] = useState('')
  const [menu, setMenu] = useState<{ name: string; x: number; y: number } | null>(null)
  const [addOpen, setAddOpen] = useState(false)
  const [confirmClear, setConfirmClear] = useState(false)
  const [soldName, setSoldName] = useState<string | null>(null)

  const visible = useMemo(() => sortItems(filterItems(items, query), sort), [items, query, sort])
  const inShop = useMemo(() => new Set(items.map((i) => i.name)), [items])
  const lockedCount = items.filter((i) => i.locked).length
  const soldItem = items.find((i) => i.name === soldName) ?? null
  const menuItem = menu ? items.find((i) => i.name === menu.name) : undefined

  const onSort = (column: SortColumn) =>
    setSort((s) => (s.column === column ? { column, ascending: !s.ascending } : { column, ascending: true }))

  const needsList = noItemList ? 'Import an item list to generate shops (⚙ App Settings → Item List).' : undefined
  const emptyMessage = !db && !noItemList
    ? 'Loading item database…'
    : items.length === 0
        ? 'No items yet. Choose settings and press Generate.'
        : 'No items match the search.'

  return (
    <div className="shop-layout">
      <StockSettings ctl={ctl} />

      <main className="inventory">
        <div className="actionbar">
          <button className="btn" disabled={!db} onClick={onGenerate} title={needsList ?? 'Generate a new shop inventory'}>
            ⚡ Generate Shop
          </button>
          <button className="btn" disabled={!db || !items.length} onClick={ctl.reroll} title={needsList ?? 'Replace 10–30% of unlocked items'}>
            ↻ Reroll (10–30%)
          </button>
          <button className="btn" disabled={!db} onClick={() => setAddOpen(true)} title={needsList ?? 'Add any item from the database'}>
            ＋ Add Item
          </button>
          <button className="btn btn--danger" disabled={!items.length} onClick={() => setConfirmClear(true)}>
            ✖ Clear
          </button>
          <div className="actionbar__divider" />
          <div className="actionbar__group">
            <label htmlFor="price-mod">Price Adjust</label>
            <input
              id="price-mod"
              type="range"
              min={50}
              max={125}
              value={state.priceMod}
              onChange={(e) => ctl.dispatch({ type: 'setPriceMod', value: Number(e.target.value) })}
            />
            <button
              className={'price-mod-label ' + (state.priceMod === 100 ? 'accent' : 'warn')}
              title="Click to reset to 100%"
              onClick={() => ctl.dispatch({ type: 'setPriceMod', value: 100 })}
            >
              {state.priceMod}%
            </button>
          </div>
          <div className="actionbar__spacer" />
          {state.savedShopId ? (
            <button className="btn btn--secondary" disabled title="This shop is saved; changes save automatically">
              ✔ Saved
            </button>
          ) : (
            <button className="btn btn--secondary" disabled={!items.length} onClick={onSave} title="Save this shop to your account">
              💾 Save
            </button>
          )}
          <button className="btn btn--secondary" disabled title="Player share links arrive in Phase 7">
            <Icon name="share" size={14} /> Share with players
          </button>
        </div>

        <div className="table-tools">
          <input
            className="field table-tools__search"
            type="search"
            placeholder="Filter by name, rarity or type…"
            aria-label="Filter items"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
          />
        </div>

        {noItemList && !items.length ? (
          <ItemListWelcome />
        ) : (
        <ItemTable
          items={visible}
          sort={sort}
          onSort={onSort}
          selectedName={ctl.selectedName}
          onSelect={ctl.select}
          onToggleLock={ctl.toggleLock}
          onContextMenu={(name, x, y) => setMenu({ name, x, y })}
          priceMod={state.priceMod}
          showStapleIndicators={prefs.showStapleIndicators}
          showQuantity={prefs.showQuantityColumn}
          showMarket={prefs.showMarketColumn}
          emptyMessage={emptyMessage}
        />
        )}

        <div className="statusbar">
          <span className="statusbar__msg">{ctl.status}</span>
          <span>
            {items.length} item{items.length === 1 ? '' : 's'} · {lockedCount} locked · {settings.shopType} · {settings.citySize} · {settings.wealth}
            {query && ` · showing ${visible.length}`}
          </span>
        </div>
        <div className="legend muted italic small">
          ✦ staple · ✧ semi-staple · ◆ locked — double-click to lock · right-click for more · ↑↓ to move
        </div>
      </main>

      <Inspector
        item={ctl.selected}
        priceMod={state.priceMod}
        onSetQuantity={ctl.setQuantity}
        onToggleLock={ctl.toggleLock}
        onReroll={ctl.rerollItem}
        onMarkSold={setSoldName}
      />

      {menu && menuItem && (
        <ContextMenu
          x={menu.x}
          y={menu.y}
          onClose={() => setMenu(null)}
          entries={[
            { label: '↻  Reroll this item', onSelect: () => ctl.rerollItem(menu.name), disabled: menuItem.locked },
            { label: menuItem.locked ? '◇  Unlock' : '◆  Lock', onSelect: () => ctl.toggleLock(menu.name) },
            'separator',
            { label: '💰  Mark as sold…', onSelect: () => setSoldName(menu.name) },
            { label: '✖  Remove from shop', onSelect: () => ctl.removeItem(menu.name), danger: true },
          ]}
        />
      )}

      {db && (
        <AddItemDialog open={addOpen} onClose={() => setAddOpen(false)} allItems={db.all} inShop={inShop} onAdd={ctl.addItem} />
      )}
      <ConfirmDialog
        open={confirmClear}
        title="Clear Shop"
        message={`Clear all ${items.length} items, including locked ones?`}
        confirmLabel="✖ Clear"
        danger
        onConfirm={ctl.clear}
        onClose={() => setConfirmClear(false)}
      />
      <MarkSoldDialog
        item={soldItem}
        priceMod={state.priceMod}
        logNote={soldLogNote}
        onConfirm={(qty, price) => soldName && ctl.markSold(soldName, qty, price)}
        onClose={() => setSoldName(null)}
      />
    </div>
  )
}
