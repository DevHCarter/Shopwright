// All Shop-tab actions in one place. Holds the shop state (via the reducer), the selected
// row and the status-bar message, and calls the engine for anything random.

import { useCallback, useMemo, useReducer, useState } from 'react'
import {
  SHOP_TYPE_TO_POOL,
  applyPriceMod,
  createRng,
  generateShop,
  generateShopName,
  generateShopkeeper,
  rerollShop,
  rerollSingleItem,
  toShopItem,
  type Item,
  type ItemDb,
  type ShopType,
} from '../engine/index.ts'
import { addTransaction, newId, nowIso, putLocal, type CampaignRecord, type ShopRecord } from '../storage/db.ts'
import type { Prefs } from './prefs.ts'
import { initialShopState, shopContent, shopReducer, stateFromRecord, type ShopAction, type ShopState } from './shop.ts'

export type { Prefs } from './prefs.ts'

/** Account context the shop actions need. */
export interface ShopContext {
  signedIn: boolean
  /** The signed-in user's campaigns (the shop's campaignId points into these). */
  campaigns: CampaignRecord[]
}

export type ShopController = ReturnType<typeof useShopController>

export function useShopController(db: ItemDb | null, prefs: Prefs, ctx: ShopContext) {
  const [state, dispatch] = useReducer(shopReducer, undefined, initialShopState)
  const [selectedName, setSelectedName] = useState<string | null>(null)
  const [status, setStatus] = useState('No shop generated.')

  const { settings, items } = state
  /** The shop's campaign (null = Unsorted, or not signed in). */
  const campaign = useMemo(() => ctx.campaigns.find((c) => c.id === state.campaignId) ?? null, [ctx.campaigns, state.campaignId])
  const folderName = campaign?.name ?? 'Unsorted'
  const selected = useMemo(() => items.find((i) => i.name === selectedName) ?? null, [items, selectedName])

  const generate = useCallback(() => {
    if (!db) return
    const rng = createRng()
    const next = generateShop(db, settings, rng)
    dispatch({ type: 'setItems', items: next, newShop: true })
    // Starting over from a saved shop: the saved one keeps its name, the new one gets its own.
    if (state.savedShopId) dispatch({ type: 'setName', name: generateShopName(settings.shopType, rng) })
    setSelectedName(null)
    setStatus(`✔ Generated ${next.length} items for ${settings.shopType} (${settings.citySize} / ${settings.wealth})`)
  }, [db, settings, state.savedShopId])

  const reroll = useCallback(() => {
    if (!db) return
    const res = rerollShop(db, items, settings, createRng())
    if (!res) {
      setStatus('Generate a shop first.')
      return
    }
    dispatch({ type: 'setItems', items: res.items })
    if (selectedName && !res.items.some((i) => i.name === selectedName)) setSelectedName(null)
    setStatus(
      res.rerolled
        ? `↻ Rerolled ~${Math.round(res.pct * 100)}% of unlocked items (${res.rerolled} swapped)`
        : '↻ Nothing to reroll — every regular item is locked.',
    )
  }, [db, items, settings, selectedName])

  const rerollItem = useCallback(
    (name: string) => {
      const target = items.find((i) => i.name === name)
      if (!db || !target) return
      if (target.locked) {
        setStatus(`'${name}' is locked — unlock it to reroll.`)
        return
      }
      const res = rerollSingleItem(db, items, target, settings, createRng())
      if (!res) {
        setStatus(`No other items match the current filters to replace '${name}'.`)
        return
      }
      dispatch({ type: 'setItems', items: res.items })
      setSelectedName(res.newItem.name)
      setStatus(`↻ Rerolled '${name}' → '${res.newItem.name}'`)
    },
    [db, items, settings],
  )

  const toggleLock = useCallback(
    (name: string) => {
      const item = items.find((i) => i.name === name)
      if (!item) return
      dispatch({ type: 'toggleLock', name })
      setStatus(item.locked ? `◇ Unlocked '${name}'` : `◆ Locked '${name}'`)
    },
    [items],
  )

  const setQuantity = useCallback((name: string, qty: number) => {
    const q = Math.max(0, Math.floor(Number.isFinite(qty) ? qty : 1))
    if (q === 0) {
      dispatch({ type: 'removeItem', name })
      setSelectedName((cur) => (cur === name ? null : cur))
      setStatus(`✖ '${name}' removed (quantity set to 0)`)
    } else {
      dispatch({ type: 'updateItem', name, patch: { quantity: q } })
    }
  }, [])

  const removeItem = useCallback((name: string) => {
    dispatch({ type: 'removeItem', name })
    setSelectedName((cur) => (cur === name ? null : cur))
    setStatus(`✖ Removed '${name}' from the shop`)
  }, [])

  /** shop.py `_record_sale`: log the sale, reduce stock, remove the item at 0. */
  const markSold = useCallback(
    async (name: string, qtySold: number, priceOverride: string) => {
      const item = items.find((i) => i.name === name)
      if (!item) return
      const sold = Math.max(1, Math.min(qtySold, item.quantity))
      const remaining = item.quantity - sold
      const price = priceOverride.trim() || applyPriceMod(item.costGiven, state.priceMod)
      // The transaction log belongs to the account: signed out, the sale only changes stock.
      if (ctx.signedIn) {
        await addTransaction({
          campaignId: state.campaignId,
          shopId: state.savedShopId,
          shopName: state.name.trim() || `${settings.shopType} Shop`,
          itemName: item.name,
          rarity: item.rarity,
          quantity: sold,
          price,
          sessionNumber: campaign?.sessionNumber ?? null,
          action: 'sold',
        })
      }
      const logNote = ctx.signedIn ? '' : ' (sign in to keep a transaction log)'
      if (remaining <= 0) {
        dispatch({ type: 'removeItem', name })
        setSelectedName((cur) => (cur === name ? null : cur))
        setStatus(`💰 Sold ${sold}× '${name}' — removed from inventory.${logNote}`)
      } else {
        dispatch({ type: 'updateItem', name, patch: { quantity: remaining } })
        setStatus(`💰 Sold ${sold}× '${name}' — ${remaining} remaining.${logNote}`)
      }
    },
    [items, state.priceMod, state.savedShopId, state.name, state.campaignId, settings.shopType, ctx.signedIn, campaign],
  )

  /** Add Item dialog. Returns false if an item with that name is already in the shop. */
  const addItem = useCallback(
    (raw: Item): boolean => {
      if (items.some((i) => i.name === raw.name)) return false
      const item = toShopItem(raw, settings.citySize, createRng(), SHOP_TYPE_TO_POOL[settings.shopType])
      dispatch({ type: 'addItem', item })
      setSelectedName(item.name)
      setStatus(`＋ Added '${raw.name}' to shop (${items.length + 1} items total)`)
      return true
    },
    [items, settings.citySize, settings.shopType],
  )

  /** Empty the shop. A saved shop stays saved; this starts a new, empty working shop. */
  const clear = useCallback(() => {
    dispatch({ type: 'setItems', items: [], newShop: true })
    setSelectedName(null)
    setStatus(state.savedShopId ? `Shop cleared. '${state.name.trim() || 'The saved shop'}' is still in Campaigns & Saves.` : 'Shop cleared.')
  }, [state.savedShopId, state.name])

  const rerollName = useCallback(() => {
    dispatch({ type: 'setName', name: generateShopName(settings.shopType, createRng()) })
  }, [settings.shopType])

  const setShopType = useCallback(
    (shopType: ShopType) => {
      dispatch({ type: 'setSettings', patch: { shopType } })
      if (prefs.autoNameOnTypeChange) dispatch({ type: 'setName', name: generateShopName(shopType, createRng()) })
    },
    [prefs.autoNameOnTypeChange],
  )

  /** Save the working shop to the account (signed in only). From then on it autosaves. */
  const save = useCallback(async (): Promise<ShopRecord> => {
    const ts = nowIso()
    const record: ShopRecord = {
      ...shopContent(state),
      name: state.name.trim() || `${settings.shopType} Shop`,
      id: newId(),
      createdAt: ts,
      updatedAt: ts,
      deletedAt: null,
    }
    // Name an unnamed shop before the write, so a name typed while it runs isn't replaced.
    if (!state.name.trim()) dispatch({ type: 'setName', name: record.name })
    await putLocal('shops', record)
    dispatch({ type: 'markSaved', shopId: record.id, savedAt: ts })
    setStatus(`✔ Saved '${record.name}' to ${folderName}. Changes now save automatically.`)
    return record
  }, [state, settings.shopType, folderName])

  /** Open a saved shop (Campaigns & Saves). */
  const openShop = useCallback((r: ShopRecord) => {
    dispatch({ type: 'restore', state: stateFromRecord(r) })
    setSelectedName(null)
    setStatus(`Opened '${r.name || 'Unnamed Shop'}' (${r.items.length} items)`)
  }, [])

  /** Sell Item tab (shop.py `_log_player_sale`): a player sold an item to the shop. */
  const logPlayerSale = useCallback(
    async (item: Item, qty: number, price: string): Promise<boolean> => {
      if (!ctx.signedIn) return false
      await addTransaction({
        campaignId: state.campaignId,
        shopId: state.savedShopId,
        shopName: state.name.trim() || `${settings.shopType} Shop`,
        itemName: item.name,
        rarity: item.rarity,
        quantity: Math.max(1, Math.floor(qty) || 1),
        price,
        sessionNumber: campaign?.sessionNumber ?? null,
        action: 'player_sold',
      })
      setStatus(`📋 Logged: Player sold ${qty}× '${item.name}' for ${price}`)
      return true
    },
    [ctx.signedIn, state.campaignId, state.savedShopId, state.name, settings.shopType, campaign],
  )

  /** shop.py `_generate_shopkeeper`: random NPC (custom race list); quirk goes after the appearance. */
  const generateKeeper = useCallback(() => {
    const sk = generateShopkeeper(createRng(), prefs.shopkeeperRaces)
    dispatch({ type: 'setShopkeeper', shopkeeper: { ...sk, appearance: `${sk.appearance}. ${sk.quirk}`, quirk: '' } })
    setStatus(`✦ Shopkeeper: ${sk.name} (${sk.race})`)
  }, [prefs.shopkeeperRaces])

  const restore = useCallback((s: ShopState) => {
    dispatch({ type: 'restore', state: s })
    setSelectedName(null)
    setStatus(`Restored: '${s.name || 'Unnamed Shop'}' (${s.items.length} items)`)
  }, [])

  return {
    state,
    campaign,
    folderName,
    dispatch: dispatch as (a: ShopAction) => void,
    selected,
    selectedName,
    select: setSelectedName,
    status,
    setStatus,
    generate,
    reroll,
    rerollItem,
    toggleLock,
    setQuantity,
    removeItem,
    markSold,
    addItem,
    clear,
    rerollName,
    setShopType,
    save,
    openShop,
    generateKeeper,
    logPlayerSale,
    restore,
  }
}
