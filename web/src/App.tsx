import { useEffect, useState } from 'react'
import { TabBar, type TabName } from './components/TabBar'
import { TopBar } from './components/TopBar'
import { loadItems } from './data/items'
import { ShopTab } from './tabs/ShopTab'

export default function App() {
  const [tab, setTab] = useState<TabName>('Shop')
  const [shopName, setShopName] = useState('')
  const [session, setSession] = useState('1')
  const [itemCount, setItemCount] = useState<number | null>(null)
  const [loadError, setLoadError] = useState<string | null>(null)

  useEffect(() => {
    loadItems()
      .then((items) => setItemCount(items.length))
      .catch((err: unknown) => setLoadError(err instanceof Error ? err.message : String(err)))
  }, [])

  return (
    <div className="app">
      <TopBar
        shopName={shopName}
        onShopNameChange={setShopName}
        session={session}
        onSessionChange={setSession}
      />
      <TabBar active={tab} onSelect={setTab} />
      {tab === 'Shop' ? (
        <ShopTab itemCount={itemCount} loadError={loadError} />
      ) : (
        <div className="placeholder">
          <div className="panel px placeholder__box">
            <h2 className="panel__title">{tab}</h2>
            <p className="muted italic">This tab arrives in Phase 4.</p>
          </div>
        </div>
      )}
    </div>
  )
}
