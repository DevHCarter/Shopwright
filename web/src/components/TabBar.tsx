export const TABS = [
  'Shop',
  'Sell Item',
  'Campaigns & Saves',
  'Item Gallery',
  'Shopkeeper',
  'Shop Info',
  'Transaction Log',
] as const

export type TabName = (typeof TABS)[number]

interface TabBarProps {
  active: TabName
  onSelect: (tab: TabName) => void
  /** Tabs switched off in App Settings */
  hidden?: readonly string[]
}

export function TabBar({ active, onSelect, hidden = [] }: TabBarProps) {
  return (
    <nav className="tabbar" role="tablist" aria-label="Sections">
      {TABS.filter((t) => !hidden.includes(t)).map((tab) => (
        <button
          key={tab}
          role="tab"
          aria-selected={tab === active}
          className="tabbar__tab"
          onClick={() => onSelect(tab)}
        >
          {tab === active ? '▶ ' : ''}
          {tab}
        </button>
      ))}
    </nav>
  )
}
