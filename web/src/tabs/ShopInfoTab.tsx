// Shop Info tab (shop.py `_refresh_shop_info`): the current shop with its services, then the
// other shop types, then general world costs. Reference text from SHOP_INFO / GENERAL_INFO.

import { GENERAL_INFO, SHOP_INFO } from '../engine/index.ts'
import type { ShopState } from '../state/shop.ts'

export function ShopInfoTab({ state }: { state: ShopState }) {
  const { shopType, citySize, wealth } = state.settings
  const info = SHOP_INFO[shopType]
  const sk = state.shopkeeper
  const n = state.items.length
  const skParts = sk?.name ? [sk.name, sk.race, sk.personality, [sk.appearance, sk.quirk].filter(Boolean).join('. ')].filter(Boolean) : []

  return (
    <div className="page">
      <section className="panel px page__panel info-current" aria-label="This shop">
        <div className="info-head">
          <h2 className="panel__title">{state.name.trim() || `${shopType} Shop`}</h2>
          <div className="chips">
            {[shopType, citySize, wealth, `${n} item${n === 1 ? '' : 's'}`].map((b) => (
              <span key={b} className="chip">
                {b}
              </span>
            ))}
          </div>
        </div>
        {info?.description && <p className="italic">{info.description}</p>}
        {skParts.length > 0 && (
          <p>
            <span className="accent bold">Shopkeeper: </span>
            {skParts.join('  •  ')}
          </p>
        )}
        {info?.services.length ? (
          <>
            <h3 className="info-sub">Services Offered</h3>
            <ul className="info-list">
              {info.services.map((s) => (
                <li key={s.name}>
                  <span className="bold">• {s.name}</span>
                  <span className="accent">{s.cost}</span>
                  {s.description && <span className="muted small info-list__desc">{s.description}</span>}
                </li>
              ))}
            </ul>
          </>
        ) : null}
      </section>

      <h2 className="page__heading">Other Shops</h2>
      {Object.entries(SHOP_INFO)
        .filter(([k]) => k !== shopType)
        .map(([k, d]) => (
          <section key={k} className="panel px page__panel" aria-label={k}>
            <h3 className="info-sub">{k}</h3>
            {d.description && <p className="italic small">{d.description}</p>}
            <ul className="info-list">
              {d.services.map((s) => (
                <li key={s.name}>
                  <span className="bold">• {s.name}</span>
                  <span className="accent">{s.cost}</span>
                  {s.description && <span className="muted small info-list__desc">{s.description}</span>}
                </li>
              ))}
            </ul>
          </section>
        ))}

      <h2 className="page__heading">General World Costs</h2>
      {GENERAL_INFO.map((cat) => (
        <section key={cat.name} className="panel px page__panel" aria-label={cat.name}>
          <h3 className="info-sub">{cat.name}</h3>
          {cat.description && <p className="italic small">{cat.description}</p>}
          <table className="info-table">
            <tbody>
              {cat.rows.map((r) => (
                <tr key={r.tier}>
                  <td className="bold">{r.tier}</td>
                  <td className="muted">{r.description}</td>
                  <td className="accent info-table__cost">{r.cost}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </section>
      ))}
    </div>
  )
}
