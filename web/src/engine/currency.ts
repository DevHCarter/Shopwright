// Currency parsing/formatting, ported from shop.py. All values are in gp (1 gp = 10 sp = 100 cp).

/**
 * Python's round(): ties go to the nearest even number (round(2.5) == 2).
 * JS Math.round sends ties up, so we need this to match shop.py exactly.
 */
export function roundHalfEven(x: number): number {
  const floor = Math.floor(x)
  const diff = x - floor
  if (diff > 0.5) return floor + 1
  if (diff < 0.5) return floor
  return floor % 2 === 0 ? floor : floor + 1
}

/**
 * Python round(x, 2) — rounds the exact binary value of x, so round(2.675, 2) == 2.67
 * (2.675 is really 2.67499999…). toFixed() also uses the exact value; the two only differ on
 * exact ties, which for 2 decimals happen only when x is an odd multiple of 1/8 (0.125, 0.375…).
 * There Python rounds half to even and toFixed rounds up.
 */
function round2(x: number): number {
  const eighths = x * 8
  if (Number.isInteger(eighths) && eighths % 2 !== 0) {
    const k = Math.floor(x * 100)
    return (k % 2 === 0 ? k : k + 1) / 100
  }
  return Number(x.toFixed(2))
}

/** "1,500 gp" → 1500, "5 sp" → 0.5, "3 cp" → 0.03; null if no amount+unit is found. */
export function parseGivenCost(valueStr: string | null | undefined): number | null {
  if (!valueStr) return null
  const s = valueStr.toUpperCase().replaceAll(',', '')
  const m = /([\d.]+)\s*(GP|SP|CP)/.exec(s)
  if (!m) return null
  let amount = Number(m[1])
  if (Number.isNaN(amount)) return null // e.g. "." — Python would raise here
  if (m[2] === 'SP') amount /= 10
  else if (m[2] === 'CP') amount /= 100
  return round2(amount)
}

/**
 * gp float → display string using the fewest denominations needed.
 * 15 → "15 gp", 1.5 → "1 gp 5 sp", 0.07 → "7 cp", 1234 → "1,234 gp", 0 → "—"
 */
export function formatCurrency(gpValue: number | string | null | undefined): string {
  if (gpValue === null || gpValue === undefined || gpValue === '') return '—'
  const n = typeof gpValue === 'number' ? gpValue : Number(gpValue)
  if (!Number.isFinite(n)) return '—'
  const totalCp = roundHalfEven(n * 100)
  if (totalCp <= 0) return '—'
  const gp = Math.floor(totalCp / 100)
  const sp = Math.floor((totalCp % 100) / 10)
  const cp = totalCp % 10
  const parts: string[] = []
  if (gp) parts.push(`${gp.toLocaleString('en-US')} gp`)
  if (sp) parts.push(`${sp} sp`)
  if (cp) parts.push(`${cp} cp`)
  return parts.length ? parts.join(' ') : '—'
}

/** Apply the shop's price modifier (percent) to a book price string. Floors at 1 cp. */
export function applyPriceMod(costStr: string | null | undefined, mod: number): string {
  if (mod === 100 || !costStr || costStr === '—') return costStr || '—'
  const val = parseGivenCost(costStr)
  if (val === null) return costStr
  const modified = Math.max(0.01, (val * mod) / 100)
  return formatCurrency(modified)
}
