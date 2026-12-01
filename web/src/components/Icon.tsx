// Pixel-art icons drawn on a 16×16 grid (crisp edges, no anti-aliasing).
// Paths taken from the approved mockup.

const PATHS = {
  cloud: 'M4 6h2V4h4v2h2v2h2v4H2V8h2z',
  gear: 'M7 1h2v2h2v1h1v1h1v2h2v2h-2v2h-1v1h-1v1H9v2H7v-2H5v-1H4v-1H3V9H1V7h2V5h1V4h1V3h2zm0 5v1H6v2h1v1h2V9h1V7H9V6z',
  share: 'M9 1h6v6h-2V4.5L8 9.5 6.5 8l5-5H9zM1 3h6v2H3v8h8V9h2v6H1z',
} as const

export type IconName = keyof typeof PATHS

export function Icon({ name, size = 16 }: { name: IconName; size?: number }) {
  return (
    <svg className="icon" width={size} height={size} viewBox="0 0 16 16" aria-hidden="true">
      <path fill="currentColor" d={PATHS[name]} />
    </svg>
  )
}
