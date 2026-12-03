export type BorderLine = { style: string; szEighths?: number } | undefined | null

const THIN_PT = 0.75

const COMPOUND_PT: Record<string, (w: number) => number> = {
  double: (w) => 3 * w,
  triple: (w) => 5 * w,
  thinThickSmallGap: (w) => w + 2 * THIN_PT,
  thickThinSmallGap: (w) => w + 2 * THIN_PT,
  thinThickThinSmallGap: (w) => w + 4 * THIN_PT,
  thinThickMediumGap: (w) => 2 * w,
  thickThinMediumGap: (w) => 2 * w,
  thinThickThinMediumGap: (w) => 3 * w,
  thinThickLargeGap: (w) => w + 3 * THIN_PT,
  thickThinLargeGap: (w) => w + 3 * THIN_PT,
  thinThickThinLargeGap: (w) => 2 * w + 4 * THIN_PT,
}

const DASHED = new Set(['dashed', 'dashSmallGap', 'dotDash', 'dotDotDash', 'dashDotStroked'])

export function isDrawnBorder(b: BorderLine): b is { style: string; szEighths?: number } {
  return !!b && b.style !== 'none' && b.style !== 'nil'
}

export function borderTotalPt(b: BorderLine): number {
  if (!isDrawnBorder(b)) return 0
  const w = (b.szEighths ?? 4) / 8
  return COMPOUND_PT[b.style]?.(w) ?? w
}

export function borderTruePx(b: BorderLine): number {
  return (borderTotalPt(b) / 72) * 96
}

export function borderDrawnPx(b: BorderLine): number {
  return isDrawnBorder(b) ? Math.max(1, Math.round(borderTruePx(b))) : 0
}

export function collapsedEdgePx(own: BorderLine, neighbour: BorderLine): number | undefined {
  if (isDrawnBorder(own)) return borderDrawnPx(own)
  if (isDrawnBorder(neighbour)) return borderDrawnPx(neighbour)
  return own ? 0 : undefined
}

export function cellPadPx(twips: number): string {
  return `${Math.round((twips / 15) * 1000) / 1000}px`
}

export function borderCssStyle(style: string): string {
  if (style === 'dotted') return 'dotted'
  if (DASHED.has(style)) return 'dashed'
  return style in COMPOUND_PT ? 'double' : 'solid'
}

export function cellDiagonalCss(
  b: { style: string; szEighths?: number; color?: string } | undefined | null,
  which: 'tl2br' | 'tr2bl',
): string | null {
  if (!isDrawnBorder(b)) return null
  const half = borderDrawnPx(b) / 2
  const color = b.color && b.color !== 'auto' ? `#${b.color}` : '#000'
  const dir = which === 'tl2br' ? 'to top right' : 'to bottom right'
  const stops = [
    `transparent calc(50% - ${half}px)`,
    `${color} calc(50% - ${half}px)`,
    `${color} calc(50% + ${half}px)`,
    `transparent calc(50% + ${half}px)`,
  ]
  return `linear-gradient(${dir},${stops.join(',')})`
}
