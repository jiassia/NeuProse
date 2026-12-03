import type { CSSProperties } from 'react'

export interface ChartTextBox {
  readonly width: number
  readonly height: number
  readonly zoom: number
}

export const AXIS_LABEL_PT = 9
export const AXIS_TITLE_PT = 10

export const CHAR_EM = 0.54

const PT_TO_PX = 4 / 3

export function chartTextUnit(
  box: ChartTextBox | undefined,
  viewBoxWidth: number,
  viewBoxHeight: number,
): number {
  if (!box || !(box.width > 0) || !(box.height > 0)) return 1
  const scale = Math.min(box.width / viewBoxWidth, box.height / viewBoxHeight)
  return round((PT_TO_PX * (box.zoom || 1)) / scale)
}

export function valueAxisLayout(
  box: ChartTextBox | undefined,
  viewBoxHeight: number,
  labelEm: number,
  pt: number,
  reservePt = 0,
): { unit: number; extra: number } {
  const base = 600
  const available = 48
  const c = labelEm * pt + reservePt
  const extraFor = (unit: number): number => Math.min(300, Math.max(0, round(c * unit - available)))
  if (!box || !(box.width > 0) || !(box.height > 0)) return { unit: 1, extra: extraFor(1) }
  const zoomedPt = PT_TO_PX * (box.zoom || 1)
  const unitH = zoomedPt / (box.height / viewBoxHeight)
  const extraH = extraFor(unitH)
  if (box.width / (base + extraH) >= box.height / viewBoxHeight) {
    return { unit: round(unitH), extra: extraH }
  }
  const a = zoomedPt / box.width
  let unit = a * base
  if (c * unit > available && a * c < 1) unit = (a * (base - available)) / (1 - a * c)
  return { unit: round(unit), extra: extraFor(unit) }
}

export interface ChartAxisText {
  readonly labelSize?: number | undefined
  readonly labelColor?: string | undefined
  readonly titleSize?: number | undefined
  readonly titleColor?: string | undefined
}

export function axisSideReservePt(
  title: string | null | undefined,
  units: string | undefined,
  titlePt: number,
  labelPt: number,
): number {
  return (title ? 1.15 * titlePt : 0) + (units ? 1.1 * labelPt : 0)
}

export function chartTextStyle(
  unit: number,
  category: ChartAxisText | undefined,
  value: ChartAxisText | undefined,
): CSSProperties {
  const style: Record<string, string | number> = { '--chart-pt': `${unit}px` }
  if (category?.labelSize) style['--chart-cat-pt'] = category.labelSize
  if (category?.labelColor) style['--chart-cat-color'] = category.labelColor
  if (value?.labelSize) style['--chart-val-pt'] = value.labelSize
  if (value?.labelColor) style['--chart-val-color'] = value.labelColor
  const titlePt = value?.titleSize ?? category?.titleSize
  if (titlePt) style['--chart-title-pt'] = titlePt
  const titleColor = value?.titleColor ?? category?.titleColor
  if (titleColor) style['--chart-title-color'] = titleColor
  return style as CSSProperties
}

export function chartAreaInk(
  fill: string | undefined,
  explicit: string | undefined,
): string | undefined {
  if (explicit) return explicit
  if (!fill) return undefined
  const luminance = relativeLuminance(fill)
  return luminance !== undefined && luminance < 0.35 ? '#F2F2F2' : undefined
}

function relativeLuminance(color: string): number | undefined {
  const hex = /^#([0-9a-f]{3}|[0-9a-f]{6})$/i.exec(color.trim())?.[1]
  if (!hex) return undefined
  const digits =
    hex.length === 3 ? [...hex].map((d) => d + d) : [hex.slice(0, 2), hex.slice(2, 4), hex.slice(4)]
  const [r, g, b] = digits.map((d) => {
    const channel = Number.parseInt(d, 16) / 255
    return channel <= 0.03928 ? channel / 12.92 : ((channel + 0.055) / 1.055) ** 2.4
  }) as [number, number, number]
  return 0.2126 * r + 0.7152 * g + 0.0722 * b
}

function round(value: number): number {
  return Number(value.toFixed(3))
}

export function bottomAxisLayout(
  wrapped: boolean,
  hasTitle: boolean,
  groupBand: boolean,
  tickFont: number,
  titleFont: number,
): { bottomY: number; viewBoxHeight: number } {
  const bottomY = groupBand ? 333 : 317
  const viewBoxHeight = groupBand ? 336 : 320
  if (!wrapped || !hasTitle) return { bottomY, viewBoxHeight }
  const secondLine = 292 + 1.1 * tickFont
  const shifted = Math.max(bottomY, round(secondLine + 0.3 * tickFont + 0.85 * titleFont))
  if (shifted <= bottomY) return { bottomY, viewBoxHeight }
  return { bottomY: shifted, viewBoxHeight: Math.ceil(shifted + 4) }
}
