export type RulerUnit = 'in' | 'cm'

export const PX_PER_UNIT: Record<RulerUnit, number> = { in: 96, cm: 96 / 2.54 }

export type RulerTick = {

  pos: number

  label: string | null
}

const LABEL_STEPS = [1, 2, 5, 10, 20, 50, 100]

export function computeRulerTicks({
  rulerLen,
  origin,
  slideLen,
  zoom,
  unit,
  minLabelPx = 28,
}: {

  rulerLen: number

  origin: number

  slideLen: number
  zoom: number
  unit: RulerUnit

  minLabelPx?: number
}): RulerTick[] {
  const unitPx = PX_PER_UNIT[unit] * zoom
  if (!(unitPx > 0) || !(rulerLen > 0)) return []
  const step = LABEL_STEPS.find((s) => s * unitPx >= minLabelPx) ?? LABEL_STEPS.at(-1)!
  const half = step / 2
  const center = origin + (slideLen / 2) * zoom

  const vFrom = Math.ceil((0 - center) / unitPx / half) * half
  const vTo = (rulerLen - center) / unitPx
  const ticks: RulerTick[] = []

  for (let n = Math.round(vFrom / half); n * half <= vTo; n++) {
    const v = n * half
    const pos = center + v * unitPx
    if (pos < 0 || pos > rulerLen) continue
    const isLabel = n % 2 === 0
    ticks.push({ pos, label: isLabel ? String(Math.abs(v)) : null })
  }
  return ticks
}

export function formatRulerValue(frac: number, slideLen: number, unit: RulerUnit): string {
  const v = Math.abs((frac - 0.5) * slideLen) / PX_PER_UNIT[unit]
  const txt = v.toFixed(2).replace(/\.?0+$/, '') || '0'
  return `${txt} ${unit}`
}
