import type { CSSProperties } from 'react'

const PT_TO_PX = 4 / 3

export function shapeZoomedPx(frameWidth: number | undefined): string {
  return frameWidth && frameWidth > 0 ? `calc(100cqw / ${frameWidth})` : '1px'
}

export function shapeTextScaleStyle(frameWidth: number | undefined): CSSProperties {
  return { '--shape-px': shapeZoomedPx(frameWidth) } as CSSProperties
}

export function shapePtLength(pt: number): string {
  return `calc(var(--shape-px, 1px) * ${Number((pt * PT_TO_PX).toFixed(3))})`
}

export const shapeRunFontSize = shapePtLength

export function shapeTextOverflowClass(
  vertOverflow: string | undefined,
  horzOverflow: string | undefined,
): string {
  const clips = (value: string | undefined) => value === 'clip' || value === 'ellipsis'
  return clips(vertOverflow) || clips(horzOverflow) ? ' shape-text-clip' : ''
}
