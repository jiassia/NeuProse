import type { ParaBorderLine, ParaBorderSides } from '@neuprose/docx-engine'

export interface ParaBorderAttrs {
  borders?: string | null

  borderLines?: string | null

  borderPad?: string | null

  borderReset?: string | null
  shadingFill?: string | null

  shadingDisplay?: string | null

  shadingClear?: boolean | null
  styleId?: string | null

  break?: true
}

export interface StyleBorderInfo {
  borderSides?: ParaBorderSides
  shadingFill?: string
}

export type StyleBorderLookup = (styleId: string | null) => StyleBorderInfo | undefined

const SIDES = ['t', 'b', 'l', 'r'] as const
type Side = (typeof SIDES)[number]

function parseJson<T>(raw: string | null | undefined): T | undefined {
  if (!raw) return undefined
  try {
    return JSON.parse(raw) as T
  } catch {
    return undefined
  }
}

function lineKey(line: ParaBorderLine | null | undefined): string {
  if (!line) return ''
  if (line.none) return line.spacePt ? `pad/${line.spacePt}` : ''
  return `${line.color ?? ''}/${line.szPt ?? ''}/${line.spacePt ?? ''}`
}

export function borderGroupKey(a: ParaBorderAttrs, lookup?: StyleBorderLookup): string {
  if (a.break) return ''
  const style = lookup?.(a.styleId ?? null)
  const lines = parseJson<Partial<Record<Side, ParaBorderLine>>>(a.borderLines)
  const pad = parseJson<Partial<Record<Side, number>>>(a.borderPad)
  const drawn = typeof a.borders === 'string' ? a.borders : ''
  const reset = typeof a.borderReset === 'string' ? a.borderReset : ''
  let sides = ''
  for (const side of SIDES) {
    let key: string
    if (drawn.includes(side)) key = lineKey(lines?.[side] ?? {})
    else if (pad?.[side]) key = `pad/${pad[side]}`
    else if (reset.includes(side)) key = ''
    else key = lineKey(style?.borderSides?.[side])
    sides += `${side}:${key}|`
  }
  if (!sides.replace(/[tblr]:\|/g, '')) return ''
  const fill =
    a.shadingDisplay ??
    a.shadingFill ??
    (a.shadingClear
      ? null
      : style?.shadingFill && style.shadingFill !== 'auto'
        ? style.shadingFill
        : null)
  return `${sides}fill:${fill ?? ''}`
}

export function affectsBorderGroup(a: ParaBorderAttrs, lookup?: StyleBorderLookup): boolean {
  return !!(
    a.borders ||
    a.borderLines ||
    a.borderPad ||
    a.borderReset ||
    a.shadingFill ||
    a.shadingDisplay ||
    a.shadingClear ||
    borderGroupKey(a, lookup)
  )
}

export function sameBorderGroup(
  a: ParaBorderAttrs,
  b: ParaBorderAttrs,
  lookup?: StyleBorderLookup,
): boolean {
  const ka = borderGroupKey(a, lookup)
  return ka !== '' && ka === borderGroupKey(b, lookup)
}

export function borderMergeFlags(
  paras: ParaBorderAttrs[],
  lookup?: StyleBorderLookup,
): Array<{ suppressTop: boolean; suppressBottom: boolean }> {
  const keys = paras.map((p) => borderGroupKey(p, lookup))
  const same = (i: number, j: number) => keys[i] !== '' && keys[i] === keys[j]
  return paras.map((_, i) => ({
    suppressTop: i > 0 && same(i - 1, i),
    suppressBottom: i < paras.length - 1 && same(i, i + 1),
  }))
}
