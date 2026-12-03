export function paraBorderCss(line?: { color?: string; szPt?: number }): string {
  const widthPx = line?.szPt ? Math.max(1, Math.round((line.szPt * 96) / 72)) : 1
  return `${widthPx}px solid #${line?.color ?? '444'}`
}

export type ParaBorderPadding = Partial<
  Record<'paddingTop' | 'paddingRight' | 'paddingBottom' | 'paddingLeft', string>
>

export type ParaBorderSideLines = Partial<
  Record<
    't' | 'b' | 'l' | 'r',
    { color?: string; szPt?: number; spacePt?: number; none?: true } | null
  >
>

export function paraBorderLinesWithPad(
  lines?: ParaBorderSideLines | null,
  pad?: Partial<Record<'t' | 'b' | 'l' | 'r', number>> | null,
): ParaBorderSideLines {
  const out: ParaBorderSideLines = { ...lines }
  for (const ch of ['t', 'b', 'l', 'r'] as const) {
    if (pad?.[ch]) out[ch] = { none: true, spacePt: pad[ch] }
  }
  return out
}

export function paraBorderPadding(drawn: string, lines?: ParaBorderSideLines): ParaBorderPadding {
  const out: ParaBorderPadding = {}
  const v = (ch: 't' | 'b') => {
    const space = lines?.[ch]?.spacePt
    return space ? `${space}pt` : '0'
  }
  const padded = (ch: 't' | 'b') => drawn.includes(ch) || lines?.[ch]?.none === true
  if (padded('t')) out.paddingTop = v('t')
  if (padded('b')) out.paddingBottom = v('b')
  return out
}

export const PARA_BORDER_SHADOW =
  'calc(-1 * var(--pbdr-l, 0pt)) 0 0 var(--pbdr-fill), var(--pbdr-r, 0pt) 0 0 var(--pbdr-fill)'

export function paraBorderShadowDecls(lines?: ParaBorderSideLines): string[] {
  const out: string[] = []
  for (const ch of ['l', 'r'] as const) {
    const line = lines?.[ch]
    if (line?.none && line.spacePt) out.push(`--pbdr-${ch}:${line.spacePt}pt`)
  }
  if (out.length > 0) out.push(`box-shadow:${PARA_BORDER_SHADOW}`)
  return out
}

const PADDING_PROP = {
  paddingTop: 'padding-top',
  paddingRight: 'padding-right',
  paddingBottom: 'padding-bottom',
  paddingLeft: 'padding-left',
} as const

export function paraBorderPaddingDecls(padding: ParaBorderPadding): string[] {
  return (Object.keys(PADDING_PROP) as Array<keyof typeof PADDING_PROP>)
    .filter((k) => padding[k] !== undefined)
    .map((k) => `${PADDING_PROP[k]}:${padding[k]}`)
}
