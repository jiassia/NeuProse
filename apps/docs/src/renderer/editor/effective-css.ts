import {
  additiveParagraphSpacing,
  autoSpacingPt,
  cssFontFamily,
  cssGridSpacingPt,
  spaceBeforeProp,
} from '../line-metrics'

export interface EffectiveParaCss {
  spaceBeforeTwips?: number | null
  spaceAfterTwips?: number | null
  spaceBeforeAuto?: boolean | null
  spaceAfterAuto?: boolean | null
  indentLeftTwips?: number | null
  indentRightTwips?: number | null
  indentFirstLineTwips?: number | null

  additiveSpacing?: boolean | null
}

export interface EffectiveParaCssOptions {

  snap?: boolean

  margins?: boolean

  length?: (twips: number) => string

  indentLeftAsPadding?: boolean

  line?: { first: boolean; last: boolean }
}

export function effectivePPrStyle(
  eff: EffectiveParaCss,
  opts: EffectiveParaCssOptions = {},
): Record<string, string> {
  const additive = eff.additiveSpacing ?? additiveParagraphSpacing()
  const pt = (v: number) => (opts.snap === false ? `${v}pt` : cssGridSpacingPt(v))
  const spacing = opts.length ?? ((twips: number) => pt(twips / 20))
  const indent = opts.length ?? ((twips: number) => `${twips / 20}pt`)
  const before = spaceBeforeProp(additive) === 'padding-top' ? 'paddingTop' : 'marginTop'
  const first = opts.line?.first ?? true
  const last = opts.line?.last ?? true
  const out: Record<string, string> = {}
  if (first) {
    if (eff.spaceBeforeAuto) out[before] = spacing(autoSpacingPt(additive) * 20)
    else if (eff.spaceBeforeTwips != null) out[before] = spacing(Number(eff.spaceBeforeTwips))
  }
  if (last) {
    if (eff.spaceAfterAuto) out.marginBottom = spacing(autoSpacingPt(additive) * 20)
    else if (eff.spaceAfterTwips != null) out.marginBottom = spacing(Number(eff.spaceAfterTwips))
  }
  if (opts.margins !== false) {

    if (eff.indentLeftTwips != null) {
      out[opts.indentLeftAsPadding ? 'paddingLeft' : 'marginInlineStart'] = indent(
        Number(eff.indentLeftTwips),
      )
    }
    if (eff.indentRightTwips != null) out.marginInlineEnd = indent(Number(eff.indentRightTwips))
  }
  if (first && eff.indentFirstLineTwips != null)
    out.textIndent = indent(Number(eff.indentFirstLineTwips))
  return out
}

export function effectivePPrCss(
  eff: EffectiveParaCss,
  opts: EffectiveParaCssOptions = {},
): string[] {
  return Object.entries(effectivePPrStyle(eff, opts)).map(([k, v]) => `${kebab(k)}:${v}`)
}

function kebab(prop: string): string {
  return prop.replace(/[A-Z]/g, (c) => `-${c.toLowerCase()}`)
}

export interface EffectiveRunCss {
  sizeHalfPoints?: number | null
  fontFamily?: string | null
  bold?: boolean | null
}

export interface EffectiveRunCssOptions {

  boldWeight?: string

  fontFamilyCss?: (font: string) => string
}

export function effectiveRPrStyle(
  eff: EffectiveRunCss,
  opts: EffectiveRunCssOptions = {},
): Record<string, string> {
  const out: Record<string, string> = {}
  if (eff.sizeHalfPoints) out.fontSize = `${Number(eff.sizeHalfPoints) / 2}pt`
  if (eff.fontFamily) out.fontFamily = (opts.fontFamilyCss ?? cssFontFamily)(eff.fontFamily)
  if (eff.bold) out.fontWeight = opts.boldWeight ?? 'bold'
  return out
}

export function effectiveRPrCss(eff: EffectiveRunCss, opts?: EffectiveRunCssOptions): string[] {
  return Object.entries(effectiveRPrStyle(eff, opts)).map(([k, v]) => `${kebab(k)}:${v}`)
}
