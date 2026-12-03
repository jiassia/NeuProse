import type { TableModel } from '@neuprose/docx-engine'
import {
  clampTableColWidths,
  expandAutofitColWidths,
  legacyIndentTable,
  type RunDefaults,
} from './convert'

export type TableWidthPolicy = 'fixed' | 'dxa' | 'pct' | 'auto'

export function tableWidthPolicy(model: TableModel): TableWidthPolicy {
  if (model.fixedLayout) return 'fixed'
  if (model.widthPct) return 'pct'
  if (model.dxaWidth) return 'dxa'
  return 'auto'
}

export interface TableWidthInput {

  widthPx: number | null
  widthPct: number | null

  autoFit: 'contents' | 'window' | 'fixed' | null

  autoFitDeclared?: 'contents' | 'window' | 'fixed'
  fixedLayout: boolean
  dxaWidth: boolean
  align: 'left' | 'center' | 'right' | null
  indentTwips: number

  floatSource: boolean

  floated: boolean

  tblpCentered: boolean
  bidiVisual: boolean
}

export interface TableGeometryCtx {
  kind: 'body' | 'nested'
  surface: 'editor' | 'static'
}

export interface TableWidthCss {

  widthExpr: string | null
  styles: string[]

  centerMargin: string | null

  rightMargin: string | null
  hold: boolean
  rtlStart: boolean
  origin: 'column' | 'marginBox' | 'rightMargin'
  bleed: 'none' | 'right' | 'left' | 'both'
  log: string[]
}

export const CONTENT_W = 'var(--doc-content-w,100%)'
const PAPER_W = `calc(${CONTENT_W} + var(--doc-margin-left,var(--doc-margin-right,0px)) + var(--doc-margin-right,0px))`

export function holdsDeclaredWidthInput(input: TableWidthInput, ctx: TableGeometryCtx): boolean {
  if (ctx.kind !== 'body' || input.widthPx === null || input.widthPct) return false
  return (
    input.fixedLayout ||
    (input.dxaWidth &&
      (input.autoFit === null || (input.autoFitDeclared ?? input.autoFit) === 'fixed') &&
      !input.floatSource &&
      !input.bidiVisual)
  )
}

export function holdsDeclaredWidth(model: TableModel): boolean {
  return (
    !model.fixedLayout &&
    holdsDeclaredWidthInput(modelWidthInput(model, colSumTwips(model)), {
      kind: 'body',
      surface: 'static',
    })
  )
}

export function holdsFixedGrid(model: TableModel, paperTwips: number): boolean {
  const sum = colSumTwips(model)
  return model.fixedLayout === true && sum !== null && sum <= paperTwips * 2
}

function colSumTwips(model: TableModel): number | null {
  const sum = model.colWidthsTwips?.reduce((a, b) => a + b, 0) ?? 0
  return sum > 0 ? sum : null
}

export function rtlStartAligned(input: TableWidthInput, ctx: TableGeometryCtx): boolean {
  return (
    input.bidiVisual &&
    ctx.kind === 'body' &&
    !input.floated &&
    input.align !== 'center' &&
    input.align !== 'right'
  )
}

export function tableWidthCss(input: TableWidthInput, ctx: TableGeometryCtx): TableWidthCss {
  const styles: string[] = []
  const log: string[] = []
  const nested = ctx.kind === 'nested'
  const rtlStart = rtlStartAligned(input, ctx)
  const spillMargin = rtlStart ? 'var(--doc-margin-left,0px)' : 'var(--doc-margin-right,0px)'
  const centred = (input.align === 'center' && !input.floated) || input.tblpCentered
  let widthExpr: string | null = null
  let centerMargin: string | null = null
  let rightMargin: string | null = null
  let hold = false
  let origin: TableWidthCss['origin'] = centred
    ? 'marginBox'
    : input.align === 'right'
      ? 'rightMargin'
      : 'column'
  let bleed: TableWidthCss['bleed'] = 'none'
  if (input.autoFit === 'contents') {
    styles.push('width:auto')
    log.push('autofit contents: width auto')
  } else if (input.autoFit === 'window') {

    widthExpr = CONTENT_W
    styles.push(`width:${widthExpr}`)
    log.push('autofit window: text column')
  } else if (input.widthPct) {
    widthExpr = nested ? `${input.widthPct}%` : `calc(${CONTENT_W} * ${input.widthPct / 100})`
    styles.push(`width:${widthExpr}`)
    log.push(`pct ${input.widthPct}% of the ${nested ? 'cell' : 'text column'}`)
  } else if (input.widthPx) {
    const widthPx = input.widthPx

    hold = holdsDeclaredWidthInput(input, ctx)
    if (hold) {
      widthExpr = `${widthPx}px`
      styles.push(`width:${widthExpr}`, 'max-width:none')

      if (centred) centerMargin = `margin-left:calc((${CONTENT_W} - ${widthPx}px)/2)`
      else if (input.align === 'right' && !input.floated)
        rightMargin = `margin-left:calc(${CONTENT_W} - ${widthPx}px)`
      bleed = centred ? 'both' : input.align === 'right' ? 'left' : 'right'
      log.push(`${input.fixedLayout ? 'fixed' : 'dxa'} ${widthPx}px held, no clamp`)
    } else if (!nested && centred) {

      styles.push(`width:min(${widthPx}px,${PAPER_W})`)
      centerMargin = `margin-left:calc((${CONTENT_W} - min(${widthPx}px,${PAPER_W}))/2)`
      bleed = 'both'
      log.push(`centred ${widthPx}px, clamped to the paper`)
    } else {

      const indented =
        !input.floated &&
        input.align !== 'center' &&
        input.align !== 'right' &&
        input.indentTwips !== 0
      const indentPx = indented ? input.indentTwips / 15 : 0
      const shift = indentPx < 0 ? `+ ${(-indentPx).toFixed(1)}px` : `- ${indentPx.toFixed(1)}px`
      const base = nested ? '100%' : `calc(${CONTENT_W} + ${spillMargin})`
      const avail = indentPx
        ? nested
          ? indentPx > 0
            ? `calc(100% - ${indentPx.toFixed(1)}px)`
            : base
          : `calc(${CONTENT_W} + ${spillMargin} ${shift})`
        : base
      widthExpr = `min(${widthPx}px,${avail})`
      styles.push(`width:${widthExpr}`)
      bleed = nested ? 'none' : rtlStart ? 'left' : 'right'
      log.push(`${widthPx}px spilling ${bleed}, capped at ${nested ? 'the cell' : 'the paper'}`)
    }
  } else {
    origin = 'column'
    log.push('no absolute grid: auto width')
  }
  return { widthExpr, styles, centerMargin, rightMargin, hold, rtlStart, origin, bleed, log }
}

export function tablePositionCss(input: TableWidthInput, css: TableWidthCss): string[] {
  if (input.align === 'center' || input.tblpCentered)
    return css.centerMargin ? [css.centerMargin] : ['margin-left:auto', 'margin-right:auto']
  if (input.align === 'right') return [css.rightMargin ?? 'margin-left:auto']
  if (css.rtlStart) return rtlStartMarginCss(css.widthExpr, input.indentTwips / 15)
  if (input.indentTwips) return [`margin-left:${(input.indentTwips / 15).toFixed(1)}px`]
  return []
}

export function rtlStartMarginCss(widthExpr: string | null, indentPx: number): string[] {
  const indent = `${indentPx.toFixed(1)}px`
  if (!widthExpr) return ['margin-left:auto', `margin-right:${indent}`]
  const shift = indentPx < 0 ? `+ ${(-indentPx).toFixed(1)}px` : `- ${indent}`
  return [`margin-left:calc(${CONTENT_W} - ${widthExpr} ${shift})`]
}

export function modelWidthInput(model: TableModel, widthPx: number | null): TableWidthInput {
  return {
    widthPx,
    widthPct: model.widthPct ?? null,
    autoFit: null,
    fixedLayout: model.fixedLayout === true,
    dxaWidth: model.dxaWidth === true && !model.autoLayout,
    align: model.align ?? null,
    indentTwips: model.indentTwips ?? 0,
    floatSource: !!model.floatSide,
    floated: false,
    tblpCentered: false,
    bidiVisual: model.bidiVisual === true,
  }
}

export interface TableWidthBudgetTwips {

  avail: number

  fit: number
  paper: number
}

export interface ResolveTableWidthCtx {

  legacyIndent: boolean
  defaults?: RunDefaults
}

export interface ResolvedTableWidth {

  model: TableModel
  policy: TableWidthPolicy

  widthTwips: number | null
  colTwips: number[] | null
  widthPct: number | null
  origin: 'column' | 'marginBox' | 'rightMargin'

  x: number

  hang: number

  hold: boolean
  bleed: 'none' | 'right' | 'left' | 'both'

  overWide: boolean
  log: string[]
}

export function resolveTableWidth(
  model: TableModel,
  budget: TableWidthBudgetTwips | null,
  ctx: ResolveTableWidthCtx,
): ResolvedTableWidth {
  const log: string[] = []
  const policy = tableWidthPolicy(model)
  let t = model
  if (ctx.legacyIndent) {
    t = legacyIndentTable(t)
    if (t !== model) log.push(`legacy indent ${model.indentTwips ?? 0} -> ${t.indentTwips}`)
  }
  const hang = ctx.legacyIndent && t !== model ? (model.indentTwips ?? 0) - (t.indentTwips ?? 0) : 0
  let hold = false
  if (budget) {
    const avail =
      model.align === 'center' || model.floatPos?.xSpec === 'center' ? budget.paper : budget.avail
    const before = t.colWidthsTwips
    t = expandAutofitColWidths(
      t,
      avail,
      budget.fit,
      undefined,
      false,
      ctx.legacyIndent,
      ctx.defaults,
    )
    if (t.colWidthsTwips !== before) log.push(`${policy} autofit within ${avail}/${budget.fit}`)
    hold = holdsDeclaredWidth(t) || holdsFixedGrid(t, budget.paper)
    if (hold) log.push(`declared ${policy} width held, no paper clamp`)
    else {
      const clamped = clampTableColWidths(t, budget.paper)
      if (clamped !== t) log.push(`clamped to the paper ${budget.paper}`)
      t = clamped
    }
  }
  const colTwips = t.colWidthsTwips ?? null
  const widthTwips = colTwips ? colTwips.reduce((a, b) => a + b, 0) : null
  const declaredTwips = colSumTwips(model)
  const origin =
    t.align === 'center' || t.floatPos?.xSpec === 'center'
      ? 'marginBox'
      : t.align === 'right'
        ? 'rightMargin'
        : 'column'
  const bleed: ResolvedTableWidth['bleed'] =
    widthTwips != null &&
    budget &&
    widthTwips > budget.fit - (origin === 'column' ? (t.indentTwips ?? 0) : 0)
      ? origin === 'marginBox'
        ? 'both'
        : origin === 'rightMargin' || t.bidiVisual
          ? 'left'
          : 'right'
      : 'none'
  return {
    model: t,
    policy,
    widthTwips,
    colTwips,
    widthPct: t.widthPct ?? null,
    origin,
    x: origin === 'column' ? (t.indentTwips ?? 0) : 0,
    hang,
    hold,
    bleed,

    overWide: t.widthPct
      ? t.widthPct > 100
      : bleed !== 'none' ||
        (widthTwips !== null && declaredTwips !== null && widthTwips < declaredTwips),
    log,
  }
}
