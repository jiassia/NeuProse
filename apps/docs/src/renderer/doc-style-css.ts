import {
  paraCsFormat,
  readSections,
  styleRunFormat,
  tocLevelOf,
  type ParaBorderSides,
  type ParsedDocFull,
  type StyleDisplay,
  type StyleInfo,
  type ThemeColors,
  type ThemeFonts,
} from '@neuprose/docx-engine'
import {
  cjkDeclaredLineFactor,
  cssAutoLineMult,
  fontChainMetricsPct,
  cssDualFontFamily,
  cssEaOnlyFontFamily,
  cssFontFamily,
  docLatinChainCss,
  cssGridLineBase,
  cssGridLineExpr,
  cssGridObjectPadExpr,
  cssGridLineMaxExpr,
  cssGridSpacingPt,
  cssExactLineCap,
  cssLeadTop,
  cssLineHeight,
  fontBoxCss,
  autoSpacingPt,
  spaceBeforeProp,
  isBundledFont,
  isCjkFontName,
  isEaLayoutFace,
  isKoreanLayoutFace,
  wordMetricAliasFace,
  isFontAvailable,
  krLineFactor,
  latinLineFactor,
  lineHeightFactor,
  textHasCjk,
  isKoreanFontName,
  wordKerns,
  wordSlotFaces,
} from './line-metrics'
import {
  documentTextContext,
  eaFaceForAutospace,
  eaFaceForCjkFactor,
  eaFaceForGridStrut,
  eaFaceForKrFactor,
} from './text-layout/document-context'
import { sectionGridPitchPt } from './pagination'
import { DARK_PAPER_HEX, DK_SIDE, darkPageBorderCss, darkPageColor } from './editor/dark-page'
import { fillInk } from './editor/shading-ink'
import { textOutlineDecl } from './editor/text-outline'
import { textAlignDecl } from './editor/text-effects'
import {
  paraBorderCss,
  paraBorderPadding,
  paraBorderPaddingDecls,
  paraBorderShadowDecls,
} from './editor/hf-dom'

const LIST_LINES = '.doc-li, .doc-li-stray'

const DARK_TWIN_SUBJECT = ':where(:not(.doc-textbox-filled *))'

const AUTO_INK: Record<'light' | 'dark', { paper: string; dark: string }> = {
  light: {
    paper: '--docs-paper-ink:#fff;color:var(--docs-paper-ink)',
    dark: `--docs-paper-ink:${DARK_PAPER_HEX}`,
  },
  dark: {
    paper: '--docs-paper-ink:#000;color:var(--docs-paper-ink)',
    dark: '--docs-paper-ink:#ffffff',
  },
}
const ownFill = (cellSel: string): string =>
  cellSel
    .split(',')
    .map((s) => `${s.trim()}:not([data-ink])`)
    .join(', ')
const underDarkInk = (sel: string): string =>
  sel
    .split(',')
    .map((s) =>
      s
        .trim()
        .replace(
          /^\.doc-page table\[/,
          ".doc-page :is([data-ink='light'] table, table[data-ink='light'])[",
        ),
    )
    .join(', ')
const insideCells = (sel: string): string =>
  sel
    .split(',')
    .map((s) => `${s.trim()} [data-ink='dark']`)
    .join(', ')

const DOC_FIRST_BLOCK = ':nth-child(1 of :not(.page-float-host))'

const docFirstBlockSel = (qualifier: string, nested = qualifier): string =>
  `.doc-page > ${qualifier}${DOC_FIRST_BLOCK}, ` +
  `.doc-page > .doc-protected${DOC_FIRST_BLOCK} > :is(.doc-anchor-line, .doc-textbox-stray)${nested}`

const CELL_BLOCK = '.doc-table :is(td, th, .cell-clip, .cell-vert) > '
const CELL_FIRST = ':nth-child(1 of :not(.doc-cell-boxes))'
const CELL_LAST = ':nth-last-child(1 of :not(.doc-cell-boxes))'

export function docThemeCss(
  fonts: ThemeFonts | null | undefined,
  colors: ThemeColors | null | undefined,
  bodyFontDeclared = false,
): string {
  const rules: string[] = []
  if (fonts?.minor && !bodyFontDeclared) {

    rules.push(`.doc-page, .pv-page { font-family:${cssFontFamily(fonts.minor)} }`)

    rules.push(
      `.page-wrap, .doc-page, .pv-page { --doc-latin-chain:${docLatinChainCss(fonts.minor)} }`,
    )
  }

  if (colors?.accent1) {

    rules.push(`.doc-page { --theme-accent:#${colors.accent1} }`)
  }
  return rules.join('\n')
}

export function docHasCjk(parsed: ParsedDocFull): boolean {
  return parsed.blocks.some((b) => !b.hidden && (b.runs ?? []).some((r) => textHasCjk(r.text)))
}

export function docLineFactor(parsed: ParsedDocFull, hasCjk: boolean): number {
  return hasCjk ? docCjkFactor(parsed) : lineHeightFactor(docBodyFont(parsed) ?? 'Calibri')
}

export function docBodyEaFont(parsed: ParsedDocFull): string | undefined {
  return documentTextContext(parsed).bodyEa ?? undefined
}

function styleDeclaresEaFace(d: { font?: string; fontAscii?: string }): boolean {
  return !!d.font && (d.font !== d.fontAscii || isEaLayoutFace(d.font))
}

export function docCjkFactor(parsed: ParsedDocFull): number {

  const factor = (f: string) => cjkDeclaredLineFactor(f) ?? lineHeightFactor(f)
  return factor(eaFaceForCjkFactor(documentTextContext(parsed)))
}

const NOTO_HAN_SUPERFAMILY_RE = /^(?:noto (?:sans|serif) cjk|source han (?:sans|serif))\b/
export function docAutospaceOff(parsed: ParsedDocFull): boolean {

  const ctx = documentTextContext(parsed)
  if (ctx.eastAsianLang) return true

  const declared = eaFaceForAutospace(ctx)
  if (!declared || !NOTO_HAN_SUPERFAMILY_RE.test(declared.toLowerCase())) return false
  return isBundledFont(declared) || !isFontAvailable(declared)
}

let blankSrcCache: string | null = null
function blankFontFaceSrc(): string | null {
  if (blankSrcCache != null) return blankSrcCache
  try {
    for (const sheet of Array.from(document.styleSheets)) {
      let cssRules: CSSRuleList
      try {
        cssRules = sheet.cssRules
      } catch {
        continue
      }
      for (const rule of Array.from(cssRules)) {
        const ff = rule as CSSFontFaceRule
        if (
          rule.type === CSSRule.FONT_FACE_RULE &&
          ff.style.getPropertyValue('font-family').includes('Neuprose PUA Blank')
        ) {
          blankSrcCache = ff.style.getPropertyValue('src') || null
        }
      }
    }
  } catch {
    blankSrcCache = null
  }
  if (blankSrcCache == null) {

    try {
      for (const el of Array.from(document.querySelectorAll('style'))) {
        const m = /@font-face\s*{[^}]*Neuprose PUA Blank[^}]*?src:\s*([^;}]+)/.exec(
          el.textContent ?? '',
        )
        if (m) blankSrcCache = m[1].trim()
      }
    } catch {
      blankSrcCache = null
    }
  }
  return blankSrcCache
}

export function defaultParaDisplay(parsed: ParsedDocFull): StyleDisplay | undefined {
  for (const info of parsed.styles.values()) {
    if (info.isDefault && info.type === 'paragraph' && info.display) return info.display
  }
  return undefined
}

export function docBodyFont(parsed: ParsedDocFull): string | undefined {
  const normal = defaultParaDisplay(parsed)
  return normal?.fontAscii ?? parsed.docDefaults?.asciiFont ?? normal?.font
}

function isHyperlinkStyle(info: StyleInfo): boolean {
  return info.styleId === 'Hyperlink' || /^hyperlink$/i.test(info.name)
}

function listGroupSelectors(parsed: ParsedDocFull): string[] {
  const groups = new Map<string, string[]>()
  for (const [numId, def] of parsed.numbering ?? []) {
    const g = groups.get(def.abstractNumId) ?? []
    g.push(`[data-num="${CSS.escape(numId)}"]`)
    groups.set(def.abstractNumId, g)
  }
  const known = [...groups.values()].flat()
  return [
    ...[...groups.values()].map((g) => (g.length === 1 ? g[0] : `:is(${g.join(',')})`)),
    known.length ? `:not(${known.join(',')})` : '',
  ]
}

function styleBorderDecls(d: StyleDisplay): { decls: string[]; darkDecls: string[] } {
  const decls: string[] = []
  const darkDecls: string[] = []
  if (d.shadingFill && d.shadingFill !== 'auto') {
    decls.push(`background-color:#${d.shadingFill}`, `--pbdr-fill:#${d.shadingFill}`)
    darkDecls.push(
      `background-color:${darkPageColor(d.shadingFill)}`,
      `--pbdr-fill:${darkPageColor(d.shadingFill)}`,
    )
  }
  if (d.borderSides) {
    let drawn = ''
    for (const side of ['top', 'bottom', 'left', 'right'] as const) {
      const line = d.borderSides[DK_SIDE[side]]
      if (!line || line.none) continue
      drawn += DK_SIDE[side]
      const css = paraBorderCss(line)
      decls.push(`border-${side}:${css}`)
      darkDecls.push(`border-${side}:${darkPageBorderCss(css)}`)
    }
    decls.push(
      ...paraBorderPaddingDecls(paraBorderPadding(drawn, d.borderSides)),
      ...paraBorderShadowDecls(d.borderSides),
    )
  }
  return { decls, darkDecls }
}

function cellPadResetDecls(d: StyleDisplay | undefined, dd: ParaBorderSides | undefined): string[] {
  if (!dd) return []
  const out: string[] = []
  for (const [ch, prop] of [
    ['t', 'padding-top'],
    ['b', 'padding-bottom'],
  ] as const) {
    const side = dd[ch]
    const own = d?.borderSides?.[ch]
    if (side?.none && side.spacePt && own?.none && own.spacePt === side.spacePt) {
      out.push(`${prop}:0`)
    }
  }
  return out
}

function cellParaPaths(cell: string, para: string): string[] {
  return [`${cell} > ${para}`, `${cell} > :is(.cell-clip, .cell-vert) > ${para}`]
}
function cellOpeningPaths(styleSel: string, cell = ':is(td, th)'): string[] {
  return cellParaPaths(cell, `${styleSel}${CELL_FIRST}`)
}

const PAGE_WIDGET = ':is(.page-gap, .page-gap-cut, .page-float-host, .page-float-carry)'
const acrossWidget = (prefix: string, next: string): string =>
  `${prefix} + ${PAGE_WIDGET} + ${next}`

function beforeTableOpening(styleSel: string, viaWidget = false): string {
  const cell = 'table.doc-table > tbody > tr:first-child > :is(td, th):first-child'
  return `:has(${cellOpeningPaths(styleSel, cell)
    .map((path) => (viaWidget ? acrossWidget('', path) : `+ ${path}`))
    .join(', ')})`
}
function cellClosingWith(closingSel: string, cell: string): string {
  return `.doc-page .doc-table :is(${cellParaPaths(cell, `${closingSel}${CELL_LAST}`).join(', ')})`
}

function cellClosingBefore(styleSel: string, closingSel: string): string {
  const next = cellOpeningPaths(styleSel)
    .map((path) => `+ ${path}`)
    .join(', ')
  return cellClosingWith(closingSel, `:is(td, th):has(${next})`)
}

function rowClosing(closingSel: string): string {
  return cellClosingWith(closingSel, ':is(td, th):last-child')
}

export function docStyleCss(parsed: ParsedDocFull): string {
  const rules: string[] = []
  const additive = parsed.doNotUseHTMLParagraphAutoSpacing === true
  const SB = spaceBeforeProp(additive)
  const autoPt = autoSpacingPt(additive)
  const listGroups = listGroupSelectors(parsed)
  const liCollapse = (item: string, side: 'before' | 'after', important = ''): void => {
    for (const g of listGroups) {
      rules.push(
        side === 'after'
          ? `.doc-page .doc-li${g}${item}:has(+ .doc-li${g}) { margin-bottom:0${important} }`
          : `.doc-page .doc-li${g} + .doc-li${g}${item} { ${SB}:0${important} }`,
        side === 'after'
          ? `.doc-page .doc-li${g}${item}:has(${acrossWidget('', `.doc-li${g}`)}) { margin-bottom:0${important} }`
          : `${acrossWidget(`.doc-page .doc-li${g}`, `.doc-li${g}${item}`)} { ${SB}:0${important} }`,
      )
    }
  }

  liCollapse('.sp-auto-a', 'after', ' !important')
  liCollapse('.sp-auto-b', 'before', ' !important')

  const darkRules: string[] = []
  const darkTwin = (selectors: string, decls: string[]): void => {
    if (decls.length === 0) return
    const sel = selectors
      .split(',')
      .map((s) => `.page-dark ${s.trim()}${DARK_TWIN_SUBJECT}`)
      .join(', ')
    darkRules.push(`${sel} { ${decls.join(';')} }`)
  }
  const inkRule = (sel: string, ink: 'light' | 'dark'): void => {
    rules.push(`${sel} { ${AUTO_INK[ink].paper} }`)
    darkTwin(sel, [AUTO_INK[ink].dark])
  }
  const autoInk = (cellSel: string, fill: string, underDark: boolean): void => {
    const ink = fillInk(fill)
    if (!ink) return
    const own = ownFill(cellSel)
    if (ink === 'light') {
      inkRule(own, 'light')

      inkRule(insideCells(own), 'dark')
    } else if (underDark) inkRule(own, 'dark')
    else inkRule(underDarkInk(own), 'dark')
  }

  const textCtx = documentTextContext(parsed)
  const typedGrid = readSections(parsed).some((s) => sectionGridPitchPt(s) != null)

  let gridStrut = false
  let eaStrut = false
  const gridBlocks = `.doc-page :is(p, h1, h2, h3, h4, h5, h6, .doc-li, .doc-textbox-para):not(.doc-lh-fixed)`
  const gridSpanSnap = `line-height:var(--doc-line-max)`
  if (typedGrid) {

    rules.push(
      `.doc-page, .doc-page * { --doc-line-grid:${cssGridLineExpr()}; ` +
        `--doc-line-max:${cssGridLineMaxExpr()}; --doc-grid-single-mult:1; --doc-lead-grid:1 }`,
    )

    rules.push(
      `.doc-page :is(.doc-nosnap, .doc-grid-nosnap), ` +
        `.doc-page :is(.doc-nosnap, .doc-grid-nosnap) * { ` +
        `--doc-line-max:calc(var(--doc-line-factor,1.2) * 1em * var(--doc-line-mult,1)); --doc-lead-grid:0 }`,
    )

    const offGrid = parsed.adjustLineHeightInTable
      ? ['.page-hf']
      : ['.doc-table :is(td, th)', '.page-hf']
    rules.push(
      `${offGrid.map((s) => `.doc-page ${s}, .doc-page ${s} *`).join(', ')} { --doc-lead-grid:0 }`,
    )

    rules.push(`${gridBlocks} span { ${gridSpanSnap} }`)

    rules.push(
      `.doc-page .doc-protected[style*="--doc-obj-h"]:not(.doc-protected-chart), ` +
        `.doc-page .doc-protected-chart[style*="--doc-obj-h"] > .doc-chart { padding-block:${cssGridObjectPadExpr()} }`,
      `${gridBlocks} img.doc-inline-img[style*="--doc-obj-h"] { vertical-align:bottom; margin-block:${cssGridObjectPadExpr()} }`,
    )

    if (parsed.adjustLineHeightInTable) {
      rules.push(`.doc-page .doc-table :is(td, th) { --doc-grid-pitch: inherit }`)
    }
  }
  const dd = parsed.docDefaults

  const normal = defaultParaDisplay(parsed)
  const docSizeHalf = normal?.sizeHalfPoints ?? dd?.sizeHalfPoints ?? 20
  const docKernHalf = normal?.kernHalfPoints ?? dd?.kernHalfPoints

  if (wordKerns(docKernHalf, docSizeHalf)) {
    rules.push('.page-wrap, .doc-page, .pv-page { font-kerning:normal }')
  }

  if (parsed.autoHyphenation && !(normal?.suppressAutoHyphens ?? dd?.suppressAutoHyphens)) {
    rules.push('.doc-page { hyphens:auto; -webkit-hyphens:auto }')
  }

  if (docAutospaceOff(parsed)) {
    rules.push(
      '.page-wrap, .doc-page, .pv-page { text-autospace:no-autospace; --doc-autospace-pad:0 }',
    )
  }
  {
    const decls: string[] = []

    const factor = docLineFactor(parsed, docHasCjk(parsed))
    decls.push(`--doc-line-factor:${factor}`)

    const scriptFactors = [
      `--doc-line-factor-cjk:${docCjkFactor(parsed)}`,
      `--doc-line-factor-latin:${latinLineFactor(docBodyFont(parsed) ?? 'Calibri')}`,
      `--doc-line-factor-kr:${krLineFactor(eaFaceForKrFactor(textCtx))}`,
    ]
    decls.push(...scriptFactors)

    const stripVars = [`--doc-line-factor:${factor}`, ...scriptFactors]

    const baseAscii = normal?.fontAscii ?? dd?.asciiFont
    const baseEa = textCtx.bodyEa ?? undefined
    const viaEa = textCtx.latinViaEaSlot
    const base = wordSlotFaces(baseAscii, baseEa, viaEa)

    const baseLatin = base.ascii ?? 'Calibri'
    const baseFamily =
      base.eastAsia && baseLatin !== base.eastAsia
        ? cssDualFontFamily(baseLatin, base.eastAsia)
        : cssFontFamily(base.eastAsia ?? baseLatin)
    decls.push(`font-family:${baseFamily}`, ...fontBoxCss(baseFamily))
    if (base.eastAsia) decls.push(`--doc-east-asian-font:${cssFontFamily(base.eastAsia)}`)

    // glyph falls through to the unchanged tail.

    const aliasFace = baseEa ? wordMetricAliasFace(baseEa) : null

    const standIn =
      !!baseEa &&
      !aliasFace &&
      isCjkFontName(baseEa) &&
      (isBundledFont(baseEa) || !isFontAvailable(baseEa))
    const eaFace = aliasFace ? baseEa : eaFaceForGridStrut(textCtx)
    if (eaFace && (typedGrid || aliasFace || standIn)) {
      const metrics = fontChainMetricsPct(cssFontFamily(eaFace))
      const blankSrc = metrics ? blankFontFaceSrc() : null
      if (metrics && blankSrc) {
        gridStrut = true
        eaStrut = !!aliasFace || standIn
        rules.push(
          `@font-face { font-family:'Neuprose Grid Strut'; src:${blankSrc}; ` +
            `ascent-override:${metrics.ascentPct}%; descent-override:${metrics.descentPct}%; ` +
            `line-gap-override:0% }`,
        )
        decls.push(`--doc-grid-strut-tail:${baseFamily}`)
      }
    }

    rules.push(
      `.page-wrap, .doc-page, .pv-page { --doc-latin-chain:${docLatinChainCss(baseLatin)} }`,
    )

    const sizeHalf = normal?.sizeHalfPoints ?? dd?.sizeHalfPoints ?? 20
    if (sizeHalf) {
      decls.push(`font-size:${sizeHalf / 2}pt`)

      rules.push(`.page-wrap, .doc-page, .pv-page { --doc-base-fs:${sizeHalf / 2}pt }`)

      rules.push(`.page-wrap, .doc-page, .pv-page { --hf-default-fs:${sizeHalf / 2}pt }`)
    }
    const color = normal?.color ?? dd?.color

    if (color && color !== 'auto') {
      decls.push(`color:#${color}`)
      darkTwin('.doc-page', [`color:${darkPageColor(color)}`])

      darkRules.push(`.page-dark .doc-textbox-filled { color:#${color} }`)
    }
    if (normal?.bold ?? dd?.bold) decls.push('font-weight:600')
    if (normal?.italic ?? dd?.italic) decls.push('font-style:italic')

    if (normal?.align && normal.align !== 'left') decls.push(`text-align:${normal.align}`)
    const normalLh = cssLineHeight(normal?.lineRule, normal?.lineRawTwips, normal?.lineSpacing)
    const ddLh = cssLineHeight(dd?.lineRule, dd?.lineRawTwips, dd?.lineSpacing)
    const lh = normalLh ?? ddLh

    decls.push(`line-height:${lh ?? cssGridLineBase()}`)

    const lhSrc = normalLh ? normal : ddLh ? dd : undefined
    const docMult = cssAutoLineMult(lhSrc?.lineRule, lhSrc?.lineRawTwips, lhSrc?.lineSpacing)
    if (docMult) {
      decls.push(`--doc-line-mult:${docMult}`)
      stripVars.push(`--doc-line-mult:${docMult}`)
    }
    rules.push(`.page-wrap { ${stripVars.join(';')} }`)
    const docLeadTop = cssLeadTop(lhSrc?.lineRule, lhSrc?.lineRawTwips, lhSrc?.lineSpacing)
    if (docLeadTop && docLeadTop !== 'initial') decls.push(`--doc-lead-top:${docLeadTop}`)
    const docCap = cssExactLineCap(lhSrc?.lineRule, lhSrc?.lineRawTwips)
    if (docCap) decls.push(`--doc-lh-cap:${docCap}`)
    if (typedGrid && lhSrc && (lhSrc.lineRule === 'exact' || lhSrc.lineRule === 'atLeast')) {
      rules.push(`${gridBlocks} span { line-height:inherit }`)

      rules.push(`${gridBlocks}[style*="--doc-line-mult"] span { ${gridSpanSnap} }`)
    }

    if (lhSrc && lhSrc.lineRule === 'exact') {
      rules.push(`.doc-page .doc-run-lf { line-height:inherit }`)
    } else if (lhSrc && lhSrc.lineRule === 'atLeast' && lh) {
      rules.push(`.doc-page .doc-run-lf { line-height:${lh} }`)

      if (typedGrid) rules.push(`${gridBlocks} span.doc-run-lf { line-height:${lh} }`)
    }

    rules.push(`.doc-page, .pv-page { ${decls.join(';')} }`)
    if (typedGrid) {

      rules.push(
        `.doc-page .page-hf { --doc-grid-pitch:0.0001px; ` +
          `--doc-line-max:calc(var(--doc-line-factor,1.2) * 1em * var(--doc-line-mult,1)); ` +
          `line-height:${lh ?? cssGridLineExpr()} }`,
      )
    }

    const blockSel =
      '.doc-page p, .doc-page .doc-li, .doc-page h1, .doc-page h2, .doc-page h3, .doc-page h4, .doc-page h5, .doc-page h6, .doc-page .doc-protected-field, .doc-page .doc-protected-formula-display, .doc-page .doc-img-para, .doc-page .doc-textbox-para, .doc-page .doc-cell-para'
    const beforePt =
      (normal?.spaceBeforeAuto ?? dd?.spaceBeforeAuto)
        ? autoPt
        : (normal?.spaceBeforeTwips ?? dd?.spaceBeforeTwips ?? 0) / 20
    const afterPt =
      (normal?.spaceAfterAuto ?? dd?.spaceAfterAuto)
        ? autoPt
        : (normal?.spaceAfterTwips ?? dd?.spaceAfterTwips ?? 0) / 20

    const spacingDecls = [
      ...(additive ? ['margin-top:0'] : []),
      `${SB}:${cssGridSpacingPt(beforePt)}`,
      `margin-bottom:${cssGridSpacingPt(afterPt)}`,
    ]
    const blockDecls = [...spacingDecls, `line-height:${lh ?? cssGridLineBase()}`]
    rules.push(`${blockSel} { ${blockDecls.join(';')} }`)

    rules.push(
      `.doc-page :is(.doc-protected[data-doc-protected="image"], .doc-protected-chart):not(.doc-img-float) { ${spacingDecls.join(';')} }`,
    )
    if (additive) {

      rules.push(
        `.doc-page :is(p, .doc-li, .doc-outline-only):not([data-style]) + :is(p, .doc-li, .doc-outline-only).ctx-sp:not([data-style]) { padding-top:0 !important }`,
        `${acrossWidget('.doc-page :is(p, .doc-li, .doc-outline-only):not([data-style])', ':is(p, .doc-li, .doc-outline-only).ctx-sp:not([data-style])')} { padding-top:0 !important }`,
      )
    }

    const unstyledBlock =
      ':is(p, .doc-li, h1, h2, h3, h4, h5, h6, .doc-protected-field, .doc-protected-formula-display, .doc-img-para, .doc-textbox-para, .doc-cell-para):not([data-style])'
    if (normal?.spaceAfterAuto ?? dd?.spaceAfterAuto) {
      liCollapse(':not([data-style])', 'after')
      rules.push(`${CELL_BLOCK}${unstyledBlock}${CELL_LAST} { margin-bottom:0 }`)
    }
    if (normal?.spaceBeforeAuto ?? dd?.spaceBeforeAuto) {
      liCollapse(':not([data-style])', 'before')
      rules.push(`${docFirstBlockSel(unstyledBlock, ':not([data-style])')} { ${SB}:0 }`)
      rules.push(`${CELL_BLOCK}${unstyledBlock}${CELL_FIRST} { ${SB}:0 }`)
    }

    rules.push(`.doc-page .doc-textbox-para { line-height:${lh ?? cssGridLineBase()} }`)

    const firstLineTwips = normal?.indentFirstLineTwips ?? dd?.indentFirstLineTwips ?? 0
    if (firstLineTwips > 0) {
      rules.push(`.doc-page p { text-indent:${(firstLineTwips / 20).toFixed(1)}pt }`)
    }

    {
      const decls: string[] = []
      if (normal?.indentLeftTwips)
        decls.push(`margin-inline-start:${(normal.indentLeftTwips / 20).toFixed(1)}pt`)
      if (normal?.indentRightTwips)
        decls.push(`margin-inline-end:${(normal.indentRightTwips / 20).toFixed(1)}pt`)
      if (decls.length > 0) {
        rules.push(
          `.doc-page :is(p, h1, h2, h3, h4, h5, h6, .doc-protected-field, .doc-protected-formula-display):not([data-style]) { ${decls.join(';')} }`,
        )
      }
    }

    if (normal) {
      const sb = styleBorderDecls(normal)
      const sels = [
        'p',
        'h1',
        'h2',
        'h3',
        'h4',
        'h5',
        'h6',
        '.doc-protected-field',
        '.doc-protected-formula-display',
      ]
        .map((s) => `.doc-page ${s}:not([data-style])`)
        .join(', ')
      if (sb.decls.length > 0) rules.push(`${sels} { ${sb.decls.join(';')} }`)
      darkTwin(sels, sb.darkDecls)
      const cell = cellPadResetDecls(normal, parsed.docDefaults?.borderSides)
      if (cell.length > 0) {
        rules.push(
          `.doc-page :is(td, th) :is(p, h1, h2, h3, h4, h5, h6):not([data-style]) { ${cell.join(';')} }`,
        )
      }
    }
  }

  for (const info of parsed.styles.values()) {
    const t = info.tableDisplay
    if (info.type !== 'table' || !t) continue
    const sel = `.doc-page table[data-tbl-style="${CSS.escape(info.styleId)}"]`
    const tableDark = fillInk(t.fill) === 'light'
    if (t.fill) {
      rules.push(`${sel} td, ${sel} th { background:#${t.fill} }`)
      darkTwin(`${sel} td, ${sel} th`, [`background:${darkPageColor(t.fill)}`])
      autoInk(`${sel} td, ${sel} th`, t.fill, false)
    }

    {
      const decls: string[] = []
      if (t.wholeTable?.sizeHalfPoints) {
        const pt = `${t.wholeTable.sizeHalfPoints / 2}pt`
        decls.push(`font-size:${pt}`, `--doc-base-fs:${pt}`)
      }
      if (t.wholeTable?.italic) decls.push('font-style:italic')
      if (t.wholeTable?.kernHalfPoints !== undefined) {
        const on = wordKerns(
          t.wholeTable.kernHalfPoints,
          t.wholeTable.sizeHalfPoints ?? docSizeHalf,
        )
        decls.push(`font-kerning:${on ? 'normal' : 'none'}`)
      }
      if (decls.length > 0) rules.push(`${sel} td, ${sel} th { ${decls.join(';')} }`)
    }

    const banded = `${sel}:not([data-tbl-nohband])`
    const bandRules = (fill: string, withHeader: string, noHeader: string) => {
      const bandSel = [
        `${banded}:not([data-tbl-nofirstrow]) ${withHeader} td`,
        `${banded}[data-tbl-nofirstrow] ${noHeader} td`,
      ].join(', ')
      rules.push(`${bandSel} { background:#${fill} }`)
      darkTwin(bandSel, [`background:${darkPageColor(fill)}`])
      autoInk(bandSel, fill, tableDark)
    }
    if (t.band1Fill) bandRules(t.band1Fill, 'tr:nth-child(even)', 'tr:nth-child(odd)')
    if (t.band2Fill) {
      bandRules(t.band2Fill, 'tr:nth-child(odd):not(:first-child)', 'tr:nth-child(even)')
    }
    if (t.firstRow) {
      const decls: string[] = []
      const darkDecls: string[] = []
      if (t.firstRow.fill) {
        decls.push(`background:#${t.firstRow.fill}`)
        darkDecls.push(`background:${darkPageColor(t.firstRow.fill)}`)
      }
      if (t.firstRow.bold) decls.push('font-weight:600')
      if (t.firstRow.italic) decls.push('font-style:italic')
      if (t.firstRow.color) {
        decls.push(`color:#${t.firstRow.color}`)
        darkDecls.push(`color:${darkPageColor(t.firstRow.color)}`)
      }
      if (t.firstRow.sizeHalfPoints) {
        const pt = `${t.firstRow.sizeHalfPoints / 2}pt`
        decls.push(`font-size:${pt}`, `--doc-base-fs:${pt}`)
      }
      if (t.firstRow.fontAscii) decls.push(`font-family:${cssFontFamily(t.firstRow.fontAscii)}`)
      if (t.firstRow.charSpacingTwips !== undefined)
        decls.push(`letter-spacing:${t.firstRow.charSpacingTwips / 20}pt`)
      if (t.firstRow.caps === 'all') decls.push('text-transform:uppercase')
      else if (t.firstRow.caps === 'small') decls.push('font-variant-caps:small-caps')

      const headerTr = 'tr[data-repeat-header="1"]:not(tr:not([data-repeat-header="1"]) ~ tr)'
      const headed = `${sel}:not([data-tbl-nofirstrow])`
      const firstRowSel = [`${headed} tr:first-child`, `${headed} ${headerTr}`]
        .flatMap((tr) => [`${tr} td`, `${tr} th`])
        .join(', ')
      if (decls.length > 0) rules.push(`${firstRowSel} { ${decls.join(';')} }`)
      darkTwin(firstRowSel, darkDecls)
      if (t.firstRow.fill && !t.firstRow.color) autoInk(firstRowSel, t.firstRow.fill, tableDark)
    }
    {

      const ps = t.paraSpacing
      const decls: string[] = []
      if (ps?.beforeTwips !== undefined && normal?.spaceBeforeTwips === undefined)
        decls.push(`${SB}:${cssGridSpacingPt(ps.beforeTwips / 20)}`)
      if (ps?.afterTwips !== undefined && normal?.spaceAfterTwips === undefined)
        decls.push(`margin-bottom:${cssGridSpacingPt(ps.afterTwips / 20)}`)
      const psLh = cssLineHeight(ps?.lineRule, ps?.lineRawTwips, ps?.lineSpacing)
      const normalLh = cssLineHeight(normal?.lineRule, normal?.lineRawTwips, normal?.lineSpacing)
      if (psLh && !normalLh) {
        decls.push(`line-height:${psLh}`)

        const psMult = cssAutoLineMult(ps?.lineRule, ps?.lineRawTwips, ps?.lineSpacing)
        if (psMult) decls.push(`--doc-line-mult:${psMult}`)
        const psLeadTop = cssLeadTop(ps?.lineRule, ps?.lineRawTwips, ps?.lineSpacing)
        if (psLeadTop) decls.push(`--doc-lead-top:${psLeadTop}`)
        const psCap = cssExactLineCap(ps?.lineRule, ps?.lineRawTwips)
        if (psCap) decls.push(`--doc-lh-cap:${psCap}`)
        if (ps?.lineRule === 'exact' || ps?.lineRule === 'atLeast') {
          const stretches = ['td p', 'th p', 'td .doc-li', 'th .doc-li']
            .map((c) => `${sel} ${c} .doc-run-lf`)
            .join(', ')
          rules.push(`${stretches} { line-height:${ps.lineRule === 'exact' ? 'inherit' : psLh} }`)
        }
      }
      if (t.paraJc && t.paraJc !== 'left' && t.paraJc !== 'start' && normal?.align === undefined) {
        const align =
          t.paraJc === 'center'
            ? 'center'
            : t.paraJc === 'right' || t.paraJc === 'end'
              ? 'right'
              : 'justify'
        decls.push(`text-align:${align}`)
      }
      if (decls.length > 0) {
        rules.push(
          `${sel} td p, ${sel} th p, ${sel} td .doc-li, ${sel} th .doc-li { ${decls.join(';')} }`,
        )
      }
    }
  }
  const viaEa = textCtx.latinViaEaSlot
  const baseEa = textCtx.bodyEa ?? undefined
  for (const info of parsed.styles.values()) {
    const d = info.display
    if (!d) continue
    const decls: string[] = []
    const darkDecls: string[] = []

    const offNormalChain =
      info.type === 'paragraph' && !info.isDefault && !chainReachesDefault(parsed.styles, info)
    const dd = offNormalChain ? parsed.docDefaults : undefined
    if (d.sizeHalfPoints) {
      decls.push(`font-size:${d.sizeHalfPoints / 2}pt`, `--doc-base-fs:${d.sizeHalfPoints / 2}pt`)
    } else if (dd?.sizeHalfPoints) {
      decls.push(`font-size:${dd.sizeHalfPoints / 2}pt`, `--doc-base-fs:${dd.sizeHalfPoints / 2}pt`)
    } else if (info.headingLevel) {

      decls.push('font-size:inherit')
    }
    if (d.color === 'auto') decls.push('color:var(--docs-paper-ink)')
    else if (d.color) {
      decls.push(`color:#${d.color}`)
      darkDecls.push(`color:${darkPageColor(d.color)}`)
    }

    if (d.bold) decls.push('font-weight:600')
    else if (d.bold === false) decls.push('font-weight:400')
    if (d.italic) decls.push('font-style:italic')
    else if (d.italic === false) decls.push('font-style:normal')
    if (d.underline || d.strike) {
      decls.push(
        `text-decoration:${[d.underline && 'underline', d.strike && 'line-through'].filter(Boolean).join(' ')}`,
      )
    }

    const styleSlot = wordSlotFaces(
      d.fontAscii,
      d.eastAsiaFont ?? (d.font !== d.fontAscii ? d.font : baseEa),
      viaEa && !!(d.font || d.fontAscii),
    )
    const styleLatin = styleSlot.ascii
    if (d.font) {

      const styleFamily = viaEa
        ? cssFontFamily(styleSlot.eastAsia ?? d.font)
        : d.fontAscii && d.fontAscii !== d.font
          ? cssDualFontFamily(d.fontAscii, d.font)
          : d.fontAscii
            ? cssFontFamily(d.font)
            : cssEaOnlyFontFamily(d.font)
      decls.push(`font-family:${styleFamily}`, ...fontBoxCss(styleFamily))
      if (!d.eaSlotEmpty && (d.eastAsiaFont || d.font !== d.fontAscii))
        decls.push(
          `--doc-east-asian-font:${cssFontFamily(styleSlot.eastAsia ?? d.eastAsiaFont ?? d.font)}`,
        )

      if (gridStrut) decls.push(`--doc-grid-strut-tail:${styleFamily}`)
      if (d.fontAscii)
        decls.push(`--doc-latin-chain:${docLatinChainCss(styleLatin ?? d.fontAscii)}`)

      if (!d.eaSlotEmpty && styleDeclaresEaFace(d)) {
        decls.push(
          `--doc-line-factor-cjk:${cjkDeclaredLineFactor(d.font) ?? lineHeightFactor(d.font)}`,
        )
        if (isKoreanLayoutFace(d.font)) decls.push(`--doc-line-factor-kr:${krLineFactor(d.font)}`)
      } else if (d.eaSlotEmpty && isCjkFontName(d.font) && !isKoreanFontName(d.font)) {

        decls.push(`--doc-line-factor-kr:${krLineFactor(d.font)}`)
      }
    } else if (styleLatin) {
      decls.push(
        `font-family:${cssFontFamily(styleLatin)}`,
        ...fontBoxCss(cssFontFamily(styleLatin)),
      )
      if (gridStrut) decls.push(`--doc-grid-strut-tail:${cssFontFamily(styleLatin)}`)
      decls.push(`--doc-latin-chain:${docLatinChainCss(styleLatin)}`)
    }

    if (d.fontAscii && info.type === 'paragraph') {
      decls.push(`--doc-line-factor-latin:${latinLineFactor(d.fontAscii)}`)
    }
    if (d.charSpacingTwips !== undefined) decls.push(`letter-spacing:${d.charSpacingTwips / 20}pt`)

    const kernHalf = d.kernHalfPoints ?? docKernHalf
    if (kernHalf !== undefined && (d.kernHalfPoints !== undefined || d.sizeHalfPoints)) {
      const on = wordKerns(kernHalf, d.sizeHalfPoints ?? docSizeHalf)
      decls.push(`font-kerning:${on ? 'normal' : 'none'}`)
    }
    if (d.caps === 'all') decls.push('text-transform:uppercase')
    else if (d.caps === 'small') decls.push('font-variant-caps:small-caps')
    else if (d.caps === 'none') decls.push('text-transform:none', 'font-variant-caps:normal')
    if (d.textOutline) decls.push(textOutlineDecl(d.textOutline))

    if (info.type === 'character' && d.shading) {
      decls.push(`background-color:#${d.shading}`)
      darkDecls.push(`background:${darkPageColor(d.shading)}`)
      if (!d.color && fillInk(d.shading) === 'light') {
        decls.push(AUTO_INK.light.paper)
        darkDecls.push(AUTO_INK.light.dark)
      }
    }
    const ownLh = cssLineHeight(d.lineRule, d.lineRawTwips, d.lineSpacing)
    const ddLh = offNormalChain
      ? cssLineHeight(dd?.lineRule, dd?.lineRawTwips, dd?.lineSpacing)
      : null
    const styleLh = ownLh ?? (offNormalChain ? (ddLh ?? cssGridLineBase()) : undefined)
    if (styleLh) decls.push(`line-height:${styleLh}`)

    const lineSrc = ownLh
      ? d
      : offNormalChain
        ? ddLh
          ? dd
          : { lineRule: undefined, lineRawTwips: undefined, lineSpacing: 1 }
        : undefined
    const styleLeadTop = lineSrc
      ? cssLeadTop(lineSrc.lineRule, lineSrc.lineRawTwips, lineSrc.lineSpacing)
      : null
    if (styleLeadTop) decls.push(`--doc-lead-top:${styleLeadTop}`)
    const styleCap = lineSrc ? cssExactLineCap(lineSrc.lineRule, lineSrc.lineRawTwips) : null
    if (styleCap) decls.push(`--doc-lh-cap:${styleCap}`)

    const styleMult = lineSrc
      ? cssAutoLineMult(lineSrc.lineRule, lineSrc.lineRawTwips, lineSrc.lineSpacing)
      : undefined
    if (styleMult) {
      decls.push(`--doc-line-mult:${styleMult}`)
      if (typedGrid) {
        rules.push(
          `.doc-page [data-style="${CSS.escape(info.styleId)}"]:not(.doc-lh-fixed) span { ${gridSpanSnap} }`,
        )
      }
    }

    if ((d.lineRule === 'exact' && d.lineRawTwips) || d.lineRule === 'atLeast') {
      decls.push('--doc-line-fixed:1')
      rules.push(
        `.doc-page [data-style="${CSS.escape(info.styleId)}"]:not(.doc-lh-fixed) span { line-height:inherit }`,
      )
    }

    if (styleLh) {
      rules.push(
        `.doc-page [data-style="${CSS.escape(info.styleId)}"]:not(.doc-lh-fixed) .doc-run-lf { line-height:${
          d.lineRule === 'exact' ? 'inherit' : styleLh
        } }`,
      )
    }
    const beforeAuto = d.spaceBeforeAuto ?? dd?.spaceBeforeAuto
    const beforeTwips =
      d.spaceBeforeTwips ?? (offNormalChain ? (dd?.spaceBeforeTwips ?? 0) : undefined)
    if (beforeAuto) decls.push(`${SB}:${cssGridSpacingPt(autoPt)}`)
    else if (beforeTwips !== undefined) decls.push(`${SB}:${cssGridSpacingPt(beforeTwips / 20)}`)
    const afterAuto = d.spaceAfterAuto ?? dd?.spaceAfterAuto
    const afterTwips =
      d.spaceAfterTwips ?? (offNormalChain ? (dd?.spaceAfterTwips ?? 0) : undefined)
    if (afterAuto) decls.push(`margin-bottom:${cssGridSpacingPt(autoPt)}`)
    else if (afterTwips !== undefined)
      decls.push(`margin-bottom:${cssGridSpacingPt(afterTwips / 20)}`)

    if (d.spaceAfterAuto || d.spaceBeforeAuto) {
      const sa = `[data-style="${CSS.escape(info.styleId)}"]`
      if (d.spaceAfterAuto) {
        liCollapse(sa, 'after')
        rules.push(`${CELL_BLOCK}${sa}${CELL_LAST} { margin-bottom:0 }`)
      }
      if (d.spaceBeforeAuto) {
        liCollapse(sa, 'before')
        rules.push(`${docFirstBlockSel(sa)} { ${SB}:0 }`)
        rules.push(`${CELL_BLOCK}${sa}${CELL_FIRST} { ${SB}:0 }`)
      }
    }

    if (d.indentRightTwips != null)
      decls.push(`margin-inline-end:${(d.indentRightTwips / 20).toFixed(1)}pt`)

    if (d.indentFirstLineTwips != null) {
      const s = `[data-style="${CSS.escape(info.styleId)}"]`
      rules.push(
        `.doc-page ${s}:not(${LIST_LINES}) { text-indent:${(d.indentFirstLineTwips / 20).toFixed(1)}pt }`,
      )
      if (d.indentFirstLineTwips < 0) {
        rules.push(
          `.doc-page :is(${LIST_LINES})${s} { --style-li-hang:${(-d.indentFirstLineTwips / 20).toFixed(1)}pt }`,
        )
      }
    }
    if (d.align) decls.push(textAlignDecl(d.align))
    if (
      parsed.autoHyphenation &&
      info.type === 'paragraph' &&
      d.suppressAutoHyphens !== undefined
    ) {
      const h = d.suppressAutoHyphens ? 'manual' : 'auto'
      decls.push(`hyphens:${h}`, `-webkit-hyphens:${h}`)
    }
    {
      const sb = styleBorderDecls(d)
      decls.push(...sb.decls)
      darkDecls.push(...sb.darkDecls)
    }

    if (info.headingLevel && info.headingLevel >= 4 && !d.italic) decls.push('font-style:normal')
    if (decls.length > 0) {
      rules.push(`.doc-page [data-style="${CSS.escape(info.styleId)}"] { ${decls.join(';')} }`)
    }
    {
      const cell = cellPadResetDecls(d, parsed.docDefaults?.borderSides)
      if (cell.length > 0) {
        rules.push(
          `.doc-page :is(td, th) [data-style="${CSS.escape(info.styleId)}"] { ${cell.join(';')} }`,
        )
      }
    }
    darkTwin(`.doc-page [data-style="${CSS.escape(info.styleId)}"]`, darkDecls)

    if (d.indentLeftTwips != null) {
      const s = `[data-style="${CSS.escape(info.styleId)}"]`
      const pt = (d.indentLeftTwips / 20).toFixed(1)
      rules.push(`.doc-page ${s}:not(${LIST_LINES}) { margin-inline-start:${pt}pt }`)
      rules.push(`.doc-page :is(${LIST_LINES})${s} { --style-li-left:${pt}pt }`)

      if (tocLevelOf(info.styleId, parsed.styles) !== null)
        rules.push(`.doc-page ${s} .doc-toc-line > .doc-toc-body { --doc-toc-indent:0px }`)
    }

    if (d.contextualSpacing) {
      const s = `[data-style="${CSS.escape(info.styleId)}"]`
      // !important so blockAttrs' inline margins (direct w:spacing) can't win:

      rules.push(`.doc-page ${s}:has(+ ${s}):not(.ctx-sp-off) { margin-bottom:0 !important }`)
      rules.push(`.doc-page ${s} + ${s}:not(.ctx-sp-off) { ${SB}:0 !important }`)
      rules.push(
        `.doc-page ${s}:has(${acrossWidget('', s)}):not(.ctx-sp-off) { margin-bottom:0 !important }`,
        `${acrossWidget(`.doc-page ${s}`, `${s}:not(.ctx-sp-off)`)} { ${SB}:0 !important }`,
      )
      rules.push(
        `.doc-page ${s}${beforeTableOpening(s)}:not(.ctx-sp-off) { margin-bottom:0 !important }`,
        `.doc-page ${s}${beforeTableOpening(s, true)}:not(.ctx-sp-off) { margin-bottom:0 !important }`,
      )
      rules.push(`${cellClosingBefore(s, `${s}:not(.ctx-sp-off)`)} { margin-bottom:0 !important }`)
      if (info.isDefault) {
        rules.push(`${rowClosing(`${s}:not(.ctx-sp-off)`)} { margin-bottom:0 !important }`)
        rules.push(
          `${rowClosing(':is(p, .doc-li):not([data-style], .ctx-sp-off)')} { margin-bottom:0 !important }`,
        )
      }
    }
  }

  {
    rules.push(
      `.doc-page span.doc-cs { font-size:${paraCsFormat(normal, dd).sizeHalfPoints / 2}pt }`,
    )
    const charRules: string[] = []
    for (const info of parsed.styles.values()) {
      const d = info.display
      if (!d) continue
      const s = `[data-style="${CSS.escape(info.styleId)}"]`
      if (info.type === 'paragraph') {
        rules.push(
          `.doc-page ${s} .doc-cs { font-size:${paraCsFormat(d, dd).sizeHalfPoints / 2}pt }`,
        )
      } else if (info.type === 'character') {
        const own = styleRunFormat(d, true).sizeHalfPoints
        if (own) charRules.push(`.doc-page span${s}.doc-cs { font-size:${own / 2}pt }`)
      }
    }
    rules.push(...charRules)
  }

  for (const info of parsed.styles.values()) {
    if (info.type !== 'paragraph' || info.display?.contextualSpacing) continue
    const s = `[data-style="${CSS.escape(info.styleId)}"]`
    rules.push(`.doc-page ${s}.ctx-sp:has(+ ${s}) { margin-bottom:0 !important }`)
    rules.push(`.doc-page ${s} + ${s}.ctx-sp { margin-top:0 !important }`)
    rules.push(
      `.doc-page ${s}.ctx-sp:has(${acrossWidget('', s)}) { margin-bottom:0 !important }`,
      `${acrossWidget(`.doc-page ${s}`, `${s}.ctx-sp`)} { margin-top:0 !important }`,
    )
    rules.push(
      `.doc-page ${s}.ctx-sp${beforeTableOpening(s)} { margin-bottom:0 !important }`,
      `.doc-page ${s}.ctx-sp${beforeTableOpening(s, true)} { margin-bottom:0 !important }`,
    )
    rules.push(`${cellClosingBefore(s, `${s}.ctx-sp`)} { margin-bottom:0 !important }`)
    if (info.isDefault) rules.push(`${rowClosing(`${s}.ctx-sp`)} { margin-bottom:0 !important }`)
  }

  const tocScopes = [
    '.doc-toc-line',
    ...[...parsed.styles.values()]
      .filter((s) => s.type === 'paragraph' && tocLevelOf(s.styleId, parsed.styles) !== null)
      .map((s) => `[data-style="${CSS.escape(s.styleId)}"]`),
  ].join(',')
  for (const info of parsed.styles.values()) {
    if (info.type !== 'character' || !isHyperlinkStyle(info)) continue
    const h = `[data-style="${CSS.escape(info.styleId)}"]`
    rules.push(`.doc-page .doc-link:has(${h}) { color:inherit;text-decoration:none }`)
    rules.push(`.doc-page :is(${tocScopes}) ${h} { color:inherit;text-decoration:none }`)
    darkRules.push(`.page-dark .doc-page :is(${tocScopes}) ${h} { color:inherit }`)
  }

  {
    const blocks = '.doc-page :is(p, h1, h2, h3, h4, h5, h6, .doc-li, .doc-textbox-para)'
    const raised =
      ':is(sup.doc-note-ref, span[style*="vertical-align:super"], span[style*="vertical-align: super"], span[style*="vertical-align:sub"], span[style*="vertical-align: sub"])'
    rules.push(`${blocks} ${raised}, ${blocks} ${raised} :is(span, .doc-run-lf) { line-height:0 }`)
  }
  if (gridStrut) {

    rules.push(
      // !important: a declared-face CJK paragraph carries its chain inline (blockAttrs)
      `.doc-page :is(${eaStrut ? '.doc-grid-strut,.doc-ea-strut' : '.doc-grid-strut'}) { font-family:'Neuprose Grid Strut',var(--doc-grid-strut-tail,serif) !important }`,
    )

    const eaSpanBlocks = eaStrut ? ':is(.doc-grid-strut,.doc-ea-strut)' : '.doc-grid-strut'
    rules.push(
      `.doc-page .doc-grid-strut span[style*='--doc-run-ff'] { font-family:'Neuprose Grid Strut',var(--doc-run-ff) !important }`,
      `.doc-page ${eaSpanBlocks} .doc-east-asian-font { font-family:'Neuprose Grid Strut',var(--doc-east-asian-font,var(--doc-grid-strut-tail,serif)) !important }`,
    )
  }
  if (darkRules.length > 0) rules.push(`@media screen {\n${darkRules.join('\n')}\n}`)
  return rules.join('\n')
}

function chainReachesDefault(styles: Map<string, StyleInfo>, info: StyleInfo): boolean {
  const seen = new Set<string>()
  let cur: StyleInfo | undefined = info
  while (cur && !seen.has(cur.styleId)) {
    if (cur.isDefault) return true
    seen.add(cur.styleId)
    cur = cur.basedOn ? styles.get(cur.basedOn) : undefined
  }
  return false
}
