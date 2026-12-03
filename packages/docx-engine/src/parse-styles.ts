import JSZip from 'jszip'

import {
  attrsOf,
  boolProp,
  findChild,
  findChildren,
  nameOf,
  xmlParser,
  type XNode,
} from './xml-utils'
import { autoColorOf, colorFrom, lineTwipsOf, onOffOf, stripHash } from './parse-xml-text'
import {
  EA_LANG_DEFAULT_FONT,
  autoSpaceFlagsOf,
  cellMarginsOf,
  charIndentsOf,
  indentTwipsOf,
  mergeCharIndents,
  mergedBorderLinesOf,
  paraBorderSidesOf,
  rowBandSizeOf,
  shdDisplayFill,
  tabStopsOf,
  themeLangEaSlotFont,
  themedRFonts,
} from './parse-props'
import { w14TextOutlineOf } from './parse-drawing-geometry'
import { xmlFlagOn } from './section'
import type {
  DocDefaults,
  Run,
  StyleDisplay,
  StyleInfo,
  TableCondFormat,
  TableStyleDisplay,
  ThemeColors,
  ThemeFonts,
} from './types'

const BUILT_IN_PARA_DEFAULTS: Pick<
  DocDefaults,
  'spaceAfterTwips' | 'lineRawTwips' | 'lineRule' | 'lineSpacing'
> = { spaceAfterTwips: 160, lineRawTwips: 276, lineRule: 'auto', lineSpacing: 1.15 }

const BUILT_IN_DOC_DEFAULTS: DocDefaults = {
  asciiFont: 'Aptos',
  sizeHalfPoints: 24,
  ...BUILT_IN_PARA_DEFAULTS,
}

const NORMAL_TEMPLATE_DEFAULTS: Pick<
  DocDefaults,
  | 'sizeHalfPoints'
  | 'sizeCsHalfPoints'
  | 'kernHalfPoints'
  | 'spaceAfterTwips'
  | 'lineRawTwips'
  | 'lineRule'
  | 'lineSpacing'
> = {
  sizeHalfPoints: 24,
  sizeCsHalfPoints: 24,
  kernHalfPoints: 2,
  spaceAfterTwips: 160,
  lineRawTwips: 278,
  lineRule: 'auto',
  lineSpacing: 278 / 240,
}

async function linksNormalTemplate(zip: JSZip): Promise<boolean> {
  const file = zip.file('word/settings.xml')
  if (!file) return false
  const xml = await file.async('string')
  return xmlFlagOn(xml, 'w:linkStyles') && !/<w:attachedTemplate\b/.test(xml)
}

function normalTemplateOverrides(dd: DocDefaults): StyleDisplay | undefined {
  const own: StyleDisplay = {}
  if (
    dd.spaceAfterTwips !== undefined &&
    dd.spaceAfterTwips !== NORMAL_TEMPLATE_DEFAULTS.spaceAfterTwips
  )
    own.spaceAfterTwips = NORMAL_TEMPLATE_DEFAULTS.spaceAfterTwips
  const sameLine =
    dd.lineRawTwips === NORMAL_TEMPLATE_DEFAULTS.lineRawTwips &&
    (dd.lineRule ?? 'auto') === NORMAL_TEMPLATE_DEFAULTS.lineRule
  if (dd.lineRawTwips !== undefined && !sameLine) {
    own.lineRawTwips = NORMAL_TEMPLATE_DEFAULTS.lineRawTwips
    own.lineRule = NORMAL_TEMPLATE_DEFAULTS.lineRule
    own.lineSpacing = NORMAL_TEMPLATE_DEFAULTS.lineSpacing
  }
  return Object.keys(own).length > 0 ? own : undefined
}

function applyNormalTemplate(dd: DocDefaults): DocDefaults {
  const {
    spaceBeforeTwips: _b,
    spaceBeforeAuto: _ba,
    spaceAfterAuto: _aa,
    bold: _bold,
    italic: _it,
    color: _c,
    borderSides: _bs,
    indentLeftTwips: _il,
    indentRightTwips: _ir,
    indentFirstLineTwips: _if,
    widowControl: _w,
    suppressAutoHyphens: _h,
    ...kept
  } = dd
  return { ...kept, ...NORMAL_TEMPLATE_DEFAULTS }
}

type OwnNumPr = { numId?: string; ilvl?: number }

function mergeNumPr(own: OwnNumPr, parent: StyleInfo['numPr']): StyleInfo['numPr'] {
  if (own.numId === undefined && parent === 'none') return 'none'
  const inherited = parent === 'none' ? undefined : parent
  const numId = own.numId ?? inherited?.numId
  if (numId === '0') return 'none'
  if (!numId) return undefined
  return { numId, ilvl: own.ilvl ?? inherited?.ilvl ?? 0 }
}

export async function parseStyles(
  zip: JSZip,
  theme?: ThemeColors | null,
  themeFonts?: ThemeFonts | null,
): Promise<{ styles: Map<string, StyleInfo>; docDefaults?: DocDefaults }> {
  const styles = new Map<string, StyleInfo>()
  const file = zip.file('word/styles.xml')
  if (!file) return { styles, docDefaults: { ...BUILT_IN_DOC_DEFAULTS } }
  let parsed: XNode[]
  try {
    parsed = xmlParser.parse(await file.async('string')) as XNode[]
  } catch (err) {
    console.warn('styles.xml unparseable, styles degraded to empty:', err)
    return { styles, docDefaults: { ...BUILT_IN_DOC_DEFAULTS } }
  }
  const root = parsed.find((n) => nameOf(n) === 'w:styles')
  if (!root) return { styles, docDefaults: { ...BUILT_IN_DOC_DEFAULTS } }

  let docDefaults: DocDefaults | undefined
  let declaredPPrDefault = false
  const defaultsNode = findChild(root, 'w:docDefaults')
  if (!defaultsNode) docDefaults = { ...BUILT_IN_PARA_DEFAULTS }
  else {
    const dd: DocDefaults = {}
    const rPr = findChild(findChild(defaultsNode, 'w:rPrDefault') ?? {}, 'w:rPr')
    const sz = rPr ? attrsOf(findChild(rPr, 'w:sz') ?? {})['w:val'] : undefined
    if (sz) dd.sizeHalfPoints = parseInt(sz, 10) || undefined
    const szCs = rPr ? attrsOf(findChild(rPr, 'w:szCs') ?? {})['w:val'] : undefined
    if (szCs) dd.sizeCsHalfPoints = parseInt(szCs, 10) || undefined
    const rfAttrs = rPr ? attrsOf(findChild(rPr, 'w:rFonts') ?? {}) : {}
    const ddRf = themedRFonts(rfAttrs, themeFonts)
    if (ddRf.ascii ?? ddRf.hAnsi) dd.asciiFont = ddRf.ascii ?? ddRf.hAnsi

    else if (!themeFonts?.minor && !rfAttrs['w:asciiTheme'] && !rfAttrs['w:hAnsiTheme']) {
      dd.asciiFont = 'Times New Roman'
      if (!sz) dd.sizeHalfPoints = 20
    }

    if (ddRf.eastAsia && !ddRf.eaSlotEmpty) dd.eastAsiaFont = ddRf.eastAsia
    if (rfAttrs['w:eastAsiaTheme']) dd.eaThemeSlot = true
    if (ddRf.cs) dd.csFont = ddRf.cs

    const eaLang = rPr ? attrsOf(findChild(rPr, 'w:lang') ?? {})['w:eastAsia'] : undefined
    if (eaLang) dd.eastAsiaLang = eaLang
    if (!dd.eastAsiaFont && eaLang) {
      const eaDefault = EA_LANG_DEFAULT_FONT[eaLang.toLowerCase()]
      if (eaDefault) {
        const ddEaTheme =
          ddRf.eaSlotEmpty && themeFonts
            ? themeLangEaSlotFont(
                themeFonts,
                rPr ? attrsOf(findChild(rPr, 'w:rFonts') ?? {})['w:eastAsiaTheme'] : undefined,
              )
            : undefined
        dd.eastAsiaFont = ddEaTheme ?? eaDefault
        dd.eaFromLang = true
        if (ddRf.eaSlotEmpty) dd.eaSlotEmpty = true
      }
    }
    if (rPr) {
      if (onOffOf(rPr, 'w:b')) dd.bold = true
      if (onOffOf(rPr, 'w:i')) dd.italic = true
      if (onOffOf(rPr, 'w:bCs')) dd.boldCs = true
      if (onOffOf(rPr, 'w:iCs')) dd.italicCs = true
      const color = colorFrom(rPr, theme)
      if (color) dd.color = color
      const kern = attrsOf(findChild(rPr, 'w:kern') ?? {})['w:val']
      if (kern !== undefined) dd.kernHalfPoints = parseInt(kern, 10) || 0
      const lang = attrsOf(findChild(rPr, 'w:lang') ?? {})['w:val']
      if (lang) dd.lang = lang
      if (onOffOf(rPr, 'w:rtl')) dd.rtl = true
    }
    const pPrDefault = findChild(defaultsNode, 'w:pPrDefault')
    if (!pPrDefault) Object.assign(dd, BUILT_IN_PARA_DEFAULTS)
    else declaredPPrDefault = true
    const pPr = findChild(pPrDefault ?? {}, 'w:pPr')
    const spacingAttrs = pPr ? attrsOf(findChild(pPr, 'w:spacing') ?? {}) : {}
    if (spacingAttrs['w:line']) {
      const line = lineTwipsOf(spacingAttrs['w:line'])
      const rule = (spacingAttrs['w:lineRule'] ?? 'auto') as 'auto' | 'atLeast' | 'exact'
      if (line > 0) {
        dd.lineRawTwips = line
        dd.lineRule = rule
        if (rule === 'auto') dd.lineSpacing = line / 240
      }
    }
    if (spacingAttrs['w:before'] !== undefined) {
      dd.spaceBeforeTwips = parseInt(spacingAttrs['w:before'], 10) || 0
    }
    if (spacingAttrs['w:after'] !== undefined) {
      dd.spaceAfterTwips = parseInt(spacingAttrs['w:after'], 10) || 0
    }
    if (spacingAttrs['w:beforeAutospacing'] !== undefined)
      dd.spaceBeforeAuto =
        spacingAttrs['w:beforeAutospacing'] === '1' ||
        spacingAttrs['w:beforeAutospacing'] === 'true'
    if (spacingAttrs['w:afterAutospacing'] !== undefined)
      dd.spaceAfterAuto =
        spacingAttrs['w:afterAutospacing'] === '1' || spacingAttrs['w:afterAutospacing'] === 'true'
    if (pPr && onOffOf(pPr, 'w:suppressAutoHyphens')) dd.suppressAutoHyphens = true
    if (pPr && onOffOf(pPr, 'w:bidi')) dd.bidi = true
    if (pPr && onOffOf(pPr, 'w:widowControl') === false) dd.widowControl = false
    const ddBorders = pPr ? paraBorderSidesOf(pPr, theme) : undefined
    if (ddBorders) dd.borderSides = ddBorders
    const ddInd = pPr ? findChild(pPr, 'w:ind') : undefined
    if (ddInd) {
      const { left, right, firstLine } = indentTwipsOf(ddInd)
      if (left !== undefined) dd.indentLeftTwips = left
      if (right !== undefined) dd.indentRightTwips = right
      if (firstLine !== undefined) dd.indentFirstLineTwips = firstLine
      const chars = charIndentsOf(ddInd)
      if (chars) dd.indentChars = chars
    }
    if (Object.keys(dd).length > 0) docDefaults = dd
  }
  const linkedTemplate = await linksNormalTemplate(zip)

  const normalOverrides =
    linkedTemplate && declaredPPrDefault ? normalTemplateOverrides(docDefaults ?? {}) : undefined
  if (linkedTemplate) docDefaults = applyNormalTemplate(docDefaults ?? {})

  const basedOnIds = new Map<string, string>()
  const ownNumPrs = new Map<string, OwnNumPr>()
  const linkedIds = new Map<string, string>()

  const outlineOffIds = new Set<string>()
  for (const styleNode of findChildren(root, 'w:style')) {
    const attrs = attrsOf(styleNode)
    const type = attrs['w:type']
    if (type !== 'paragraph' && type !== 'character' && type !== 'table') continue
    const styleId = attrs['w:styleId']
    if (!styleId) continue
    const name = attrsOf(findChild(styleNode, 'w:name') ?? {})['w:val'] ?? styleId
    let headingLevel: number | undefined
    if (type === 'paragraph') {
      const nameMatch = /^heading\s*([1-9])$/i.exec(name) ?? /^Heading([1-9])$/.exec(styleId)
      if (nameMatch) headingLevel = parseInt(nameMatch[1], 10)
      else {
        const pPr = findChild(styleNode, 'w:pPr')
        const outline = pPr ? attrsOf(findChild(pPr, 'w:outlineLvl') ?? {})['w:val'] : undefined
        if (outline !== undefined) {
          const lvl = parseInt(outline, 10)
          if (lvl >= 0 && lvl <= 8) headingLevel = lvl + 1
          else outlineOffIds.add(styleId)
        }
      }
    }
    const basedOn = attrsOf(findChild(styleNode, 'w:basedOn') ?? {})['w:val']
    if (basedOn) basedOnIds.set(styleId, basedOn)
    const link = attrsOf(findChild(styleNode, 'w:link') ?? {})['w:val']
    if (link) linkedIds.set(styleId, link)
    const uiPriorityRaw = attrsOf(findChild(styleNode, 'w:uiPriority') ?? {})['w:val']
    const uiPriority =
      uiPriorityRaw !== undefined && /^\d+$/.test(uiPriorityRaw)
        ? parseInt(uiPriorityRaw, 10)
        : undefined
    let numPr: StyleInfo['numPr']
    if (type === 'paragraph') {
      const styleNumPr = findChild(findChild(styleNode, 'w:pPr') ?? {}, 'w:numPr')
      if (styleNumPr) {
        const numId = attrsOf(findChild(styleNumPr, 'w:numId') ?? {})['w:val']
        const ilvlRaw = attrsOf(findChild(styleNumPr, 'w:ilvl') ?? {})['w:val']
        const own: OwnNumPr = {}
        if (numId !== undefined) own.numId = numId
        if (ilvlRaw !== undefined) own.ilvl = parseInt(ilvlRaw, 10) || 0
        ownNumPrs.set(styleId, own)
        numPr = mergeNumPr(own, undefined)
      }
    }
    styles.set(styleId, {
      styleId,
      name,
      type,
      headingLevel,
      headingOutlineOff: outlineOffIds.has(styleId) ? true : undefined,
      basedOn,
      semiHidden: onOffOf(styleNode, 'w:semiHidden'),
      qFormat: onOffOf(styleNode, 'w:qFormat'),
      uiPriority,
      unhideWhenUsed: onOffOf(styleNode, 'w:unhideWhenUsed'),
      custom:
        attrs['w:customStyle'] === '1' || attrs['w:customStyle'] === 'true' ? true : undefined,
      display: type === 'table' ? undefined : styleDisplayOf(styleNode, theme, themeFonts),
      tableDisplay:
        type === 'table' ? tableStyleDisplayOf(styleNode, theme, themeFonts) : undefined,
      numPr,
      isDefault: attrs['w:default'] === '1' || attrs['w:default'] === 'true' ? true : undefined,
    })
  }

  {
    const declared = new Map<string, StyleInfo>()
    const normalOfType = new Map<string, StyleInfo>()
    for (const info of styles.values()) {
      if (info.isDefault) declared.set(info.type, info)
      if (
        !normalOfType.has(info.type) &&
        (info.styleId.toLowerCase() === 'normal' || info.name.toLowerCase() === 'normal')
      ) {
        normalOfType.set(info.type, info)
      }
      info.isDefault = undefined
    }
    for (const type of new Set([...declared.keys(), ...normalOfType.keys()])) {
      const pick = declared.get(type) ?? normalOfType.get(type)
      if (pick) pick.isDefault = true
    }

    const normal = linkedTemplate && (normalOfType.get('paragraph') ?? declared.get('paragraph'))
    if (normal) {
      normal.display = normalOverrides
      normal.basedOn = undefined
      basedOnIds.delete(normal.styleId)
      ownNumPrs.delete(normal.styleId)
      normal.numPr = undefined
    }
  }

  const resolved = new Set<string>()
  const resolve = (styleId: string, seen: Set<string>): StyleInfo | undefined => {
    const info = styles.get(styleId)
    if (!info) return undefined
    const parentId = basedOnIds.get(styleId)
    if (resolved.has(styleId) || !parentId || seen.has(styleId)) return info
    seen.add(styleId)
    const parent = resolve(parentId, seen)
    resolved.add(styleId)
    if (parent?.display) {
      const own = info.display
      info.display = { ...parent.display, ...(own ?? {}) }

      if (parent.display.indentChars && own?.indentChars) {
        info.display.indentChars = mergeCharIndents(parent.display.indentChars, own.indentChars)
      }

      if (parent.display.borderSides && own?.borderSides) {
        info.display.borderSides = { ...parent.display.borderSides, ...own.borderSides }
      }

      if (parent.display.tabStops && own?.tabStops) {
        const merged = [
          ...parent.display.tabStops.filter((p) => !own.tabStops!.some((o) => o.pos === p.pos)),
          ...own.tabStops.filter((o) => o.val !== 'clear'),
        ].sort((a, b) => a.pos - b.pos)
        if (merged.length > 0) info.display.tabStops = merged
        else delete info.display.tabStops
      }
      if (Object.keys(info.display).length === 0) info.display = undefined
    }
    if (parent?.tableDisplay) {
      info.tableDisplay = mergeTableDisplay(parent.tableDisplay, info.tableDisplay)
    }
    if (
      info.type === 'paragraph' &&
      info.headingLevel === undefined &&
      !info.headingOutlineOff &&
      parent?.headingLevel
    ) {
      info.headingLevel = parent.headingLevel
      info.headingLevelInherited = true
    }
    if (info.type === 'paragraph' && (ownNumPrs.has(styleId) || parent?.numPr)) {
      info.numPr = mergeNumPr(ownNumPrs.get(styleId) ?? {}, parent?.numPr)
    }
    return info
  }
  for (const styleId of styles.keys()) resolve(styleId, new Set())

  if (
    docDefaults &&
    (docDefaults.indentLeftTwips !== undefined ||
      docDefaults.indentRightTwips !== undefined ||
      docDefaults.indentFirstLineTwips !== undefined ||
      docDefaults.indentChars)
  ) {
    for (const info of styles.values()) {
      if (info.type !== 'paragraph') continue
      const d: StyleDisplay = { ...info.display }
      if (d.indentLeftTwips === undefined && docDefaults.indentLeftTwips !== undefined)
        d.indentLeftTwips = docDefaults.indentLeftTwips
      if (d.indentRightTwips === undefined && docDefaults.indentRightTwips !== undefined)
        d.indentRightTwips = docDefaults.indentRightTwips
      if (d.indentFirstLineTwips === undefined && docDefaults.indentFirstLineTwips !== undefined)
        d.indentFirstLineTwips = docDefaults.indentFirstLineTwips
      if (docDefaults.indentChars)
        d.indentChars = d.indentChars
          ? mergeCharIndents(docDefaults.indentChars, d.indentChars)
          : docDefaults.indentChars
      info.display = d
    }
  }
  if (docDefaults?.borderSides) {
    for (const info of styles.values()) {
      if (info.type !== 'paragraph') continue
      info.display = {
        ...info.display,
        borderSides: { ...docDefaults.borderSides, ...info.display?.borderSides },
      }
    }
  }

  const RUN_KEYS = [
    'sizeHalfPoints',
    'color',
    'bold',
    'italic',
    'boldCs',
    'italicCs',
    'sizeCsHalfPoints',
    'rtl',
    'underline',
    'strike',
    'font',
    'fontAscii',
    'eastAsiaFont',
    'csFont',
    'caps',
    'bdr',
    'shading',
    'textOutline',
  ] as const
  for (const [fromId, toId] of linkedIds) {
    const a = styles.get(fromId)
    const b = styles.get(toId)
    if (!a || !b) continue

    const back = linkedIds.get(toId)
    if (back !== undefined && back !== fromId) continue
    for (const [self, other] of [
      [a, b],
      [b, a],
    ] as const) {
      if (self.type !== 'character' || other.type !== 'paragraph') continue
      const fill: Partial<StyleDisplay> = {}
      for (const key of RUN_KEYS) {
        if (self.display?.[key] === undefined && other.display?.[key] !== undefined) {
          ;(fill as Record<string, unknown>)[key] = other.display[key]
        }
      }
      if (Object.keys(fill).length > 0) self.display = { ...fill, ...(self.display ?? {}) }
    }
    if (a.type === 'character' && b.type === 'paragraph') a.linkedCharShell = true
    if (b.type === 'character' && a.type === 'paragraph') b.linkedCharShell = true
  }

  return { styles, docDefaults }
}

function mergeTableDisplay(
  parent: TableStyleDisplay,
  child: TableStyleDisplay | undefined,
): TableStyleDisplay | undefined {
  const merged: TableStyleDisplay = { ...parent, ...(child ?? {}) }
  const DEEP = [
    'wholeTable',
    'firstRow',
    'firstCol',
    'lastCol',
    'lastRow',
    'band1Horz',
    'band2Horz',
    'paraSpacing',
  ] as const
  for (const key of DEEP) {
    const a = parent[key] as Record<string, unknown> | undefined
    const b = child?.[key] as Record<string, unknown> | undefined
    if (!a && !b) continue
    const m: Record<string, unknown> = { ...(a ?? {}), ...(b ?? {}) }
    for (const side of ['borders', 'cellMarTwips']) {
      if (a?.[side] && b?.[side]) {
        m[side] = { ...(a[side] as object), ...(b[side] as object) }
      }
    }
    merged[key] = m as never
  }
  return Object.keys(merged).length > 0 ? merged : undefined
}

function tableParaProps(pPr: XNode | undefined): Pick<TableCondFormat, 'paraSpacing' | 'paraJc'> {
  const out: Pick<TableCondFormat, 'paraSpacing' | 'paraJc'> = {}
  if (!pPr) return out
  const jc = attrsOf(findChild(pPr, 'w:jc') ?? {})['w:val']
  if (jc) out.paraJc = jc
  const spacing = findChild(pPr, 'w:spacing')
  if (spacing) {
    const a = attrsOf(spacing)
    const ps: NonNullable<TableCondFormat['paraSpacing']> = {}
    const before = parseInt(a['w:before'] ?? '', 10)
    if (before >= 0 && a['w:before'] !== undefined) ps.beforeTwips = before
    const after = parseInt(a['w:after'] ?? '', 10)
    if (after >= 0 && a['w:after'] !== undefined) ps.afterTwips = after
    const line = lineTwipsOf(a['w:line'])
    if (line > 0) {
      ps.lineRawTwips = line
      const rule = (a['w:lineRule'] ?? 'auto') as 'auto' | 'atLeast' | 'exact'
      ps.lineRule = rule
      if (rule === 'auto') ps.lineSpacing = Math.round((line / 240) * 100) / 100
    }
    if (Object.keys(ps).length > 0) out.paraSpacing = ps
  }
  return out
}

function tableStyleDisplayOf(
  styleNode: XNode,
  theme?: ThemeColors | null,
  themeFonts?: ThemeFonts | null,
): TableStyleDisplay | undefined {
  const display: TableStyleDisplay = {}
  const shdFill = (node: XNode | undefined): string | undefined => {
    const fill = node ? attrsOf(findChild(node, 'w:shd') ?? {})['w:fill'] : undefined
    return fill && fill !== 'auto' ? stripHash(fill) : undefined
  }
  const baseFill = shdFill(findChild(styleNode, 'w:tcPr'))
  if (baseFill) display.fill = baseFill
  const szHalfOf = (rPr: XNode | undefined): number | undefined => {
    const val = parseInt(attrsOf(findChild(rPr ?? {}, 'w:sz') ?? {})['w:val'] ?? '', 10)
    return val > 0 ? val : undefined
  }
  const styleRPr = findChild(styleNode, 'w:rPr')
  if (styleRPr) {
    const wholeTable: NonNullable<TableStyleDisplay['wholeTable']> = {}
    const color = colorFrom(styleRPr, theme)
    if (color) wholeTable.color = color
    if (boolProp(styleRPr, 'w:b')) wholeTable.bold = true
    if (boolProp(styleRPr, 'w:i')) wholeTable.italic = true
    const sz = szHalfOf(styleRPr)
    if (sz) wholeTable.sizeHalfPoints = sz
    const kern = attrsOf(findChild(styleRPr, 'w:kern') ?? {})['w:val']
    if (kern !== undefined) wholeTable.kernHalfPoints = parseInt(kern, 10) || 0
    if (Object.keys(wholeTable).length > 0) display.wholeTable = wholeTable
  }
  for (const cond of findChildren(styleNode, 'w:tblStylePr')) {
    const type = attrsOf(cond)['w:type']
    const tcPr = findChild(cond, 'w:tcPr')
    const fill = shdFill(tcPr)
    if (type === 'firstRow' || type === 'firstCol' || type === 'lastCol' || type === 'lastRow') {
      const rPr = findChild(cond, 'w:rPr')
      const fmt: TableCondFormat = {}
      if (fill) fmt.fill = fill
      if (rPr && boolProp(rPr, 'w:b')) fmt.bold = true
      if (rPr && boolProp(rPr, 'w:i')) fmt.italic = true
      const color = colorFrom(rPr, theme)
      if (color) fmt.color = color
      const sz = szHalfOf(rPr)
      if (sz) fmt.sizeHalfPoints = sz
      if (rPr) {
        const capsOn = onOffOf(rPr, 'w:caps')
        const smallCapsOn = onOffOf(rPr, 'w:smallCaps')
        if (capsOn) fmt.caps = 'all'
        else if (smallCapsOn) fmt.caps = 'small'
        else if (capsOn === false || smallCapsOn === false) fmt.caps = 'none'
        const rf = themedRFonts(attrsOf(findChild(rPr, 'w:rFonts') ?? {}), themeFonts)
        if (rf.ascii) fmt.fontAscii = rf.ascii
        const spc = parseInt(attrsOf(findChild(rPr, 'w:spacing') ?? {})['w:val'] ?? '', 10)
        if (!Number.isNaN(spc)) fmt.charSpacingTwips = spc
      }
      const borders = mergedBorderLinesOf(tcPr, 'w:tcBorders', false)
      if (borders) fmt.borders = borders
      const tcMar = cellMarginsOf(findChild(tcPr ?? {}, 'w:tcMar'))
      if (tcMar) fmt.cellMarTwips = tcMar
      Object.assign(fmt, tableParaProps(findChild(cond, 'w:pPr')))
      if (Object.keys(fmt).length > 0) display[type] = fmt
    } else if (type === 'band1Horz' || type === 'band2Horz') {
      if (fill) display[type === 'band1Horz' ? 'band1Fill' : 'band2Fill'] = fill
      const fmt: TableCondFormat = {}
      const borders = mergedBorderLinesOf(tcPr, 'w:tcBorders', false)
      if (borders) fmt.borders = borders
      const tcMar = cellMarginsOf(findChild(tcPr ?? {}, 'w:tcMar'))
      if (tcMar) fmt.cellMarTwips = tcMar
      if (Object.keys(fmt).length > 0) display[type] = fmt
    }
  }
  const styleTblPr = findChild(styleNode, 'w:tblPr')
  const bandSize = rowBandSizeOf(styleTblPr)
  if (bandSize) display.rowBandSize = bandSize
  const borders = mergedBorderLinesOf(styleTblPr, 'w:tblBorders', true)
  if (borders) display.borders = borders
  const cellMar = cellMarginsOf(findChild(styleTblPr ?? {}, 'w:tblCellMar'))
  if (cellMar) display.cellMarTwips = cellMar
  Object.assign(display, tableParaProps(findChild(styleNode, 'w:pPr')))
  return Object.keys(display).length > 0 ? display : undefined
}

export function styleRunFormat(
  display: StyleDisplay | undefined,
  cs: boolean,
): Pick<StyleDisplay, 'bold' | 'italic' | 'sizeHalfPoints'> {
  if (!display) return {}
  return cs
    ? { bold: display.boldCs, italic: display.italicCs, sizeHalfPoints: display.sizeCsHalfPoints }
    : { bold: display.bold, italic: display.italic, sizeHalfPoints: display.sizeHalfPoints }
}

export type CsFormat = { sizeHalfPoints: number; bold: boolean; italic: boolean }

export function paraCsFormat(
  paraStyle: StyleDisplay | undefined,
  docDefaults: DocDefaults | undefined,
): CsFormat {
  const p = styleRunFormat(paraStyle, true)
  return {
    sizeHalfPoints: p.sizeHalfPoints ?? docDefaults?.sizeCsHalfPoints ?? 20,
    bold: p.bold ?? docDefaults?.boldCs ?? false,
    italic: p.italic ?? docDefaults?.italicCs ?? false,
  }
}

export function runBorderOf(bdrNode: XNode): Run['bdr'] {
  const bdr = attrsOf(bdrNode)
  if (!bdr['w:val'] || bdr['w:val'] === 'none' || bdr['w:val'] === 'nil') return undefined
  return {
    val: bdr['w:val'],
    sz: parseInt(bdr['w:sz'] ?? '', 10) || 4,
    ...(bdr['w:color'] && bdr['w:color'] !== 'auto' ? { color: stripHash(bdr['w:color']) } : {}),
    ...(parseInt(bdr['w:space'] ?? '', 10) > 0 ? { space: parseInt(bdr['w:space'], 10) } : {}),
  }
}

function styleDisplayOf(
  styleNode: XNode,
  theme?: ThemeColors | null,
  themeFonts?: ThemeFonts | null,
): StyleDisplay | undefined {
  const display: StyleDisplay = {}
  const rPr = findChild(styleNode, 'w:rPr')
  if (rPr) {
    const sz = attrsOf(findChild(rPr, 'w:sz') ?? {})['w:val']
    if (sz) display.sizeHalfPoints = parseInt(sz, 10) || undefined
    const color = colorFrom(rPr, theme) ?? autoColorOf(rPr)
    if (color) display.color = color
    const bold = onOffOf(rPr, 'w:b')
    if (bold !== undefined) display.bold = bold
    const italic = onOffOf(rPr, 'w:i')
    if (italic !== undefined) display.italic = italic

    const boldCs = onOffOf(rPr, 'w:bCs')
    if (boldCs !== undefined) display.boldCs = boldCs
    const italicCs = onOffOf(rPr, 'w:iCs')
    if (italicCs !== undefined) display.italicCs = italicCs
    const szCs = attrsOf(findChild(rPr, 'w:szCs') ?? {})['w:val']
    if (szCs) display.sizeCsHalfPoints = parseInt(szCs, 10) || undefined
    const rtl = onOffOf(rPr, 'w:rtl')
    if (rtl !== undefined) display.rtl = rtl
    const u = attrsOf(findChild(rPr, 'w:u') ?? {})['w:val']
    if (u) display.underline = u !== 'none'
    const strike = onOffOf(rPr, 'w:strike')
    if (strike !== undefined) display.strike = strike
    const bdrNode = findChild(rPr, 'w:bdr')
    const bdr = bdrNode ? runBorderOf(bdrNode) : undefined
    if (bdr) display.bdr = bdr
    const rf = themedRFonts(attrsOf(findChild(rPr, 'w:rFonts') ?? {}), themeFonts)
    const font = rf.eastAsia ?? rf.ascii
    if (rf.ascii) display.fontAscii = rf.ascii
    if (rf.eastAsia && !rf.eaSlotEmpty) display.eastAsiaFont = rf.eastAsia
    if (rf.cs) display.csFont = rf.cs
    if (font) display.font = font
    if (rf.eaSlotEmpty && font && font === rf.eastAsia) display.eaSlotEmpty = true
    const spc = parseInt(attrsOf(findChild(rPr, 'w:spacing') ?? {})['w:val'] ?? '', 10)
    if (!Number.isNaN(spc)) display.charSpacingTwips = spc
    const kern = attrsOf(findChild(rPr, 'w:kern') ?? {})['w:val']
    if (kern !== undefined) display.kernHalfPoints = parseInt(kern, 10) || 0
    const eaLang = attrsOf(findChild(rPr, 'w:lang') ?? {})['w:eastAsia']
    if (eaLang) display.eastAsiaLang = eaLang
    const capsOn = onOffOf(rPr, 'w:caps')
    const smallCapsOn = onOffOf(rPr, 'w:smallCaps')
    if (capsOn) display.caps = 'all'
    else if (smallCapsOn) display.caps = 'small'
    else if (capsOn === false || smallCapsOn === false) display.caps = 'none'
    const shading = shdDisplayFill(findChild(rPr, 'w:shd'), theme)
    if (shading) display.shading = shading
    const outline = w14TextOutlineOf(rPr, theme)
    if (outline) display.textOutline = outline

    const vanish = onOffOf(rPr, 'w:vanish')
    if (vanish !== undefined && onOffOf(rPr, 'w:specVanish') !== true) display.vanish = vanish
  }
  const pPr = findChild(styleNode, 'w:pPr')
  if (pPr) {
    const spacing = attrsOf(findChild(pPr, 'w:spacing') ?? {})
    const line = lineTwipsOf(spacing['w:line'])
    if (line > 0) {
      const rule = (spacing['w:lineRule'] ?? 'auto') as 'auto' | 'atLeast' | 'exact'
      display.lineRule = rule
      display.lineRawTwips = line
      if (rule === 'auto') {
        display.lineSpacing = line / 240
      }
    }
    if (spacing['w:before'] !== undefined) {
      display.spaceBeforeTwips = parseInt(spacing['w:before'], 10) || 0
    }
    if (spacing['w:after'] !== undefined) {
      display.spaceAfterTwips = parseInt(spacing['w:after'], 10) || 0
    }

    if (spacing['w:beforeAutospacing'] !== undefined)
      display.spaceBeforeAuto =
        spacing['w:beforeAutospacing'] === '1' || spacing['w:beforeAutospacing'] === 'true'
    if (spacing['w:afterAutospacing'] !== undefined)
      display.spaceAfterAuto =
        spacing['w:afterAutospacing'] === '1' || spacing['w:afterAutospacing'] === 'true'
    if (boolProp(pPr, 'w:keepNext')) display.keepNext = true
    if (boolProp(pPr, 'w:keepLines')) display.keepLines = true
    {
      const sln = onOffOf(pPr, 'w:suppressLineNumbers')
      if (sln !== undefined) display.suppressLineNumbers = sln
    }
    {
      const pbb = onOffOf(pPr, 'w:pageBreakBefore')
      if (pbb !== undefined) display.pageBreakBefore = pbb
    }
    {
      const wc = onOffOf(pPr, 'w:widowControl')
      if (wc !== undefined) display.widowControl = wc
    }
    {
      const sah = onOffOf(pPr, 'w:suppressAutoHyphens')
      if (sah !== undefined) display.suppressAutoHyphens = sah
    }
    {

      const ctx = onOffOf(pPr, 'w:contextualSpacing')
      if (ctx !== undefined) display.contextualSpacing = ctx
    }
    const autoSpace = autoSpaceFlagsOf(pPr)
    if (autoSpace.de !== undefined) display.autoSpaceDE = autoSpace.de
    if (autoSpace.dn !== undefined) display.autoSpaceDN = autoSpace.dn
    const wordWrap = onOffOf(pPr, 'w:wordWrap')
    if (wordWrap !== undefined) display.wordWrap = wordWrap
    const overflowPunct = onOffOf(pPr, 'w:overflowPunct')
    if (overflowPunct !== undefined) display.overflowPunct = overflowPunct
    const jc = attrsOf(findChild(pPr, 'w:jc') ?? {})['w:val']
    if (jc === 'center' || jc === 'right' || jc === 'left' || jc === 'justify') display.align = jc
    else if (jc === 'both' || /kashida$|^thaiDistribute$/i.test(jc ?? '')) display.align = 'justify'
    else if (jc === 'distribute') display.align = 'distribute'
    const bidi = onOffOf(pPr, 'w:bidi')
    if (bidi !== undefined) display.bidi = bidi
    const shd = findChild(pPr, 'w:shd')
    const shdDisp = shdDisplayFill(shd, theme)
    if (shdDisp) display.shadingFill = shdDisp
    else if (shd) display.shadingFill = 'auto'
    const borderSides = paraBorderSidesOf(pPr, theme)
    if (borderSides) display.borderSides = borderSides
    const stops = tabStopsOf(pPr)
    if (stops) display.tabStops = stops
    const ind = findChild(pPr, 'w:ind')
    if (ind) {
      const { left, right, firstLine } = indentTwipsOf(ind)
      if (left !== undefined) display.indentLeftTwips = left
      if (right !== undefined) display.indentRightTwips = right
      if (firstLine !== undefined) display.indentFirstLineTwips = firstLine

      const chars = charIndentsOf(ind)
      if (chars) display.indentChars = chars
    }
  }
  return Object.keys(display).length > 0 ? display : undefined
}
