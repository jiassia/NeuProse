import type {
  ParsedDoc,
  SectionInfo,
  SectionSettings,
  DocGrid,
  NoteProps,
  LineNumbering,
} from './types'
import { onOffTagIn } from './parse-xml-text'

export const DEFAULT_SECTION: SectionSettings = {
  pageWidth: 12240,
  pageHeight: 15840,
  orientation: 'portrait',
  marginTop: 1440,
  marginRight: 1440,
  marginBottom: 1440,
  marginLeft: 1440,
  pageBorder: false,
  columns: 1,
  headerDist: 720,
  footerDist: 720,
}

function vAlignOf(xml: string): 'center' | 'both' | 'bottom' | undefined {
  const v = strAttr(/<w:vAlign[^>]*\/?>/.exec(xml)?.[0] ?? '', 'w:val')
  return v === 'center' || v === 'both' || v === 'bottom' ? v : undefined
}

function strAttr(tag: string, name: string): string | undefined {
  return new RegExp(`${name}\\s*=\\s*["']([^"']*)["']`).exec(tag)?.[1]
}

function intAttr(tag: string, name: string, fallback: number): number {
  const m = new RegExp(`${name}=["'](-?\\d+(?:\\.\\d+)?)["']`).exec(tag)
  const v = m ? Math.round(parseFloat(m[1])) : NaN
  return Number.isFinite(v) ? v : fallback
}

function hasVisiblePageBorder(xml: string): boolean {
  const pgBorders = /<w:pgBorders[^>]*\/>|<w:pgBorders[\s\S]*?<\/w:pgBorders>/.exec(xml)?.[0]
  if (!pgBorders) return false
  const sides = pgBorders.match(/<w:(?:top|left|bottom|right)\b[^>]*\/?>/g) ?? []
  return sides.some((side) => {
    const val = strAttr(side, 'w:val')
    return val !== undefined && val !== 'none' && val !== 'nil'
  })
}

function onOffAttr(tag: string, attr: string): boolean {
  const v = strAttr(tag, attr)
  return v === '1' || v === 'true' || v === 'on'
}

export const LINE_BORDER_VALS = new Set([
  'single',
  'thick',
  'double',
  'dotted',
  'dashed',
  'dotDash',
  'dotDotDash',
  'triple',
  'thinThickSmallGap',
  'thickThinSmallGap',
  'thinThickThinSmallGap',
  'thinThickMediumGap',
  'thickThinMediumGap',
  'thinThickThinMediumGap',
  'thinThickLargeGap',
  'thickThinLargeGap',
  'thinThickThinLargeGap',
  'wave',
  'doubleWave',
  'dashSmallGap',
  'dashDotStroked',
  'threeDEmboss',
  'threeDEngrave',
  'outset',
  'inset',
])

function pageBorderPropsOf(xml: string): SectionSettings['pageBorderProps'] {
  const pgBorders = /<w:pgBorders[^>]*\/>|<w:pgBorders[\s\S]*?<\/w:pgBorders>/.exec(xml)?.[0]
  if (!pgBorders || !hasVisiblePageBorder(xml)) return undefined
  const display = strAttr(pgBorders, 'w:display') as 'firstPage' | 'notFirstPage' | undefined
  const offsetFrom = strAttr(pgBorders, 'w:offsetFrom') as 'page' | 'text' | undefined
  const zOrder = /\bw:zOrder\s*=\s*["']back["']/.test(pgBorders) ? 'back' : undefined
  let spacePt = 0
  let widthPt = 0
  let color: string | undefined
  const sides: NonNullable<SectionSettings['pageBorderProps']>['sides'] = {}
  for (const side of pgBorders.match(/<w:(?:top|left|bottom|right)\b[^>]*\/?>/g) ?? []) {
    const val = strAttr(side, 'w:val')
    if (!val || val === 'none' || val === 'nil') continue
    const name = /<w:(top|left|bottom|right)\b/.exec(side)![1] as keyof typeof sides
    const sideColor = /w:color\s*=\s*["']([0-9A-Fa-f]{6})["']/.exec(side)?.[1]

    const art = !LINE_BORDER_VALS.has(val)
    const sz = intAttr(side, 'w:sz', 0)
    sides[name] = {
      val,
      widthPt: art ? sz : sz / 8,
      spacePt: intAttr(side, 'w:space', 0),
      ...(sideColor ? { color: sideColor } : {}),
      ...(art ? { art } : {}),
      ...(onOffAttr(side, 'w:shadow') ? { shadow: true } : {}),
      ...(onOffAttr(side, 'w:frame') ? { frame: true } : {}),
    }
    spacePt = Math.max(spacePt, intAttr(side, 'w:space', 0))
    widthPt = Math.max(widthPt, sides[name]!.widthPt)
    color ??= sideColor
  }
  return {
    ...(display ? { display } : {}),
    ...(offsetFrom ? { offsetFrom } : {}),
    ...(zOrder ? { zOrder } : {}),
    spacePt,
    widthPt,
    ...(color ? { color } : {}),
    sides,
  }
}

export function sectionSettingsFromXml(
  xml: string,
  opts: { gutterAtTop?: boolean } = {},
): SectionSettings {
  const pgSz = /<w:pgSz[^>]*\/?>/.exec(xml)?.[0] ?? ''
  const pgMar = /<w:pgMar[^>]*\/?>/.exec(xml)?.[0] ?? ''

  let docGrid: DocGrid | undefined
  const docGridTag = /<w:docGrid[^>]*\/?>/.exec(xml)?.[0]
  if (docGridTag) {
    const gridType = (strAttr(docGridTag, 'w:type') ?? 'default') as DocGrid['type']
    const validTypes: DocGrid['type'][] = ['default', 'lines', 'linesAndChars', 'snapToChars']
    const linePitch = intAttr(docGridTag, 'w:linePitch', -1)
    const charSpace = intAttr(docGridTag, 'w:charSpace', Number.NaN)
    docGrid = {
      type: validTypes.includes(gridType) ? gridType : 'default',
      ...(linePitch >= 0 ? { linePitch } : {}),
      ...(Number.isFinite(charSpace) ? { charSpace } : {}),
    }
  }

  const colsElement = /<w:cols[^>]*>[\s\S]*?<\/w:cols>/.exec(xml)?.[0]
  const colWidths = (colsElement?.match(/<w:col [^>]*w:w=["'][\d.]+["'][^>]*>/g) ?? [])
    .map((tag) => intAttr(tag, 'w:w', 0))
    .filter((w) => w > 0)

  const pageBorderProps = pageBorderPropsOf(xml)
  const footnotePr = notePropsFromXml(xml, 'w:footnotePr')
  const endnotePr = notePropsFromXml(xml, 'w:endnotePr')
  const lineNumbers = lineNumberingOf(xml)
  const marginTop = intAttr(pgMar, 'w:top', DEFAULT_SECTION.marginTop)
  const marginBottom = intAttr(pgMar, 'w:bottom', DEFAULT_SECTION.marginBottom)

  const gutter = Math.max(0, intAttr(pgMar, 'w:gutter', 0))
  const gutterAtTop = gutter > 0 && !!opts.gutterAtTop

  return {
    pageWidth: intAttr(pgSz, 'w:w', DEFAULT_SECTION.pageWidth),
    pageHeight: intAttr(pgSz, 'w:h', DEFAULT_SECTION.pageHeight),
    orientation: strAttr(pgSz, 'w:orient') === 'landscape' ? 'landscape' : 'portrait',
    marginTop: Math.abs(marginTop) + (gutterAtTop ? gutter : 0),
    marginRight: intAttr(pgMar, 'w:right', DEFAULT_SECTION.marginRight),
    marginBottom: Math.abs(marginBottom),
    marginLeft: intAttr(pgMar, 'w:left', DEFAULT_SECTION.marginLeft) + (gutterAtTop ? 0 : gutter),
    ...(marginTop < 0 ? { marginTopFixed: true } : {}),
    ...(marginBottom < 0 ? { marginBottomFixed: true } : {}),
    ...(gutter > 0 ? { gutter } : {}),
    ...(gutterAtTop ? { gutterAtTop: true } : {}),
    headerDist: intAttr(pgMar, 'w:header', 720),
    footerDist: intAttr(pgMar, 'w:footer', 720),
    ...(vAlignOf(xml) ? { vAlign: vAlignOf(xml) } : {}),
    pageBorder: hasVisiblePageBorder(xml),
    ...(pageBorderProps ? { pageBorderProps } : {}),
    columns: intAttr(/<w:cols[^>]*\/?>/.exec(xml)?.[0] ?? '', 'w:num', 1),
    colSpace: intAttr(/<w:cols[^>]*\/?>/.exec(xml)?.[0] ?? '', 'w:space', 720),
    ...(colWidths.length >= 2 ? { colWidths } : {}),
    ...(lineNumbers ? { lineNumbers } : {}),
    ...(onOffTagIn(xml, 'w:bidi') ? { bidi: true } : {}),
    ...(docGrid ? { docGrid } : {}),
    ...(textDirectionOf(xml) ? { textDirection: textDirectionOf(xml) } : {}),
    ...(footnotePr ? { footnotePr } : {}),
    ...(endnotePr ? { endnotePr } : {}),
  }
}

export function notePropsFromXml(
  xml: string,
  tag: 'w:footnotePr' | 'w:endnotePr',
): NoteProps | undefined {
  const el = new RegExp(`<${tag}>([\\s\\S]*?)</${tag}>`).exec(xml)?.[1]
  if (!el) return undefined
  const val = (name: string) => {
    const tag = new RegExp(`<w:${name}\\b[^>]*\\/?>`).exec(el)?.[0] ?? ''
    return strAttr(tag, 'w:val')
  }
  const pos = val('pos')
  const numFmt = val('numFmt')
  const numStart = val('numStart')
  const numRestart = val('numRestart')
  const out: NoteProps = {
    ...(pos === 'pageBottom' || pos === 'beneathText' || pos === 'sectEnd' || pos === 'docEnd'
      ? { pos }
      : {}),
    ...(numFmt ? { numFmt } : {}),
    ...(numStart && /^\d+$/.test(numStart) ? { numStart: parseInt(numStart, 10) } : {}),
    ...(numRestart === 'continuous' || numRestart === 'eachSect' || numRestart === 'eachPage'
      ? { numRestart }
      : {}),
  }
  return Object.keys(out).length > 0 ? out : undefined
}

const LINE_NUMBER_TAG = /<w:lnNumType(?=[\s/>])[^>]*(?:\/>|>[\s\S]*?<\/w:lnNumType>)/
export const CONTINUOUS_LINE_NUMBERING_XML = '<w:lnNumType w:countBy="1" w:start="0" w:restart="continuous"/>'

export function lineNumberingXmlOf(xml: string): string | null {
  return LINE_NUMBER_TAG.exec(xml.split(/<w:sectPrChange(?=[\s/>])/, 1)[0]!)?.[0] ?? null
}

export function lineNumberingOf(xml: string): LineNumbering | undefined {
  const tag = lineNumberingXmlOf(xml)
  if (!tag) return undefined
  const restart = strAttr(tag, 'w:restart')
  const distance = intAttr(tag, 'w:distance', -1)
  return {
    countBy: Math.max(1, intAttr(tag, 'w:countBy', 1)),

    start: Math.max(0, intAttr(tag, 'w:start', 0)) + 1,
    ...(distance >= 0 ? { distance } : {}),
    restart: restart === 'continuous' || restart === 'newSection' ? restart : 'newPage',
  }
}

export function applyLineNumberingOverrides(xml: string, overrides: ReadonlyArray<string | null | undefined>): string {
  const tags = /<\/?w:sectPr(?=[\s/>])[^>]*>/g
  const segments: Array<{ start: number; end: number }> = []
  let depth = 0
  let start = 0
  for (const match of xml.matchAll(tags)) {
    if (match[0].startsWith('</')) {
      if (--depth === 0) segments.push({ start, end: match.index + match[0].length })
    } else if (match[0].endsWith('/>')) {
      if (depth === 0) segments.push({ start: match.index, end: match.index + match[0].length })
    } else if (depth++ === 0) start = match.index
  }
  if (!segments.length && overrides.length === 1) {
    const tag = overrides[0]
    return tag ? xml.replace('</w:body>', () => `<w:sectPr>${tag}</w:sectPr></w:body>`) : xml
  }
  if (depth || segments.length !== overrides.length)
    throw new Error('Word section boundaries changed before saving line numbering.')
  for (let index = segments.length - 1; index >= 0; index--) {
    const tag = overrides[index]
    if (tag === undefined) continue
    const { start, end } = segments[index]!
    const raw = xml.slice(start, end)
    const old = lineNumberingXmlOf(raw)
    const next = old ? raw.replace(old, () => tag ?? '') : tag
      ? (raw.endsWith('/>') ? injectIntoSectPr(raw, tag) :
        insertBefore(raw, tag, /<w:(?:pgNumType|cols|formProt|vAlign|noEndnote|titlePg|textDirection|bidi|rtlGutter|docGrid|printerSettings|sectPrChange)[\s/>]/))
      : raw
    xml = xml.slice(0, start) + next + xml.slice(end)
  }
  return xml
}

function textDirectionOf(xml: string): string | undefined {
  const val = strAttr(/<w:textDirection[^>]*\/?>/.exec(xml)?.[0] ?? '', 'w:val')
  return val && val !== 'lrTb' ? val : undefined
}

export function readSectionSettings(parsed: ParsedDoc): SectionSettings {
  const sectBlock = parsed.blocks.find((b) => b.hidden && b.originalXml?.includes('<w:sectPr'))
  return sectionSettingsFromXml(sectBlock?.originalXml ?? '', { gutterAtTop: parsed.gutterAtTop })
}

const SECT_PR_RE = /<w:sectPr[^>]*\/>|<w:sectPr[\s\S]*?<\/w:sectPr>/

export function xmlFlagOn(xml: string, tag: string): boolean {
  for (const m of xml.matchAll(new RegExp(`<${tag}(?=[\\s/>])[^>]*>`, 'g'))) {
    const val = strAttr(m[0], 'w:val')
    if (val === undefined || !/^(?:0|false|off)$/.test(val)) return true
  }
  return false
}

export function hfReferenceTags(xml: string, kind: 'header' | 'footer'): string[] {
  return (
    xml.match(
      new RegExp(`<w:${kind}Reference\\b[^>]*(?:\\/>|>\\s*<\\/w:${kind}Reference>)`, 'g'),
    ) ?? []
  )
}

export function hfReferenceType(tag: string): string | undefined {
  return /\bw:type\s*=\s*["']([^"']*)["']/.exec(tag)?.[1]
}

export function hfReferenceRId(tag: string): string | undefined {
  return /\br:id\s*=\s*["']([^"']+)["']/.exec(tag)?.[1]
}

function hfRefs(
  xml: string,
  kind: 'header' | 'footer',
): Partial<Record<'default' | 'first' | 'even', string>> {
  const refs: Partial<Record<'default' | 'first' | 'even', string>> = {}
  for (const ref of hfReferenceTags(xml, kind)) {
    const declared = hfReferenceType(ref)
    const type = declared === 'first' || declared === 'even' ? declared : 'default'
    const rId = hfReferenceRId(ref)
    if (rId) refs[type] = rId
  }
  return refs
}

export function sectionFromSectPr(
  sectPrXml: string,
  firstBlockIndex: number,
  lastBlockIndex: number,
  gutterAtTop?: boolean,
): SectionInfo {
  const pgNumTag = /<w:pgNumType[^>]*\/?>/.exec(sectPrXml)?.[0] ?? ''
  const type = strAttr(/<w:type[^>]*\/?>/.exec(sectPrXml)?.[0] ?? '', 'w:val')
  const startType =
    type === 'continuous' ||
    type === 'evenPage' ||
    type === 'oddPage' ||
    type === 'nextColumn' ||
    type === 'nextPage'
      ? type
      : 'nextPage'
  const pgNumStart = /w:start\s*=\s*["'](\d+)["']/.exec(pgNumTag)?.[1]
  const pgNumFmt = /w:fmt\s*=\s*["']([^"']+)["']/.exec(pgNumTag)?.[1]
  return {
    settings: sectionSettingsFromXml(sectPrXml, { gutterAtTop }),
    startType,
    firstBlockIndex,
    lastBlockIndex,
    sectPrXml,
    titlePg: xmlFlagOn(sectPrXml, 'w:titlePg'),
    ...(pgNumStart !== undefined ? { pageNumberStart: parseInt(pgNumStart, 10) } : {}),
    ...(pgNumFmt !== undefined ? { pageNumberFmt: pgNumFmt } : {}),
    headerRefs: hfRefs(sectPrXml, 'header'),
    footerRefs: hfRefs(sectPrXml, 'footer'),
  }
}

function stripElement(xml: string, tag: string): string {
  return xml.replace(new RegExp(`<${tag}[^>]*\\/>|<${tag}[^>]*>[\\s\\S]*?<\\/${tag}>`, 'g'), '')
}

export function applyPageNumType(
  sectPrXml: string,
  fmt: string | undefined,
  start: number | undefined,
): string {
  const xml = stripElement(sectPrXml, 'w:pgNumType')
  if (fmt === undefined && start === undefined) return xml
  const tag = `<w:pgNumType${fmt !== undefined ? ` w:fmt="${fmt}"` : ''}${start !== undefined ? ` w:start="${start}"` : ''}/>`
  return insertBefore(xml, tag, PG_NUM_TYPE_FOLLOWERS)
}

export function injectIntoSectPr(xml: string, tag: string): string {
  const m = /<w:sectPr(?:\s[^>]*?)?\/>|<w:sectPr(?:\s[^>]*?)?>/.exec(xml)
  if (!m) return xml
  const open = m[0].endsWith('/>') ? `${m[0].slice(0, -2)}>` : m[0]
  return xml.replace(m[0], () => `${open}${tag}${m![0].endsWith('/>') ? '</w:sectPr>' : ''}`)
}

const PG_NUM_TYPE_FOLLOWERS =
  /<w:(?:cols|formProt|vAlign|noEndnote|titlePg|textDirection|bidi|rtlGutter|docGrid|printerSettings)[\s/>]/
const TITLE_PG_FOLLOWERS = /<w:(?:textDirection|bidi|rtlGutter|docGrid|printerSettings)[\s/>]/

function insertBefore(sectPrXml: string, tag: string, followers: RegExp): string {
  const m = followers.exec(sectPrXml)
  if (m) return `${sectPrXml.slice(0, m.index)}${tag}${sectPrXml.slice(m.index)}`
  return sectPrXml.replace(/<\/w:sectPr>/, `${tag}</w:sectPr>`)
}

export function readSections(parsed: ParsedDoc): SectionInfo[] {
  const sections: SectionInfo[] = []
  let first = 0
  for (const block of parsed.blocks) {
    const xml = block.originalXml ?? ''
    if (block.docxIndex == null || !xml.includes('<w:sectPr')) continue
    const sectPrXml = SECT_PR_RE.exec(xml)?.[0]
    if (!sectPrXml) continue
    sections.push(sectionFromSectPr(sectPrXml, first, block.docxIndex, parsed.gutterAtTop))
    first = block.docxIndex + 1
  }
  if (sections.length === 0) {
    const last = parsed.blocks[parsed.blocks.length - 1]?.docxIndex ?? 0
    sections.push(sectionFromSectPr('', 0, last))
  }
  return sections
}

function roundColsInPlace(xml: string, cols: string): string {
  const rounded = cols.replace(
    / w:(num|space|w)="(\d+\.\d+)"/g,
    (_m, name: string, v: string) => ` w:${name}="${Math.round(parseFloat(v))}"`,
  )
  return rounded === cols ? xml : xml.replace(cols, rounded)
}

export function pageBordersXml(props: SectionSettings['pageBorderProps']): string {
  const sides = props?.sides
  if (props && !(sides && Object.keys(sides).length > 0)) return ''
  if (!props || !sides) {
    const side = (name: string) =>
      `<w:${name} w:val="single" w:sz="4" w:space="24" w:color="auto"/>`
    return (
      '<w:pgBorders w:offsetFrom="page">' +
      `${side('top')}${side('left')}${side('bottom')}${side('right')}` +
      '</w:pgBorders>'
    )
  }
  let out = '<w:pgBorders'
  if (props.zOrder === 'back') out += ' w:zOrder="back"'
  if (props.display) out += ` w:display="${props.display}"`
  out += ` w:offsetFrom="${props.offsetFrom ?? 'text'}">`
  for (const name of ['top', 'left', 'bottom', 'right'] as const) {
    const side = sides[name]
    if (!side) continue
    const sz = side.art ? Math.round(side.widthPt) : Math.round(side.widthPt * 8)
    out += `<w:${name} w:val="${side.val}" w:sz="${sz}" w:space="${Math.round(side.spacePt)}"`
    out += ` w:color="${side.color ?? 'auto'}"`
    if (side.shadow) out += ' w:shadow="1"'
    if (side.frame) out += ' w:frame="1"'
    out += '/>'
  }
  return out + '</w:pgBorders>'
}

export function applySectionSettings(sectPrXml: string, settings: SectionSettings): string {
  const orient = settings.orientation === 'landscape' ? ' w:orient="landscape"' : ''
  const pgSz = `<w:pgSz w:w="${settings.pageWidth}" w:h="${settings.pageHeight}"${orient}/>`
  let xml = sectPrXml
  if (/<w:pgSz[^>]*\/?>/.test(xml)) {
    xml = xml.replace(/<w:pgSz[^>]*\/?>/, pgSz)
  } else {
    xml = injectIntoSectPr(xml, pgSz)
  }
  const replaceMarAttr = (tag: string, name: string, value: number): string => {
    if (new RegExp(`${name}="`).test(tag)) {
      return tag.replace(new RegExp(`${name}="-?[\\d.]+"`), `${name}="${value}"`)
    }
    return tag.replace(/\/>$/, ` ${name}="${value}"/>`)
  }
  const marMatch = /<w:pgMar[^>]*\/>/.exec(xml)
  if (marMatch) {
    let tag = marMatch[0]

    const gutter = settings.gutter ?? 0
    const top = Math.max(0, settings.marginTop - (settings.gutterAtTop ? gutter : 0))
    tag = replaceMarAttr(tag, 'w:top', settings.marginTopFixed ? -top : top)
    tag = replaceMarAttr(tag, 'w:right', settings.marginRight)
    tag = replaceMarAttr(
      tag,
      'w:bottom',
      settings.marginBottomFixed ? -settings.marginBottom : settings.marginBottom,
    )
    tag = replaceMarAttr(
      tag,
      'w:left',
      Math.max(0, settings.marginLeft - (settings.gutterAtTop ? 0 : gutter)),
    )
    if (settings.headerDist !== undefined)
      tag = replaceMarAttr(tag, 'w:header', settings.headerDist)
    if (settings.footerDist !== undefined)
      tag = replaceMarAttr(tag, 'w:footer', settings.footerDist)
    if (settings.gutter !== undefined) tag = replaceMarAttr(tag, 'w:gutter', gutter)
    xml = xml.replace(marMatch[0], tag)
  } else {
    const gutter = settings.gutter ?? 0
    const pgMar =
      `<w:pgMar w:top="${settings.marginTop - (settings.gutterAtTop ? gutter : 0)}" w:right="${settings.marginRight}"` +
      ` w:bottom="${settings.marginBottom}" w:left="${settings.marginLeft - (settings.gutterAtTop ? 0 : gutter)}"` +
      ` w:header="708" w:footer="708" w:gutter="${gutter}"/>`
    xml = xml.replace(/<\/w:sectPr>/, `${pgMar}</w:sectPr>`)
  }

  xml = xml.replace(/<w:pgBorders[^>]*\/>|<w:pgBorders[\s\S]*?<\/w:pgBorders>/, '')
  if (settings.pageBorder) {
    const pgBorders = pageBordersXml(settings.pageBorderProps)
    if (pgBorders) xml = xml.replace(/(<w:pgMar[^>]*\/>)/, `$1${pgBorders}`)
  }

  const colsMatch = /<w:cols[^>]*\/>|<w:cols[^>]*>[\s\S]*?<\/w:cols>/.exec(xml)
  const numAttr = settings.columns > 1 ? ` w:num="${settings.columns}"` : ''
  const colsAnchor = (tag: string): string => {
    const anchor = /(<w:pgBorders[\s\S]*?<\/w:pgBorders>|<w:pgMar[^>]*\/>)/.exec(xml)
    if (anchor) return xml.replace(anchor[0], `${anchor[0]}${tag}`)
    return xml.replace(/<\/w:sectPr>/, `${tag}</w:sectPr>`)
  }
  if (
    settings.colWidths !== undefined &&
    settings.columns > 1 &&
    settings.colWidths.length === settings.columns
  ) {

    const currentWidths = (colsMatch?.[0].match(/<w:col [^>]*w:w=["'][\d.]+["'][^>]*>/g) ?? []).map(
      (t) => intAttr(t, 'w:w', 0),
    )
    const unchanged =
      colsMatch !== null &&
      intAttr(colsMatch[0], 'w:num', 1) === settings.columns &&
      currentWidths.length === settings.colWidths.length &&
      currentWidths.every((w, i) => w === settings.colWidths![i])
    if (!unchanged) {
      const space = settings.colSpace ?? 720
      const children = settings.colWidths
        .map((w, i) =>
          i < settings.colWidths!.length - 1
            ? `<w:col w:w="${w}" w:space="${space}"/>`
            : `<w:col w:w="${w}"/>`,
        )
        .join('')
      const tag = `<w:cols${numAttr} w:space="${space}" w:equalWidth="0">${children}</w:cols>`
      xml = colsMatch ? xml.replace(colsMatch[0], tag) : colsAnchor(tag)
    } else if (colsMatch) {
      xml = roundColsInPlace(xml, colsMatch[0])
    }
  } else if (colsMatch) {
    const openTag = /^<w:cols[^>]*>/.exec(colsMatch[0])?.[0] ?? colsMatch[0]
    const selfClosing = colsMatch[0].endsWith('/>')
    const currentNum = String(intAttr(openTag, 'w:num', 1))
    if (selfClosing || currentNum !== String(settings.columns)) {

      let tag = openTag.replace(/ w:num="[\d.]+"/, '').replace(/\/?>$/, '/>')
      if (numAttr) tag = tag.replace(/^<w:cols/, `<w:cols${numAttr}`)

      if (settings.colSpace !== undefined && settings.colSpace !== intAttr(tag, 'w:space', 720)) {
        tag = / w:space="[\d.]+"/.test(tag)
          ? tag.replace(/ w:space="[\d.]+"/, ` w:space="${settings.colSpace}"`)
          : tag.replace(/\/>$/, ` w:space="${settings.colSpace}"/>`)
      }
      xml = xml.replace(colsMatch[0], tag)
    } else {
      xml = roundColsInPlace(xml, colsMatch[0])
    }
  } else if (numAttr) {
    xml = colsAnchor(`<w:cols${numAttr} w:space="${settings.colSpace ?? 425}"/>`)
  }

  const BIDI_ELEMENT = /<w:bidi(?=[\s/>])[^>]*(?:\/>|>[\s\S]*?<\/w:bidi>)/i
  if (settings.bidi !== undefined) {
    const hasBidi = BIDI_ELEMENT.test(xml)
    if (settings.bidi && hasBidi && !onOffTagIn(xml, 'w:bidi')) {
      xml = xml.replace(BIDI_ELEMENT, '<w:bidi/>')
    } else if (settings.bidi && !hasBidi) {
      if (/<w:docGrid/.test(xml)) xml = xml.replace(/(<w:docGrid)/, '<w:bidi/>$1')
      else xml = xml.replace(/<\/w:sectPr>/, '<w:bidi/></w:sectPr>')
    } else if (!settings.bidi && hasBidi) {
      xml = xml.replace(BIDI_ELEMENT, '')
    }
  }
  return xml
}

export function applySectionStartType(
  sectPrXml: string,
  type: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage' | 'nextColumn',
): string {
  let xml = stripElement(sectPrXml, 'w:type')
  if (type === 'nextPage') return xml
  const tag = `<w:type w:val="${type}"/>`
  if (/<w:pgSz/.test(xml)) xml = xml.replace(/(<w:pgSz)/, `${tag}$1`)
  else xml = injectIntoSectPr(xml, tag)
  return xml
}

export function applyTitlePg(sectPrXml: string, on: boolean): string {
  const xml = stripElement(sectPrXml, 'w:titlePg')
  return on ? insertBefore(xml, '<w:titlePg/>', TITLE_PG_FOLLOWERS) : xml
}

export function readPageColor(parsed: ParsedDoc): string | null {
  const m = /<w:background[^>]*w:color="([0-9A-Fa-f]{6})"/.exec(parsed.internal.documentXml)
  return m ? m[1].toUpperCase() : null
}
