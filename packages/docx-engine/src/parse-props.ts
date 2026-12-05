import {
  attrsOf,
  childrenOf,
  findChild,
  findChildren,
  nameOf,
  textOf,
  xmlParser,
  type XNode,
} from './xml-utils'
import {
  EMU_PER_PX,
  decodeEntities,
  decodeNumericCharRefs,
  onOffOf,
  plainText,
  stripHash,
} from './parse-xml-text'
import type {
  Block,
  CellBorders,
  CellMargins,
  CharIndents,
  ParaBorderLine,
  ParaBorderSides,
  ParaFormat,
  RevisionInfo,
  Run,
  TableBorders,
  TableModel,
  ThemeColors,
  ThemeFonts,
} from './types'
import type { AutoSpace } from './types'
import { resolveThemeColor } from './theme'
import { isOn } from './checkbox-control'

export function staysVanished(xml: string): boolean {
  if (/<w:vanish\s[^>]*w:val=(?:"(?:0|false|none|off)"|'(?:0|false|none|off)')/i.test(xml))
    return false
  return !/<w:(?:drawing|pict|object|sectPr|bookmarkStart|commentRangeStart|commentRangeEnd)[\s/>]/.test(
    xml,
  )
}

export function allRunsVanished(node: XNode): boolean {
  for (const child of childrenOf(node)) {
    const name = nameOf(child)
    if (name === 'w:pPr' || name === 'w:rPr') continue
    if (name === 'w:r') {
      const rPr = findChild(child, 'w:rPr')
      if (!rPr || onOffOf(rPr, 'w:vanish') !== true || onOffOf(rPr, 'w:specVanish') === true)
        return false
      continue
    }
    if (!allRunsVanished(child)) return false
  }
  return true
}

const LAYOUT_RUN_CONTENT = /^w:(?:br|cr|tab|sym|footnoteReference|endnoteReference)$/

export function hasLayoutRunContent(node: XNode, pattern = LAYOUT_RUN_CONTENT): boolean {
  for (const child of childrenOf(node)) {
    const name = nameOf(child)
    if (name === 'w:pPr' || name === 'w:rPr') continue
    if (name !== undefined && pattern.test(name)) return true
    if (hasLayoutRunContent(child, pattern)) return true
  }
  return false
}

export const LAYOUT_RUN_CONTENT_BESIDES_BREAKS =
  /^w:(?:cr|tab|sym|footnoteReference|endnoteReference)$/

export function crossParaCommentMarkers(xml: string): {
  commentStarts: string[] | undefined
  commentEnds: string[] | undefined
} {
  const ids = (re: RegExp) => [...xml.matchAll(re)].map((m) => m[1])
  const starts = ids(/<w:commentRangeStart\b[^>]*\bw:id\s*=\s*["']([^"']+)["']/g)
  const ends = ids(/<w:commentRangeEnd\b[^>]*\bw:id\s*=\s*["']([^"']+)["']/g)
  const onlyStarts = starts.filter((id) => !ends.includes(id))
  const onlyEnds = ends.filter((id) => !starts.includes(id))
  return {
    commentStarts: onlyStarts.length ? onlyStarts : undefined,
    commentEnds: onlyEnds.length ? onlyEnds : undefined,
  }
}

export function bookmarkNamesOf(xml: string): {
  bookmarks: string[] | undefined
  hiddenBookmarks: string[] | undefined
} {
  const names: string[] = []
  const hidden: string[] = []
  for (const m of xml.matchAll(/<w:bookmarkStart [^>]*w:name=(?:"([^"]+)"|'([^']+)')/g)) {
    const name = decodeEntities(m[1] ?? m[2] ?? '')

    const list = name.startsWith('_') ? hidden : names
    if (!list.includes(name)) list.push(name)
  }
  return {
    bookmarks: names.length > 0 ? names : undefined,
    hiddenBookmarks: hidden.length > 0 ? hidden : undefined,
  }
}

export function rawPPrOf(xml: string): string | undefined {

  const openEnd = xml.indexOf('>') + 1
  if (openEnd === 0) return undefined

  const start = openEnd + (/^\s*/.exec(xml.slice(openEnd))?.[0].length ?? 0)
  if (!xml.startsWith('<w:pPr', start)) return undefined
  const re = /<w:pPr(?=[\s/>])|<\/w:pPr>/g
  re.lastIndex = start
  let depth = 0
  let match: RegExpExecArray | null
  while ((match = re.exec(xml)) !== null) {
    if (match[0] === '</w:pPr>') {
      depth--
      if (depth === 0) return xml.slice(start, match.index + match[0].length)
    } else {

      const gt = xml.indexOf('>', match.index)
      if (xml[gt - 1] === '/') {
        if (depth === 0) return xml.slice(start, gt + 1)
        continue
      }
      depth++
    }
  }
  return undefined
}

export function isThinRule(xml: string): boolean {
  const m = /<wp:extent cx="(\d+)" cy="(\d+)"/.exec(xml)
  if (!m) return false
  const cx = parseInt(m[1], 10)
  const cy = parseInt(m[2], 10)

  return cy <= 130000 && (cy > 0 || cx > 0)
}

export function ruleDisplayOf(
  xml: string,
): Pick<Block, 'ruleColorHex' | 'ruleThicknessPx' | 'ruleWidthPx'> {
  const out: Pick<Block, 'ruleColorHex' | 'ruleThicknessPx' | 'ruleWidthPx'> = {}
  const ln = /<a:ln\b[^>]*>[\s\S]*?<\/a:ln>/.exec(xml)?.[0]
  if (ln) {
    const color = /<a:solidFill>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(ln)?.[1]
    if (color) out.ruleColorHex = color.toUpperCase()
    const w = parseInt(/<a:ln\b[^>]*\bw="(\d+)"/.exec(ln)?.[1] ?? '', 10)
    if (Number.isFinite(w) && w > 0) out.ruleThicknessPx = Math.max(1, Math.round(w / EMU_PER_PX))
  }
  const cx = parseInt(/<wp:extent cx="(\d+)"/.exec(xml)?.[1] ?? '', 10)
  if (Number.isFinite(cx) && cx > 0) out.ruleWidthPx = Math.round(cx / EMU_PER_PX)
  return out
}

export function isInvisibleEmptyShape(xml: string): boolean {
  if (!xml.includes('<wps:wsp') || xml.includes('<a:blip') || plainText(xml).trim() !== '') {
    return false
  }
  let parsed: XNode[]
  try {
    parsed = xmlParser.parse(xml) as XNode[]
  } catch {
    return false
  }
  const shapes: XNode[] = []
  collectNodes(parsed, 'wps:wsp', shapes)
  if (shapes.length === 0) return false
  return shapes.every((shape) => {
    const spPr = findChild(shape, 'wps:spPr')
    if (!spPr || !findChild(spPr, 'a:noFill')) return false
    const ln = findChild(spPr, 'a:ln')
    if (!ln || !findChild(ln, 'a:noFill')) return false
    const effects = findChild(spPr, 'a:effectLst')
    return !effects || childrenOf(effects).length === 0
  })
}

export function isInvisibleVmlPict(xml: string): boolean {
  if (!/<v:(?:shapetype|shape|rect|roundrect|oval|line|polyline)\b/.test(xml)) return false
  if (xml.includes('<v:imagedata') || xml.includes('<w:txbxContent')) return false
  const shapes = xml.match(/<v:(?:shape|rect|roundrect|oval|line|polyline)\b[^>]*>/g) ?? []

  return shapes.every((tag) => {
    const style = /style="([^"]*)"/.exec(tag)?.[1] ?? ''
    if (/visibility:\s*hidden/.test(style)) return true
    const fill = /fillcolor="([^"]+)"/.exec(tag)?.[1]?.trim().toLowerCase()
    const unstroked = /\bstroked="(?:f|false|0)"/.test(tag)
    return unstroked && (fill === 'white' || fill === '#ffffff' || fill === '#fff')
  })
}

export function stripTextboxes(xml: string): string {
  return xml.includes('<w:txbxContent')
    ? xml.replace(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g, '')
    : xml
}

export function hostPageBreak(xml: string): boolean {
  return /<w:br\s[^>]*w:type="page"/.test(stripTextboxes(xml))
}

export function txbxHasStructuredContent(content: XNode): boolean {
  return childrenOf(content).some((c) => {
    const n = nameOf(c)
    return n === 'w:tbl' || n === 'w:sdt'
  })
}

export function collectNodes(nodes: XNode[], name: string, out: XNode[]): void {
  for (const node of nodes) {
    if (nameOf(node) === name) out.push(node)
    collectNodes(childrenOf(node), name, out)
  }
}

export function collectTopNodes(nodes: XNode[], name: string, out: XNode[]): void {
  for (const node of nodes) {
    if (nameOf(node) === name) {
      out.push(node)
      continue
    }
    collectTopNodes(childrenOf(node), name, out)
  }
}

export const JC_ALIGN: Record<string, ParaFormat['align']> = {
  left: 'left',
  start: 'left',
  center: 'center',
  right: 'right',
  end: 'right',
  both: 'justify',

  lowKashida: 'justify',
  mediumKashida: 'justify',
  highKashida: 'justify',
  thaiDistribute: 'justify',
  distribute: 'distribute',
}

export function autoSpaceFlagsOf(pPr: XNode): { de?: boolean; dn?: boolean } {
  return { de: onOffOf(pPr, 'w:autoSpaceDE'), dn: onOffOf(pPr, 'w:autoSpaceDN') }
}

export function autoSpaceMode(de?: boolean, dn?: boolean): AutoSpace | undefined {
  if (de === undefined && dn === undefined) return undefined
  if (de !== false && dn !== false) return true
  if (de === false && dn === false) return false
  return de === false ? 'digits' : 'latin'
}

export function tabStopsOf(pPr: XNode): import('./types').TabStop[] | undefined {
  const tabsEl = findChild(pPr, 'w:tabs')
  if (!tabsEl) return undefined
  const stops: import('./types').TabStop[] = []
  for (const tab of findChildren(tabsEl, 'w:tab')) {
    const attrs = attrsOf(tab)
    const pos = parseInt(attrs['w:pos'] ?? '', 10)
    const val = attrs['w:val'] ?? 'left'
    if (!Number.isFinite(pos)) continue
    const validVals = ['left', 'center', 'right', 'decimal', 'bar', 'clear'] as const
    const safeVal = validVals.includes(val as (typeof validVals)[number])
      ? (val as (typeof validVals)[number])
      : 'left'
    const stop: import('./types').TabStop = { pos, val: safeVal }
    const leader = attrs['w:leader']
    if (leader && leader !== 'none') {
      const validLeaders = ['dot', 'hyphen', 'underscore', 'heavy', 'middleDot'] as const
      if (validLeaders.includes(leader as (typeof validLeaders)[number])) {
        stop.leader = leader as (typeof validLeaders)[number]
      }
    }
    stops.push(stop)
  }
  return stops.length > 0 ? stops : undefined
}

export function ptabDisplayStops(pNode: XNode): import('./types').TabStop[] {
  const out: import('./types').TabStop[] = []
  const walk = (n: XNode): void => {
    for (const c of childrenOf(n)) {
      const name = nameOf(c)
      if (name === 'w:pPr') continue
      if (name === 'w:ptab') {
        const a = attrsOf(c)
        const align = a['w:alignment']
        if (align !== 'center' && align !== 'right') continue
        const stop: import('./types').TabStop = {
          pos: align === 'center' ? 50 : 100,
          val: align,
          rel: 'margin',
        }
        const leader = a['w:leader']
        if (
          leader === 'dot' ||
          leader === 'hyphen' ||
          leader === 'underscore' ||
          leader === 'heavy' ||
          leader === 'middleDot'
        ) {
          stop.leader = leader
        }
        out.push(stop)
      } else walk(c)
    }
  }
  walk(pNode)
  return out
}

export const SIMPLE_INLINE_FIELD_RE =
  /^\s*(?:(?:DATE|TIME|CREATEDATE|SAVEDATE|NUMPAGES|FILENAME|AUTHOR|PAGEREF|PAGE)\b|SEQ\s+(?:"(?:Figure|Fig\.?|Table|图|表)"|(?:Figure|Fig\.?|Table|图|表))(?=\s|$))/iu

export const MERGEFIELD_INSTR_RE = /^\s*MERGEFIELD\s+(?:"([^"]*)"|(\S+))/

export function fieldCharsBalanced(xml: string): boolean {
  let depth = 0
  const re = /<w:fldChar\b[^>]*\bw:fldCharType=(?:"(begin|end)"|'(begin|end)')/g
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    if ((m[1] ?? m[2]) === 'begin') depth++
    else if (--depth < 0) return false
  }
  return depth === 0
}

export const ZOTERO_INLINE_FIELD_RE =
  /^\s*(?:ADDIN\s+)?(?:ZOTERO_(?:ITEM|BIBL|TEMP)|CSL_(?:ITEM|BIBL|TEMP|CITATION|BIBLIOGRAPHY))\b/i

export function convertibleHyperlink(instr: string): { href: string; tooltip?: string } | null {
  const m = /^\s*HYPERLINK\s+"([^"\\]+)"\s*(?:\\o\s+"([^"]*)"\s*)?$/.exec(
    decodeNumericCharRefs(instr),
  )
  if (!m) return null
  return { href: m[1], ...(m[2] ? { tooltip: m[2] } : {}) }
}

export function onlyOleFields(xml: string): boolean {
  if (xml.includes('<w:fldSimple')) return false
  const instrs = fieldInstructions(xml)
  if (instrs.length === 0) return false
  return instrs.every((text) => /^\s*(EMBED|LINK)\b/.test(text))
}

function fieldsNested(xml: string): boolean {
  let depth = 0
  const re = /<w:fldChar\b[^>]*\bw:fldCharType=["'](begin|end)["']/g
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    if (m[1] === 'begin') {
      if (++depth > 1) return true
    } else depth--
  }
  return false
}

export function fieldInstructions(xml: string): string[] {
  const out: string[] = []
  const stack: { text: string; inResult: boolean }[] = []
  const re = /<w:fldChar\b[^>]*>|<w:instrText\b[^>]*>([\s\S]*?)<\/w:instrText>/g
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    if (m[0].startsWith('<w:instrText')) {
      const top = stack[stack.length - 1]
      if (top && !top.inResult) top.text += decodeEntities(m[1])
      else if (!top) out.push(decodeEntities(m[1]))
      continue
    }
    const type = /\bw:fldCharType\s*=\s*["'](begin|separate|end)["']/.exec(m[0])?.[1]
    if (type === 'begin') stack.push({ text: '', inResult: false })
    else if (type === 'separate') {
      const top = stack[stack.length - 1]
      if (top) top.inResult = true
    } else if (type === 'end') {
      const top = stack.pop()
      if (top) out.push(top.text)
    }
  }
  for (const open of stack) out.push(open.text)
  return out
}

export function onlyXeFields(xml: string): boolean {

  const simple = [...xml.matchAll(/<w:fldSimple\b([^>]*)>/g)].map(
    (m) => /\bw:instr="([^"]*)"/.exec(m[1])?.[1],
  )
  if (simple.some((instr) => instr === undefined)) return false
  const instrs = fieldInstructions(xml)
  if (instrs.length === 0 && simple.length === 0) return false
  if (!fieldCharsBalanced(xml)) return false
  // Normalize caption fields only in text paragraphs. Mixed drawing, field
  // and formula blocks must stay opaque to preserve their layout.
  if (/<(?:w:(?:drawing|pict|object)|m:oMath(?:Para)?)[\s>]/.test(xml) &&
      [...simple, ...instrs].some((instruction) => /^\s*SEQ\s/i.test(instruction ?? '')))
    return false

  if (instrs.some((text) => text.trim() === '') && fieldsNested(xml)) return false
  const simpleOk = simple.every((raw) => {
    const text = decodeEntities(raw!)
    return (
      /^\s*XE[\s"]/.test(text) ||
      /^\s*REF\s/.test(text) ||
      SIMPLE_INLINE_FIELD_RE.test(text) ||
      MERGEFIELD_INSTR_RE.test(text)
    )
  })
  if (!simpleOk) return false
  let checkboxInstrs = 0
  const ok = instrs.every((text) => {
    if (/^\s*FORMCHECKBOX\s*$/.test(text)) {
      checkboxInstrs++
      return true
    }
    return (
      text.trim() === '' ||
      /^\s*XE[\s"]/.test(text) ||
      /^\s*REF\s/.test(text) ||
      ZOTERO_INLINE_FIELD_RE.test(text) ||
      SIMPLE_INLINE_FIELD_RE.test(text) ||
      MERGEFIELD_INSTR_RE.test(text) ||
      convertibleHyperlink(text) !== null
    )
  })
  if (!ok) return false

  const checkBoxDefs = (xml.match(/<w:checkBox[\s/>]/g) ?? []).length
  return checkboxInstrs <= checkBoxDefs
}

export function checkboxStateOf(beginRun: XNode | null): { checked: boolean } | null {
  if (!beginRun) return null
  const ffData = findChild(findChild(beginRun, 'w:fldChar') ?? {}, 'w:ffData')
  const box = ffData ? findChild(ffData, 'w:checkBox') : undefined
  if (!box) return null
  const state = findChild(box, 'w:checked') ?? findChild(box, 'w:default')
  if (!state) return { checked: false }
  const val = attrsOf(state)['w:val']
  return { checked: isOn(val) }
}

export function indentTwipsOf(ind: XNode): { left?: number; right?: number; firstLine?: number } {
  const a = attrsOf(ind)
  const out: { left?: number; right?: number; firstLine?: number } = {}
  const left = parseInt(a['w:left'] ?? a['w:start'] ?? '', 10)
  if (Number.isFinite(left)) out.left = left
  const right = parseInt(a['w:right'] ?? a['w:end'] ?? '', 10)
  if (Number.isFinite(right)) out.right = right
  const firstLine = parseInt(a['w:firstLine'] ?? '', 10)
  const hanging = parseInt(a['w:hanging'] ?? '', 10)
  if (hanging > 0) out.firstLine = -hanging
  else if (firstLine > 0) out.firstLine = firstLine
  else if (Number.isFinite(firstLine) || Number.isFinite(hanging)) out.firstLine = 0
  return out
}

export function charIndentsOf(ind: XNode | undefined): CharIndents | undefined {
  if (!ind) return undefined
  const a = attrsOf(ind)
  const num = (v: string | undefined): number | undefined => {
    const n = parseInt(v ?? '', 10)
    return Number.isFinite(n) ? n : undefined
  }
  const chars: CharIndents = {}
  const left = num(a['w:leftChars'] ?? a['w:startChars'])
  if (left !== undefined) chars.left = left
  const right = num(a['w:rightChars'] ?? a['w:endChars'])
  if (right !== undefined) chars.right = right
  const firstLine = num(a['w:firstLineChars'])
  if (firstLine !== undefined && firstLine >= 0) chars.firstLine = firstLine
  const hanging = num(a['w:hangingChars'])
  if (hanging !== undefined && hanging >= 0) chars.hanging = hanging
  return Object.keys(chars).length > 0 ? chars : undefined
}

export function mergeCharIndents(
  base: CharIndents | undefined,
  over: CharIndents | undefined,
): CharIndents | undefined {
  if (!base) return over
  if (!over) return base
  const merged: CharIndents = { ...base }
  if (over.left !== undefined) merged.left = over.left
  if (over.right !== undefined) merged.right = over.right
  if (over.firstLine !== undefined || over.hanging !== undefined) {
    delete merged.firstLine
    delete merged.hanging
    if (over.firstLine !== undefined) merged.firstLine = over.firstLine
    if (over.hanging !== undefined) merged.hanging = over.hanging
  }
  return merged
}

export function activeCharIndents(chars: CharIndents | undefined): CharIndents | undefined {
  if (!chars) return undefined
  const active: CharIndents = {}
  if (chars.left) active.left = chars.left
  if (chars.right) active.right = chars.right
  if (chars.firstLine) active.firstLine = chars.firstLine
  if (chars.hanging) active.hanging = chars.hanging
  return Object.keys(active).length > 0 ? active : undefined
}

export interface CharUnits {

  run: number

  normal: number
}

export function resolveCharIndents(
  format: ParaFormat | undefined,
  chars: CharIndents,
  units: CharUnits,
): ParaFormat {
  const f: ParaFormat = { ...(format ?? {}) }
  const twips = (hundredths: number, unit: number) => Math.round((hundredths / 100) * unit)
  const twipsHanging =
    f.indentFirstLine !== undefined && f.indentFirstLine < 0 ? -f.indentFirstLine : 0
  const twipsFirst =
    f.indentFirstLine !== undefined && f.indentFirstLine > 0 ? f.indentFirstLine : 0
  const hanging =
    chars.hanging !== undefined
      ? twips(chars.hanging, units.run)
      : chars.firstLine !== undefined
        ? 0
        : twipsHanging
  const firstLine =
    hanging > 0 ? 0 : chars.firstLine !== undefined ? twips(chars.firstLine, units.run) : twipsFirst
  if (chars.left !== undefined || chars.hanging !== undefined) {
    const uiLeft = chars.left !== undefined ? twips(chars.left, units.normal) : 0
    f.indentLeft = uiLeft + hanging
  }
  if (hanging > 0) f.indentFirstLine = -hanging
  else if (firstLine > 0) f.indentFirstLine = firstLine
  else if (f.indentFirstLine) delete f.indentFirstLine
  if (chars.right !== undefined) f.indentRight = twips(chars.right, units.normal)
  return f
}

export function emptyParaSizeHalfPoints(
  pNode: XNode,
  pPr: XNode | undefined,
  markOnly = false,
  csSizeHalfPoints?: number,
): number | undefined {

  const bidi = pPr ? onOffOf(pPr, 'w:bidi') === true : false
  const sizeOf = (rPr: XNode | undefined, isMark = false): string | undefined => {
    if (!rPr) return undefined
    if ((isMark && bidi) || onOffOf(rPr, 'w:rtl') === true) {
      return (
        attrsOf(findChild(rPr, 'w:szCs') ?? {})['w:val'] ??
        (csSizeHalfPoints !== undefined ? String(csSizeHalfPoints) : undefined)
      )
    }
    return attrsOf(findChild(rPr, 'w:sz') ?? {})['w:val']
  }
  let sz = pPr ? sizeOf(findChild(pPr, 'w:rPr'), true) : undefined
  if (!sz && !markOnly) {
    for (const r of findChildren(pNode, 'w:r')) {
      const v = sizeOf(findChild(r, 'w:rPr'))
      if (v) sz = v
    }
  }
  const n = sz ? parseInt(sz, 10) : NaN
  return Number.isFinite(n) && n > 0 ? n : undefined
}

export function emptyParaMarkFont(
  pNode: XNode,
  pPr: XNode | undefined,
  themeFonts?: ThemeFonts | null,
  markOnly = false,
): string | undefined {
  const pick = (rPr: XNode | undefined): string | undefined => {
    const a = attrsOf(findChild(rPr ?? {}, 'w:rFonts') ?? {})

    const rf = themedRFonts(a, themeFonts)
    return rf.ascii
  }
  let font = pPr ? pick(findChild(pPr, 'w:rPr')) : undefined
  if (!font && !markOnly) {
    for (const r of findChildren(pNode, 'w:r')) {
      const v = pick(findChild(r, 'w:rPr'))
      if (v) font = v
    }
  }
  return font
}

const SPACE_ONLY_RE = /^[ \u00a0\u3000]+$/

export function spaceOnlyRuns(runs: ReadonlyArray<{ text: string }>): boolean {
  return runs.length > 0 && runs.every((r) => SPACE_ONLY_RE.test(r.text))
}

const BREAK_ONLY_RE = /^[\f\v \u00a0\u3000]*$/

export function breakOnlyRuns(runs: ReadonlyArray<{ text: string }>): boolean {
  return runs.every((r) => BREAK_ONLY_RE.test(r.text)) && runs.some((r) => /[\f\v]/.test(r.text))
}

export const IMAGE_RUN_CHILDREN = new Set([
  'w:drawing',
  'w:pict',
  'w:object',
  'mc:AlternateContent',
])

export function splitImageRun(rNode: XNode): XNode[] {
  const attrs = rNode[':@']
  const rPr = findChild(rNode, 'w:rPr')
  const parts: XNode[][] = []
  let current: XNode[] = rPr ? [rPr] : []
  for (const child of childrenOf(rNode)) {
    if (nameOf(child) === 'w:rPr') continue
    current.push(child)
    if (IMAGE_RUN_CHILDREN.has(nameOf(child) ?? '')) {
      parts.push(current)
      current = rPr ? [rPr] : []
    }
  }
  if (current.length > (rPr ? 1 : 0)) parts.push(current)
  return parts.map((children) => ({ 'w:r': children, ...(attrs ? { ':@': attrs } : {}) }))
}

export function splitSymRun(rNode: XNode): XNode[] {
  const kids = childrenOf(rNode).filter((c) => nameOf(c) !== 'w:rPr')
  if (kids.length < 2 || !kids.some((c) => nameOf(c) === 'w:sym')) return [rNode]
  const attrs = rNode[':@']
  const rPr = findChild(rNode, 'w:rPr')
  const parts: XNode[][] = []
  let current: XNode[] = []
  for (const child of kids) {
    if (nameOf(child) === 'w:sym') {
      if (current.length > 0) parts.push(current)
      parts.push([child])
      current = []
    } else current.push(child)
  }
  if (current.length > 0) parts.push(current)
  return parts.map((children) => ({
    'w:r': rPr ? [rPr, ...children] : children,
    ...(attrs ? { ':@': attrs } : {}),
  }))
}

export function rubyFragmentsOf(xml: string): string[] {
  return xml.match(/<w:ruby>[\s\S]*?<\/w:ruby>/g) ?? []
}

export function rubyPartText(rubyNode: XNode, part: 'w:rubyBase' | 'w:rt'): string {
  const partNode = findChild(rubyNode, part)
  if (!partNode) return ''
  let text = ''
  for (const r of childrenOf(partNode)) {
    if (nameOf(r) !== 'w:r') continue
    for (const c of childrenOf(r)) {
      if (nameOf(c) === 'w:t') text += decodeNumericCharRefs(textOf(c))
    }
  }
  return text
}

export const EMPTY_EA_THEME_FONT = 'DengXian'

const EMPTY_EA_SLOT_BY_LANG: Record<string, { major: string; minor: string }> = {
  ja: { major: 'Yu Gothic', minor: 'Yu Mincho' },

  ko: { major: 'Malgun Gothic', minor: 'Malgun Gothic' },
}

const EA_LANG_SCRIPT: Record<string, string> = {
  ko: 'Hang',
  ja: 'Jpan',
  zh: 'Hans',
  'zh-cn': 'Hans',
  'zh-sg': 'Hans',
  'zh-tw': 'Hant',
  'zh-hk': 'Hant',
  'zh-mo': 'Hant',
}

const BIDI_LANG_SCRIPT: Record<string, string> = {
  ar: 'Arab',
  fa: 'Arab',
  ur: 'Arab',
  ps: 'Arab',
  ug: 'Arab',
  he: 'Hebr',
  yi: 'Hebr',
  th: 'Thai',
  syr: 'Syrc',
  dv: 'Thaa',
  hi: 'Deva',
  mr: 'Deva',
  ne: 'Deva',
  bn: 'Beng',
  pa: 'Guru',
  gu: 'Gujr',
  ta: 'Taml',
  te: 'Telu',
  kn: 'Knda',
  ml: 'Mlym',
  si: 'Sinh',
  km: 'Khmr',
  lo: 'Laoo',
  bo: 'Tibt',
  my: 'Mymr',
  am: 'Ethi',
  ti: 'Ethi',
  ka: 'Geor',
  hy: 'Armn',
  mn: 'Mong',
}

function emptyCsSlotFont(fonts: ThemeFonts, csRef: string): string {
  const lang = fonts.bidiLang?.toLowerCase().split('-')[0]
  const script = lang ? BIDI_LANG_SCRIPT[lang] : undefined
  const table = csRef === 'majorBidi' ? fonts.majorScripts : fonts.minorScripts
  return (script ? table?.[script] : undefined) ?? 'Times New Roman'
}

function emptyEaSlotFont(fonts: ThemeFonts, eaRef: string | undefined): string {
  return themeLangEaSlotFont(fonts, eaRef) ?? EMPTY_EA_THEME_FONT
}

export function themeScriptEaFont(
  fonts: ThemeFonts,
  eaRef: string | undefined,
): string | undefined {
  const full = fonts.eaLang?.toLowerCase()
  if (!full || (eaRef !== 'majorEastAsia' && eaRef !== 'minorEastAsia')) return undefined
  const script = EA_LANG_SCRIPT[full] ?? EA_LANG_SCRIPT[full.split('-')[0]]
  const table = eaRef === 'majorEastAsia' ? fonts.majorScripts : fonts.minorScripts
  return (script ? table?.[script] : undefined) || undefined
}

export function themeLangEaSlotFont(
  fonts: ThemeFonts,
  eaRef: string | undefined,
): string | undefined {
  const fromScript = themeScriptEaFont(fonts, eaRef)
  if (fromScript) return fromScript
  const lang = fonts.eaLang?.toLowerCase().split('-')[0]
  const byLang = lang ? EMPTY_EA_SLOT_BY_LANG[lang] : undefined
  return byLang ? (eaRef === 'majorEastAsia' ? byLang.major : byLang.minor) : undefined
}

export function themedRFonts(
  attrs: Record<string, string | undefined>,
  fonts: ThemeFonts | null | undefined,
): {
  ascii?: string
  hAnsi?: string
  eastAsia?: string
  cs?: string
  eaSlotEmpty?: boolean
  themed?: { ascii?: boolean; hAnsi?: boolean; eastAsia?: boolean }
} {
  const themeVal = (ref: string | undefined): string | undefined => {
    if (!ref || !fonts) return undefined
    switch (ref) {
      case 'majorAscii':
      case 'majorHAnsi':
        return fonts.major || undefined
      case 'minorAscii':
      case 'minorHAnsi':
        return fonts.minor || undefined
      case 'majorEastAsia':
        return fonts.majorEastAsia || undefined
      case 'minorEastAsia':
        return fonts.eastAsia || undefined
      case 'majorBidi':
        return fonts.majorCs || undefined
      case 'minorBidi':
        return fonts.minorCs || undefined
      default:
        return undefined
    }
  }
  const eaRef = attrs['w:eastAsiaTheme']
  const literalEa = themeVal(eaRef)
  const eaSlotEmpty =
    !literalEa && !!fonts && (eaRef === 'majorEastAsia' || eaRef === 'minorEastAsia')
  const themedEa = literalEa && fonts ? (themeScriptEaFont(fonts, eaRef) ?? literalEa) : literalEa

  const themedOrEmptySlot = (ref: string | undefined): string | undefined => {
    const themed = themeVal(ref)
    if (!fonts) return themed
    if (themed) return themeScriptEaFont(fonts, ref) ?? themed
    if (ref === 'majorBidi' || ref === 'minorBidi') return emptyCsSlotFont(fonts, ref)
    if (ref === 'majorEastAsia' || ref === 'minorEastAsia') return emptyEaSlotFont(fonts, ref)
    return undefined
  }
  const themedAscii = themedOrEmptySlot(attrs['w:asciiTheme'])
  const themedHAnsi = themedOrEmptySlot(attrs['w:hAnsiTheme'])
  return {
    ascii: themedAscii ?? attrs['w:ascii'],
    hAnsi: themedHAnsi ?? attrs['w:hAnsi'],
    eastAsia: themedEa ?? (eaSlotEmpty ? emptyEaSlotFont(fonts!, eaRef) : attrs['w:eastAsia']),
    cs: themedOrEmptySlot(attrs['w:cstheme']) ?? attrs['w:cs'],
    ...(eaSlotEmpty ? { eaSlotEmpty } : {}),
    themed: {
      ascii: themedAscii !== undefined,
      hAnsi: themedHAnsi !== undefined,
      eastAsia: themedEa !== undefined || eaSlotEmpty,
    },
  }
}

export function partXmlSpacePreserve(partXml: string, rootTag: string): boolean {
  const open = new RegExp(`<${rootTag}(\\s[^>]*)?>`).exec(partXml)?.[1] ?? ''
  return /\sxml:space=(?:"preserve"|'preserve')/.test(open)
}

export function mergeRuns(runs: Run[]): Run[] {
  const merged: Run[] = []
  for (const run of runs) {
    const prev = merged[merged.length - 1]
    if (prev && sameStyle(prev, run)) prev.text += run.text
    else merged.push({ ...run })
  }
  return merged
}

function sameStyle(a: Run, b: Run): boolean {

  if (a.noteRef || b.noteRef || a.xeTerm !== undefined || b.xeTerm !== undefined) return false
  if (a.refField !== undefined || b.refField !== undefined) return false
  if (a.instrField !== undefined || b.instrField !== undefined) return false
  if (a.sdtCheckboxXml !== undefined || b.sdtCheckboxXml !== undefined) return false
  if (a.math || b.math) return false
  if (a.sym || b.sym) return false
  if (a.ruby || b.ruby) return false
  if (a.image || b.image) return false
  return (
    (a.rawRPr ?? '') === (b.rawRPr ?? '') &&
    a.styleId === b.styleId &&
    !!a.cs === !!b.cs &&
    !!a.bold === !!b.bold &&
    !!a.italic === !!b.italic &&
    !!a.underline === !!b.underline &&
    !!a.strike === !!b.strike &&
    a.color === b.color &&
    a.sizeHalfPoints === b.sizeHalfPoints &&
    a.font === b.font &&
    a.fontAscii === b.fontAscii &&
    a.csFont === b.csFont &&
    a.highlight === b.highlight &&
    a.vertAlign === b.vertAlign &&
    (a.link?.href ?? '') === (b.link?.href ?? '') &&
    (a.link?.rId ?? '') === (b.link?.rId ?? '') &&
    (a.link?.plain ?? false) === (b.link?.plain ?? false) &&
    (a.commentIds ?? []).join(',') === (b.commentIds ?? []).join(',') &&
    sameRevision(a.ins, b.ins) &&
    sameRevision(a.del, b.del)
  )
}

function sameRevision(a: RevisionInfo | undefined, b: RevisionInfo | undefined): boolean {
  if (!a || !b) return !a === !b
  return a.author === b.author && a.date === b.date && a.dateUtc === b.dateUtc && a.id === b.id
}

const SHD_PCT_EXACT: Record<string, number> = { pct12: 12.5, pct37: 37.5, pct62: 62.5, pct87: 87.5 }

function blendHex(fg: string, bg: string, ratio: number): string {
  const ch = (hex: string, i: number) => parseInt(hex.slice(i, i + 2), 16)
  const mix = (i: number) =>
    Math.round(ch(fg, i) * ratio + ch(bg, i) * (1 - ratio))
      .toString(16)
      .padStart(2, '0')
  return (mix(0) + mix(2) + mix(4)).toUpperCase()
}

export function shdDisplayFill(
  shd: XNode | undefined,
  theme?: ThemeColors | null,
): string | undefined {
  if (!shd) return undefined
  const a = attrsOf(shd)
  const hex = (v: string | undefined) => {
    const s = v ? stripHash(v) : undefined
    return s && /^[0-9a-fA-F]{6}$/.test(s) ? s : undefined
  }

  const themed = (slot: string, tint: string, shade: string): string | undefined =>
    theme && a[slot]
      ? (resolveThemeColor(a[slot], theme, a[tint], a[shade]) ?? undefined)
      : undefined
  const fill =
    themed('w:themeFill', 'w:themeFillTint', 'w:themeFillShade') ??
    (a['w:fill'] === 'auto' ? undefined : hex(a['w:fill']))
  const val = a['w:val'] ?? 'clear'
  if (val === 'clear' || val === 'nil') return fill
  const ink =
    themed('w:themeColor', 'w:themeTint', 'w:themeShade') ??
    (a['w:color'] === 'auto' ? undefined : hex(a['w:color']))
  if (val === 'solid') return ink ?? '000000'
  let ratio: number | undefined
  if (val.startsWith('pct')) {
    ratio = (SHD_PCT_EXACT[val] ?? Number(val.slice(3))) / 100
    if (!(ratio > 0 && ratio <= 1)) ratio = undefined
  } else if (/stripe|cross/i.test(val)) {
    ratio = val.startsWith('thin') ? 0.25 : 0.5
  }
  if (ratio === undefined) return fill
  return blendHex(ink ?? '000000', fill ?? 'FFFFFF', ratio)
}

export function rowBandSizeOf(tblPr: XNode | undefined): number | undefined {
  const n = parseInt(
    attrsOf(findChild(tblPr ?? {}, 'w:tblStyleRowBandSize') ?? {})['w:val'] ?? '',
    10,
  )
  return n > 0 ? n : undefined
}

export function tableLookOf(tblPr: XNode | undefined): NonNullable<TableModel['tableLook']> {
  const look = attrsOf(findChild(tblPr ?? {}, 'w:tblLook') ?? {})
  const bits = parseInt(look['w:val'] ?? '', 16)
  const flag = (attr: string, bit: number, dflt: boolean): boolean =>
    look[attr] !== undefined
      ? look[attr] !== '0' && look[attr] !== 'false'
      : Number.isFinite(bits)
        ? (bits & bit) !== 0
        : dflt
  return {
    firstRow: flag('w:firstRow', 0x20, true),
    lastRow: flag('w:lastRow', 0x40, false),
    firstColumn: flag('w:firstColumn', 0x80, true),
    lastColumn: flag('w:lastColumn', 0x100, false),
    bandedRows: !flag('w:noHBand', 0x200, false),
    bandedColumns: !flag('w:noVBand', 0x400, true),
  }
}

function borderLinesOf(node: XNode | undefined, withInside: true): TableBorders | undefined

function borderLinesOf(node: XNode | undefined, withInside: false): CellBorders | undefined

function borderLinesOf(node: XNode | undefined, withInside: boolean): TableBorders | undefined {
  if (!node) return undefined
  const ALIAS: Record<string, keyof TableBorders> = {
    'w:top': 'top',
    'w:left': 'left',
    'w:bottom': 'bottom',
    'w:right': 'right',
    'w:start': 'left',
    'w:end': 'right',

    ...(withInside
      ? { 'w:insideH': 'insideH', 'w:insideV': 'insideV' }
      : { 'w:tl2br': 'tl2br', 'w:tr2bl': 'tr2bl' }),
  }
  const borders: TableBorders = {}
  for (const [tag, side] of Object.entries(ALIAS)) {
    const child = findChild(node, tag)
    if (!child || borders[side]) continue
    const a = attrsOf(child)
    if (!a['w:val']) continue
    borders[side] = {
      style: a['w:val'],
      ...(a['w:sz'] ? { szEighths: Number(a['w:sz']) || undefined } : {}),
      ...(a['w:color'] ? { color: stripHash(a['w:color']) } : {}),
    }
  }
  return Object.keys(borders).length > 0 ? borders : undefined
}

export function paraBorderSidesOf(
  pPr: XNode,
  theme?: ThemeColors | null,
): ParaBorderSides | undefined {
  const pBdrs = findChildren(pPr, 'w:pBdr')
  if (pBdrs.length === 0) return undefined
  const sides: ParaBorderSides = {}
  for (const [side, ch] of [
    ['top', 't'],
    ['bottom', 'b'],
    ['left', 'l'],
    ['right', 'r'],
  ] as const) {
    let el: XNode | undefined
    for (const pBdr of pBdrs) el = findChild(pBdr, `w:${side}`) ?? el
    if (!el) continue
    const a = attrsOf(el)
    const val = a['w:val']
    const line: ParaBorderLine = {}
    if (val === 'none' || val === 'nil') {
      const space = parseInt(a['w:space'] ?? '', 10)
      sides[ch] = Number.isFinite(space) && space > 0 ? { none: true, spacePt: space } : null
      continue
    }
    const themed =
      theme && a['w:themeColor']
        ? resolveThemeColor(a['w:themeColor'], theme, a['w:themeTint'], a['w:themeShade'])
        : undefined
    if (themed) line.color = themed
    else if (a['w:color'] && a['w:color'] !== 'auto') line.color = stripHash(a['w:color'])
    const sz = parseInt(a['w:sz'] ?? '', 10)
    if (Number.isFinite(sz) && sz > 0) line.szPt = sz / 8
    const space = parseInt(a['w:space'] ?? '', 10)
    if (Number.isFinite(space) && space > 0) line.spacePt = space
    sides[ch] = line
  }
  return Object.keys(sides).length > 0 ? sides : undefined
}

export function paraBordersOf(sides: ParaBorderSides): ParaBorderModel {
  const out: ParaBorderModel = {}
  let borders = ''
  let reset = ''
  const lines: NonNullable<ParaFormat['borderLines']> = {}
  const pad: NonNullable<ParaFormat['borderPad']> = {}
  for (const ch of ['t', 'b', 'l', 'r'] as const) {
    const line = sides[ch]
    if (line === undefined) continue
    if (line === null || line.none) {
      reset += ch
      if (line?.spacePt) pad[ch] = line.spacePt
      continue
    }
    borders += ch
    if (line.color !== undefined || line.szPt !== undefined || line.spacePt !== undefined)
      lines[ch] = line
  }
  if (borders) out.borders = borders
  if (borders && Object.keys(lines).length > 0) out.borderLines = lines
  if (reset) out.borderReset = reset
  if (Object.keys(pad).length > 0) out.borderPad = pad
  return out
}

export type ParaBorderModel = Pick<
  ParaFormat,
  'borders' | 'borderLines' | 'borderReset' | 'borderPad'
>

export function mergeStyleBorders(
  sides: ParaBorderSides,
  direct: ParaBorderModel | undefined,
): Pick<ParaFormat, 'borders' | 'borderLines' | 'borderPad'> {
  const declared = `${direct?.borders ?? ''}${direct?.borderReset ?? ''}`
  const merged: ParaBorderSides = {}
  for (const ch of ['t', 'b', 'l', 'r'] as const) {
    if (direct?.borders?.includes(ch)) merged[ch] = direct.borderLines?.[ch] ?? {}
    else if (direct?.borderPad?.[ch]) merged[ch] = { none: true, spacePt: direct.borderPad[ch] }
    else if (sides[ch] && !declared.includes(ch)) merged[ch] = sides[ch]
  }
  const { borders, borderLines, borderPad } = paraBordersOf(merged)
  return {
    ...(borders ? { borders } : {}),
    ...(borderLines ? { borderLines } : {}),
    ...(borderPad ? { borderPad } : {}),
  }
}

export function mergedBorderLinesOf(
  parent: XNode | undefined,
  tag: string,
  withInside: true,
): TableBorders | undefined

export function mergedBorderLinesOf(
  parent: XNode | undefined,
  tag: string,
  withInside: false,
): CellBorders | undefined

export function mergedBorderLinesOf(
  parent: XNode | undefined,
  tag: string,
  withInside: boolean,
): TableBorders | undefined {
  if (!parent) return undefined
  let merged: TableBorders | undefined
  for (const node of findChildren(parent, tag)) {
    const b = borderLinesOf(node, withInside as true)
    if (b) merged = { ...merged, ...b }
  }
  return merged
}

export function cellMarginsOf(node: XNode | undefined): CellMargins | undefined {
  if (!node) return undefined
  const SIDES: Array<[string, keyof CellMargins]> = [
    ['w:top', 'top'],
    ['w:left', 'left'],
    ['w:bottom', 'bottom'],
    ['w:right', 'right'],
    ['w:start', 'left'],
    ['w:end', 'right'],
  ]
  const m: CellMargins = {}
  for (const [tag, side] of SIDES) {
    const a = attrsOf(findChild(node, tag) ?? {})
    if (a['w:type'] && a['w:type'] !== 'dxa') continue
    const v = Number(a['w:w'])
    if (Number.isFinite(v) && v >= 0 && m[side] === undefined) m[side] = v
  }
  return Object.keys(m).length > 0 ? m : undefined
}

export const EA_LANG_DEFAULT_FONT: Record<string, string> = {

  ko: 'Malgun Gothic',
  'ko-kr': 'Malgun Gothic',
  ja: 'MS Mincho',
  'ja-jp': 'MS Mincho',
  'zh-cn': 'SimSun',
  'zh-tw': 'PMingLiU',
  'zh-hk': 'PMingLiU',
}
