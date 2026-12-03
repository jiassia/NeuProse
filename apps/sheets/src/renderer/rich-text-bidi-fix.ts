import { DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY, DOCS_NORMAL_EDITOR_UNIT_ID_KEY } from '@univerjs/core'
import { DocSelectionRenderService, NodePositionConvertToCursor } from '@univerjs/docs-ui'
import { DocumentSkeleton, FontCache, GlyphType } from '@univerjs/engine-render'

import { resolveBidiDirection } from './rtl-text-fix'

export type BidiClass = 'L' | 'R' | 'AL' | 'EN' | 'AN' | 'ES' | 'ET' | 'CS' | 'NSM' | 'WS' | 'ON'

const HAS_RTL =
  /[\p{Script=Arabic}\p{Script=Hebrew}\p{Script=Syriac}\p{Script=Thaana}\p{Script=Nko}\p{Script=Samaritan}\p{Script=Mandaic}\p{Script=Adlam}\u200F\u061C]/u

const AL_LETTER = /[\p{Script=Arabic}\p{Script=Syriac}\p{Script=Thaana}\u061B\u061F\u0640]/u
const R_LETTER =
  /[\p{Script=Hebrew}\p{Script=Nko}\p{Script=Samaritan}\p{Script=Mandaic}\p{Script=Adlam}]/u
const EN_CHAR = /[0-9\u06F0-\u06F9]/
const AN_CHAR = /[\u0660-\u0669\u066B\u066C]/
const ES_CHAR = /[+\-\u2212]/
const ET_CHAR = /[#$%\u00A2-\u00A5\u066A\u00B0\u2030\u2031\u20A0-\u20BF]/
const CS_CHAR = /[,.:/\u00A0\u060C\u2044]/

const UNIVER_ARABIC_ONLY = /^[\u0600-\u06FF\u0750\u0870-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]{2,}$/

const MIRROR: Record<string, string> = {
  '(': ')',
  ')': '(',
  '[': ']',
  ']': '[',
  '{': '}',
  '}': '{',
  '<': '>',
  '>': '<',
  '«': '»',
  '»': '«',
  '‹': '›',
  '›': '‹',
}

export function logicalGlyphContent(content: string): string {
  if (!UNIVER_ARABIC_ONLY.test(content)) return content
  return [...content].reverse().join('')
}

function weakClass(ch: string): BidiClass {
  if (ES_CHAR.test(ch)) return 'ES'
  if (ET_CHAR.test(ch)) return 'ET'

  if (CS_CHAR.test(ch)) return 'CS'
  if (/\s/.test(ch)) return 'WS'
  if (/\p{M}/u.test(ch)) return 'NSM'
  return 'ON'
}

export function classifyBidiGlyph(content: string): BidiClass {
  let first: BidiClass | null = null
  for (const ch of content) {
    if (ch === '\u200E') return 'L'
    if (ch === '\u200F') return 'R'
    if (ch === '\u061C') return 'AL'
    if (AN_CHAR.test(ch)) {
      first ??= 'AN'
      continue
    }
    if (EN_CHAR.test(ch)) {
      first ??= 'EN'
      continue
    }
    if (AL_LETTER.test(ch)) return 'AL'
    if (R_LETTER.test(ch)) return 'R'
    if (/\p{L}/u.test(ch)) return 'L'
    first ??= weakClass(ch)
  }
  return first ?? 'ON'
}

export function resolveBidiLevels(classes: readonly BidiClass[], rtlParagraph: boolean): number[] {
  const sos: BidiClass = rtlParagraph ? 'R' : 'L'
  const cls: BidiClass[] = [...classes]
  const n = cls.length
  for (let i = 0; i < n; i += 1) if (cls[i] === 'NSM') cls[i] = (i > 0 ? cls[i - 1] : sos) ?? sos

  let lastStrong: BidiClass = sos
  for (let i = 0; i < n; i += 1) {
    const c = cls[i]
    if (c === 'L' || c === 'R' || c === 'AL') lastStrong = c
    else if (c === 'EN' && lastStrong === 'AL') cls[i] = 'AN'
  }
  for (let i = 0; i < n; i += 1) if (cls[i] === 'AL') cls[i] = 'R'
  for (let i = 1; i < n - 1; i += 1) {
    const prev = cls[i - 1]
    if (cls[i] === 'ES' && prev === 'EN' && cls[i + 1] === 'EN') cls[i] = 'EN'
    else if (cls[i] === 'CS' && prev === cls[i + 1] && (prev === 'EN' || prev === 'AN'))
      cls[i] = prev
  }
  for (let i = 0; i < n; i += 1) {
    if (cls[i] !== 'ET') continue
    let j = i
    while (j < n && cls[j] === 'ET') j += 1
    if ((i > 0 && cls[i - 1] === 'EN') || (j < n && cls[j] === 'EN'))
      for (let k = i; k < j; k += 1) cls[k] = 'EN'
    i = j - 1
  }
  for (let i = 0; i < n; i += 1)
    if (cls[i] === 'ES' || cls[i] === 'ET' || cls[i] === 'CS') cls[i] = 'ON'
  lastStrong = sos
  for (let i = 0; i < n; i += 1) {
    const c = cls[i]
    if (c === 'L' || c === 'R') lastStrong = c
    else if (c === 'EN' && lastStrong === 'L') cls[i] = 'L'
  }
  const dirOf = (c: BidiClass | undefined): 'L' | 'R' | null =>
    c === 'L' ? 'L' : c === 'R' || c === 'EN' || c === 'AN' ? 'R' : null
  for (let i = 0; i < n; i += 1) {
    if (cls[i] !== 'WS' && cls[i] !== 'ON') continue
    let j = i
    while (j < n && (cls[j] === 'WS' || cls[j] === 'ON')) j += 1
    const before = i > 0 ? dirOf(cls[i - 1]) : sos
    const after = j < n ? dirOf(cls[j]) : sos
    const fill = before === after && before !== null ? before : sos
    for (let k = i; k < j; k += 1) cls[k] = fill
    i = j - 1
  }
  return cls.map((c) => (rtlParagraph ? (c === 'R' ? 1 : 2) : c === 'L' ? 0 : c === 'R' ? 1 : 2))
}

export function bidiVisualOrder(levels: readonly number[]): number[] {
  const order = levels.map((_unused, i) => i)
  const lv = [...levels]
  let max = 0
  for (const level of lv) if (level > max) max = level
  for (let level = max; level >= 1; level -= 1) {
    let i = 0
    while (i < lv.length) {
      if ((lv[i] ?? 0) < level) {
        i += 1
        continue
      }
      let j = i
      while (j < lv.length && (lv[j] ?? 0) >= level) j += 1
      for (let a = i, b = j - 1; a < b; a += 1, b -= 1) {
        ;[order[a], order[b]] = [order[b]!, order[a]!]
        ;[lv[a], lv[b]] = [lv[b]!, lv[a]!]
      }
      i = j
    }
  }
  return order
}

interface SkeletonGlyphLike {
  content?: string
  width: number
  left: number
}

interface SkeletonLike {
  getViewModel?: () => {
    getDataModel?: () => {
      getSnapshot?: () => { id?: string; body?: { dataStream?: string } } | undefined
    }
  }
  getSkeletonData?: () =>
    | {
        pages?: Array<{
          sections?: Array<{
            columns?: Array<{
              lines?: Array<{
                paragraphIndex?: number | undefined
                divides?: Array<{ glyphGroup?: SkeletonGlyphLike[] }>
              }>
            }>
          }>
        }>
      }
    | null
    | undefined
}

const processedDivides = new WeakMap<object, { first: object | undefined; count: number }>()
const originalContents = new WeakMap<object, string>()

const rtlGlyphs = new WeakSet<object>()

export const REORDERED_EDITOR_IDS: readonly string[] = [
  DOCS_NORMAL_EDITOR_UNIT_ID_KEY,
  DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY,
]

export function isReorderedDocumentId(id: string | undefined): boolean {
  return id === 'rich-cell' || REORDERED_EDITOR_IDS.includes(id ?? '')
}

export function paragraphIsRtl(
  dataStream: string,
  paragraphIndex: number | undefined,
  formulaAware = false,
): boolean {
  if (formulaAware && dataStream.startsWith('=')) return false
  const end =
    typeof paragraphIndex === 'number' && paragraphIndex >= 0 && paragraphIndex <= dataStream.length
      ? paragraphIndex
      : dataStream.length
  const start = dataStream.lastIndexOf('\r', end - 1) + 1
  return resolveBidiDirection(dataStream.slice(start, end)) === 'rtl'
}

/** @returns whether the divide holds any glyph now seated right-to-left */
function reorderDivide(glyphs: SkeletonGlyphLike[], rtlParagraph: boolean): boolean {
  if (glyphs.length === 0) return false
  let sawRtl = false
  const contents: string[] = []
  for (const glyph of glyphs) {
    let original = originalContents.get(glyph)
    if (original === undefined) {
      original = glyph.content ?? ''
      originalContents.set(glyph, original)
    }
    const logical = logicalGlyphContent(original)
    if (logical !== glyph.content) glyph.content = logical
    if (HAS_RTL.test(logical)) sawRtl = true
    contents.push(logical)
  }
  if (!sawRtl && !rtlParagraph) return false
  const levels = resolveBidiLevels(contents.map(classifyBidiGlyph), rtlParagraph)
  let anyRtl = false
  for (let i = 0; i < glyphs.length; i += 1) {
    const glyph = glyphs[i]!
    if ((levels[i] ?? 0) % 2 === 1) {
      anyRtl = true
      rtlGlyphs.add(glyph)
      const mirrored = MIRROR[contents[i] ?? '']
      if (mirrored !== undefined) glyph.content = mirrored
    } else {
      rtlGlyphs.delete(glyph)
    }
  }
  const order = bidiVisualOrder(levels)

  let left = glyphs.reduce((min, glyph) => Math.min(min, glyph.left), Number.POSITIVE_INFINITY)
  for (const logicalIndex of order) {
    const glyph = glyphs[logicalIndex]
    if (!glyph) continue
    glyph.left = left
    left += glyph.width
  }
  return anyRtl
}

const reorderedSkeletons = new WeakSet<object>()

function eachDivide(
  skeleton: SkeletonLike,
  visit: (
    glyphs: SkeletonGlyphLike[],
    line: { paragraphIndex?: number | undefined },
    lineState: { rtl?: boolean },
  ) => void,
): void {
  const data = skeleton.getSkeletonData?.()
  for (const page of data?.pages ?? [])
    for (const section of page.sections ?? [])
      for (const column of section.columns ?? [])
        for (const line of column.lines ?? []) {
          const lineState: { rtl?: boolean } = {}
          for (const divide of line.divides ?? []) visit(divide.glyphGroup ?? [], line, lineState)
        }
}

export function reorderRichCellSkeleton(skeleton: SkeletonLike): void {
  const snapshot = skeleton.getViewModel?.()?.getDataModel?.()?.getSnapshot?.()
  if (!isReorderedDocumentId(snapshot?.id)) return
  const dataStream = snapshot?.body?.dataStream ?? ''
  if (!HAS_RTL.test(dataStream)) {

    if (reorderedSkeletons.has(skeleton)) {
      reorderedSkeletons.delete(skeleton)
      eachDivide(skeleton, (glyphs) => {
        for (const glyph of glyphs) rtlGlyphs.delete(glyph)
      })
    }
    return
  }
  const editor = snapshot?.id !== 'rich-cell'
  eachDivide(skeleton, (glyphs, line, lineState) => {
    const memo = processedDivides.get(glyphs)
    if (memo && memo.first === glyphs[0] && memo.count === glyphs.length) return
    processedDivides.set(glyphs, { first: glyphs[0], count: glyphs.length })
    lineState.rtl ??= paragraphIsRtl(dataStream, line.paragraphIndex, editor)
    if (reorderDivide(glyphs, lineState.rtl)) reorderedSkeletons.add(skeleton)
  })
}

interface EditorGlyphLike {
  left: number
  width: number
  glyphType?: unknown
}

export function glyphBoundaryX(glyph: EditorGlyphLike, back: boolean, rtl: boolean): number {
  return glyph.left + (back !== rtl ? 0 : glyph.width)
}

export function divideSelectionExtent(
  glyphs: readonly EditorGlyphLike[],
  startIndex: number,
  startBack: boolean,
  endIndex: number,
  endBack: boolean,
  isRtlGlyph: (glyph: EditorGlyphLike) => boolean,
): { startX: number; endX: number } {
  const first = startBack ? startIndex : startIndex + 1
  const last = endBack ? endIndex - 1 : endIndex
  if (first > last) {
    const glyph = glyphs[startIndex]
    if (!glyph) return { startX: 0, endX: 0 }
    const x = glyphBoundaryX(glyph, startBack, isRtlGlyph(glyph))
    return { startX: x, endX: x }
  }
  let startX = Number.POSITIVE_INFINITY
  let endX = Number.NEGATIVE_INFINITY
  for (let i = first; i <= last; i += 1) {
    const glyph = glyphs[i]
    if (!glyph) continue
    startX = Math.min(startX, glyph.left)
    endX = Math.max(endX, glyph.left + glyph.width)
  }
  return { startX, endX }
}

interface NodePositionLike {
  page: number
  section: number
  column: number
  line: number
  divide: number
  glyph: number
  isBack: boolean
}

function positionIsBefore(a: NodePositionLike, b: NodePositionLike): boolean {
  for (const key of ['page', 'section', 'column', 'line', 'divide', 'glyph'] as const) {
    if (a[key] !== b[key]) return a[key] < b[key]
  }
  return true
}

interface PointGroup {
  x: number
  y: number
}

function reseatBox(points: PointGroup[] | undefined, startX: number, endX: number): void {
  if (!points || points.length !== 5) return
  for (const index of [0, 3, 4]) points[index]!.x = startX
  for (const index of [1, 2]) points[index]!.x = endX
}

type DivideVisitor = (
  start_sp: number,
  end_sp: number,
  isFirst: boolean,
  isLast: boolean,
  divide: { glyphGroup: EditorGlyphLike[] },
  line: unknown,
) => void

function patchCaretGeometry(): void {
  const proto = NodePositionConvertToCursor.prototype as any
  const origGetRangePointData = proto.getRangePointData
  proto.getRangePointData = function (startOrigin: NodePositionLike, endOrigin: NodePositionLike) {
    if (!startOrigin || !endOrigin || !reorderedSkeletons.has(this._docSkeleton))
      return origGetRangePointData.call(this, startOrigin, endOrigin)
    const ordered = positionIsBefore(startOrigin, endOrigin)
    const start = ordered ? startOrigin : endOrigin
    const end = ordered ? endOrigin : startOrigin
    const fixes: Array<{ startX: number; endX: number } | null> = []
    let clipped = false

    const origIterator = this._selectionIterator
    const ownIterator = Object.prototype.hasOwnProperty.call(this, '_selectionIterator')
    this._selectionIterator = (s: NodePositionLike, e: NodePositionLike, visit: DivideVisitor) =>
      origIterator.call(this, s, e, (...args: Parameters<DivideVisitor>) => {
        const [start_sp, end_sp, isFirst, isLast, divide] = args
        const glyphs = divide.glyphGroup
        if (glyphs.length > 0) {
          if (this._horizontalClip != null) clipped = true
          const rtl =
            glyphs.some((glyph) => rtlGlyphs.has(glyph)) &&
            glyphs[start_sp]?.glyphType !== GlyphType.LIST
          if (rtl) {
            const isStartBack = start.glyph === start_sp && isFirst ? start.isBack : true
            const isEndBack = end.glyph === end_sp && isLast ? end.isBack : false
            const extent = divideSelectionExtent(
              glyphs,
              start_sp,
              isStartBack,
              end_sp,
              isEndBack,
              (glyph) => rtlGlyphs.has(glyph),
            )
            const liquidX: number = this._liquid.x
            fixes.push({ startX: liquidX + extent.startX, endX: liquidX + extent.endX })
          } else fixes.push(null)
        }
        return visit(...args)
      })
    try {
      const result = origGetRangePointData.call(this, startOrigin, endOrigin)
      if (!clipped && result.borderBoxPointGroup.length === fixes.length) {
        fixes.forEach((fix, index) => {
          if (!fix) return
          reseatBox(result.borderBoxPointGroup[index], fix.startX, fix.endX)
          reseatBox(result.contentBoxPointGroup[index], fix.startX, fix.endX)
        })
      }
      return result
    } finally {
      if (ownIterator) this._selectionIterator = origIterator
      else delete this._selectionIterator
    }
  }
}

function patchClickSide(): void {
  const proto = DocSelectionRenderService.prototype as any
  const origGetNodePosition = proto._getNodePosition
  proto._getNodePosition = function (node: { node?: EditorGlyphLike } | null | undefined) {
    const position = origGetNodePosition.call(this, node)
    const glyph = node?.node
    if (position && glyph && rtlGlyphs.has(glyph) && glyph.glyphType !== GlyphType.LIST) {
      position.isBack = !position.isBack
    }
    return position
  }
}

let measureLogicalDepth = 0

function patchArabicChunkMeasure(): void {
  const cache = FontCache as unknown as {
    getTextSize(content: string, fontStyle: unknown): unknown
  }
  const origGetTextSize = cache.getTextSize
  cache.getTextSize = function (content: string, fontStyle: unknown) {
    const measured = measureLogicalDepth > 0 ? logicalGlyphContent(content) : content
    return origGetTextSize.call(this, measured, fontStyle)
  }
}

let installed = false

export function installRichTextBidiFix(): void {
  if (installed) return
  installed = true

  const proto = (DocumentSkeleton as unknown as { prototype: Record<string, unknown> }).prototype
  const previousCalculate = proto.calculate
  if (typeof previousCalculate !== 'function') return
  proto.calculate = function (this: SkeletonLike, bounds?: unknown): void {
    const reordered = isReorderedDocumentId(
      this.getViewModel?.()?.getDataModel?.()?.getSnapshot?.()?.id,
    )
    if (reordered) measureLogicalDepth += 1
    try {
      previousCalculate.call(this, bounds)
    } finally {
      if (reordered) measureLogicalDepth -= 1
    }
    try {
      reorderRichCellSkeleton(this)
    } catch {

    }
  }
  patchArabicChunkMeasure()
  patchCaretGeometry()
  patchClickSide()
}
