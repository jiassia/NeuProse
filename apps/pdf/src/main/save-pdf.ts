import { readFile } from 'node:fs/promises'
import {
  PDFArray,
  PDFBool,
  PDFDict,
  PDFDocument,
  PDFDropdown,
  PDFHexString,
  PDFName,
  PDFNumber,
  PDFOptionList,
  PDFRef,
  PDFString,
  degrees,
  rgb,
} from 'pdf-lib'
import type { PDFPage } from 'pdf-lib'
import { VISUAL_SIGNATURE_CONTENT_PREFIX } from '../shared/ipc'
import {
  decryptDocument,
  encryptDocument,
  encryptDocumentWithOriginalProtection,
  type OriginalProtection,
} from './pdf-crypt'
import { applyAttachments } from './pdf-attachments'
import type {
  BlankPageInput,
  DrawingInput,
  OutlineEntryInput,
  FormValueInput,
  ImageEditFailure,
  MarkupInput,
  MetadataInput,
  NoteReplyTarget,
  PdfEncryptionInput,
  SavePdfRequest,
  StaticFormFillRecord,
  TextEditFailure,
  TextInsertFailure,
} from '../shared/ipc'
import { writePdfAtomically } from './atomic-write'
import { createMeasureLabelWriter, MEASURE_LABEL_SIZE, type MeasureLabel } from './measure-label'
import { pruneDeletedOutlineTargets } from './outline-targets'
import { redactPdf } from './redaction'

const num = (v: number) => Math.round(v * 100) / 100
const STATIC_FORM_FILLS_KEY = PDFName.of('NeuproseStaticFormFills')

const DEFAULT_ANNOT_AUTHOR = 'Neuprose'

const rectsIntersect = (a: readonly number[], b: readonly number[]): boolean =>
  Math.min(a[0]!, a[2]!) < Math.max(b[0]!, b[2]!) &&
  Math.max(a[0]!, a[2]!) > Math.min(b[0]!, b[2]!) &&
  Math.min(a[1]!, a[3]!) < Math.max(b[1]!, b[3]!) &&
  Math.max(a[1]!, a[3]!) > Math.min(b[1]!, b[3]!)

function validStaticFormFill(value: unknown): value is StaticFormFillRecord {
  if (!value || typeof value !== 'object') return false
  const record = value as Partial<StaticFormFillRecord>
  return (
    typeof record.id === 'string' &&
    (record.kind === 'text' || record.kind === 'check' || record.kind === 'cross') &&
    Number.isInteger(record.pageIndex) &&
    Array.isArray(record.rect) &&
    record.rect.length === 4 &&
    record.rect.every((entry) => typeof entry === 'number' && Number.isFinite(entry))
  )
}

export async function readStaticFormFills(bytes: Uint8Array): Promise<StaticFormFillRecord[]> {
  const pdfDoc = await PDFDocument.load(bytes, { updateMetadata: false })
  const value = pdfDoc.catalog.get(STATIC_FORM_FILLS_KEY)
  if (!(value instanceof PDFHexString)) return []
  try {
    const parsed: unknown = JSON.parse(value.decodeText())
    return Array.isArray(parsed) ? parsed.filter(validStaticFormFill) : []
  } catch {
    return []
  }
}

function resultingStaticFormFills(
  request: SavePdfRequest,
  pageCount: number,
): StaticFormFillRecord[] | undefined {
  if (request.staticFormFills === undefined) return undefined
  const deleted = new Set(request.deletedPages ?? [])
  const remaining =
    request.pageOrder?.filter((pageIndex) => !deleted.has(pageIndex)) ??
    Array.from({ length: pageCount }, (_, pageIndex) => pageIndex).filter(
      (pageIndex) => !deleted.has(pageIndex),
    )
  const newPageIndex = new Map(remaining.map((oldPageIndex, index) => [oldPageIndex, index]))
  return request.staticFormFills.flatMap((record) => {

    if (
      request.redactions?.some(
        (redaction) =>
          redaction.pageIndex === record.pageIndex && rectsIntersect(redaction.rect, record.rect),
      )
    )
      return []
    const pageIndex = newPageIndex.get(record.pageIndex)
    return pageIndex === undefined ? [] : [{ ...record, pageIndex }]
  })
}

function setVisualSignatureMetadata(annot: PDFDict, fieldName: string | undefined): void {
  if (!fieldName) return
  annot.set(PDFName.of('NeuproseFormField'), PDFHexString.fromText(fieldName))
  annot.set(
    PDFName.of('Contents'),
    PDFHexString.fromText(`${VISUAL_SIGNATURE_CONTENT_PREFIX}${fieldName}`),
  )
}

const quadBounds = (q: number[]) => {
  const xs = [q[0]!, q[2]!, q[4]!, q[6]!]
  const ys = [q[1]!, q[3]!, q[5]!, q[7]!]
  return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)] as const
}

function markupAppearance(
  pdfDoc: PDFDocument,
  m: MarkupInput,
  rect: number[],
  pageRot: number,
): ReturnType<typeof pdfDoc.context.stream> {
  const [r, g, b] = m.color
  const ops: string[] = []
  if (m.type === 'highlight') {
    ops.push('/GsM gs', `${r} ${g} ${b} rg`)
    for (const q of m.quads) {
      const [x1, y1, x2, y2] = quadBounds(q)
      ops.push(`${num(x1)} ${num(y1)} ${num(x2 - x1)} ${num(y2 - y1)} re f`)
    }
  } else if (m.type === 'squiggly') {
    const t = 0.08
    ops.push(`${r} ${g} ${b} RG`)
    for (const q of m.quads) {
      const [x1, y1, x2, y2] = quadBounds(q)
      const h = pageRot % 180 === 0 ? y2 - y1 : x2 - x1
      ops.push(`${Math.max(0.8, num(h * 0.06))} w`)

      if (pageRot === 90) {
        squigglyOps(ops, x2 - h * t, y1, 0, 1, -1, 0, y2 - y1)
      } else if (pageRot === 270) {
        squigglyOps(ops, x1 + h * t, y1, 0, 1, 1, 0, y2 - y1)
      } else {
        const y = pageRot === 180 ? y2 - h * t : y1 + h * t
        squigglyOps(ops, x1, y, 1, 0, 0, pageRot === 180 ? -1 : 1, x2 - x1)
      }
    }
  } else {
    const t = m.type === 'underline' ? 0.08 : 0.46
    ops.push(`${r} ${g} ${b} RG`)
    for (const q of m.quads) {
      const [x1, y1, x2, y2] = quadBounds(q)
      const h = pageRot % 180 === 0 ? y2 - y1 : x2 - x1
      ops.push(`${Math.max(0.8, num(h * 0.06))} w`)
      if (pageRot === 90) {
        const x = x2 - h * t
        ops.push(`${num(x)} ${num(y1)} m ${num(x)} ${num(y2)} l S`)
      } else if (pageRot === 270) {
        const x = x1 + h * t
        ops.push(`${num(x)} ${num(y1)} m ${num(x)} ${num(y2)} l S`)
      } else {
        const y = pageRot === 180 ? y2 - h * t : y1 + h * t
        ops.push(`${num(x1)} ${num(y)} m ${num(x2)} ${num(y)} l S`)
      }
    }
  }
  return pdfDoc.context.stream(ops.join('\n'), {
    Type: 'XObject',
    Subtype: 'Form',
    BBox: rect,
    Resources:
      m.type === 'highlight'
        ? { ExtGState: { GsM: { Type: 'ExtGState', BM: 'Multiply', ca: 1 } } }
        : {},
  })
}

const SUBTYPE: Record<MarkupInput['type'], string> = {
  highlight: 'Highlight',
  underline: 'Underline',
  strikeout: 'StrikeOut',
  squiggly: 'Squiggly',
}

function validMarkup(m: MarkupInput): boolean {
  if (!Array.isArray(m.color) || m.color.length !== 3) return false
  if (!m.color.every((c) => typeof c === 'number' && Number.isFinite(c) && c >= 0 && c <= 1)) {
    return false
  }
  if (!Array.isArray(m.quads) || m.quads.length === 0) return false
  return m.quads.every(
    (q) =>
      Array.isArray(q) &&
      q.length === 8 &&
      q.every((v) => typeof v === 'number' && Number.isFinite(v)),
  )
}

function addMarkup(pdfDoc: PDFDocument, page: PDFPage, m: MarkupInput, author: string): void {
  const xs = m.quads.flatMap((q) => [q[0]!, q[2]!, q[4]!, q[6]!])
  const ys = m.quads.flatMap((q) => [q[1]!, q[3]!, q[5]!, q[7]!])
  const rect = [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)]
  const pageRot = ((page.getRotation().angle % 360) + 360) % 360
  const apRef = pdfDoc.context.register(markupAppearance(pdfDoc, m, rect, pageRot))
  const annot = pdfDoc.context.obj({
    Type: 'Annot',
    Subtype: SUBTYPE[m.type],
    Rect: rect,
    QuadPoints: m.quads.flat(),
    C: m.color,
    F: 4,
    T: PDFHexString.fromText(author),
    P: page.ref,
    AP: { N: apRef },
  })
  appendAnnot(pdfDoc, page, pdfDoc.context.register(annot))
}

function appendAnnot(pdfDoc: PDFDocument, page: PDFPage, annotRef: PDFRef): void {
  const existing = page.node.lookupMaybe(PDFName.of('Annots'), PDFArray)
  if (existing) {
    existing.push(annotRef)
  } else {
    page.node.set(PDFName.of('Annots'), pdfDoc.context.obj([annotRef]))
  }
}

function squigglyOps(
  ops: string[],
  ax: number,
  ay: number,
  dx: number,
  dy: number,
  px: number,
  py: number,
  length: number,
): void {
  const half = 2
  const amp = 1.5
  const at = (d: number, off: number) =>
    `${num(ax + dx * d + px * off)} ${num(ay + dy * d + py * off)}`
  ops.push(`${at(0, amp)} m`)
  let side = 1
  let from = 0
  while (from < length) {
    const to = Math.min(from + half, length)

    const ctrl = amp + (side * 4 * amp) / 3
    const third = (to - from) / 3
    ops.push(`${at(from + third, ctrl)} ${at(from + 2 * third, ctrl)} ${at(to, amp)} c`)
    from = to
    side = -side
  }
  ops.push('S')
}

function ellipseOps(x1: number, y1: number, x2: number, y2: number): string[] {
  const k = 0.5522847
  const cx = (x1 + x2) / 2
  const cy = (y1 + y2) / 2
  const rx = Math.abs(x2 - x1) / 2
  const ry = Math.abs(y2 - y1) / 2
  const n = num
  return [
    `${n(cx + rx)} ${n(cy)} m`,
    `${n(cx + rx)} ${n(cy + k * ry)} ${n(cx + k * rx)} ${n(cy + ry)} ${n(cx)} ${n(cy + ry)} c`,
    `${n(cx - k * rx)} ${n(cy + ry)} ${n(cx - rx)} ${n(cy + k * ry)} ${n(cx - rx)} ${n(cy)} c`,
    `${n(cx - rx)} ${n(cy - k * ry)} ${n(cx - k * rx)} ${n(cy - ry)} ${n(cx)} ${n(cy - ry)} c`,
    `${n(cx + k * rx)} ${n(cy - ry)} ${n(cx + rx)} ${n(cy - k * ry)} ${n(cx + rx)} ${n(cy)} c`,
    'S',
  ]
}

async function addImageStamp(
  pdfDoc: PDFDocument,
  page: PDFPage,
  d: Extract<DrawingInput, { kind: 'image' }>,
  author: string,
): Promise<void> {
  const png = await pdfDoc.embedPng(d.image)
  const [x1, y1, x2, y2] = d.rect
  const rw = x2 - x1
  const rh = y2 - y1
  const rot = ((page.getRotation().angle % 360) + 360) % 360

  const cm =
    rot === 90
      ? `0 ${num(rh)} ${num(-rw)} 0 ${num(rw)} 0`
      : rot === 180
        ? `${num(-rw)} 0 0 ${num(-rh)} ${num(rw)} ${num(rh)}`
        : rot === 270
          ? `0 ${num(-rh)} ${num(rw)} 0 0 ${num(rh)}`
          : `${num(rw)} 0 0 ${num(rh)} 0 0`
  const ap = pdfDoc.context.stream(`q ${cm} cm /Im0 Do Q`, {
    Type: 'XObject',
    Subtype: 'Form',
    BBox: [0, 0, num(rw), num(rh)],
    Resources: { XObject: { Im0: png.ref } },
  })
  const annot = pdfDoc.context.obj({
    Type: 'Annot',
    Subtype: 'Stamp',
    Rect: [num(x1), num(y1), num(x2), num(y2)],
    F: 4,
    P: page.ref,
    AP: { N: pdfDoc.context.register(ap) },
  })
  annot.set(PDFName.of('T'), PDFHexString.fromText(author))
  setVisualSignatureMetadata(annot, d.formFieldName)
  appendAnnot(pdfDoc, page, pdfDoc.context.register(annot))
}

function applyOutline(
  pdfDoc: PDFDocument,
  entries: readonly OutlineEntryInput[],
  deleted: ReadonlySet<number>,
): void {

  const prune = (list: readonly OutlineEntryInput[]): OutlineEntryInput[] =>
    list
      .filter((entry) => !deleted.has(entry.pageIndex))
      .map((entry) => ({
        ...entry,
        children: entry.children?.length ? prune(entry.children) : undefined,
      }))

  const kept = prune(entries)

  if (entries.length > 0 && kept.length === 0) return

  const verify = (list: readonly OutlineEntryInput[]): void => {
    for (const entry of list) {
      const title = typeof entry.title === 'string' ? entry.title.trim() : ''
      if (title === '') throw new Error('Outline entries need a non-empty title.')
      if (
        !Number.isInteger(entry.pageIndex) ||
        entry.pageIndex < 0 ||
        entry.pageIndex >= pdfDoc.getPageCount()
      ) {
        throw new Error(`Outline entry "${title}" points at page ${entry.pageIndex}.`)
      }
      if (entry.children?.length) verify(entry.children)
    }
  }
  verify(kept)

  const pages = pdfDoc.getPages()
  const rootRef = pdfDoc.context.register(pdfDoc.context.obj({ Type: 'Outlines' }))

  const build = (
    list: readonly OutlineEntryInput[],
    parentRef: PDFRef,
  ): { first: PDFRef | null; last: PDFRef | null; total: number } => {
    let first: PDFRef | null = null
    let previous: PDFRef | null = null
    let count = 0
    for (const entry of list) {
      const page = pages[entry.pageIndex]!
      const dict = pdfDoc.context.obj({
        Title: PDFHexString.fromText(entry.title.trim()),
        Parent: parentRef,
        Dest: pdfDoc.context.obj([
          page.ref,
          PDFName.of('XYZ'),
          0,
          typeof entry.top === 'number' ? num(entry.top) : null,
          null,
        ]),
      })
      const ref = pdfDoc.context.register(dict)
      count += 1
      if (previous !== null) {
        ;(pdfDoc.context.lookup(previous, PDFDict) as PDFDict).set(PDFName.of('Next'), ref)
        dict.set(PDFName.of('Prev'), previous)
      }
      if (first === null) first = ref
      previous = ref
      if (entry.children?.length) {
        const child = build(entry.children, ref)
        if (child.first) dict.set(PDFName.of('First'), child.first)
        if (child.last) dict.set(PDFName.of('Last'), child.last)
        dict.set(PDFName.of('Count'), PDFNumber.of(child.total))
        count += child.total
      }
    }
    return { first, last: previous, total: count }
  }

  const top = build(kept, rootRef)
  const root = pdfDoc.context.lookup(rootRef, PDFDict) as PDFDict

  if (top.first) root.set(PDFName.of('First'), top.first)
  if (top.last) root.set(PDFName.of('Last'), top.last)
  root.set(PDFName.of('Count'), PDFNumber.of(top.total))
  pdfDoc.catalog.set(PDFName.of('Outlines'), rootRef)
}

function addLinkAnnot(
  pdfDoc: PDFDocument,
  pages: PDFPage[],
  page: PDFPage,
  d: Extract<DrawingInput, { kind: 'link' }>,
): void {
  const annot = pdfDoc.context.obj({
    Type: 'Annot',
    Subtype: 'Link',
    Rect: [num(d.rect[0]), num(d.rect[1]), num(d.rect[2]), num(d.rect[3])],
    F: 4,
    P: page.ref,
  })
  if (d.url) {
    annot.set(
      PDFName.of('A'),
      pdfDoc.context.obj({ Type: 'Action', S: 'URI', URI: PDFString.of(d.url) }),
    )
  } else {
    const target = pages[(d.destPage ?? 1) - 1]
    if (!target) return
    annot.set(
      PDFName.of('Dest'),
      pdfDoc.context.obj([target.ref, PDFName.of('XYZ'), null, null, null]),
    )
  }
  appendAnnot(pdfDoc, page, pdfDoc.context.register(annot))
}

function pdfDateString(ms: number): string {
  const d = new Date(ms)
  const p = (n: number) => String(n).padStart(2, '0')
  const off = -d.getTimezoneOffset()
  const sign = off >= 0 ? '+' : '-'
  const abs = Math.abs(off)
  return (
    `D:${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}` +
    `${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}` +
    `${sign}${p(Math.floor(abs / 60))}'${p(abs % 60)}'`
  )
}

const NOTE_RECT_TOL = 2

const noteRectsClose = (a: readonly number[], b: readonly number[]): boolean =>
  Math.abs(Math.min(a[0]!, a[2]!) - Math.min(b[0]!, b[2]!)) <= NOTE_RECT_TOL &&
  Math.abs(Math.max(a[1]!, a[3]!) - Math.max(b[1]!, b[3]!)) <= NOTE_RECT_TOL

function findNoteAnnotRef(
  pdfDoc: PDFDocument,
  page: PDFPage,
  target: NoteReplyTarget,
): PDFRef | null {
  const annots = page.node.lookupMaybe(PDFName.of('Annots'), PDFArray)
  if (!annots) return null
  const matches: PDFRef[] = []
  for (let i = 0; i < annots.size(); i++) {
    const ref = annots.get(i)
    if (!(ref instanceof PDFRef)) continue
    const dict = pdfDoc.context.lookupMaybe(ref, PDFDict)
    if (!dict || dict.lookupMaybe(PDFName.of('Subtype'), PDFName) !== PDFName.of('Text')) continue
    const rectArr = dict.lookupMaybe(PDFName.of('Rect'), PDFArray)
    if (!rectArr || rectArr.size() !== 4) continue
    const rect: number[] = []
    for (let j = 0; j < rectArr.size(); j++) {
      const v = rectArr.lookupMaybe(j, PDFNumber)
      if (v) rect.push(v.asNumber())
    }
    if (rect.length !== 4 || !noteRectsClose(rect, target.rect)) continue
    const contents = dict.lookup(PDFName.of('Contents'))
    const text =
      contents instanceof PDFString || contents instanceof PDFHexString ? contents.decodeText() : ''
    if (text !== target.contents) continue
    if (ref.objectNumber === target.objNum) return ref
    matches.push(ref)
  }
  return matches[0] ?? null
}

function noteAppearance(
  pdfDoc: PDFDocument,
  rect: number[],
  color: [number, number, number],
): ReturnType<typeof pdfDoc.context.stream> {
  const [x0, y0, x1, y1] = rect as [number, number, number, number]
  const [r, g, b] = color
  const w = x1 - x0
  const h = y1 - y0

  const sx = w / 20
  const sy = h / 18
  const p = (vx: number, vy: number) => `${num(x0 + vx * sx)} ${num(y0 + vy * sy)}`
  const line = 0.75 * Math.min(sx, sy)
  const dark = (f: number) => `${num(r * f)} ${num(g * f)} ${num(b * f)}`

  const body = [
    `${p(1, 4.5)} m`,
    `${p(1, 0.5)} l`,
    `${p(6, 4.5)} l`,
    `${p(17.5, 4.5)} l`,
    `${p(20, 8)} l`,
    `${p(20, 15.5)} l`,
    `${p(17.5, 18)} l`,
    `${p(2.5, 18)} l`,
    `${p(0, 15.5)} l`,
    `${p(0, 8)} l`,
    `${p(1, 4.5)} l`,
    'B',
  ].join('\n')

  const rules = [5.5, 9, 12.5]
    .map((y, i) => `${p(3.5, y)} m ${p(i === 1 ? 13 : 16.5, y)} l S`)
    .join('\n')

  const ops = [
    '/NoteRGB CS',
    `${dark(0.62)} SCN`,
    `${num(line)} w`,
    '/NoteRGB cs',
    `${num(r)} ${num(g)} ${num(b)} scn`,
    body,
    `${dark(0.62)} SCN`,
    `${num(line * 0.7)} w`,
    rules,
  ]
  return pdfDoc.context.stream(ops.join('\n'), {
    Type: 'XObject',
    Subtype: 'Form',
    BBox: rect,
    Resources: { ColorSpace: { NoteRGB: 'DeviceRGB' } },
  })
}

const CARET_HALF_WIDTH = 8
const CARET_DEPTH = 6

function addDrawing(
  pdfDoc: PDFDocument,
  page: PDFPage,
  d: DrawingInput,

  noteRefs?: Map<string, PDFRef>,

  measureLabel?: MeasureLabel,
  author = DEFAULT_ANNOT_AUTHOR,
): void {
  if (d.kind === 'image') return
  if (d.kind === 'link') return
  const [r, g, b] = d.color

  if (d.kind === 'note') {
    const [x, y] = d.at
    const rect: [number, number, number, number] = [x, y - 18, x + 20, y]
    const annot = pdfDoc.context.obj({
      Type: 'Annot',
      Subtype: 'Text',
      Rect: rect.map(num),
      Name: 'Comment',
      C: d.color,
      F: 4,
      P: page.ref,
      AP: { N: pdfDoc.context.register(noteAppearance(pdfDoc, rect, d.color)) },
    })
    annot.set(PDFName.of('Contents'), PDFHexString.fromText(d.contents))
    annot.set(PDFName.of('T'), PDFHexString.fromText(d.author || author))
    const when = pdfDateString(d.createdMs ?? Date.now())
    annot.set(PDFName.of('CreationDate'), PDFString.of(when))
    annot.set(PDFName.of('M'), PDFString.of(when))

    const parentRef = d.replyToLocalId
      ? (noteRefs?.get(d.replyToLocalId) ?? null)
      : d.replyToSaved
        ? findNoteAnnotRef(pdfDoc, page, d.replyToSaved)
        : null
    if (parentRef) {
      annot.set(PDFName.of('IRT'), parentRef)
      annot.set(PDFName.of('RT'), PDFName.of('R'))
    }
    const ref = pdfDoc.context.register(annot)
    if (d.localId) noteRefs?.set(d.localId, ref)
    appendAnnot(pdfDoc, page, ref)
    return
  }

  if (d.kind === 'caret') {
    const [x, y] = d.point
    const rect = [num(x - 10), num(y - 10), num(x + 10), num(y + 10)]

    const ops = [
      `${r} ${g} ${b} rg`,
      `${num(x)} ${num(y)} m ${num(x - CARET_HALF_WIDTH)} ${num(y - CARET_DEPTH)} l ${num(x + CARET_HALF_WIDTH)} ${num(y - CARET_DEPTH)} l f`,
    ]
    const ap = pdfDoc.context.stream(ops.join('\n'), {
      Type: 'XObject',
      Subtype: 'Form',
      BBox: rect,
    })
    const annot = pdfDoc.context.obj({
      Type: 'Annot',
      Subtype: 'Caret',
      Rect: rect,
      F: 4,
      P: page.ref,
      C: d.color,
      AP: { N: pdfDoc.context.register(ap) },
    })
    annot.set(PDFName.of('T'), PDFHexString.fromText(author))
    appendAnnot(pdfDoc, page, pdfDoc.context.register(annot))
    return
  }

  if (d.kind === 'polygon') {
    const xs = d.vertices.map((v) => v[0])
    const ys = d.vertices.map((v) => v[1])
    const rect = [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)].map(num)

    const ops = [`${num(d.width)} w 1 J 1 j ${r} ${g} ${b} RG`]
    d.vertices.forEach(([vx, vy], i) => {
      ops.push(`${num(vx)} ${num(vy)} ${i === 0 ? 'm' : 'l'}`)
    })
    ops.push('h S')
    const ap = pdfDoc.context.stream(ops.join('\n'), {
      Type: 'XObject',
      Subtype: 'Form',
      BBox: rect,
    })
    const annot = pdfDoc.context.obj({
      Type: 'Annot',
      Subtype: 'Polygon',
      Rect: rect,
      Vertices: d.vertices.flat().map(num),
      F: 4,
      P: page.ref,
      C: d.color,
      BS: { W: d.width },
      AP: { N: pdfDoc.context.register(ap) },
    })
    annot.set(PDFName.of('T'), PDFHexString.fromText(author))
    appendAnnot(pdfDoc, page, pdfDoc.context.register(annot))
    return
  }

  const ops: string[] = [`${num(d.width)} w 1 J 1 j ${r} ${g} ${b} RG`]
  let xs: number[] = []
  let ys: number[] = []
  let subtype: string

  if (d.kind === 'ink') {
    subtype = 'Ink'
    for (const path of d.paths) {
      if (path.length < 4) continue
      ops.push(`${num(path[0]!)} ${num(path[1]!)} m`)
      for (let i = 2; i < path.length; i += 2) ops.push(`${num(path[i]!)} ${num(path[i + 1]!)} l`)
      ops.push('S')
      for (let i = 0; i < path.length; i += 2) {
        xs.push(path[i]!)
        ys.push(path[i + 1]!)
      }
    }
  } else if (d.kind === 'rect' || d.kind === 'ellipse') {
    const [x1, y1, x2, y2] = d.rect
    subtype = d.kind === 'rect' ? 'Square' : 'Circle'
    if (d.kind === 'rect') ops.push(`${num(x1)} ${num(y1)} ${num(x2 - x1)} ${num(y2 - y1)} re S`)
    else ops.push(...ellipseOps(x1, y1, x2, y2))
    xs = [x1, x2]
    ys = [y1, y2]
  } else {
    const [fx, fy] = d.from
    const [tx, ty] = d.to
    subtype = 'Line'
    ops.push(`${num(fx)} ${num(fy)} m ${num(tx)} ${num(ty)} l S`)
    xs = [fx, tx]
    ys = [fy, ty]
    if (d.kind === 'measure' && measureLabel) {

      const mx = (fx + tx) / 2
      const my = (fy + ty) / 2
      const ang = Math.atan2(ty - fy, tx - fx)
      const flip = Math.abs(ang) > Math.PI / 2
      const tilt = flip ? ang + Math.PI : ang
      const cos = num(Math.cos(tilt))
      const sin = num(Math.sin(tilt))
      const transform = `${cos} ${sin} ${-sin} ${cos} ${num(mx)} ${num(my + 6)}`
      const size = MEASURE_LABEL_SIZE
      let halfW: number
      let top: number
      let bottom: number
      if (measureLabel.kind === 'standard') {
        const { font, text } = measureLabel
        halfW = font.widthOfTextAtSize(text, size) / 2
        top = font.heightAtSize(size, { descender: false })
        bottom = top - font.heightAtSize(size)
        ops.push(`BT ${r} ${g} ${b} rg /F1 ${size} Tf`, `${transform} Tm`)
        ops.push(`${num(-halfW)} 0 Td`, `${font.encodeText(text)} Tj ET`)
      } else {
        halfW = measureLabel.page.width / 2
        bottom = measureLabel.bottom
        top = bottom + measureLabel.page.height
        ops.push(`q ${transform} cm`, `1 0 0 1 ${num(-halfW)} ${num(bottom)} cm /Label Do Q`)
      }

      // Include the entire rotated label, not just its baseline, in the appearance.
      for (const x of [-halfW, halfW]) {
        for (const y of [bottom, top]) {
          xs.push(mx + cos * x - sin * y)
          ys.push(my + 6 + sin * x + cos * y)
        }
      }
    }
    if (d.kind === 'arrow') {
      const ang = Math.atan2(ty - fy, tx - fx)
      const len = Math.max(9, d.width * 4.5)
      for (const off of [-0.45, 0.45]) {
        const hx = tx - len * Math.cos(ang + off)
        const hy = ty - len * Math.sin(ang + off)
        ops.push(`${num(tx)} ${num(ty)} m ${num(hx)} ${num(hy)} l S`)
        xs.push(hx)
        ys.push(hy)
      }
    }
  }

  const pad = d.width + 2
  const rect = [
    Math.min(...xs) - pad,
    Math.min(...ys) - pad,
    Math.max(...xs) + pad,
    Math.max(...ys) + pad,
  ]

  const ap = pdfDoc.context.stream(ops.join('\n'), {
    Type: 'XObject',
    Subtype: 'Form',
    BBox: rect,
    ...(measureLabel?.kind === 'standard' ? { Resources: { Font: { F1: measureLabel.font.ref } } } : {}),
    ...(measureLabel?.kind === 'embedded' ? { Resources: { XObject: { Label: measureLabel.page.ref } } } : {}),
  })
  const annot = pdfDoc.context.obj({
    Type: 'Annot',
    Subtype: subtype,
    Rect: rect,
    C: d.color,
    F: 4,
    P: page.ref,
    BS: { W: d.width },
    AP: { N: pdfDoc.context.register(ap) },
  })
  if (d.kind === 'ink') annot.set(PDFName.of('InkList'), pdfDoc.context.obj(d.paths))
  if (d.kind === 'line' || d.kind === 'arrow') {
    annot.set(PDFName.of('L'), pdfDoc.context.obj([...d.from, ...d.to]))
  }
  if (d.kind === 'measure') {
    annot.set(PDFName.of('L'), pdfDoc.context.obj([...d.from, ...d.to]))
    annot.set(PDFName.of('Contents'), PDFHexString.fromText(d.label))
  }
  annot.set(PDFName.of('T'), PDFHexString.fromText(author))
  if (d.kind === 'ink') setVisualSignatureMetadata(annot, d.formFieldName)
  appendAnnot(pdfDoc, page, pdfDoc.context.register(annot))
}

function applyFormValues(pdfDoc: PDFDocument, values: FormValueInput[]): void {
  const form = pdfDoc.getForm()
  for (const v of values) {
    if (v.kind === 'text') {
      form.getTextField(v.name).setText(v.value ?? '')
    } else if (v.kind === 'radio') {
      const rg = form.getRadioGroup(v.name)
      if (v.value) rg.select(v.value)
      else rg.clear()
    } else if (v.kind === 'choice') {
      const f = form.getField(v.name)
      if (f instanceof PDFDropdown || f instanceof PDFOptionList) {
        if (v.value) f.select(v.value)
        else f.clear()
      }
    } else {
      const cb = form.getCheckBox(v.name)
      if (v.checked) cb.check()
      else cb.uncheck()
    }
  }
}

export async function extractPagesBytes(bytes: Uint8Array, pages: number[]): Promise<Uint8Array> {
  const src = await PDFDocument.load(bytes, { updateMetadata: false })
  const out = await PDFDocument.create()
  const valid = pages.filter((p) => p >= 0 && p < src.getPageCount())
  const copied = await out.copyPages(src, valid)
  for (const p of copied) out.addPage(p)
  return out.save({ useObjectStreams: false })
}

export async function insertPdfBytes(
  bytes: Uint8Array,
  otherBytes: Uint8Array,
  afterPageIndex: number,
): Promise<{ merged: Uint8Array; count: number }> {
  const dst = await PDFDocument.load(bytes, { updateMetadata: false })
  const src = await PDFDocument.load(otherBytes, { updateMetadata: false })
  const copied = await dst.copyPages(src, src.getPageIndices())
  let at = Math.min(Math.max(afterPageIndex + 1, 0), dst.getPageCount())
  for (const p of copied) dst.insertPage(at++, p)
  return { merged: await dst.save({ useObjectStreams: false }), count: copied.length }
}

export async function insertBlankPageBytes(
  bytes: Uint8Array,
  afterPageIndex: number,
): Promise<Uint8Array> {
  const doc = await PDFDocument.load(bytes, { updateMetadata: false })
  const at = Math.min(Math.max(afterPageIndex + 1, 0), doc.getPageCount())
  const ref = doc.getPage(Math.min(Math.max(afterPageIndex, 0), doc.getPageCount() - 1))
  const page = doc.insertPage(at, [ref.getWidth(), ref.getHeight()])

  page.setRotation(ref.getRotation())
  return doc.save({ useObjectStreams: false })
}

export async function splitPdfBytes(bytes: Uint8Array, chunkSize: number): Promise<Uint8Array[]> {
  const src = await PDFDocument.load(bytes, { updateMetadata: false })
  const total = src.getPageCount()
  const size = Math.max(1, Math.floor(chunkSize))
  const out: Uint8Array[] = []
  for (let start = 0; start < total; start += size) {
    const part = await PDFDocument.create()
    const count = Math.min(size, total - start)
    const copied = await part.copyPages(
      src,
      Array.from({ length: count }, (_, i) => start + i),
    )
    for (const p of copied) part.addPage(p)
    out.push(await part.save({ useObjectStreams: false }))
  }
  return out
}

export interface MergePagesOptions {

  perSheet: number

  direction: 'horizontal' | 'vertical'

  separator: boolean
}

export function mergeGrid(perSheet: number): { cols: number; rows: number } {
  const n = Math.min(Math.max(Math.floor(perSheet), 2), 16)
  if (n === 2) return { cols: 2, rows: 1 }
  const cols = Math.ceil(Math.sqrt(n))
  return { cols, rows: Math.ceil(n / cols) }
}

export async function mergePagesBytes(
  bytes: Uint8Array,
  options: MergePagesOptions,
): Promise<Uint8Array> {
  const perSheet = Math.min(Math.max(Math.floor(options.perSheet), 2), 16)
  const src = await PDFDocument.load(bytes, { updateMetadata: false })
  const out = await PDFDocument.create()
  const total = src.getPageCount()
  const first = src.getPage(0)
  const { cols, rows } = mergeGrid(perSheet)
  const normalizeRotation = (angle: number): number =>
    (((Math.round(angle / 90) * 90) % 360) + 360) % 360
  const firstRotation = normalizeRotation(first.getRotation().angle)
  const firstTurns = firstRotation === 90 || firstRotation === 270
  const firstDisplayW = firstTurns ? first.getHeight() : first.getWidth()
  const firstDisplayH = firstTurns ? first.getWidth() : first.getHeight()
  const sheetW = perSheet === 2 ? firstDisplayH : firstDisplayW
  const sheetH = perSheet === 2 ? firstDisplayW : firstDisplayH

  for (const p of src.getPages()) {
    if (!p.node.Contents()) {
      p.node.set(PDFName.of('Contents'), src.context.register(src.context.stream('')))
    }
  }
  const embedded = await out.embedPages(src.getPages())
  const cellW = sheetW / cols
  const cellH = sheetH / rows
  for (let start = 0; start < total; start += perSheet) {
    const sheet = out.addPage([sheetW, sheetH])
    for (let i = 0; i < perSheet && start + i < total; i++) {
      const ep = embedded[start + i]!
      const sourcePage = src.getPage(start + i)
      const rotation = normalizeRotation(sourcePage.getRotation().angle)
      const turns = rotation === 90 || rotation === 270
      const displayW = turns ? ep.height : ep.width
      const displayH = turns ? ep.width : ep.height
      const scale = Math.min(cellW / displayW, cellH / displayH)
      const w = ep.width * scale
      const h = ep.height * scale
      const col = options.direction === 'vertical' ? Math.floor(i / rows) : i % cols
      const row = options.direction === 'vertical' ? i % rows : Math.floor(i / cols)
      const cellX = col * cellW
      const cellY = sheetH - (row + 1) * cellH
      const x =
        rotation === 90
          ? cellX + (cellW - h) / 2
          : rotation === 180
            ? cellX + (cellW + w) / 2
            : rotation === 270
              ? cellX + (cellW + h) / 2
              : cellX + (cellW - w) / 2
      const y =
        rotation === 90
          ? cellY + (cellH + w) / 2
          : rotation === 180
            ? cellY + (cellH + h) / 2
            : rotation === 270
              ? cellY + (cellH - w) / 2
              : cellY + (cellH - h) / 2
      sheet.drawPage(ep, {
        x,
        y,
        xScale: scale,
        yScale: scale,
        rotate: degrees((360 - rotation) % 360),
      })
    }
    if (options.separator) {

      const line = { thickness: 0.75, color: rgb(0.62, 0.62, 0.62) }
      for (let c = 1; c < cols; c++) {
        sheet.drawLine({
          start: { x: c * cellW, y: 0 },
          end: { x: c * cellW, y: sheetH },
          ...line,
        })
      }
      for (let r = 1; r < rows; r++) {
        sheet.drawLine({
          start: { x: 0, y: r * cellH },
          end: { x: sheetW, y: r * cellH },
          ...line,
        })
      }
    }
  }
  return out.save({ useObjectStreams: false })
}

export async function replacePagesBytes(
  bytes: Uint8Array,
  otherBytes: Uint8Array,
  pages: number[],
): Promise<{ merged: Uint8Array; removed: number; inserted: number }> {
  const dst = await PDFDocument.load(bytes, { updateMetadata: false })
  const src = await PDFDocument.load(otherBytes, { updateMetadata: false })
  const valid = [...new Set(pages.filter((p) => p >= 0 && p < dst.getPageCount()))].sort(
    (a, b) => a - b,
  )
  if (valid.length === 0) throw new Error('replacePages: no valid pages to replace')
  const at = valid[0]!
  for (const p of [...valid].reverse()) dst.removePage(p)
  const copied = await dst.copyPages(src, src.getPageIndices())
  let i = Math.min(at, dst.getPageCount())
  for (const p of copied) dst.insertPage(i++, p)
  return {
    merged: await dst.save({ useObjectStreams: false }),
    removed: valid.length,
    inserted: copied.length,
  }
}

export async function setPageSizeBytes(
  bytes: Uint8Array,
  targetW: number,
  targetH: number,
): Promise<Uint8Array> {
  const doc = await PDFDocument.load(bytes, { updateMetadata: false })
  for (const page of doc.getPages()) {
    const rot = ((page.getRotation().angle % 360) + 360) % 360
    const tw = rot === 90 || rot === 270 ? targetH : targetW
    const th = rot === 90 || rot === 270 ? targetW : targetH
    const { x, y, width: w, height: h } = page.getMediaBox()
    if (w === tw && h === th) continue
    const k = Math.min(tw / w, th / h)
    page.scaleContent(k, k)
    page.scaleAnnotations(k, k)

    const bx = x * k - (tw - w * k) / 2
    const by = y * k - (th - h * k) / 2
    page.setMediaBox(bx, by, tw, th)
    page.setCropBox(bx, by, tw, th)
  }
  return doc.save({ useObjectStreams: false })
}

function displayFracToUserRect(
  rot: number,
  box: { x: number; y: number; width: number; height: number },
  l: number,
  t: number,
  r: number,
  b: number,
): { x: number; y: number; w: number; h: number } {
  const { x: x0, y: y0, width: W, height: H } = box
  if (rot === 90) {

    return { x: x0 + t * W, y: y0 + l * H, w: (b - t) * W, h: (r - l) * H }
  }
  if (rot === 180) {
    return { x: x0 + (1 - r) * W, y: y0 + t * H, w: (r - l) * W, h: (b - t) * H }
  }
  if (rot === 270) {
    return { x: x0 + (1 - b) * W, y: y0 + (1 - r) * H, w: (b - t) * W, h: (r - l) * H }
  }
  return { x: x0 + l * W, y: y0 + (1 - b) * H, w: (r - l) * W, h: (b - t) * H }
}

export async function splitPagesBytes(bytes: Uint8Array, perPage: 2 | 4 | 9): Promise<Uint8Array> {
  const src = await PDFDocument.load(bytes, { updateMetadata: false })
  const out = await PDFDocument.create()
  const { cols, rows } = mergeGrid(perPage)
  const total = src.getPageCount()
  for (let i = 0; i < total; i++) {
    const copies = await out.copyPages(
      src,
      Array.from({ length: perPage }, () => i),
    )
    for (let c = 0; c < perPage; c++) {
      const page = copies[c]!
      const rot = ((page.getRotation().angle % 360) + 360) % 360
      const col = c % cols
      const row = Math.floor(c / cols)
      const rect = displayFracToUserRect(
        rot,
        page.getCropBox(),
        col / cols,
        row / rows,
        (col + 1) / cols,
        (row + 1) / rows,
      )
      page.setMediaBox(rect.x, rect.y, rect.w, rect.h)
      page.setCropBox(rect.x, rect.y, rect.w, rect.h)
      out.addPage(page)
    }
  }
  return out.save({ useObjectStreams: false })
}

export interface CropFractionsRect {
  l: number
  t: number
  r: number
  b: number
}

export async function cropPagesBytes(
  bytes: Uint8Array,
  pages: number[],
  frac: CropFractionsRect,
): Promise<Uint8Array> {
  const doc = await PDFDocument.load(bytes, { updateMetadata: false })
  const l = Math.min(Math.max(frac.l, 0), 1)
  const t = Math.min(Math.max(frac.t, 0), 1)
  const r = Math.min(Math.max(frac.r, l), 1)
  const b = Math.min(Math.max(frac.b, t), 1)
  if (r - l <= 0 || b - t <= 0) throw new Error('cropPages: empty crop rect')
  for (const idx of pages) {
    if (idx < 0 || idx >= doc.getPageCount()) continue
    const page = doc.getPage(idx)
    const rot = ((page.getRotation().angle % 360) + 360) % 360
    const rect = displayFracToUserRect(rot, page.getCropBox(), l, t, r, b)
    page.setCropBox(rect.x, rect.y, rect.w, rect.h)
  }
  return doc.save({ useObjectStreams: false })
}

export async function mergePdfBytes(
  first: Uint8Array,
  others: Uint8Array[],
): Promise<{ merged: Uint8Array; appended: number }> {
  const dst = await PDFDocument.load(first, { updateMetadata: false })
  let appended = 0
  for (const otherBytes of others) {
    const src = await PDFDocument.load(otherBytes, { updateMetadata: false })
    const copied = await dst.copyPages(src, src.getPageIndices())
    for (const p of copied) dst.addPage(p)
    appended += copied.length
  }
  return { merged: await dst.save({ useObjectStreams: false }), appended }
}

function applyMetadata(pdfDoc: PDFDocument, meta: MetadataInput): void {
  if (meta.title !== undefined) pdfDoc.setTitle(meta.title)
  if (meta.author !== undefined) pdfDoc.setAuthor(meta.author)
  if (meta.subject !== undefined) pdfDoc.setSubject(meta.subject)
  if (meta.keywords !== undefined) {
    pdfDoc.setKeywords(
      meta.keywords
        .split(/[,，;；]/)
        .map((k) => k.trim())
        .filter(Boolean),
    )
  }
  pdfDoc.setModificationDate(new Date())
}

export interface SavePdfSkips {
  skippedTextEdits: TextEditFailure[]
  skippedTextInserts: TextInsertFailure[]
  skippedImageEdits: ImageEditFailure[]
}

function finalPageIndex(request: SavePdfRequest, p: number): number | null {
  if (request.pageOrder) {
    const i = request.pageOrder.indexOf(p)
    return i >= 0 ? i : null
  }
  const del = request.deletedPages ?? []
  if (del.includes(p)) return null
  return p - del.filter((d) => d < p).length
}

export function savedOutputPassword(request: SavePdfRequest): string | undefined {

  if (request.protectionDirty === false) return request.decryption?.userPassword
  return request.encryption?.userPassword
}

async function verifyContentEdits(
  bytes: Uint8Array,
  request: SavePdfRequest,
  skips: SavePdfSkips,
): Promise<void> {
  const failures: { pageIndex: number; reason: string }[] = []
  const appliedText = (request.textEdits ?? []).filter(
    (_e, editIndex) => !skips.skippedTextEdits.some((s) => s.editIndex === editIndex),
  )
  if (appliedText.length > 0) {
    const { verifyTextEdits } = await import('./text-edit')
    const remapped = appliedText.flatMap((e) => {
      const pageIndex = finalPageIndex(request, e.pageIndex)
      return pageIndex === null ? [] : [{ pageIndex, newText: e.newText }]
    })
    failures.push(...(await verifyTextEdits(bytes, remapped, savedOutputPassword(request))))
  }
  const appliedInserts = (request.textInserts ?? []).filter(
    (_insert, editIndex) =>
      !skips.skippedTextInserts.some((skipped) => skipped.editIndex === editIndex),
  )
  if (appliedInserts.length > 0) {
    const { verifyTextEdits } = await import('./text-edit')
    const remapped = appliedInserts.flatMap((insert) => {
      const pageIndex = finalPageIndex(request, insert.pageIndex)
      return pageIndex === null ? [] : [{ pageIndex, newText: insert.text }]
    })
    failures.push(...(await verifyTextEdits(bytes, remapped, savedOutputPassword(request))))
  }
  const appliedImages = (request.imageEdits ?? []).filter(
    (e, i) => e.kind !== 'deleteImage' && !skips.skippedImageEdits.some((s) => s.editIndex === i),
  )
  if (appliedImages.length > 0) {
    const { verifyImageEdits } = await import('./image-edit')
    const remapped = appliedImages.flatMap((e) => {
      const pageIndex = finalPageIndex(request, e.pageIndex)
      return pageIndex === null || e.kind === 'deleteImage' ? [] : [{ pageIndex, rect: e.rect }]
    })
    failures.push(...(await verifyImageEdits(bytes, remapped, savedOutputPassword(request))))
  }
  if (failures.length > 0) {
    const pages = [...new Set(failures.map((f) => f.pageIndex + 1))].sort((a, b) => a - b)

    throw new Error(
      `save-verify-failed pages=${pages.join(',')}: ${failures[0]!.reason}; the file was not written`,
    )
  }
}

// A user save is one transaction. Applying only the writable subset would
// invalidate the old anchors and incorrectly consume skipped edits on reload.
function assertCompletePdfSave(skips: SavePdfSkips): void {
  const problems = [
    ...skips.skippedTextEdits.map((s) => ({ ...s, kind: 'text' })),
    ...skips.skippedTextInserts.map((s) => ({ ...s, kind: 'insert' })),
    ...skips.skippedImageEdits.map((s) => ({ ...s, kind: 'image' })),
  ]
  if (!problems.length) return
  const pages = [...new Set(problems.map((p) => p.pageIndex + 1))].sort((a, b) => a - b)
  const details = problems.map((p) =>
    `${p.kind} #${p.editIndex + 1} (p.${p.pageIndex + 1}): ${p.reason}`).join('; ')
  throw new Error(`save-incomplete pages=${pages.join(',')}: ${details}`)
}

export async function savePdfToPath(
  sourcePath: string,
  targetPath: string,
  request: SavePdfRequest,
  beforeCommit?: () => void,
  writeOptions?: { exclusive?: boolean },
): Promise<SavePdfSkips> {
  const { bytes, ...skips } = await serializePdfSave(
    new Uint8Array(await readFile(sourcePath)),
    request,
    { requireAll: true },
  )
  await writePdfAtomically(targetPath, bytes, beforeCommit, writeOptions)
  return skips
}

export async function serializePdfSave(
  sourceBytes: Uint8Array,
  request: SavePdfRequest,
  options?: { requireAll: boolean },
): Promise<AppliedSaveRequest> {
  const result = await applySaveRequest(sourceBytes, request)
  if (options?.requireAll) assertCompletePdfSave(result)
  await verifyContentEdits(result.bytes, request, result)
  return result
}

export interface AppliedSaveRequest {
  bytes: Uint8Array

  skippedTextEdits: TextEditFailure[]
  skippedTextInserts: TextInsertFailure[]

  skippedImageEdits: ImageEditFailure[]
}

async function appendBlankPages(bytes: Uint8Array, blanks: BlankPageInput[]): Promise<Uint8Array> {
  const doc = await PDFDocument.load(bytes, { updateMetadata: false })
  for (const blank of [...blanks].sort((a, b) => a.pageIndex - b.pageIndex)) {
    if (blank.pageIndex !== doc.getPageCount()) {
      throw new Error(
        `Blank page index ${blank.pageIndex} does not follow the document (${doc.getPageCount()} pages)`,
      )
    }
    if (!(blank.width > 0) || !(blank.height > 0))
      throw new Error('Blank page needs a positive size')
    doc.addPage([blank.width, blank.height])
  }
  return doc.save({ useObjectStreams: false })
}

export async function applySaveRequest(
  bytes: Uint8Array,
  request: SavePdfRequest,
): Promise<AppliedSaveRequest> {

  const sourcePassword = request.decryption?.userPassword ?? request.encryption?.userPassword
  let originalProtection: OriginalProtection | null = null
  if (sourcePassword !== undefined) {
    const opened = await decryptDocument(bytes, sourcePassword)
    bytes = opened.bytes
    originalProtection = opened.protection ?? null
  }

  const preserved = request.protectionDirty === false ? originalProtection : null
  const protection: { preserved: OriginalProtection } | { fresh: PdfEncryptionInput } | null =
    preserved !== null ? { preserved } : request.encryption ? { fresh: request.encryption } : null
  const protect = (doc: PDFDocument): void => {
    if (protection === null) return
    if ('preserved' in protection) encryptDocumentWithOriginalProtection(doc, protection.preserved)
    else encryptDocument(doc, protection.fresh)
  }
  let skippedTextEdits: TextEditFailure[] = []
  let skippedTextInserts: TextInsertFailure[] = []
  let skippedImageEdits: ImageEditFailure[] = []
  if (request.annotDeletes && request.annotDeletes.length > 0) {

    const { applyAnnotDeletes } = await import('./annot-delete')
    bytes = await applyAnnotDeletes(bytes, request.annotDeletes)
  }
  if (request.blankPages && request.blankPages.length > 0) {

    bytes = await appendBlankPages(bytes, request.blankPages)
  }
  if (request.textEdits && request.textEdits.length > 0) {

    const { applyTextEdits } = await import('./text-edit')
    const applied = await applyTextEdits(bytes, request.textEdits)
    bytes = applied.bytes
    skippedTextEdits = applied.skipped
    for (const s of skippedTextEdits) {
      console.warn(`[pdf] text edit skipped on page ${s.pageIndex + 1}: ${s.reason}`)
    }
  }
  if (request.textInserts && request.textInserts.length > 0) {
    const { applyTextInserts } = await import('./text-edit')
    const applied = await applyTextInserts(bytes, request.textInserts)
    bytes = applied.bytes
    skippedTextInserts = applied.skipped
    for (const s of skippedTextInserts) {
      console.warn(`[pdf] text insert skipped on page ${s.pageIndex + 1}: ${s.reason}`)
    }
  }
  if (request.imageEdits && request.imageEdits.length > 0) {
    const { applyImageEdits } = await import('./image-edit')
    const applied = await applyImageEdits(bytes, request.imageEdits)
    bytes = applied.bytes
    skippedImageEdits = applied.skipped
  }
  const pdfDoc = await PDFDocument.load(bytes, { updateMetadata: false })
  if (request.formValues.length > 0) applyFormValues(pdfDoc, request.formValues)
  const pages = pdfDoc.getPages()

  for (const r of request.rotations ?? []) {
    const page = pages[r.pageIndex]
    if (page) page.setRotation(degrees((page.getRotation().angle + r.delta) % 360))
  }
  const author = request.annotationAuthor || DEFAULT_ANNOT_AUTHOR
  for (const m of request.markups) {
    const page = pages[m.pageIndex]
    if (page && validMarkup(m)) addMarkup(pdfDoc, page, m, author)
  }
  const noteRefs = new Map<string, PDFRef>()

  const drawings = request.drawings ?? []
  const writeMeasureLabel = createMeasureLabelWriter(pdfDoc)
  for (const d of drawings) {
    const page = pages[d.pageIndex]
    if (!page) continue
    if (d.kind === 'image') await addImageStamp(pdfDoc, page, d, author)
    else if (d.kind === 'link') addLinkAnnot(pdfDoc, pages, page, d)
    else {
      const label = d.kind === 'measure' ? await writeMeasureLabel(d.label, d.color) : undefined
      addDrawing(pdfDoc, page, d, noteRefs, label, author)
    }
  }

  for (const e of request.noteEdits ?? []) {
    const page = pages[e.pageIndex]
    if (!page) continue
    const ref = findNoteAnnotRef(pdfDoc, page, {
      objNum: e.objNum,
      rect: e.rect,
      contents: e.oldContents,
    })
    const dict = ref ? pdfDoc.context.lookupMaybe(ref, PDFDict) : null
    if (!dict) continue
    dict.set(PDFName.of('Contents'), PDFHexString.fromText(e.contents))
    dict.set(PDFName.of('M'), PDFString.of(pdfDateString(Date.now())))
  }
  for (const s of request.stamps ?? []) {
    const page = pages[s.pageIndex]
    if (!page) continue
    const png = await pdfDoc.embedPng(s.image)
    const [x1, y1, x2, y2] = s.rect
    page.drawImage(png, {
      x: x1,
      y: y1,
      width: x2 - x1,
      height: y2 - y1,
      opacity: s.opacity ?? 1,
    })
  }
  if (request.metadata) applyMetadata(pdfDoc, request.metadata)
  if (request.outline !== undefined && request.outline !== null) {

    applyOutline(pdfDoc, request.outline, new Set(request.deletedPages ?? []))
  }

  for (const redaction of request.redactions ?? []) {
    const page = pages[redaction.pageIndex]
    if (!page) continue
    page.node.delete(PDFName.of('Thumb'))
    page.node.delete(PDFName.of('PieceInfo'))
  }

  const deleted = new Set(request.deletedPages ?? [])
  const deletedPageRefs = new Set<PDFRef>()
  for (const idx of [...deleted].sort((a, b) => b - a)) {
    if (idx >= 0 && idx < pdfDoc.getPageCount() && pdfDoc.getPageCount() > 1) {
      deletedPageRefs.add(pages[idx]!.ref)
      pdfDoc.removePage(idx)
    }
  }
  pruneDeletedOutlineTargets(pdfDoc, deletedPageRefs)

  const order = request.pageOrder
  if (order && order.length > 0) {
    const target = order
      .filter((o) => !deleted.has(o))
      .map((o) => pages[o])
      .filter((p) => p !== undefined)
    if (target.length === pdfDoc.getPageCount()) {
      while (pdfDoc.getPageCount() > 0) pdfDoc.removePage(0)
      for (const p of target) pdfDoc.addPage(p)
    }
  }
  const staticFormFills = resultingStaticFormFills(request, pages.length)
  if (staticFormFills !== undefined) {
    if (staticFormFills.length === 0) pdfDoc.catalog.delete(STATIC_FORM_FILLS_KEY)
    else
      pdfDoc.catalog.set(
        STATIC_FORM_FILLS_KEY,
        PDFHexString.fromText(JSON.stringify(staticFormFills)),
      )
  }
  if (request.attachments) applyAttachments(pdfDoc, request.attachments)
  refreshFieldAppearances(pdfDoc)

  if (protection !== null && !request.redactions?.length) {

    await pdfDoc.flush()
    protect(pdfDoc)
  }
  let saved = await pdfDoc.save({ useObjectStreams: false, updateFieldAppearances: false })

  if (request.redactions?.length) {
    saved = await redactPdf(saved, request.redactions)
    if (protection !== null) {
      const cleaned = await PDFDocument.load(saved, { updateMetadata: false })
      await cleaned.flush()
      protect(cleaned)
      saved = await cleaned.save({ useObjectStreams: false })
    }
  }
  return {
    bytes: saved,
    skippedTextEdits,
    skippedTextInserts,
    skippedImageEdits,
  }
}

function refreshFieldAppearances(pdfDoc: PDFDocument): void {
  if (!pdfDoc.catalog.has(PDFName.of('AcroForm'))) return
  const form = pdfDoc.getForm()
  const font = form.getDefaultFont()
  let needAppearances = false
  for (const field of form.getFields()) {
    if (!field.needsAppearancesUpdate()) continue

    try {
      field.defaultUpdateAppearances(font)
    } catch {
      needAppearances = true
    }
  }
  if (needAppearances) form.acroForm.dict.set(PDFName.of('NeedAppearances'), PDFBool.True)
}
