import { readFileSync } from 'node:fs'
import { PDFDict, PDFDocument, PDFName, PDFRawStream, decodePDFRawStream } from 'pdf-lib'
import { fontCoversText, fontGlyphIds } from './font-cmap'
import { findFontCovering, findSystemFont, isTruetype } from './font-locate'
import { identityCffCharset, subsetTtf } from './font-subset'
import { pdfiumWasmPath } from './wasm-path'
import type {
  TextEditFailure,
  TextEditInput,
  TextEditValidation,
  TextInsertFailure,
  TextInsertInput,
} from '../shared/ipc'
import { SYNTHETIC_BOLD_STROKE_EM } from '../shared/ipc'
import { foldRadicals } from '../shared/radicals'
import { chainLayers } from '../shared/x-layers'
import {
  SHARED_TEMPLATE_REASON,
  chainIsExclusive,
  formDrawTree,
  liftOutOfForms,
  transformRect,
  walkPageText,
} from './form-text'
import type { FormChain, FormDrawTree } from './form-text'

export const FPDF_PAGEOBJ_TEXT = 1
const FPDF_FONT_TYPE1 = 1
const FPDF_FONT_TRUETYPE = 2
const FPDF_TEXTRENDERMODE_FILL_STROKE = 2
const FPDF_TEXTRENDERMODE_FILL_STROKE_CLIP = 6
const FPDF_LINEJOIN_ROUND = 1

export interface Pdfium {
  HEAPU8: Uint8Array
  HEAP32: Int32Array
  HEAPF32: Float32Array
  HEAPF64: Float64Array
  _malloc(size: number): number
  _free(ptr: number): void
  _PDFiumExt_Init(): void
  _PDFiumExt_OpenFileWriter(): number
  _PDFiumExt_SaveAsCopy(doc: number, writer: number): number
  _PDFiumExt_GetFileWriterSize(writer: number): number
  _PDFiumExt_GetFileWriterData(writer: number, buf: number, size: number): number
  _PDFiumExt_CloseFileWriter(writer: number): void
  _FPDF_LoadMemDocument(ptr: number, size: number, password: number): number
  _FPDF_CloseDocument(doc: number): void
  _FPDF_LoadPage(doc: number, index: number): number
  _FPDF_ClosePage(page: number): void
  _FPDF_GetPageCount(doc: number): number
  _FPDFText_LoadPage(page: number): number
  _FPDFText_ClosePage(textPage: number): void
  _FPDFText_CountChars(textPage: number): number

  _FPDFText_GetText(textPage: number, startIndex: number, count: number, buffer: number): number
  _FPDF_GetMetaText(doc: number, tag: number, buffer: number, bufferLen: number): number
  _FPDFText_GetTextObject(textPage: number, index: number): number
  _FPDFText_GetLooseCharBox(textPage: number, index: number, rect: number): number
  _FPDFText_GetCharOrigin(textPage: number, index: number, x: number, y: number): number
  _FPDFText_LoadFont(doc: number, data: number, size: number, fontType: number, cid: number): number
  _FPDFText_LoadStandardFont(doc: number, fontName: number): number
  _FPDFText_SetCharcodes(textObj: number, charcodes: number, count: number): number
  _FPDFText_SetText(textObj: number, text: number): number
  _FPDFFont_Close(font: number): void
  _FPDFPage_CountObjects(page: number): number
  _FPDFPage_GetObject(page: number, index: number): number
  _FPDFPage_RemoveObject(page: number, obj: number): number
  _FPDFPage_InsertObject(page: number, obj: number): void
  _FPDFPage_InsertObjectAtIndex?(page: number, obj: number, index: number): number
  _FPDFPage_GenerateContent(page: number): number
  _FPDFPageObj_GetType(obj: number): number
  _FPDFFormObj_CountObjects(form: number): number
  _FPDFFormObj_GetObject(form: number, index: number): number
  _FPDFFormObj_RemoveObject(form: number, obj: number): number
  _FPDFPageObj_Destroy(obj: number): void
  _FPDFPageObj_GetBounds(obj: number, l: number, b: number, r: number, t: number): number
  _FPDFImageObj_GetImageDataRaw(obj: number, buffer: number, buflen: number): number
  _FPDFPageObj_GetMatrix(obj: number, matrix: number): number
  _FPDFPageObj_SetMatrix(obj: number, matrix: number): number
  _FPDFPageObj_GetFillColor(obj: number, r: number, g: number, b: number, a: number): number
  _FPDFPageObj_SetFillColor(obj: number, r: number, g: number, b: number, a: number): number
  _FPDFPageObj_GetStrokeColor(obj: number, r: number, g: number, b: number, a: number): number
  _FPDFPageObj_SetStrokeColor(obj: number, r: number, g: number, b: number, a: number): number
  _FPDFPageObj_GetStrokeWidth(obj: number, width: number): number
  _FPDFPageObj_SetStrokeWidth(obj: number, width: number): number
  _FPDFPageObj_SetLineJoin(obj: number, join: number): number
  _FPDFPageObj_CreateNewRect(x: number, y: number, width: number, height: number): number
  _FPDFPath_SetDrawMode(path: number, fillMode: number, stroke: number): number
  _FPDFTextObj_GetTextRenderMode(obj: number): number
  _FPDFTextObj_SetTextRenderMode(obj: number, mode: number): number
  _FPDFPageObj_CreateTextObj(doc: number, font: number, size: number): number
  _FPDFTextObj_GetText(obj: number, textPage: number, buf: number, len: number): number
  _FPDFTextObj_GetFont(obj: number): number
  _FPDFTextObj_GetFontSize(obj: number, size: number): number
  _FPDFFont_GetIsEmbedded(font: number): number
  _FPDFFont_GetFontData(font: number, buffer: number, buflen: number, outBuflen: number): number
  _FPDFFont_GetGlyphWidth(font: number, glyph: number, fontSize: number, width: number): number
  _FPDFFont_GetBaseFontName(font: number, buffer: number, buflen: number): number
  _FPDFFont_GetFamilyName(font: number, buffer: number, buflen: number): number
  _FPDFPageObj_Transform(
    obj: number,
    a: number,
    b: number,
    c: number,
    d: number,
    e: number,
    f: number,
  ): void
  _FPDFPageObj_NewImageObj(doc: number): number
  _FPDFImageObj_SetBitmap(pages: number, count: number, obj: number, bitmap: number): number
  _FPDFImageObj_GetRenderedBitmap(doc: number, page: number, obj: number): number
  _FPDFBitmap_CreateEx(w: number, h: number, format: number, buf: number, stride: number): number
  _FPDFBitmap_FillRect(
    bitmap: number,
    left: number,
    top: number,
    width: number,
    height: number,
    color: number,
  ): void
  _FPDF_RenderPageBitmap(
    bitmap: number,
    page: number,
    startX: number,
    startY: number,
    sizeX: number,
    sizeY: number,
    rotate: number,
    flags: number,
  ): void
  _FPDF_GetPageWidthF(page: number): number
  _FPDF_GetPageHeightF(page: number): number
  _FPDFBitmap_Destroy(bitmap: number): void
  _FPDFBitmap_GetBuffer(bitmap: number): number
  _FPDFBitmap_GetWidth(bitmap: number): number
  _FPDFBitmap_GetHeight(bitmap: number): number
  _FPDFBitmap_GetStride(bitmap: number): number

  _FPDFPage_GetAnnotCount(page: number): number
  _FPDFPage_GetAnnot(page: number, index: number): number
  _FPDFPage_CloseAnnot(annot: number): void
  _FPDFPage_RemoveAnnot(page: number, index: number): number
  _FPDFPage_CreateAnnot(page: number, subtype: number): number
  _FPDFAnnot_SetRect(annot: number, rect: number): number
  _FPDFAnnot_SetColor(
    annot: number,
    type: number,
    r: number,
    g: number,
    b: number,
    a: number,
  ): number
  _EPDFAnnot_SetColor(annot: number, type: number, r: number, g: number, b: number): number
  _FPDFAnnot_GetSubtype(annot: number): number
  _FPDFAnnot_GetRect(annot: number, rect: number): number
  _FPDFAnnot_GetStringValue(annot: number, key: number, buffer: number, buflen: number): number
  _EPDFPage_GetAnnotByObjectNumber(page: number, objNum: number): number
  _EPDFPage_RemoveAnnotByObjectNumber(page: number, objNum: number): number

  _EPDFAnnot_ApplyRedaction(page: number, annot: number): number
}

let pdfiumPromise: Promise<Pdfium> | null = null

export function loadPdfium(): Promise<Pdfium> {
  pdfiumPromise ??= (async () => {
    const { init } = (await import('@embedpdf/pdfium')) as unknown as {
      init(overrides: object): Promise<{ pdfium: Pdfium } | Pdfium>
    }
    const raw = readFileSync(pdfiumWasmPath())

    const wasmBinary = raw.buffer.slice(raw.byteOffset, raw.byteOffset + raw.byteLength)

    const wrapped = await init({ wasmBinary, thisProgram: 'neuprose-pdf' })
    const m = ('pdfium' in wrapped ? wrapped.pdfium : wrapped) as Pdfium
    m._PDFiumExt_Init()
    return m
  })()
  return pdfiumPromise
}

const FALLBACK_FONT_PATHS = [
  '/System/Library/Fonts/Supplemental/Arial Unicode.ttf',
  'C:\\Windows\\Fonts\\arialuni.ttf',
  '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',
]

const FALLBACK_SYSTEM_FACES: readonly (readonly [string, string])[] = [
  ['ArialMT', 'Arial'],
  ['SegoeUI', 'Segoe UI'],
  ['Helvetica', 'Helvetica'],
  ['MicrosoftYaHei', 'Microsoft YaHei'],
  ['SimSun', 'SimSun'],
  ['PingFangSC-Regular', 'PingFang SC'],
  ['HiraginoSans-W3', 'Hiragino Sans'],
  ['YuGothic-Regular', 'Yu Gothic'],
  ['MSGothic', 'MS Gothic'],
  ['MalgunGothic', 'Malgun Gothic'],
  ['AppleSDGothicNeo-Regular', 'Apple SD Gothic Neo'],
  ['NotoSansCJKsc-Regular', 'Noto Sans CJK SC'],
  ['DejaVuSans', 'DejaVu Sans'],
  ['LiberationSans-Regular', 'Liberation Sans'],
]

const fallbackPathCache = new Map<string, Buffer | null>()

function readFallbackPath(p: string): Buffer | null {
  let bytes = fallbackPathCache.get(p)
  if (bytes === undefined) {
    try {
      bytes = readFileSync(p)
    } catch {
      bytes = null
    }
    fallbackPathCache.set(p, bytes)
  }
  return bytes
}

export function fallbackFontFor(drawn: string): Buffer | null {
  for (const p of FALLBACK_FONT_PATHS) {
    const bytes = readFallbackPath(p)
    if (bytes && fontCoversText(bytes, drawn)) return bytes
  }
  for (const [ps, family] of FALLBACK_SYSTEM_FACES) {
    const bytes = findSystemFont(ps, family)
    if (bytes && fontCoversText(bytes, drawn)) return bytes
  }
  return findFontCovering(drawn)
}

export type EditFontStyle = 'regular' | 'bold' | 'italic' | 'bolditalic'

const EDIT_FONT_PATHS: Record<string, Record<EditFontStyle, string[]>> = {
  arial: {
    regular: [
      '/System/Library/Fonts/Supplemental/Arial.ttf',
      'C:\\Windows\\Fonts\\arial.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf',
    ],
    bold: [
      '/System/Library/Fonts/Supplemental/Arial Bold.ttf',
      'C:\\Windows\\Fonts\\arialbd.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf',
    ],
    italic: [
      '/System/Library/Fonts/Supplemental/Arial Italic.ttf',
      'C:\\Windows\\Fonts\\ariali.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationSans-Italic.ttf',
    ],
    bolditalic: [
      '/System/Library/Fonts/Supplemental/Arial Bold Italic.ttf',
      'C:\\Windows\\Fonts\\arialbi.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationSans-BoldItalic.ttf',
    ],
  },
  times: {
    regular: [
      '/System/Library/Fonts/Supplemental/Times New Roman.ttf',
      'C:\\Windows\\Fonts\\times.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf',
    ],
    bold: [
      '/System/Library/Fonts/Supplemental/Times New Roman Bold.ttf',
      'C:\\Windows\\Fonts\\timesbd.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationSerif-Bold.ttf',
    ],
    italic: [
      '/System/Library/Fonts/Supplemental/Times New Roman Italic.ttf',
      'C:\\Windows\\Fonts\\timesi.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationSerif-Italic.ttf',
    ],
    bolditalic: [
      '/System/Library/Fonts/Supplemental/Times New Roman Bold Italic.ttf',
      'C:\\Windows\\Fonts\\timesbi.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationSerif-BoldItalic.ttf',
    ],
  },
  courier: {
    regular: [
      '/System/Library/Fonts/Supplemental/Courier New.ttf',
      'C:\\Windows\\Fonts\\cour.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationMono-Regular.ttf',
    ],
    bold: [
      '/System/Library/Fonts/Supplemental/Courier New Bold.ttf',
      'C:\\Windows\\Fonts\\courbd.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationMono-Bold.ttf',
    ],
    italic: [
      '/System/Library/Fonts/Supplemental/Courier New Italic.ttf',
      'C:\\Windows\\Fonts\\couri.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationMono-Italic.ttf',
    ],
    bolditalic: [
      '/System/Library/Fonts/Supplemental/Courier New Bold Italic.ttf',
      'C:\\Windows\\Fonts\\courbi.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationMono-BoldItalic.ttf',
    ],
  },
}

const editFontCache = new Map<string, Buffer | null>()

function loadEditFont(id: string, style: EditFontStyle = 'regular'): Buffer | null {
  const key = `${id}#${style}`
  let cached = editFontCache.get(key)
  if (cached === undefined) {
    cached = null
    for (const p of EDIT_FONT_PATHS[id]?.[style] ?? []) {
      try {
        cached = readFileSync(p)
        break
      } catch {

      }
    }
    editFontCache.set(key, cached)
  }
  return cached
}

export function listEditFonts(): string[] {
  return Object.keys(EDIT_FONT_PATHS).filter((id) => loadEditFont(id) !== null)
}

export function canDrawText(text: string, font?: string, bold = false, italic = false): boolean {
  const drawn = text.replace(/\n/g, '')
  if (font) {
    const style: EditFontStyle =
      bold && italic ? 'bolditalic' : bold ? 'bold' : italic ? 'italic' : 'regular'
    for (const s of style === 'regular' ? (['regular'] as const) : ([style, 'regular'] as const)) {
      const bytes = loadEditFont(font, s)
      if (bytes && fontCoversText(bytes, drawn)) return true
    }
  }
  return fallbackFontFor(drawn) !== null
}

export const norm = (s: string) => foldRadicals(s).normalize('NFKC').replace(/\s+/g, '')

export function foldMap(
  raw: string,
  keepSpaces = false,
): { units: string[]; idx: number[]; end: number[] } {
  const units: string[] = []
  const idx: number[] = []
  const end: number[] = []
  let i = 0
  let inWs = false
  for (const ch of raw) {
    if (/\s/.test(ch)) {
      if (keepSpaces && !inWs) {
        units.push(' ')
        idx.push(i)
        end.push(i + ch.length)
      }
      inWs = true
    } else {
      inWs = false
      for (const u of foldRadicals(ch).normalize('NFKC')) {
        if (/\s/.test(u)) continue
        units.push(u)
        idx.push(i)
        end.push(i + ch.length)
      }
    }
    i += ch.length
  }
  idx.push(raw.length)
  return { units, idx, end }
}

export function spliceIntoEngine(engineRaw: string, oldText: string, newText: string): string {
  const oldK = foldMap(oldText, true)
  const newK = foldMap(newText, true)
  const eng = foldMap(engineRaw)

  let p = 0
  const maxP = Math.min(oldK.units.length, newK.units.length)
  while (p < maxP && oldK.units[p] === newK.units[p]) p++
  let s = 0
  const maxS = maxP - p
  while (
    s < maxS &&
    oldK.units[oldK.units.length - 1 - s] === newK.units[newK.units.length - 1 - s]
  )
    s++

  if (newText.includes('\n')) return spliceLines(engineRaw, eng, newK, p, s, newText)
  const nonSpace = (units: string[]) => units.filter((u) => u !== ' ').length

  for (;;) {
    const np = nonSpace(oldK.units.slice(0, p))
    const ns = nonSpace(oldK.units.slice(oldK.units.length - s))
    const splitsEng =
      (np > 0 && eng.idx[np] === eng.idx[np - 1]) ||
      (ns > 0 && eng.idx[eng.units.length - ns] === eng.idx[eng.units.length - ns - 1])
    const splitsNew =
      (p > 0 && newK.idx[p] === newK.idx[p - 1]) ||
      (s > 0 && newK.idx[newK.units.length - s] === newK.idx[newK.units.length - s - 1])
    if (!splitsEng && !splitsNew) {

      const prefixEndsSpace = p > 0 && oldK.units[p - 1] === ' '
      const suffixStartsSpace = s > 0 && oldK.units[oldK.units.length - s] === ' '
      const engPrefixEnd = p === 0 ? 0 : prefixEndsSpace ? eng.idx[np]! : eng.end[np - 1]!
      const engSuffixStart =
        s === 0
          ? engineRaw.length
          : suffixStartsSpace || ns === 0
            ? eng.end[eng.units.length - ns - 1]!
            : eng.idx[eng.units.length - ns]!
      return (
        engineRaw.slice(0, engPrefixEnd) +
        newText.slice(newK.idx[p]!, newK.idx[newK.units.length - s]!) +
        engineRaw.slice(engSuffixStart)
      )
    }
    if (p > 0) p--
    else if (s > 0) s--
    else return newText
  }
}

function spliceLines(
  engineRaw: string,
  eng: ReturnType<typeof foldMap>,
  newK: ReturnType<typeof foldMap>,
  p: number,
  s: number,
  newText: string,
): string {

  const E = eng.units.length
  const nsPos: number[] = []
  for (let k = 0; k < newK.units.length; k++) if (newK.units[k] !== ' ') nsPos.push(k)
  const N = nsPos.length
  const out: string[] = []
  let k = 0
  let rank = 0
  let off = 0
  for (const line of newText.split('\n')) {
    const lineEnd = off + line.length

    while (k < newK.units.length && newK.idx[k]! < off) {
      if (newK.units[k] !== ' ') rank++
      k++
    }
    const kStart = k
    const g1 = rank
    while (k < newK.units.length && newK.idx[k]! < lineEnd) {
      if (newK.units[k] !== ' ') rank++
      k++
    }
    const g2 = rank
    off = lineEnd + 1
    const inPrefix = k <= p
    const inSuffix = kStart >= newK.units.length - s
    if (g2 === g1 || (!inPrefix && !inSuffix)) {
      out.push(line)
      continue
    }

    const shift = inPrefix ? 0 : E - N
    out.push(engineLineText(engineRaw, eng, nsPos, g1 + shift, g2 + shift, g1) ?? line)
  }
  return out.join('\n')
}

function engineLineText(
  engineRaw: string,
  eng: ReturnType<typeof foldMap>,
  nsPos: number[],
  e1: number,
  e2: number,
  g1: number,
): string | null {
  if (e1 > 0 && eng.idx[e1]! < eng.end[e1 - 1]!) return null
  if (e2 < eng.units.length && eng.idx[e2]! < eng.end[e2 - 1]!) return null
  let out = ''
  for (let e = e1; e < e2; e++) {
    if (e > e1) {
      if (eng.idx[e]! < eng.end[e - 1]!) continue
      const gap = engineRaw.slice(eng.end[e - 1]!, eng.idx[e]!)
      out += gap

      const g = g1 + (e - e1)
      if (!/\s/.test(gap) && nsPos[g]! - nsPos[g - 1]! > 1) out += ' '
    }
    out += engineRaw.slice(eng.idx[e]!, eng.end[e]!)
  }
  return out
}

export function mergeEngineCodepoints(engineRaw: string, oldText: string, newText: string): string {
  const oldU = foldMap(oldText)
  const newU = foldMap(newText)
  const eng = foldMap(engineRaw)
  if (eng.units.length !== oldU.units.length) return newText
  let p = 0
  const maxP = Math.min(oldU.units.length, newU.units.length)
  while (p < maxP && oldU.units[p] === newU.units[p]) p++
  let s = 0
  const maxS = maxP - p
  while (
    s < maxS &&
    oldU.units[oldU.units.length - 1 - s] === newU.units[newU.units.length - 1 - s]
  )
    s++

  const splits = (fm: ReturnType<typeof foldMap>, i: number) =>
    i > 0 && i < fm.units.length && fm.idx[i]! < fm.end[i - 1]!
  while (p > 0 && (splits(eng, p) || splits(newU, p))) p--
  while (s > 0 && (splits(eng, eng.units.length - s) || splits(newU, newU.units.length - s))) s--
  const total = newU.units.length
  const engShift = eng.units.length - total
  let out = ''
  let k = 0
  let engEnd = 0
  for (const ch of newText) {
    if (/\s/.test(ch)) {
      out += ch
      continue
    }
    const m = [...ch.normalize('NFKC')].filter((u) => !/\s/.test(u)).length
    if (m === 0) {
      out += ch
      continue
    }
    const inPrefix = k + m <= p
    const inSuffix = k >= total - s
    if (inPrefix || inSuffix) {
      const at = inPrefix ? k : k + engShift
      const rawStart = eng.idx[at]!
      const rawEnd = eng.end[at + m - 1]!

      out += engineRaw.slice(Math.max(rawStart, engEnd), rawEnd)
      engEnd = Math.max(engEnd, rawEnd)
    } else {
      out += ch
    }
    k += m
  }
  return out
}

interface PageTextObj {
  obj: number

  index: number
  text: string
  font: number

  bounds: [number, number, number, number]

  chain: FormChain
  ordinals: readonly number[]
}

function collectTextObjects(m: Pdfium, page: number, textPage: number): PageTextObj[] {
  const out: PageTextObj[] = []
  const bl = m._malloc(4)
  const bb = m._malloc(4)
  const br = m._malloc(4)
  const bt = m._malloc(4)
  walkPageText(m, page, FPDF_PAGEOBJ_TEXT, ({ obj, chain, ordinals, topIndex, toPage }) => {

    const len = m._FPDFTextObj_GetText(obj, textPage, 0, 0)
    let text = ''
    if (len > 2) {
      const buf = m._malloc(len)
      m._FPDFTextObj_GetText(obj, textPage, buf, len)
      text = Buffer.from(m.HEAPU8.buffer, buf, len - 2).toString('utf16le')
      m._free(buf)
    }
    if (!m._FPDFPageObj_GetBounds(obj, bl, bb, br, bt)) return
    const local: [number, number, number, number] = [
      m.HEAPF32[bl >> 2]!,
      m.HEAPF32[bb >> 2]!,
      m.HEAPF32[br >> 2]!,
      m.HEAPF32[bt >> 2]!,
    ]
    out.push({
      obj,
      index: topIndex,
      text,
      font: m._FPDFTextObj_GetFont(obj),
      bounds: chain.length > 0 ? transformRect(local, toPage) : local,
      chain,
      ordinals,
    })
  })
  for (const p of [bl, bb, br, bt]) m._free(p)
  return out
}

type FormExclusive = (pageIndex: number, t: PageTextObj) => Promise<boolean>

function formExclusivity(bytes: Uint8Array): FormExclusive {
  let tree: Promise<FormDrawTree> | null = null
  return async (pageIndex, t) => {
    if (t.chain.length === 0) return true
    tree ??= formDrawTree(bytes)
    return chainIsExclusive(await tree, pageIndex, t.ordinals)
  }
}

function liftMatches(
  m: Pdfium,
  page: number,
  matches: Set<PageTextObj>,
  objects: PageTextObj[],
): Map<PageTextObj, string> {
  const failed = new Map<PageTextObj, string>()
  const lifted = objects.filter((t) => matches.has(t) && t.chain.length > 0)
  if (lifted.length === 0) return failed
  for (const t of lifted.reverse()) {
    try {
      liftOutOfForms(m, page, t.obj, t.chain)
      t.chain = []
    } catch (err) {
      failed.set(t, errMsg(err))
    }
  }
  const idx = new Map<number, number>()
  const count = m._FPDFPage_CountObjects(page)
  for (let i = 0; i < count; i++) idx.set(m._FPDFPage_GetObject(page, i), i)
  for (const o of objects) {
    const i = idx.get(o.obj)
    if (i !== undefined) o.index = i
  }
  return failed
}

type Rect = readonly [number, number, number, number]

function overlapArea(a: Rect, b: Rect): number {
  const w = Math.min(a[2], b[2]) - Math.max(a[0], b[0])
  const h = Math.min(a[3], b[3]) - Math.max(a[1], b[1])
  return w > 0 && h > 0 ? w * h : 0
}

const overlapRatio = (o: Rect, r: Rect) =>
  overlapArea(o, r) / Math.max((o[2] - o[0]) * (o[3] - o[1]), 1e-6)

const rectCoverage = (o: Rect, r: Rect) =>
  overlapArea(o, r) / Math.max((r[2] - r[0]) * (r[3] - r[1]), 1e-6)

function utf16Ptr(m: Pdfium, str: string): number {
  const bytes = Buffer.from(`${str}\0`, 'utf16le')
  const p = m._malloc(bytes.length)
  m.HEAPU8.set(bytes, p)
  return p
}

function canReuseFont(
  edit: TextEditInput,
  newText: string,
  matches: PageTextObj[],
  all: PageTextObj[],
  whole: boolean,
): boolean {
  if (matches.length !== 1) return false
  if (edit.newFontSize !== undefined || edit.newColor !== undefined || edit.newFont !== undefined)
    return false

  const runs = editStyleRuns(edit)
  if (runs && runs.length > 0) return false

  if (edit.lineXOffsets !== undefined) return false

  if (edit.newItalic || (edit.newBold && (edit.newFont || !whole))) return false
  if (!/^[\x20-\x7e]*$/.test(newText)) return false
  const font = matches[0]!.font
  const charset = new Set<string>()
  for (const o of all) if (o.font === font) for (const ch of o.text) charset.add(ch)
  return [...newText].every((ch) => ch === ' ' || charset.has(ch))
}

interface PlannedMatch {
  matches: PageTextObj[]
  newText: string

  whole: boolean
}

function xLayers(objs: PageTextObj[]): PageTextObj[][] {
  const sorted = [...objs].sort((a, b) => a.bounds[0] - b.bounds[0])
  const heights = sorted.map((o) => o.bounds[3] - o.bounds[1]).sort((a, b) => a - b)
  const tieMargin = (heights[heights.length >> 1] ?? 0) * 0.5
  const assign = chainLayers(
    sorted.map((o) => ({ left: o.bounds[0], right: o.bounds[2] })),
    tieMargin,
  )
  const layers: PageTextObj[][] = []
  sorted.forEach((o, i) => {
    ;(layers[assign[i]!] ??= []).push(o)
  })
  return layers
}

function indexOfUnits(hay: string[], needle: string[]): number {
  if (needle.length === 0) return -1
  outer: for (let i = 0; i + needle.length <= hay.length; i++) {
    for (let j = 0; j < needle.length; j++) if (hay[i + j] !== needle[j]) continue outer
    return i
  }
  return -1
}

const joinX = (objs: PageTextObj[]) =>
  [...objs]
    .sort((a, b) => a.bounds[0] - b.bounds[0])
    .map((o) => o.text)
    .join('')

function readingOrder(objs: PageTextObj[]): PageTextObj[] {
  const sorted = [...objs].sort((a, b) => b.bounds[3] - a.bounds[3])
  const rows: PageTextObj[][] = []
  for (const o of sorted) {
    const row = rows[rows.length - 1]
    const first = row?.[0]
    const overlap = first
      ? Math.min(first.bounds[3], o.bounds[3]) - Math.max(first.bounds[1], o.bounds[1])
      : 0
    if (
      first &&
      overlap >= 0.5 * Math.min(first.bounds[3] - first.bounds[1], o.bounds[3] - o.bounds[1])
    ) {
      row.push(o)
    } else rows.push([o])
  }
  return rows.flatMap((row) => [...row].sort((a, b) => a.bounds[0] - b.bounds[0]))
}

const joinRows = (objs: PageTextObj[]): string =>
  readingOrder(objs)
    .map((o) => o.text)
    .join('')

function matchByText(objects: PageTextObj[], edit: TextEditInput): PlannedMatch | null {
  const target = foldMap(edit.oldText)
  if (target.units.length === 0) return null
  const pad = Math.max(2, edit.fontSize * 0.2)
  const r: Rect = [edit.rect[0] - pad, edit.rect[1] - pad, edit.rect[2] + pad, edit.rect[3] + pad]
  const touching = readingOrder(objects.filter((o) => overlapArea(o.bounds, r) > 0))
  if (touching.length === 0) return null
  const joined = touching.map((o) => o.text).join('')
  const eng = foldMap(joined)

  const objAt: number[] = []
  const rawStartOf: number[] = []
  const rawEndOf: number[] = []
  let rawOff = 0
  for (const [i, o] of touching.entries()) {
    rawStartOf.push(rawOff)
    rawOff += o.text.length
    rawEndOf.push(rawOff)
    for (let k = foldMap(o.text).units.length; k > 0; k--) objAt.push(i)
  }
  let best: { at: number; score: number } | null = null
  let at = indexOfUnits(eng.units, target.units)
  while (at >= 0) {
    const endU = at + target.units.length - 1
    const set = touching.slice(objAt[at]!, objAt[endU]! + 1)
    const b = matchBounds(set)
    const score = overlapArea(b, edit.rect) / Math.max((b[2] - b[0]) * (b[3] - b[1]), 1e-6)
    if (score > 0 && (!best || score > best.score)) best = { at, score }
    const next = indexOfUnits(eng.units.slice(at + 1), target.units)
    at = next < 0 ? -1 : at + 1 + next
  }
  if (!best) return null
  const endU = best.at + target.units.length - 1
  const set = touching.slice(objAt[best.at]!, objAt[endU]! + 1)

  const setStart = rawStartOf[objAt[best.at]!]!
  const setEnd = rawEndOf[objAt[endU]!]!
  const setRaw = joined.slice(setStart, setEnd)
  const rawStart = eng.idx[best.at]!

  const rawEnd = eng.end[endU]!
  const whole = norm(setRaw) === norm(edit.oldText)
  if (whole) {
    return {
      matches: set,
      newText:
        edit.newText === ''
          ? ''
          : edit.lineLeading !== undefined
            ? mergeEngineCodepoints(setRaw, edit.oldText, edit.newText)
            : spliceIntoEngine(setRaw, edit.oldText, edit.newText),
      whole: true,
    }
  }

  if (edit.origin !== undefined || edit.lineLeading !== undefined) return null
  const fragment = spliceIntoEngine(joined.slice(rawStart, rawEnd), edit.oldText, edit.newText)
  return {
    matches: set,
    newText: joined.slice(setStart, rawStart) + fragment + joined.slice(rawEnd, setEnd),
    whole: false,
  }
}

function matchEdit(objects: PageTextObj[], edit: TextEditInput): PlannedMatch | { reason: string } {

  if (edit.newText.trim() === '' && edit.newText !== '') edit = { ...edit, newText: '' }
  const oldKey = norm(edit.oldText)
  const matches = objects.filter((o) => overlapRatio(o.bounds, edit.rect) >= 0.5)
  const candidates: PageTextObj[][] = [matches]
  if (matches.length > 1) candidates.push(...xLayers(matches))
  for (const set of candidates) {
    if (set.length === 0) continue
    const streamJoin = set.map((o) => o.text).join('')
    for (const joined of [streamJoin, joinX(set), joinRows(set)]) {
      if (norm(joined) === oldKey) {
        return {
          matches: set,

          newText:
            edit.newText === ''
              ? ''
              : edit.lineLeading !== undefined
                ? mergeEngineCodepoints(joined, edit.oldText, edit.newText)
                : spliceIntoEngine(joined, edit.oldText, edit.newText),
          whole: true,
        }
      }
    }
  }
  const container = objects
    .map((o) => ({ o, cover: rectCoverage(o.bounds, edit.rect) }))
    .filter((c) => c.cover >= 0.5)
    .sort((a, b) => b.cover - a.cover)[0]?.o
  if (container) {
    const raw = container.text
    const eng = foldMap(raw)
    const target = foldMap(edit.oldText)
    const at = indexOfUnits(eng.units, target.units)
    if (at >= 0) {
      const rawStart = eng.idx[at]!

      const rawEnd = eng.end[at + target.units.length - 1]!
      const fragment = spliceIntoEngine(raw.slice(rawStart, rawEnd), edit.oldText, edit.newText)
      return {
        matches: [container],
        newText: raw.slice(0, rawStart) + fragment + raw.slice(rawEnd),
        whole: false,
      }
    }
  }
  const rescued = matchByText(objects, edit)
  if (rescued) return rescued
  return { reason: 'the edited text could not be located on the page' }
}

const readHeapU32 = (m: Pdfium, ptr: number) =>
  m.HEAPU8[ptr]! +
  m.HEAPU8[ptr + 1]! * 0x100 +
  m.HEAPU8[ptr + 2]! * 0x10000 +
  m.HEAPU8[ptr + 3]! * 0x1000000

function embeddedFontData(m: Pdfium, font: number): Buffer | null {
  if (!font || !m._FPDFFont_GetIsEmbedded(font)) return null
  const lenPtr = m._malloc(4)
  try {
    if (!m._FPDFFont_GetFontData(font, 0, 0, lenPtr)) return null
    const len = readHeapU32(m, lenPtr)
    if (!len) return null
    const buf = m._malloc(len)
    try {
      if (!m._FPDFFont_GetFontData(font, buf, len, lenPtr)) return null
      return Buffer.from(m.HEAPU8.subarray(buf, buf + len))
    } finally {
      m._free(buf)
    }
  } finally {
    m._free(lenPtr)
  }
}

function fontString(m: Pdfium, read: (buf: number, len: number) => number): string {
  const len = read(0, 0)
  if (len <= 1) return ''
  const buf = m._malloc(len)
  try {
    read(buf, len)
    return Buffer.from(m.HEAPU8.subarray(buf, buf + len - 1)).toString()
  } finally {
    m._free(buf)
  }
}

const STANDARD_LATIN_FONTS = new Set([
  'Helvetica',
  'Helvetica-Bold',
  'Helvetica-Oblique',
  'Helvetica-BoldOblique',
  'Times-Roman',
  'Times-Bold',
  'Times-Italic',
  'Times-BoldItalic',
  'Courier',
  'Courier-Bold',
  'Courier-Oblique',
  'Courier-BoldOblique',
])

const WIN_ANSI_HIGH = '€‚ƒ„…†‡ˆ‰Š‹ŒŽ‘’“”•–—˜™š›œžŸ'

export function winAnsiCovers(text: string): boolean {
  for (const ch of text) {
    const cp = ch.codePointAt(0)!
    if ((cp >= 0x20 && cp <= 0x7e) || (cp >= 0xa0 && cp <= 0xff)) continue
    if (!WIN_ANSI_HIGH.includes(ch)) return false
  }
  return true
}

export function keptStandardFont(
  name: string,
  embedded: boolean,
  edit: Pick<TextEditInput, 'newFont' | 'newItalic'>,
  drawn: string,
): string | null {
  if (embedded || edit.newFont || edit.newItalic) return null
  if (!STANDARD_LATIN_FONTS.has(name)) return null
  return winAnsiCovers(drawn) ? name : null
}

function loadStandardFont(m: Pdfium, doc: number, name: string): number {
  const ptr = m._malloc(name.length + 1)
  try {
    for (let i = 0; i < name.length; i++) m.HEAPU8[ptr + i] = name.charCodeAt(i)
    m.HEAPU8[ptr + name.length] = 0
    return m._FPDFText_LoadStandardFont(doc, ptr)
  } finally {
    m._free(ptr)
  }
}

async function resolveRebuildFont(
  m: Pdfium,
  font: number,
  edit: TextEditInput,
  newText: string,
): Promise<{ bytes: Buffer; syntheticBold: boolean }> {
  const drawn = newText.replace(/\n/g, '')

  const wantBold = !!edit.newBold && (!!edit.newFont || !(font && faceIsBold(m, font)))
  const done = (bytes: Buffer) => ({ bytes, syntheticBold: wantBold })
  const style: EditFontStyle =
    edit.newFont && wantBold && edit.newItalic
      ? 'bolditalic'
      : edit.newFont && wantBold
        ? 'bold'
        : edit.newItalic
          ? 'italic'
          : 'regular'
  if (edit.newFont) {

    for (const s of style === 'regular' ? (['regular'] as const) : ([style, 'regular'] as const)) {
      const chosen = loadEditFont(edit.newFont, s)
      if (chosen && fontCoversText(chosen, drawn)) {
        const gotBold = s === 'bold' || s === 'bolditalic'
        return { bytes: await subsetTtf(chosen, drawn), syntheticBold: wantBold && !gotBold }
      }
    }
  } else if (font) {
    if (style !== 'regular') {

      const ps = fontString(m, (b, l) => m._FPDFFont_GetBaseFontName(font, b, l)).replace(
        /^[A-Z]{6}\+/,
        '',
      )
      const family = fontString(m, (b, l) => m._FPDFFont_GetFamilyName(font, b, l))
      if (ps || family) {

        let sys = findSystemFont(`${ps}-${style}`, family)
        const original = findSystemFont(ps, family)

        const psTokens = (ps.toLowerCase().match(/bolditalic|bold|italic|oblique/g) ?? []).flatMap(
          (t) => (t === 'bolditalic' ? ['bold', 'italic'] : t === 'oblique' ? ['italic'] : [t]),
        )
        const wanted = style === 'bolditalic' ? ['bold', 'italic'] : [style]
        const alreadyStyled = wanted.every((t) => psTokens.includes(t))
        if (!alreadyStyled && sys && original && sys.equals(original)) {
          const stripped = ps.replace(/bolditalic|bold|italic|oblique/gi, '')
          const alt = findSystemFont(`${stripped}-${style}`, family)
          sys = alt && !alt.equals(original) ? alt : null
        }
        if (sys && fontCoversText(sys, drawn)) {
          try {
            return done(identityCffCharset(await subsetTtf(sys, drawn)))
          } catch {

          }
        }
      }
    }
    const embedded = embeddedFontData(m, font)

    if (embedded && fontCoversText(embedded, drawn)) {
      try {
        return done(identityCffCharset(embedded))
      } catch {

      }
    }
    const ps = fontString(m, (b, l) => m._FPDFFont_GetBaseFontName(font, b, l)).replace(
      /^[A-Z]{6}\+/,
      '',
    )
    const family = fontString(m, (b, l) => m._FPDFFont_GetFamilyName(font, b, l))
    if (ps || family) {
      const sys = findSystemFont(ps, family)
      if (sys && fontCoversText(sys, drawn)) {
        try {
          return done(identityCffCharset(await subsetTtf(sys, drawn)))
        } catch {

        }
      }
    }
  }
  const fallback = fallbackFontFor(drawn)

  if (!fallback) {
    throw new Error('the replacement contains characters no available font can draw')
  }
  const sub = await subsetTtf(fallback, drawn)
  try {

    return done(identityCffCharset(sub))
  } catch {

    if (isTruetype(sub)) return done(sub)
    throw new Error('the fallback font for this text could not be embedded')
  }
}

function faceIsBold(m: Pdfium, font: number): boolean {
  const ps = fontString(m, (b, l) => m._FPDFFont_GetBaseFontName(font, b, l))
  return /bold|black|heavy|semibold|demibold|extrabold|ultrabold/i.test(ps)
}

interface InheritedStroke {
  mode: number
  color: readonly [number, number, number, number]
  width: number
  sameAsFill: boolean
}

function readStroke(m: Pdfium, obj: number): InheritedStroke | null {
  const mode = m._FPDFTextObj_GetTextRenderMode(obj)
  if (mode !== FPDF_TEXTRENDERMODE_FILL_STROKE && mode !== FPDF_TEXTRENDERMODE_FILL_STROKE_CLIP)
    return null
  const ptr = m._malloc(36)
  try {
    if (!m._FPDFPageObj_GetStrokeColor(obj, ptr, ptr + 4, ptr + 8, ptr + 12)) return null
    const color = [0, 4, 8, 12].map((o) => m.HEAPU8[ptr + o]!) as [number, number, number, number]
    const width = m._FPDFPageObj_GetStrokeWidth(obj, ptr + 16) ? m.HEAPF32[(ptr + 16) >> 2]! : 0
    const hasFill = m._FPDFPageObj_GetFillColor(obj, ptr + 20, ptr + 24, ptr + 28, ptr + 32)
    const sameAsFill = !!hasFill && [20, 24, 28].every((o, i) => m.HEAPU8[ptr + o] === color[i])
    return { mode, color, width, sameAsFill }
  } finally {
    m._free(ptr)
  }
}

function strokeObject(
  m: Pdfium,
  obj: number,
  color: readonly [number, number, number, number],
  width: number,
  mode = FPDF_TEXTRENDERMODE_FILL_STROKE,
): void {
  m._FPDFTextObj_SetTextRenderMode(obj, mode)
  m._FPDFPageObj_SetStrokeColor(obj, color[0], color[1], color[2], color[3])
  m._FPDFPageObj_SetStrokeWidth(obj, width)
  m._FPDFPageObj_SetLineJoin(obj, FPDF_LINEJOIN_ROUND)
}

const syntheticBoldWidth = (emPt: number) => emPt * SYNTHETIC_BOLD_STROKE_EM

function fillColorOf(m: Pdfium, obj: number): readonly [number, number, number, number] {
  const ptr = m._malloc(16)
  try {
    if (!m._FPDFPageObj_GetFillColor(obj, ptr, ptr + 4, ptr + 8, ptr + 12)) return [0, 0, 0, 255]
    const c = [0, 4, 8, 12].map((o) => m.HEAPU8[ptr + o]!) as [number, number, number, number]
    if (c[3] === 0) c[3] = 255
    return c
  } finally {
    m._free(ptr)
  }
}

function renderedEm(m: Pdfium, obj: number): number {
  const ptr = m._malloc(24)
  try {
    const size = m._FPDFTextObj_GetFontSize(obj, ptr) ? m.HEAPF32[ptr >> 2]! : 1
    if (!m._FPDFPageObj_GetMatrix(obj, ptr)) return size
    return size * Math.hypot(m.HEAPF32[ptr >> 2]!, m.HEAPF32[(ptr >> 2) + 1]!)
  } finally {
    m._free(ptr)
  }
}

const LINE_GAP = 1.2

type Rgb = readonly [number, number, number]

export interface RunStyle {
  color?: Rgb
  font?: string
  size?: number
  bold?: boolean
  italic?: boolean
}

const styleKeyOf = (s: RunStyle | null): string =>
  s
    ? [
        s.color ? s.color.join(',') : '',
        s.font ?? '',
        s.size ?? '',
        s.bold === undefined ? '' : s.bold ? 1 : 0,
        s.italic === undefined ? '' : s.italic ? 1 : 0,
      ].join('|')
    : ''

const styledBeyondColor = (s: RunStyle | null): boolean =>
  !!s &&
  (s.font !== undefined || s.size !== undefined || s.bold !== undefined || s.italic !== undefined)

const editStyleRuns = (
  edit: Pick<TextEditInput, 'colorRuns' | 'styleRuns'>,
): NonNullable<TextEditInput['styleRuns']> | undefined => edit.styleRuns ?? edit.colorRuns

export function plannedCharStyles(
  edit: Pick<TextEditInput, 'newText' | 'colorRuns' | 'styleRuns'>,
  plannedText: string,
): (RunStyle | null)[] | null {
  const runs = editStyleRuns(edit)
  if (!runs || runs.length === 0) return null
  const user = foldMap(edit.newText)
  const planned = foldMap(plannedText)
  const off = indexOfUnits(planned.units, user.units)
  if (off < 0) return null

  const styles = runs.map((r): RunStyle => ({
    color: r.color,
    font: r.font,
    size: r.size,
    bold: r.bold,
    italic: r.italic,
  }))
  const styleAt = (i: number): RunStyle | null => {
    for (const [ri, r] of runs.entries()) if (i >= r.start && i < r.end) return styles[ri]!
    return null
  }
  const out: (RunStyle | null)[] = new Array<RunStyle | null>(plannedText.length).fill(null)
  for (let u = 0; u < user.units.length; u++) {
    const s = styleAt(user.idx[u]!)
    if (!s) continue
    const p = u + off
    for (let k = planned.idx[p]!; k < planned.end[p]!; k++) out[k] = s
  }

  for (let k = 1; k < out.length; k++) {
    if (out[k] === null && plannedText[k] !== '\n' && /\s/.test(plannedText[k]!)) {
      out[k] = out[k - 1]!
    }
  }
  return out.some((s) => s !== null) ? out : null
}

function matchCharColors(
  m: Pdfium,
  matches: PageTextObj[],
  targetText: string,
): (Rgb | null)[] | null {
  if (matches.length < 2) return null
  const colPtr = m._malloc(16)
  const byKey = new Map<string, Rgb>()
  const colorOf = new Map<PageTextObj, Rgb | null>()
  try {
    for (const t of matches) {
      if (!m._FPDFPageObj_GetFillColor(t.obj, colPtr, colPtr + 4, colPtr + 8, colPtr + 12)) {
        colorOf.set(t, null)
        continue
      }
      const rgb = [0, 4, 8].map((off) => m.HEAPU8[colPtr + off]!) as unknown as Rgb
      const key = rgb.join(',')

      const c = byKey.get(key) ?? rgb
      byKey.set(key, c)
      colorOf.set(t, c)
    }
  } finally {
    m._free(colPtr)
  }
  if (byKey.size <= 1) return null
  const engUnits: string[] = []
  const engColors: (Rgb | null)[] = []
  for (const t of readingOrder(matches)) {
    const units = foldMap(t.text).units
    const c = colorOf.get(t) ?? null
    for (const u of units) {
      engUnits.push(u)
      engColors.push(c)
    }
  }
  const tgt = foldMap(targetText)
  let p = 0
  const maxP = Math.min(tgt.units.length, engUnits.length)
  while (p < maxP && tgt.units[p] === engUnits[p]) p++
  let s = 0
  const maxS = maxP - p
  while (s < maxS && tgt.units[tgt.units.length - 1 - s] === engUnits[engUnits.length - 1 - s]) s++
  const shift = engUnits.length - tgt.units.length
  const out: (Rgb | null)[] = new Array<Rgb | null>(targetText.length).fill(null)
  let any = false
  for (let u = 0; u < tgt.units.length; u++) {
    const c = u < p ? engColors[u]! : u >= tgt.units.length - s ? engColors[u + shift]! : null
    if (!c) continue
    for (let k = tgt.idx[u]!; k < tgt.end[u]!; k++) out[k] = c
    any = true
  }
  return any ? out : null
}

function overlayStyles(
  baseColors: (Rgb | null)[] | null,
  over: (RunStyle | null)[] | null,
  text: string,
): (RunStyle | null)[] | null {
  if (!baseColors && !over) return null
  const out: (RunStyle | null)[] = new Array<RunStyle | null>(text.length).fill(null)
  const colorOnly = new Map<Rgb, RunStyle>()
  for (let k = 0; k < text.length; k++) {
    const b = baseColors?.[k] ?? null
    const o = over?.[k] ?? null
    if (o) {
      out[k] = o.color === undefined && b ? { ...o, color: b } : o
    } else if (b) {
      let s = colorOnly.get(b)
      if (!s) colorOnly.set(b, (s = { color: b }))
      out[k] = s
    }
  }
  for (let k = 1; k < out.length; k++) {
    if (out[k] === null && text[k] !== '\n' && /\s/.test(text[k]!)) out[k] = out[k - 1]!
  }
  return out.some((s) => s !== null) ? out : null
}

interface LineSeg {
  text: string
  style: RunStyle | null

  xPt: number
}

function segmentLine(
  line: string,
  styles: (RunStyle | null)[] | null,
  advancePt: (cp: number, style: RunStyle | null) => number | null,
): LineSeg[] {
  const whole: LineSeg[] = [{ text: line, style: null, xPt: 0 }]
  if (!styles) return whole

  const groups: { text: string; style: RunStyle | null; key: string }[] = []
  let cu = 0
  for (const ch of line) {
    const s = styles[cu] ?? null
    const key = styleKeyOf(s)
    const last = groups[groups.length - 1]
    if (last && last.key === key) last.text += ch
    else groups.push({ text: ch, style: s, key })
    cu += ch.length
  }
  if (groups.length <= 1) {
    return groups.length ? groups.map((g) => ({ text: g.text, style: g.style, xPt: 0 })) : whole
  }
  const segs: LineSeg[] = []
  let x = 0
  for (const g of groups) {
    segs.push({ text: g.text, style: g.style, xPt: x })
    for (const ch of g.text) {
      const a = advancePt(ch.codePointAt(0)!, g.style)
      if (a === null) return whole
      x += a
    }
  }
  return segs
}

interface KeepPlanObj {
  src: PageTextObj

  startK: number
  endK: number

  advW: number

  origX: number
  origY: number

  color: Rgb | null
}

class PreserveAbort extends Error {}

export function wsEditClamp(
  oldText: string,
  newText: string,
): { headNS: number | null; tailNS: number | null } | null {
  const o = foldMap(oldText, true)
  const n = foldMap(newText, true)
  let pw = 0
  const maxPw = Math.min(o.units.length, n.units.length)
  while (pw < maxPw && o.units[pw] === n.units[pw]) pw++
  if (pw === o.units.length && pw === n.units.length) return null
  let sw = 0
  const maxSw = maxPw - pw
  while (sw < maxSw && o.units[o.units.length - 1 - sw] === n.units[n.units.length - 1 - sw]) sw++

  const winUnit = (fm: { units: string[] }, i: number): string | undefined =>
    pw < fm.units.length - sw ? fm.units[i] : undefined
  const headWs = winUnit(o, pw) === ' ' || winUnit(n, pw) === ' '
  const tailWs =
    winUnit(o, o.units.length - 1 - sw) === ' ' || winUnit(n, n.units.length - 1 - sw) === ' '
  if (!headWs && !tailWs) return null
  const nonSpace = (units: string[], from: number, to: number) => {
    let c = 0
    for (let i = from; i < to; i++) if (units[i] !== ' ') c++
    return c
  }
  return {
    headNS: headWs ? nonSpace(o.units, 0, pw) - 1 : null,
    tailNS: tailWs ? nonSpace(o.units, o.units.length - sw, o.units.length) - 1 : null,
  }
}

function buildKeepPlan(
  m: Pdfium,
  textPage: number,
  matches: PageTextObj[],
  newText: string,
  charStyles: (RunStyle | null)[] | null,
  newColor: Rgb | undefined,
  edit: Pick<TextEditInput, 'oldText' | 'newText'>,
): KeepPlanObj[] | null {
  const charsOf = new Map<number, number[]>(matches.map((t) => [t.obj, []]))
  const total = m._FPDFText_CountChars(textPage)
  for (let i = 0; i < total; i++) {
    charsOf.get(m._FPDFText_GetTextObject(textPage, i))?.push(i)
  }
  const rectPtr = m._malloc(16)
  const xPtr = m._malloc(8)
  const yPtr = m._malloc(8)
  try {
    const ordered = readingOrder(matches)
    const engUnits: string[] = []
    const unitCount: number[] = []
    const geo: ({ origX: number; origY: number; advW: number } | null)[] = []
    for (const t of ordered) {
      const chars = charsOf.get(t.obj) ?? []
      let g: { origX: number; origY: number; advW: number } | null = null

      const cpLen = [...t.text].length
      const trimmedCpLen = [...t.text.replace(/\s+$/, '')].length
      if (chars.length > 0 && (chars.length === cpLen || chars.length === trimmedCpLen)) {
        let advW = 0
        for (const ci of chars) {
          if (!m._FPDFText_GetLooseCharBox(textPage, ci, rectPtr)) {
            advW = NaN
            break
          }
          advW += m.HEAPF32[(rectPtr >> 2) + 2]! - m.HEAPF32[rectPtr >> 2]!
        }
        if (Number.isFinite(advW) && m._FPDFText_GetCharOrigin(textPage, chars[0]!, xPtr, yPtr)) {
          g = { origX: m.HEAPF64[xPtr >> 3]!, origY: m.HEAPF64[yPtr >> 3]!, advW }
        }
      }
      geo.push(g)
      const units = foldMap(t.text).units
      unitCount.push(units.length)
      engUnits.push(...units)
    }
    const tgt = foldMap(newText)
    let p = 0
    const maxP = Math.min(tgt.units.length, engUnits.length)
    while (p < maxP && tgt.units[p] === engUnits[p]) p++

    const ws = wsEditClamp(edit.oldText, edit.newText)
    const oldUnits = ws ? foldMap(edit.oldText).units : []
    const off = !ws
      ? -1
      : engUnits.length === oldUnits.length
        ? 0
        : indexOfUnits(engUnits, oldUnits)
    if (ws && off >= 0 && ws.headNS !== null) p = Math.min(p, Math.max(0, off + ws.headNS))
    let s = 0
    const maxS = maxP - p
    while (s < maxS && tgt.units[tgt.units.length - 1 - s] === engUnits[engUnits.length - 1 - s])
      s++
    if (ws && off >= 0 && ws.tailNS !== null) {
      const extra = engUnits.length - off - oldUnits.length
      s = Math.min(s, Math.max(0, extra + ws.tailNS))
    }
    const shift = engUnits.length - tgt.units.length
    const out: KeepPlanObj[] = []
    let a = 0
    let prevEnd = -1
    for (const [oi, t] of ordered.entries()) {
      const b = a + unitCount[oi]!
      const g = geo[oi]
      const inPrefix = b <= p
      const inSuffix = a >= engUnits.length - s
      if (g && b > a && (inPrefix || inSuffix)) {
        const ua = inPrefix ? a : a - shift
        const startK = tgt.idx[ua]!
        const endK = tgt.end[(inPrefix ? b : b - shift) - 1]!
        if (startK >= prevEnd && endK > startK && !newText.slice(startK, endK).includes('\n')) {

          let color: Rgb | null | undefined = newColor ?? null
          if (!newColor && charStyles) {
            const colorKey = (k: number) => {
              const c = (charStyles[k] ?? null)?.color
              return c ? c.join(',') : ''
            }
            const first = charStyles[startK] ?? null
            color = first?.color ?? null
            for (let k = startK; k < endK; k++) {
              if (styledBeyondColor(charStyles[k] ?? null) || colorKey(k) !== colorKey(startK)) {
                color = undefined
                break
              }
            }
          }
          if (color !== undefined) {
            out.push({ src: t, startK, endK, advW: g.advW, origX: g.origX, origY: g.origY, color })
            prevEnd = endK
          }
        }
      }
      a = b
    }
    return out.length > 0 ? out : null
  } finally {
    for (const ptr of [rectPtr, xPtr, yPtr]) m._free(ptr)
  }
}

async function rebuildRun(
  m: Pdfium,
  doc: number,
  page: number,
  edit: TextEditInput,
  matches: PageTextObj[],
  newText: string,
  textPage: number,
): Promise<boolean> {
  const anchor = matches.reduce((a, b) => (b.bounds[0] < a.bounds[0] ? b : a))
  const matPtr = m._malloc(24)
  const sizePtr = m._malloc(4)
  const colPtr = m._malloc(16)
  const widthPtr = m._malloc(4)
  try {
    m._FPDFPageObj_GetMatrix(anchor.obj, matPtr)
    let matrix = Array.from(m.HEAPF32.subarray(matPtr >> 2, (matPtr >> 2) + 6))
    let fontSize = edit.fontSize
    if (m._FPDFTextObj_GetFontSize(anchor.obj, sizePtr)) fontSize = m.HEAPF32[sizePtr >> 2]!
    if (edit.newFontSize !== undefined && edit.newFontSize > 0) fontSize = edit.newFontSize
    if (edit.origin) {

      matrix = [1, 0, 0, 1, edit.origin[0], edit.origin[1]]
      fontSize =
        edit.newFontSize !== undefined && edit.newFontSize > 0 ? edit.newFontSize : edit.fontSize
    }
    const hasColor = m._FPDFPageObj_GetFillColor(
      anchor.obj,
      colPtr,
      colPtr + 4,
      colPtr + 8,
      colPtr + 12,
    )
    const color: readonly [number, number, number, number] = edit.newColor
      ? [edit.newColor[0], edit.newColor[1], edit.newColor[2], 255]
      : hasColor
        ? ([0, 4, 8, 12].map((off) => m.HEAPU8[colPtr + off]!) as [number, number, number, number])
        : [0, 0, 0, 255]

    if (color[3] === 0) (color as [number, number, number, number])[3] = 255

    const keepColors = edit.newColor ? null : matchCharColors(m, matches, newText)
    const charStyles = overlayStyles(keepColors, plannedCharStyles(edit, newText), newText)

    const styleOverride =
      edit.newFontSize !== undefined || edit.newFont !== undefined || edit.newBold || edit.newItalic
    const axisAligned =
      Math.abs(matrix[1]!) < 1e-4 && Math.abs(matrix[2]!) < 1e-4 && matrix[0]! > 0 && matrix[3]! > 0
    const keeps =
      !styleOverride && axisAligned
        ? buildKeepPlan(m, textPage, matches, newText, charStyles, edit.newColor, edit)
        : null

    const redrawOnly = (): string => {
      if (!keeps) return newText
      const parts: string[] = []
      let k = 0
      for (const kp of [...keeps].sort((a, b) => a.startK - b.startK)) {
        parts.push(newText.slice(k, kp.startK))
        k = kp.endK
      }
      parts.push(newText.slice(k))
      return parts.join('')
    }

    let font = 0
    let fontSynth = false
    let anyCff = false
    const loadFont = async (
      styleEdit: TextEditInput,
      text: string,
    ): Promise<{ font: number; synth: boolean }> => {
      const originalStandard = anchor.font
        ? keptStandardFont(
            fontString(m, (b, l) => m._FPDFFont_GetBaseFontName(anchor.font, b, l)),
            !!m._FPDFFont_GetIsEmbedded(anchor.font),
            { newFont: styleEdit.newFont },
            (text.trim() ? text : 'x').replace(/\n/g, ''),
          )
        : null
      if (originalStandard) {
        // The standard Latin families have real italic faces. A system substitution
        // can silently lose both the requested slant and the original weight.
        let standard = originalStandard
        if (styleEdit.newItalic) {
          const family = originalStandard.split('-')[0]!
          const weight = styleEdit.newBold || originalStandard.includes('Bold') ? 'Bold' : ''
          standard = `${family}-${weight}${family === 'Times' ? 'Italic' : 'Oblique'}`
        }
        const f = loadStandardFont(m, doc, standard)
        if (!f) throw new Error('FPDFText_LoadStandardFont failed')
        return { font: f, synth: !!styleEdit.newBold && !standard.includes('Bold') }
      }
      const { bytes: fontBytes, syntheticBold } = await resolveRebuildFont(
        m,
        anchor.font,
        styleEdit,
        text.trim() ? text : 'x',
      )
      const fontPtr = m._malloc(fontBytes.length)
      m.HEAPU8.set(fontBytes, fontPtr)
      const f = m._FPDFText_LoadFont(
        doc,
        fontPtr,
        fontBytes.length,
        isTruetype(fontBytes) ? FPDF_FONT_TRUETYPE : FPDF_FONT_TYPE1,
        1,
      )
      m._free(fontPtr)
      if (!f) throw new Error('FPDFText_LoadFont failed')
      anyCff = anyCff || !isTruetype(fontBytes)
      return { font: f, synth: syntheticBold }
    }
    const loadRebuild = async (text: string) => {
      ;({ font, synth: fontSynth } = await loadFont(edit, text))
    }
    const inherited = readStroke(m, anchor.obj)
    await loadRebuild(keeps ? redrawOnly() : newText)

    const faceOf = (s: RunStyle | null) => ({
      font: s?.font ?? edit.newFont,
      bold: s?.bold ?? !!edit.newBold,
      italic: s?.italic ?? !!edit.newItalic,
    })
    const faceKeyOf = (s: RunStyle | null) => {
      const f = faceOf(s)
      return `${f.font ?? ''}|${f.bold ? 1 : 0}|${f.italic ? 1 : 0}`
    }
    const baseFaceKey = faceKeyOf(null)
    const sizeOf = (s: RunStyle | null) => (s?.size !== undefined && s.size > 0 ? s.size : fontSize)

    const styleFonts = new Map<string, { font: number; synth: boolean }>()
    if (charStyles) {
      const byFace = new Map<string, { style: RunStyle; text: string }>()
      for (let k = 0; k < newText.length; k++) {
        const s = charStyles[k] ?? null
        if (!s) continue
        const fk = faceKeyOf(s)
        if (fk === baseFaceKey) continue
        const e = byFace.get(fk)
        if (e) e.text += newText[k]!
        else byFace.set(fk, { style: s, text: newText[k]! })
      }
      for (const [fk, { style, text }] of byFace) {
        const face = faceOf(style)
        styleFonts.set(
          fk,
          await loadFont(
            { ...edit, newFont: face.font, newBold: face.bold, newItalic: face.italic },
            text,
          ),
        )
      }
    }
    const fontFor = (s: RunStyle | null): number => styleFonts.get(faceKeyOf(s))?.font ?? font
    const synthFor = (s: RunStyle | null): boolean =>
      styleFonts.get(faceKeyOf(s))?.synth ?? fontSynth

    const advancePt = (cp: number, s: RunStyle | null): number | null =>
      m._FPDFFont_GetGlyphWidth(fontFor(s), cp, 1, widthPtr)
        ? m.HEAPF32[widthPtr >> 2]! * sizeOf(s)
        : null

    const lineHeight = edit.lineLeading ?? fontSize * LINE_GAP
    const [baseX, baseY] = edit.origin ?? [matrix[4]!, matrix[5]!]
    const newObjs: number[] = []
    const moves: { obj: number; dx: number; dy: number; color: Rgb | null }[] = []

    const segAnchors: number[] = []
    let lastKeptObj = 0

    const makeSeg = (text: string, x: number, y: number, style: RunStyle | null) => {
      const newObj = m._FPDFPageObj_CreateTextObj(doc, fontFor(style), sizeOf(style))
      const textPtr = utf16Ptr(m, text)
      const ok = m._FPDFText_SetText(newObj, textPtr)
      m._free(textPtr)
      if (!ok) {
        m._FPDFPageObj_Destroy(newObj)
        throw new Error('FPDFText_SetText failed on rebuilt object')
      }
      const lineMatrix = [...matrix]
      lineMatrix[4] = x
      lineMatrix[5] = y
      m.HEAPF32.set(lineMatrix, matPtr >> 2)
      m._FPDFPageObj_SetMatrix(newObj, matPtr)
      const c: readonly [number, number, number, number] = style?.color
        ? [style.color[0], style.color[1], style.color[2], 255]
        : color
      m._FPDFPageObj_SetFillColor(newObj, c[0], c[1], c[2], c[3])
      const emPt = sizeOf(style) * Math.hypot(matrix[0]!, matrix[1]!)
      if (synthFor(style)) strokeObject(m, newObj, c, syntheticBoldWidth(emPt))
      else if (inherited?.sameAsFill)
        strokeObject(m, newObj, c, syntheticBoldWidth(emPt), inherited.mode)
      else if (inherited) strokeObject(m, newObj, inherited.color, inherited.width, inherited.mode)
      newObjs.push(newObj)
      segAnchors.push(lastKeptObj)
    }

    const buildRedraw = () => {
      let lineStart = 0
      for (const [lineIdx, line] of newText.split('\n').entries()) {
        const lineStyles = charStyles ? charStyles.slice(lineStart, lineStart + line.length) : null
        lineStart += line.length + 1
        if (!line) continue
        const drop = lineIdx * lineHeight
        for (const seg of segmentLine(line, lineStyles, advancePt)) {
          if (!seg.text) continue

          const segX = seg.xPt
          makeSeg(
            seg.text,
            baseX + (edit.lineXOffsets?.[lineIdx] ?? 0) + matrix[0]! * segX - matrix[2]! * drop,
            baseY + matrix[1]! * segX - matrix[3]! * drop,
            seg.style,
          )
        }
      }
    }

    const buildPreserved = (plan: KeepPlanObj[]) => {
      const sorted = [...plan].sort((a, b) => a.startK - b.startK)
      let ki = 0
      let lineStart = 0

      const xScale = matrix[0]!
      const advOf = (ch: string, s: RunStyle | null): number => {
        const a = advancePt(ch.codePointAt(0)!, s)
        if (a !== null) return a * xScale
        if (/\s/.test(ch)) return sizeOf(s) * xScale * 0.28
        throw new PreserveAbort()
      }
      for (const [lineIdx, line] of newText.split('\n').entries()) {
        const lineEnd = lineStart + line.length
        const baseline = baseY - lineIdx * lineHeight * matrix[3]!
        let cursor = baseX + (edit.lineXOffsets?.[lineIdx] ?? 0)
        let prev: { keep: KeepPlanObj; placedX: number } | null = null
        let k = lineStart
        while (k < lineEnd) {
          const keep = ki < sorted.length && sorted[ki]!.startK === k ? sorted[ki]! : null
          if (keep) {
            if (
              prev &&
              Math.abs(keep.origY - prev.keep.origY) < 0.5 &&
              keep.origX > prev.keep.origX &&
              /^\s*$/.test(newText.slice(prev.keep.endK, keep.startK))
            ) {
              cursor = prev.placedX + (keep.origX - prev.keep.origX)
            }
            moves.push({
              obj: keep.src.obj,
              dx: cursor - keep.origX,
              dy: baseline - keep.origY,
              color: keep.color,
            })
            lastKeptObj = keep.src.obj
            prev = { keep, placedX: cursor }
            cursor += keep.advW
            k = keep.endK
            ki++
            continue
          }
          const runEnd = ki < sorted.length ? Math.min(sorted[ki]!.startK, lineEnd) : lineEnd
          if (runEnd <= k) throw new PreserveAbort()
          const runText = newText.slice(k, runEnd)
          if (runText.trim()) {
            const runStyles = charStyles ? charStyles.slice(k, runEnd) : null
            for (const seg of segmentLine(runText, runStyles, advancePt)) {
              if (!seg.text.trim()) continue
              makeSeg(seg.text, cursor + seg.xPt * xScale, baseline, seg.style)
            }
            prev = null
          }
          let cu = k
          for (const ch of runText) {
            cursor += advOf(ch, charStyles?.[cu] ?? null)
            cu += ch.length
          }
          k = runEnd
        }
        lineStart = lineEnd + 1
      }
      if (ki !== sorted.length) throw new PreserveAbort()
    }

    try {
      if (keeps) {
        try {
          buildPreserved(keeps)
        } catch (err) {
          if (!(err instanceof PreserveAbort)) throw err
          for (const o of newObjs) m._FPDFPageObj_Destroy(o)
          newObjs.length = 0
          moves.length = 0
          segAnchors.length = 0
          lastKeptObj = 0

          await loadRebuild(newText)
          buildRedraw()
        }
      } else {
        buildRedraw()
      }
    } catch (err) {
      for (const o of newObjs) m._FPDFPageObj_Destroy(o)
      throw err
    }

    const kept = new Set(moves.map((v) => v.obj))
    for (const v of moves) {
      m._FPDFPageObj_GetMatrix(v.obj, matPtr)
      m.HEAPF32[(matPtr >> 2) + 4] += v.dx
      m.HEAPF32[(matPtr >> 2) + 5] += v.dy
      m._FPDFPageObj_SetMatrix(v.obj, matPtr)
      if (v.color) {

        const st = readStroke(m, v.obj)
        m._FPDFPageObj_SetFillColor(v.obj, v.color[0]!, v.color[1]!, v.color[2]!, 255)
        if (st?.sameAsFill)
          m._FPDFPageObj_SetStrokeColor(v.obj, v.color[0]!, v.color[1]!, v.color[2]!, 255)
      }
    }
    const removed = matches.filter((t) => !kept.has(t.obj))
    for (const t of removed) {
      m._FPDFPage_RemoveObject(page, t.obj)
      m._FPDFPageObj_Destroy(t.obj)
    }
    if (kept.size > 0 && newObjs.length > 0 && m._FPDFPage_InsertObjectAtIndex) {

      const idxOf = new Map<number, number>()
      const count = m._FPDFPage_CountObjects(page)
      for (let i = 0; i < count; i++) idxOf.set(m._FPDFPage_GetObject(page, i), i)
      const runStart = Math.min(
        ...matches.filter((t) => kept.has(t.obj)).map((t) => idxOf.get(t.obj) ?? 0),
      )
      const groups: { at: number; objs: number[] }[] = []
      for (const [i, newObj] of newObjs.entries()) {
        const anchor = segAnchors[i]!
        const at = anchor && idxOf.has(anchor) ? idxOf.get(anchor)! + 1 : runStart
        const g = groups[groups.length - 1]
        if (g && g.at === at) g.objs.push(newObj)
        else groups.push({ at, objs: [newObj] })
      }
      groups.sort((a, b) => b.at - a.at)
      for (const g of groups) {
        for (const [j, newObj] of g.objs.entries()) {
          m._FPDFPage_InsertObjectAtIndex(page, newObj, g.at + j)
        }
      }
    } else {

      const insertAt = removed.length > 0 ? Math.min(...removed.map((t) => t.index)) : -1
      for (const [i, newObj] of newObjs.entries()) {
        if (insertAt >= 0 && m._FPDFPage_InsertObjectAtIndex) {
          m._FPDFPage_InsertObjectAtIndex(page, newObj, insertAt + i)
        } else {
          m._FPDFPage_InsertObject(page, newObj)
        }
      }
    }
    return anyCff
  } finally {
    for (const p of [matPtr, sizePtr, colPtr, widthPtr]) m._free(p)
  }
}

async function relabelOpenTypeFontFiles(bytes: Uint8Array): Promise<Uint8Array> {
  const doc = await PDFDocument.load(bytes)
  let touched = false
  for (const [, obj] of doc.context.enumerateIndirectObjects()) {
    if (!(obj instanceof PDFDict)) continue
    if (obj.get(PDFName.of('Type')) !== PDFName.of('FontDescriptor')) continue
    const ff = obj.get(PDFName.of('FontFile'))
    if (!ff) continue
    const stream = doc.context.lookup(ff)
    if (!(stream instanceof PDFRawStream)) continue
    let program: Uint8Array
    try {
      program = decodePDFRawStream(stream).decode()
    } catch {
      continue
    }
    if (Buffer.from(program.subarray(0, 4)).toString('latin1') !== 'OTTO') continue
    obj.delete(PDFName.of('FontFile'))
    obj.set(PDFName.of('FontFile3'), ff)
    stream.dict.set(PDFName.of('Subtype'), PDFName.of('OpenType'))
    touched = true
  }
  return touched ? doc.save({ useObjectStreams: false }) : bytes
}

export function saveDoc(m: Pdfium, doc: number): Uint8Array {
  const writer = m._PDFiumExt_OpenFileWriter()
  try {
    if (!m._PDFiumExt_SaveAsCopy(doc, writer)) throw new Error('PDFium SaveAsCopy failed')
    const size = m._PDFiumExt_GetFileWriterSize(writer)
    const buf = m._malloc(size)
    m._PDFiumExt_GetFileWriterData(writer, buf, size)
    const out = Uint8Array.from(m.HEAPU8.subarray(buf, buf + size))
    m._free(buf)
    return out
  } finally {
    m._PDFiumExt_CloseFileWriter(writer)
  }
}

let applyChain: Promise<unknown> = Promise.resolve()

export function chainPdfium<T>(fn: () => Promise<T>): Promise<T> {
  const run = applyChain.then(fn)
  applyChain = run.catch(() => undefined)
  return run
}

export function createTextAppearance(
  fontBytes: Buffer,
  text: string,
  size: number,
  color: [number, number, number],
): Promise<{ bytes: Uint8Array; bounds: [number, number, number, number] }> {
  return chainPdfium(async () => {
    const m = await loadPdfium()
    const truetype = isTruetype(fontBytes)
    const subset = identityCffCharset(await subsetTtf(fontBytes, text))
    const glyphs = fontGlyphIds(subset, text)
    if (!glyphs.length || glyphs.includes(0)) throw new Error('The font subset is missing a text glyph')
    const blank = await PDFDocument.create()
    blank.addPage()
    return withDocument(m, await blank.save(), async (doc) => {
      const page = m._FPDF_LoadPage(doc, 0)
      if (!page) throw new Error('Could not open the text appearance page')
      const fontPtr = m._malloc(subset.length)
      const codesPtr = m._malloc(glyphs.length * 4)
      const boundsPtr = m._malloc(16)
      let font = 0
      try {
        m.HEAPU8.set(subset, fontPtr)
        font = m._FPDFText_LoadFont(
          doc, fontPtr, subset.length, truetype ? FPDF_FONT_TRUETYPE : FPDF_FONT_TYPE1, 1,
        )
        const obj = font && m._FPDFPageObj_CreateTextObj(doc, font, size)
        if (!obj) throw new Error('Could not create the text appearance')
        m._FPDFPage_InsertObject(page, obj)
        // The Identity-H font uses glyph IDs as character codes. Passing UTF-16
        // to PDFium instead would lose code points represented by surrogate pairs.
        m.HEAP32.set(glyphs, codesPtr >> 2)
        if (!m._FPDFText_SetCharcodes(obj, codesPtr, glyphs.length)) {
          throw new Error('Could not encode the text appearance')
        }
        m._FPDFPageObj_SetFillColor(obj, color[0], color[1], color[2], 255)
        if (
          !m._FPDFPageObj_GetBounds(obj, boundsPtr, boundsPtr + 4, boundsPtr + 8, boundsPtr + 12) ||
          !m._FPDFPage_GenerateContent(page)
        ) {
          throw new Error('Could not write the text appearance')
        }
        const offset = boundsPtr >> 2
        const bounds: [number, number, number, number] = [
          m.HEAPF32[offset]!, m.HEAPF32[offset + 1]!, m.HEAPF32[offset + 2]!, m.HEAPF32[offset + 3]!,
        ]
        const bytes = saveDoc(m, doc)
        return { bounds, bytes: truetype ? bytes : await relabelOpenTypeFontFiles(bytes) }
      } finally {
        for (const ptr of [fontPtr, codesPtr, boundsPtr]) m._free(ptr)
        m._FPDF_ClosePage(page)
        if (font) m._FPDFFont_Close(font)
      }
    })
  })
}

const errMsg = (err: unknown) => (err instanceof Error ? err.message : String(err))

export interface TextEditsResult {
  bytes: Uint8Array

  skipped: TextEditFailure[]
}

export interface TextInsertsResult {
  bytes: Uint8Array
  skipped: TextInsertFailure[]
}

export function applyTextEdits(
  bytes: Uint8Array,
  edits: TextEditInput[],
): Promise<TextEditsResult> {
  return chainPdfium(() => applyTextEditsInner(bytes, edits))
}

export function textInsertAxes(rotate = 0): readonly [number, number, number, number] {
  switch (((rotate % 360) + 360) % 360) {
    case 90:
      return [0, 1, -1, 0]
    case 180:
      return [-1, 0, 0, -1]
    case 270:
      return [0, -1, 1, 0]
    default:
      return [1, 0, 0, 1]
  }
}

export function applyTextInserts(
  bytes: Uint8Array,
  inserts: TextInsertInput[],
): Promise<TextInsertsResult> {
  return chainPdfium(async () => {
    const m = await loadPdfium()
    const skipped: TextInsertFailure[] = []
    return withDocument(m, bytes, async (doc) => {
      const pageCount = m._FPDF_GetPageCount(doc)
      let appliedTotal = 0
      let embeddedCff = false
      const byPage = new Map<number, { input: TextInsertInput; editIndex: number }[]>()
      inserts.forEach((input, editIndex) => {
        if (input.pageIndex < 0 || input.pageIndex >= pageCount) {
          skipped.push({ editIndex, pageIndex: input.pageIndex, reason: 'page does not exist' })
          return
        }
        byPage.set(input.pageIndex, [...(byPage.get(input.pageIndex) ?? []), { input, editIndex }])
      })

      const faceKeyOf = (input: TextInsertInput): string =>
        `${input.font ?? ''}|${input.bold ? 1 : 0}|${input.italic ? 1 : 0}`
      const faces = new Map<string, { input: TextInsertInput; editIndex: number }[]>()
      for (const pageInserts of byPage.values())
        for (const entry of pageInserts) {
          const key = faceKeyOf(entry.input)
          faces.set(key, [...(faces.get(key) ?? []), entry])
        }
      const faceCache = new Map<
        string,
        { font: number; truetype: boolean; syntheticBold: boolean; failed?: string }
      >()
      for (const [key, group] of faces) {
        const first = group[0]!.input
        const merged = group.map(({ input }) => input.text.replace(/\n/g, '')).join('')
        const pseudoEdit: TextEditInput = {
          pageIndex: 0,
          rect: [0, 0, 0, 0],
          oldText: '',
          newText: merged,
          fontSize: first.fontSize,
          newFontSize: first.fontSize,
          newColor: first.color,
          newFont: first.font,
          newBold: first.bold,
          newItalic: first.italic,
        }
        try {
          const { bytes: fontBytes, syntheticBold } = await resolveRebuildFont(
            m,
            0,
            pseudoEdit,
            merged,
          )
          const fontPtr = m._malloc(fontBytes.length)
          m.HEAPU8.set(fontBytes, fontPtr)
          const font = m._FPDFText_LoadFont(
            doc,
            fontPtr,
            fontBytes.length,
            isTruetype(fontBytes) ? FPDF_FONT_TRUETYPE : FPDF_FONT_TYPE1,
            1,
          )
          m._free(fontPtr)
          if (!font) throw new Error('FPDFText_LoadFont failed')
          faceCache.set(key, { font, truetype: isTruetype(fontBytes), syntheticBold })
        } catch (err) {
          const reason = errMsg(err)
          faceCache.set(key, { font: 0, truetype: true, syntheticBold: false, failed: reason })
          for (const { input, editIndex } of group)
            skipped.push({ editIndex, pageIndex: input.pageIndex, reason })
        }
      }
      for (const [pageIndex, pageInserts] of byPage) {
        const page = m._FPDF_LoadPage(doc, pageIndex)
        if (!page) throw new Error(`could not load page ${pageIndex + 1}`)
        let applied = 0
        try {
          for (const { input, editIndex } of pageInserts) {
            const text = input.text.trim()
            if (!text) {
              skipped.push({ editIndex, pageIndex, reason: 'empty inserted text' })
              continue
            }
            const face = faceCache.get(faceKeyOf(input))
            if (!face || face.failed) continue
            const created: number[] = []
            try {
              const font = face.font
              const matrixPtr = m._malloc(24)
              try {
                const leading = input.lineLeading ?? input.fontSize * LINE_GAP
                const [a, b, c, d] = textInsertAxes(input.rotate)
                for (const [lineIndex, line] of input.text.split('\n').entries()) {
                  if (!line) continue
                  const obj = m._FPDFPageObj_CreateTextObj(doc, font, input.fontSize)
                  const textPtr = utf16Ptr(m, line)
                  const ok = m._FPDFText_SetText(obj, textPtr)
                  m._free(textPtr)
                  if (!ok) {
                    m._FPDFPageObj_Destroy(obj)
                    throw new Error('FPDFText_SetText failed on inserted object')
                  }
                  const offset = input.lineXOffsets?.[lineIndex] ?? 0
                  const drop = lineIndex * leading
                  m.HEAPF32.set(
                    [
                      a,
                      b,
                      c,
                      d,
                      input.origin[0] + a * offset - c * drop,
                      input.origin[1] + b * offset - d * drop,
                    ],
                    matrixPtr >> 2,
                  )
                  m._FPDFPageObj_SetMatrix(obj, matrixPtr)
                  m._FPDFPageObj_SetFillColor(
                    obj,
                    input.color[0],
                    input.color[1],
                    input.color[2],
                    255,
                  )
                  if (input.invisible) {

                    m._FPDFTextObj_SetTextRenderMode(obj, 3)
                  }
                  if (face.syntheticBold && !input.invisible)
                    strokeObject(
                      m,
                      obj,
                      [input.color[0], input.color[1], input.color[2], 255],
                      syntheticBoldWidth(input.fontSize),
                    )
                  created.push(obj)
                }
              } finally {
                m._free(matrixPtr)
              }
              for (const obj of created) m._FPDFPage_InsertObject(page, obj)
              if (!face.truetype) embeddedCff = true
              applied++
            } catch (err) {
              for (const obj of created) m._FPDFPageObj_Destroy(obj)
              skipped.push({ editIndex, pageIndex, reason: errMsg(err) })
            }
          }
          if (applied > 0 && !m._FPDFPage_GenerateContent(page)) {
            throw new Error(`could not regenerate page ${pageIndex + 1}`)
          }
          appliedTotal += applied
        } finally {
          m._FPDF_ClosePage(page)
        }
      }
      if (appliedTotal === 0) return { bytes, skipped }
      const saved = saveDoc(m, doc)
      return { bytes: embeddedCff ? await relabelOpenTypeFontFiles(saved) : saved, skipped }
    })
  })
}

export function validateTextEdits(
  bytes: Uint8Array,
  edits: TextEditInput[],
): Promise<TextEditValidation[]> {
  return chainPdfium(() => validateTextEditsInner(bytes, edits))
}

export async function withDocument<T>(
  m: Pdfium,
  bytes: Uint8Array,
  fn: (doc: number) => Promise<T>,
  password?: string,
): Promise<T> {
  const docPtr = m._malloc(bytes.length)
  m.HEAPU8.set(bytes, docPtr)
  let pwPtr = 0
  if (password) {
    const pw = Buffer.from(password, 'utf8')
    pwPtr = m._malloc(pw.length + 1)
    m.HEAPU8.set(pw, pwPtr)
    m.HEAPU8[pwPtr + pw.length] = 0
  }
  const doc = m._FPDF_LoadMemDocument(docPtr, bytes.length, pwPtr)
  if (pwPtr) m._free(pwPtr)
  if (!doc) {
    m._free(docPtr)
    throw new Error('PDFium could not load the document')
  }
  try {
    return await fn(doc)
  } finally {
    m._FPDF_CloseDocument(doc)
    m._free(docPtr)
  }
}

function groupByPage(
  m: Pdfium,
  doc: number,
  edits: TextEditInput[],
  outOfRange: (edit: TextEditInput) => void,
): Map<number, TextEditInput[]> {
  const pageCount = m._FPDF_GetPageCount(doc)
  const byPage = new Map<number, TextEditInput[]>()
  for (const e of edits) {
    if (e.pageIndex < 0 || e.pageIndex >= pageCount) {
      outOfRange(e)
      continue
    }
    byPage.set(e.pageIndex, [...(byPage.get(e.pageIndex) ?? []), e])
  }
  return byPage
}

async function applyPageEdits(
  m: Pdfium,
  doc: number,
  page: number,
  textPage: number,
  pageIndex: number,
  pageEdits: TextEditInput[],
  skip: (edit: TextEditInput, reason: string) => void,
  exclusive: FormExclusive,
): Promise<{ applied: number; embeddedCff: boolean }> {
  let embeddedCff = false
  const objects = collectTextObjects(m, page, textPage)

  const claimed = new Set<number>()
  let planned: {
    edit: TextEditInput
    matches: PageTextObj[]
    newText: string
    whole: boolean
  }[] = []
  for (const edit of pageEdits) {
    const res = matchEdit(objects, edit)
    if ('reason' in res) {
      skip(edit, res.reason)
    } else if (res.matches.some((t) => claimed.has(t.obj))) {
      skip(edit, 'overlaps another pending text edit')
    } else {
      const verdicts = await Promise.all(res.matches.map((t) => exclusive(pageIndex, t)))
      if (verdicts.includes(false)) {
        skip(edit, SHARED_TEMPLATE_REASON)
        continue
      }
      for (const t of res.matches) claimed.add(t.obj)
      planned.push({ edit, ...res })
    }
  }

  const unlifted = liftMatches(m, page, new Set(planned.flatMap((p) => p.matches)), objects)
  if (unlifted.size > 0) {
    planned = planned.filter((p) => {
      const bad = p.matches.find((t) => unlifted.has(t))
      if (bad) skip(p.edit, unlifted.get(bad)!)
      return !bad
    })
  }

  planned.sort((a, b) => b.matches[0]!.index - a.matches[0]!.index)
  let applied = 0
  for (const { edit, matches, newText, whole } of planned) {

    if (edit.translate) {
      if (!whole) {
        skip(edit, 'the text block cannot be moved as one unit')
        continue
      }
      const [dx, dy] = edit.translate
      for (const t of matches) m._FPDFPageObj_Transform(t.obj, 1, 0, 0, 1, dx, dy)
      applied++
      continue
    }

    if (newText.trim() === '') {
      for (const t of matches) {
        m._FPDFPage_RemoveObject(page, t.obj)
        m._FPDFPageObj_Destroy(t.obj)
      }
      applied++
      continue
    }

    const eff = whole
      ? edit
      : { ...edit, origin: undefined, lineLeading: undefined, lineXOffsets: undefined }
    try {
      if (canReuseFont(eff, newText, matches, objects, whole)) {
        const obj = matches[0]!.obj
        const textPtr = utf16Ptr(m, newText)
        const ok = m._FPDFText_SetText(obj, textPtr)
        m._free(textPtr)
        if (!ok) throw new Error('FPDFText_SetText failed')
        if (eff.newBold && !faceIsBold(m, matches[0]!.font) && !readStroke(m, obj)) {
          strokeObject(m, obj, fillColorOf(m, obj), syntheticBoldWidth(renderedEm(m, obj)))
        }
      } else {
        embeddedCff =
          (await rebuildRun(m, doc, page, eff, matches, newText, textPage)) || embeddedCff
      }
      applied++
    } catch (err) {
      skip(edit, errMsg(err))
    }
  }
  return { applied, embeddedCff }
}

export async function eraseTextRuns(
  m: Pdfium,
  doc: number,
  page: number,
  pageIndex: number,
  bytes: Uint8Array,
  probes: TextEditInput[],
): Promise<boolean[]> {
  const textPage = m._FPDFText_LoadPage(page)
  try {
    const edits = probes.map((p) => ({ ...p, newText: '', translate: undefined }))
    const failed = new Set<TextEditInput>()
    const { applied } = await applyPageEdits(
      m,
      doc,
      page,
      textPage,
      pageIndex,
      edits,
      (e) => failed.add(e),
      formExclusivity(bytes),
    )
    if (applied > 0) m._FPDFPage_GenerateContent(page)
    return edits.map((e) => !failed.has(e))
  } finally {
    m._FPDFText_ClosePage(textPage)
  }
}

async function applyTextEditsInner(
  bytes: Uint8Array,
  edits: TextEditInput[],
): Promise<TextEditsResult> {
  const m = await loadPdfium()
  const skipped: TextEditFailure[] = []
  // A structured-cloned request may still reference the same operation twice.
  const indexed = edits.map((edit, editIndex) => ({ ...edit, editIndex }))
  const skip = (edit: TextEditInput, reason: string) =>
    skipped.push({ editIndex: (edit as typeof indexed[number]).editIndex, pageIndex: edit.pageIndex, oldText: edit.oldText, reason })

  return withDocument(m, bytes, async (doc) => {
    const byPage = groupByPage(m, doc, indexed, (e) => skip(e, 'page does not exist'))
    const exclusive = formExclusivity(bytes)
    let appliedTotal = 0
    let embeddedCff = false
    for (const [pageIndex, pageEdits] of byPage) {
      const page = m._FPDF_LoadPage(doc, pageIndex)
      if (!page) throw new Error(`could not load page ${pageIndex + 1}`)
      const textPage = m._FPDFText_LoadPage(page)
      try {
        const res = await applyPageEdits(
          m,
          doc,
          page,
          textPage,
          pageIndex,
          pageEdits,
          skip,
          exclusive,
        )
        embeddedCff = res.embeddedCff || embeddedCff
        if (res.applied > 0 && !m._FPDFPage_GenerateContent(page)) {
          throw new Error(`could not regenerate page ${pageIndex + 1}`)
        }
        appliedTotal += res.applied
      } finally {
        m._FPDFText_ClosePage(textPage)
        m._FPDF_ClosePage(page)
      }
    }

    if (appliedTotal === 0) return { bytes, skipped }
    const saved = saveDoc(m, doc)
    return { bytes: embeddedCff ? await relabelOpenTypeFontFiles(saved) : saved, skipped }
  })
}

function matchBounds(matches: PageTextObj[]): [number, number, number, number] {
  return matches
    .slice(1)
    .reduce(
      (u, t) => [
        Math.min(u[0], t.bounds[0]),
        Math.min(u[1], t.bounds[1]),
        Math.max(u[2], t.bounds[2]),
        Math.max(u[3], t.bounds[3]),
      ],
      [...matches[0]!.bounds] as [number, number, number, number],
    )
}

async function validateTextEditsInner(
  bytes: Uint8Array,
  edits: TextEditInput[],
): Promise<TextEditValidation[]> {
  const m = await loadPdfium()
  return withDocument(m, bytes, async (doc) => {
    const results: TextEditValidation[] = edits.map(() => ({ reason: null }))
    const indexOf = new Map(edits.map((e, i) => [e, i]))
    const exclusive = formExclusivity(bytes)
    const byPage = groupByPage(m, doc, edits, (e) => {
      results[indexOf.get(e)!] = { reason: 'page does not exist' }
    })
    for (const [pageIndex, pageEdits] of byPage) {
      const page = m._FPDF_LoadPage(doc, pageIndex)
      if (!page) {
        for (const e of pageEdits)
          results[indexOf.get(e)!] = { reason: `could not load page ${pageIndex + 1}` }
        continue
      }
      const textPage = m._FPDFText_LoadPage(page)
      const colPtr = m._malloc(16)
      try {
        const objects = collectTextObjects(m, page, textPage)
        for (const e of pageEdits) {
          const res = matchEdit(objects, e)
          if ('reason' in res) {
            results[indexOf.get(e)!] = { reason: res.reason }
            continue
          }

          if (e.translate && !res.whole) {
            results[indexOf.get(e)!] = { reason: 'the text block cannot be moved as one unit' }
            continue
          }
          const verdicts = await Promise.all(res.matches.map((t) => exclusive(pageIndex, t)))
          if (verdicts.includes(false)) {
            results[indexOf.get(e)!] = { reason: SHARED_TEMPLATE_REASON }
            continue
          }

          const b = matchBounds(res.matches)
          const whole = norm(res.matches.map((t) => t.text).join('')) === norm(e.oldText)

          const kept = whole ? matchCharColors(m, res.matches, e.oldText) : null
          const runs: { start: number; end: number; c: Rgb }[] = []
          if (kept) {
            for (let k = 0; k < kept.length; k++) {
              const c = kept[k]
              if (!c) continue
              const last = runs[runs.length - 1]
              if (last && last.end === k && last.c === c) last.end = k + 1
              else runs.push({ start: k, end: k + 1, c })
            }
          }

          const first = readingOrder(res.matches)[0]!
          const baseColor = m._FPDFPageObj_GetFillColor(
            first.obj,
            colPtr,
            colPtr + 4,
            colPtr + 8,
            colPtr + 12,
          )
            ? ([m.HEAPU8[colPtr]!, m.HEAPU8[colPtr + 4]!, m.HEAPU8[colPtr + 8]!] as [
                number,
                number,
                number,
              ])
            : undefined
          results[indexOf.get(e)!] = {
            reason: null,
            bounds: whole ? b : [e.rect[0], b[1], e.rect[2], b[3]],
            colorRuns:
              runs.length > 0
                ? runs.map((r) => ({
                    start: r.start,
                    end: r.end,
                    color: [r.c[0], r.c[1], r.c[2]] as [number, number, number],
                  }))
                : undefined,
            baseColor,
          }
        }
      } finally {
        m._free(colPtr)
        m._FPDFText_ClosePage(textPage)
        m._FPDF_ClosePage(page)
      }
    }
    return results
  })
}

export function verifyTextEdits(
  bytes: Uint8Array,
  edits: { pageIndex: number; newText: string }[],

  password?: string,
): Promise<{ pageIndex: number; reason: string }[]> {
  return chainPdfium(async () => {
    const m = await loadPdfium()

    const open = <T>(fn: (doc: number) => Promise<T>) => withDocument(m, bytes, fn, password)
    return open(async (doc) => {
      const failures: { pageIndex: number; reason: string }[] = []
      const pageCount = m._FPDF_GetPageCount(doc)
      const byPage = new Map<number, string[]>()
      for (const e of edits) {
        if (e.pageIndex < 0 || e.pageIndex >= pageCount) {
          failures.push({ pageIndex: e.pageIndex, reason: 'page missing from saved output' })
          continue
        }
        byPage.set(e.pageIndex, [...(byPage.get(e.pageIndex) ?? []), e.newText])
      }
      for (const [pageIndex, texts] of byPage) {
        const page = m._FPDF_LoadPage(doc, pageIndex)
        if (!page) {
          for (const _ of texts)
            failures.push({ pageIndex, reason: 'page unreadable in saved output' })
          continue
        }
        const textPage = m._FPDFText_LoadPage(page)
        try {

          const canon = (s: string) => norm(s.normalize('NFC'))
          const objects = collectTextObjects(m, page, textPage)
          const pageText = canon(objects.map((o) => o.text).join(''))

          const visualText = canon(joinRows(objects))
          for (const newText of texts) {

            const missing = newText
              .split('\n')
              .map(canon)
              .filter((l) => l.length > 0 && !pageText.includes(l) && !visualText.includes(l))
            if (missing.length > 0) {
              const snippet = missing[0]!.slice(0, 20)
              failures.push({
                pageIndex,
                reason: `replacement text missing from saved output ("${snippet}")`,
              })
            }
          }
        } finally {
          m._FPDFText_ClosePage(textPage)
          m._FPDF_ClosePage(page)
        }
      }
      return failures
    })
  })
}
