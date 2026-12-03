import { analyzePage, PAGE_CONFIDENCE_MIN } from './analyze'
import { classifyPages } from './analyze/canvas'
import { detectFurniture, type FurnitureHf, type FurnitureResult } from './analyze/furniture'
import type { ListSeq } from './analyze/lists'
import {
  extractPage,
  PdfLoadError,
  readDocMetadata,
  renderPageByIndexPng,
  renderPageWithoutTextPng,
  withPdfDocument,
} from './extract'
import type { ExtractedPage, PdfiumModule } from './extract'
import type { IrPage, PageBlock, PageRender, TextBlock } from './ir'
import { coverageRatio, type Rect } from './geometry'
import { tryOcrScannedPage, type OcrEngine } from './ocr'

export interface ConvertOptions {

  pdfium: PdfiumModule
  onProgress?: (page: number, total: number) => void

  renderScale?: number

  password?: string

  ocr?: OcrEngine

  cellData?: boolean

  absoluteLayout?: boolean
}

export interface PageResult {

  page: number

  status: 'ok' | 'degraded' | 'scanned' | 'ocr'

  reason?: string

  confidence?: number
}

export interface IrDocument {
  irPages: IrPage[]
  warnings: string[]
  pageResults: PageResult[]
  furnitureHf: FurnitureHf[]
}

const DEGRADED_LABEL: Record<string, string> = {
  'bad-tounicode': 'unreliable text encoding (bad ToUnicode map)',
  rotated: 'rotated page',
  'vertical-text': 'vertical or rotated text',
  'low-confidence': 'low layout confidence',
  'content-lost': 'content could not be recovered',
  'graphics-lost': 'graphical content could not be recovered',
}

const CONTENT_GUARD_MIN_CHARS = 10

const CELL_DATA_KEEP_MIN_CHARS = 40

const GRAPHICS_GUARD_MIN_AUTHORED = 0.3

const GRAPHICS_GUARD_EMIT_SHARE = 0.35

const GUARD_WHITE_MIN = 0xf2

function isNearWhiteHex(hex: string): boolean {
  const v = (hex ?? '').trim()
  if (!/^[0-9a-fA-F]{6}$/.test(v)) return false
  return (
    parseInt(v.slice(0, 2), 16) >= GUARD_WHITE_MIN &&
    parseInt(v.slice(2, 4), 16) >= GUARD_WHITE_MIN &&
    parseInt(v.slice(4, 6), 16) >= GUARD_WHITE_MIN
  )
}

export function authoredInkBoxes(extracted: ExtractedPage): Rect[] {
  const boxes: Rect[] = []
  for (const c of extracted.chars) {
    if (!c.isGenerated && !c.invisible && c.text.trim() !== '') boxes.push(c.box)
  }

  for (const img of extracted.images) if (!img.synthetic) boxes.push(img.box)
  for (const p of extracted.paths) {
    if (!p.filled || (p.fillAlpha ?? 255) < 128 || isNearWhiteHex(p.fillColor)) continue
    for (const sub of p.subpaths) {
      if (sub.points.length < 3) continue

      let x0 = Infinity
      let y0 = Infinity
      let x1 = -Infinity
      let y1 = -Infinity
      for (const pt of sub.points) {
        if (pt.x < x0) x0 = pt.x
        if (pt.x > x1) x1 = pt.x
        if (pt.y < y0) y0 = pt.y
        if (pt.y > y1) y1 = pt.y
      }
      boxes.push({ x0, y0, x1, y1 })
    }
  }
  return boxes
}

function emittedInkBoxes(page: IrPage): Rect[] {
  if (page.render) return [{ x0: 0, y0: 0, x1: page.widthPt, y1: page.heightPt }]
  const boxes: Rect[] = []
  for (const b of page.blocks) {
    if (b.kind === 'image' && b.synthetic) continue
    boxes.push(b.box)
  }
  for (const panel of page.bgPanels ?? []) boxes.push(panel.box)
  return boxes
}

function keepTextOverUnderlay(page: IrPage, underlay: PageRender): void {
  page.bgRender = underlay
  delete page.bgColor
  delete page.bgPanels
  delete page.decorImages
  delete page.shapes
  const textOnly = (blocks: PageBlock[]): PageBlock[] =>
    blocks
      .filter((b) => b.kind !== 'image')
      .map((b) => {
        if (b.kind !== 'text' || b.border === undefined) return b
        const { border: _border, ...rest } = b
        return rest
      })
  page.blocks = textOnly(page.blocks)
  for (const section of page.sections ?? []) {
    for (const column of section.columns) column.blocks = textOnly(column.blocks)
  }
}

function irTextCharCount(page: IrPage): number {
  let n = 0
  const addTextBlock = (b: { lines: Array<{ spans: Array<{ text: string }> }> }): void => {
    for (const line of b.lines) {
      for (const span of line.spans) n += span.text.replace(/\s+/g, '').length
    }
  }
  for (const block of page.blocks) {
    if (block.kind === 'text') addTextBlock(block)
    else if (block.kind === 'table') {
      for (const row of block.rows) {
        for (const cell of row) for (const tb of cell.blocks) addTextBlock(tb)
      }
    }
  }
  return n
}

const STITCH_SIZE_TOL = 1.1

const STITCH_LEFT_TOL_EMS = 0.6

const STITCH_TAIL_FULL_RATIO = 0.9

const STITCH_PREV_FILL_MIN = 0.72

const stitchableText = (b: PageBlock | undefined): TextBlock | null =>
  b !== undefined &&
  b.kind === 'text' &&
  b.list === undefined &&
  b.tocEntry === undefined &&
  b.cardId === undefined &&
  b.lines.length > 0
    ? b
    : null

const lineFontSizePt = (line: TextBlock['lines'][number]): number =>
  line.spans.reduce((max, span) => Math.max(max, span.fontSize), 1)

const lineWidth = (line: TextBlock['lines'][number]): number => line.box.x1 - line.box.x0

export function stitchCrossPageParagraphs(pages: IrPage[]): void {
  for (let i = 1; i < pages.length; i++) {
    const prev = pages[i - 1]!
    const cur = pages[i]!
    if (prev.scanned || prev.degraded || prev.canvas) continue
    if (cur.scanned || cur.degraded || cur.canvas) continue

    if (prev.bgRender || cur.bgRender || prev.bgPanels?.length || cur.bgPanels?.length) continue

    if ((prev.sections?.length ?? 0) > 1 || (cur.sections?.length ?? 0) > 1) continue
    if (prev.sections?.some((s) => s.columns.length > 1)) continue
    if (cur.sections?.some((s) => s.columns.length > 1)) continue
    const tail = stitchableText(prev.blocks[prev.blocks.length - 1])
    const head = stitchableText(cur.blocks[0])
    if (!tail || !head || tail.dir !== head.dir) continue

    const tops = prev.blocks.map((b) => b.box.y1)
    const bottoms = prev.blocks.map((b) => b.box.y0)
    const top = tops.reduce((max, value) => Math.max(max, value), Number.NEGATIVE_INFINITY)
    const bottom = bottoms.reduce((min, value) => Math.min(min, value), Number.POSITIVE_INFINITY)
    if (prev.heightPt <= 0 || (top - bottom) / prev.heightPt < STITCH_PREV_FILL_MIN) {
      continue
    }
    const tailLine = tail.lines[tail.lines.length - 1]!
    const headLine = head.lines[0]!
    const fontSize = lineFontSizePt(tailLine)
    const sizeRatio = fontSize / lineFontSizePt(headLine)
    if (sizeRatio > STITCH_SIZE_TOL || sizeRatio < 1 / STITCH_SIZE_TOL) continue

    const widest = tail.lines.reduce((max, line) => Math.max(max, lineWidth(line)), 0)
    if (lineWidth(tailLine) < STITCH_TAIL_FULL_RATIO * widest) continue

    if (Math.abs(tail.box.x0 - head.box.x0) > STITCH_LEFT_TOL_EMS * fontSize) continue
    if (head.firstLineIndentPt > STITCH_LEFT_TOL_EMS * fontSize) continue
    tail.stitchedFromLine = tail.lines.length
    tail.lines.push(...head.lines)
    cur.blocks.shift()

    for (const section of cur.sections ?? []) {
      for (const column of section.columns) {
        const at = column.blocks.indexOf(head)
        if (at >= 0) column.blocks.splice(at, 1)
      }
    }
    cur.flowsFromPrev = true
  }
}

export function isScannedDocument(pageResults: PageResult[], pages: number): boolean {
  const scannedPages = pageResults.filter((r) => r.status === 'scanned').length
  return pages > 0 && scannedPages > pages / 2
}

export function extractIrDocument(pdf: Uint8Array, opts: ConvertOptions): IrDocument {
  const m = opts.pdfium
  const irPages: IrPage[] = []
  const warnings: string[] = []
  const pageResults: PageResult[] = []
  let furnitureHf: FurnitureHf[] = []

  withPdfDocument(
    m,
    pdf,
    (doc) => {
      const total = m._FPDF_GetPageCount(doc)

      if (total <= 0) throw new PdfLoadError('corrupt', 0)
      const extractedPages: ExtractedPage[] = []
      for (let i = 0; i < total; i++) {
        extractedPages.push(
          extractPage(m, doc, i, {
            renderScale: opts.renderScale,
            rasterizeVectorRegions: !opts.cellData,
            cellData: opts.cellData,
          }),
        )
      }

      const furniture: FurnitureResult = opts.absoluteLayout
        ? { drop: extractedPages.map(() => new Set()), droppedLines: 0, hf: [] }
        : detectFurniture(
            extractedPages.map((p) => ({
              index: p.index,
              heightPt: p.heightPt,
              chars: p.chars,
              skip: p.scanned || p.degraded,
            })),

            { keepUnemitted: opts.cellData === true },
          )
      if (furniture.droppedLines > 0) {
        warnings.push(
          `headers/footers: ${furniture.droppedLines} repeated line(s) detected across pages and deduplicated`,
        )
      }
      furnitureHf = furniture.hf

      const listSeq: ListSeq = { next: 0 }

      for (let i = 0; i < total; i++) {
        const extracted = extractedPages[i]!
        const dropSet = furniture.drop[i]!
        if (dropSet.size > 0) extracted.chars = extracted.chars.filter((c) => !dropSet.has(c))
        let page = analyzePage(extracted, {
          absoluteLayout: opts.absoluteLayout === true,
          listSeq,
        })
        let graphicsUnderlay = false

        let ocrConfidence: number | undefined
        if (page.scanned && opts.ocr) {
          const hiRender =
            renderPageByIndexPng(m, doc, i, Math.max(opts.renderScale ?? 2, 3)) ?? undefined
          const recovered = tryOcrScannedPage(extracted, opts.ocr, hiRender, listSeq)
          if (recovered) {
            page = recovered.page
            ocrConfidence = recovered.confidence
          }
        }

        const keepForCellData = (): boolean =>
          opts.cellData === true && irTextCharCount(page) >= CELL_DATA_KEEP_MIN_CHARS

        if (
          !page.scanned &&
          !page.degraded &&
          !page.ocrRecovered &&
          page.confidence !== undefined &&
          page.confidence < PAGE_CONFIDENCE_MIN &&
          !keepForCellData()
        ) {
          page.degraded = true
          page.degradedReason = 'low-confidence'
          page.blocks = []
          page.sections = undefined
          page.shapes = undefined
          page.render = renderPageByIndexPng(m, doc, i, opts.renderScale ?? 2) ?? undefined
        }

        if (!page.scanned && !page.degraded) {
          const visibleBody = extracted.chars.filter(
            (c) => !c.isGenerated && !c.invisible && c.text.trim() !== '',
          ).length
          if (
            extracted.textLost ||
            (visibleBody >= CONTENT_GUARD_MIN_CHARS && irTextCharCount(page) === 0)
          ) {
            page.degraded = true
            page.degradedReason = 'content-lost'
            page.blocks = []
            page.sections = undefined
            page.shapes = undefined
            page.render = renderPageByIndexPng(m, doc, i, opts.renderScale ?? 2) ?? undefined
          }
        }

        if (
          !page.scanned &&
          !page.degraded &&
          !page.ocrRecovered &&
          !extracted.ocrTextRecovered &&
          !keepForCellData()
        ) {
          const authoredCover = coverageRatio(
            authoredInkBoxes(extracted),
            page.widthPt,
            page.heightPt,
          )
          if (authoredCover >= GRAPHICS_GUARD_MIN_AUTHORED) {
            const emittedCover = coverageRatio(emittedInkBoxes(page), page.widthPt, page.heightPt)
            if (emittedCover < GRAPHICS_GUARD_EMIT_SHARE * authoredCover) {
              const underlay =
                opts.absoluteLayout && irTextCharCount(page) > 0
                  ? renderPageWithoutTextPng(m, doc, i, opts.renderScale ?? 2)
                  : null
              if (underlay) {
                keepTextOverUnderlay(page, underlay)
                graphicsUnderlay = true
              } else {
                page.degraded = true
                page.degradedReason = 'graphics-lost'
                page.blocks = []
                page.sections = undefined
                page.shapes = undefined
                page.render = renderPageByIndexPng(m, doc, i, opts.renderScale ?? 2) ?? undefined
              }
            }
          }
        }

        if (extracted.ocrTextRecovered) {
          warnings.push(
            extracted.ocrImageKept
              ? `page ${i + 1}: graphics-dominant searchable scan, exported as full-page image`
              : `page ${i + 1}: hidden OCR text layer recovered from scanned page image`,
          )
        }

        if (page.ocrRecovered) {
          warnings.push(
            `page ${i + 1}: scanned page, text recovered via local OCR (confidence ${(
              ocrConfidence ?? 0
            ).toFixed(2)})`,
          )
        } else if (page.scanned) {
          warnings.push(`page ${i + 1}: scanned page, exported as full-page image`)
        } else if (page.degraded) {
          const label =
            DEGRADED_LABEL[page.degradedReason ?? ''] ?? page.degradedReason ?? 'unknown'
          warnings.push(`page ${i + 1}: ${label}, exported as full-page image`)
        }
        if (graphicsUnderlay) {
          warnings.push(
            `page ${i + 1}: graphical content could not be recovered, painted as one image behind the text`,
          )
        }
        if ((page.scanned || page.degraded) && !page.render) {
          warnings.push(`page ${i + 1}: fallback render failed, page content dropped`)
        }
        if (extracted.rotatedDropped) {
          warnings.push(
            `page ${i + 1}: ${extracted.rotatedDropped} rotated char(s) dropped (not representable in cells)`,
          )
        }
        if (extracted.vectorRegions.length > 0) {
          warnings.push(
            `page ${i + 1}: ${extracted.vectorRegions.length} vector illustration region(s) rendered as image`,
          )
        }
        if (page.shapes && page.shapes.ignoredPaths > 0) {
          warnings.push(
            `page ${i + 1}: ${page.shapes.ignoredPaths} stray vector path(s) ignored (curves/diagonals outside illustration regions)`,
          )
        }
        if (page.ignoredVerticalDecor) {
          warnings.push(
            `page ${i + 1}: ${page.ignoredVerticalDecor} decorative line(s) ignored (vertical or over the per-page cap)`,
          )
        }
        for (const w of page.warnings ?? []) warnings.push(`page ${i + 1}: ${w}`)

        pageResults.push({
          page: i + 1,
          status: page.ocrRecovered
            ? 'ocr'
            : page.scanned
              ? 'scanned'
              : page.degraded
                ? 'degraded'
                : 'ok',
          ...(page.degraded && page.degradedReason ? { reason: page.degradedReason } : {}),
          ...(page.ocrRecovered && ocrConfidence !== undefined
            ? { confidence: ocrConfidence }
            : page.confidence !== undefined
              ? { confidence: page.confidence }
              : {}),
        })
        irPages.push(page)
        opts.onProgress?.(i + 1, total)
      }

      classifyPages(irPages, readDocMetadata(m, doc))

      if (!opts.cellData && !opts.absoluteLayout) stitchCrossPageParagraphs(irPages)
    },
    opts.password,
  )

  return { irPages, warnings, pageResults, furnitureHf }
}
