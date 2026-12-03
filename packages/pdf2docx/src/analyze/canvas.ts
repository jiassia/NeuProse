import type { IrPage, PageBlock, TextBlock } from '../ir'
import { rectHeight, rectWidth } from '../geometry'

export interface DocMeta {
  producer?: string
  creator?: string
}

export interface CanvasDocPrior {
  slideProducer: boolean

  slideSizeShare: number

  medianPageChars: number

  continuityShare: number

  pointsNeeded: number
}

const SLIDE_PRODUCER_RE =
  /powerpoint|keynote|google slides|impress|wps\s*演示|wps\s+presentation|beamer/i

export function isSlideProducer(meta: DocMeta): boolean {
  return SLIDE_PRODUCER_RE.test(`${meta.producer ?? ''} ${meta.creator ?? ''}`)
}

const TEX_PRODUCER_RE = /pdftex|xetex|luatex|luahbtex|dvips|dvipdfm|latex|miktex|tex\s?live/i

export function isTexProducer(meta: DocMeta): boolean {
  return TEX_PRODUCER_RE.test(`${meta.producer ?? ''} ${meta.creator ?? ''}`)
}

const MM_TO_PT = 72 / 25.4

const BEAMER_PAGE_SIZES_MM: ReadonlyArray<readonly [number, number]> = [
  [128, 96],
  [160, 90],
  [160, 100],
  [140, 90],
  [125, 100],
  [135, 90],
]
const BEAMER_SIZE_TOL_PT = 1

export function isBeamerPageSize(widthPt: number, heightPt: number): boolean {
  return BEAMER_PAGE_SIZES_MM.some(
    ([w, h]) =>
      Math.abs(widthPt - w * MM_TO_PT) <= BEAMER_SIZE_TOL_PT &&
      Math.abs(heightPt - h * MM_TO_PT) <= BEAMER_SIZE_TOL_PT,
  )
}

const SLIDE_ASPECTS = [16 / 9, 4 / 3]
const SLIDE_ASPECT_TOL = 0.02

const SLIDE_MIN_WIDTH_PT = 576

export function isSlideSizedPage(widthPt: number, heightPt: number): boolean {
  if (widthPt <= heightPt || widthPt < SLIDE_MIN_WIDTH_PT) return false
  return isSlideAspect(widthPt, heightPt)
}

export function isSlideAspect(widthPt: number, heightPt: number): boolean {
  if (widthPt <= heightPt) return false
  const aspect = widthPt / heightPt
  return SLIDE_ASPECTS.some((a) => Math.abs(aspect - a) / a <= SLIDE_ASPECT_TOL)
}

function pageCharCount(page: IrPage): number {
  let n = 0
  const countText = (b: TextBlock) => {
    for (const line of b.lines) for (const s of line.spans) n += s.text.replace(/\s/g, '').length
  }
  for (const b of page.blocks) {
    if (b.kind === 'text') countText(b)
    else if (b.kind === 'table') {
      for (const row of b.rows) for (const cell of row) cell.blocks.forEach(countText)
    }
  }
  return n
}

function weightedMedianFontPt(page: IrPage): number {
  const buckets: Array<{ size: number; chars: number }> = []
  for (const b of page.blocks) {
    if (b.kind !== 'text') continue
    for (const line of b.lines) {
      for (const s of line.spans) {
        const chars = s.text.replace(/\s/g, '').length
        if (chars > 0) buckets.push({ size: s.fontSize, chars })
      }
    }
  }
  if (buckets.length === 0) return 0
  buckets.sort((a, b) => a.size - b.size)
  const half = buckets.reduce((t, b) => t + b.chars, 0) / 2
  let acc = 0
  for (const b of buckets) {
    acc += b.chars
    if (acc >= half) return b.size
  }
  return buckets[buckets.length - 1]!.size
}

const isBehindFloat = (b: PageBlock): boolean => b.kind === 'image' && b.float !== undefined

function backgroundCoverShare(page: IrPage): number {
  if (page.bgRender) return 1
  const boxes = [
    ...(page.bgPanels ?? []).map((p) => p.box),
    ...page.blocks.filter(isBehindFloat).map((b) => b.box),
  ]
  if (boxes.length === 0) return 0
  const N = 24
  let covered = 0
  for (let gy = 0; gy < N; gy++) {
    for (let gx = 0; gx < N; gx++) {
      const x = ((gx + 0.5) / N) * page.widthPt
      const y = ((gy + 0.5) / N) * page.heightPt
      if (boxes.some((b) => x >= b.x0 && x <= b.x1 && y >= b.y0 && y <= b.y1)) covered++
    }
  }
  return covered / (N * N)
}

const overlapArea = (a: TextBlock['box'], b: TextBlock['box']): number =>
  Math.max(0, Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0)) *
  Math.max(0, Math.min(a.y1, b.y1) - Math.max(a.y0, b.y0))

const VETO_MAX_CHARS = 1000
const VETO_MAX_TEXT_LINES = 40

const SPARSE_MAX_CHARS = 600
const DISPLAY_MEDIAN_FONT_PT = 13.5
const DISPLAY_MAX_FONT_PT = 26
const BG_COVER_MIN_SHARE = 0.3
const ISLANDS_MIN_BLOCKS = 3
const ISLANDS_MAX_INK_SHARE = 0.35
const OVERLAP_MIN_SHARE = 0.3

function canvasPoints(page: IrPage): number {
  const textBlocks = page.blocks.filter((b): b is TextBlock => b.kind === 'text')
  const chars = pageCharCount(page)
  let points = 0
  if (chars <= SPARSE_MAX_CHARS) points++
  const median = weightedMedianFontPt(page)
  const maxFont = Math.max(
    0,
    ...textBlocks.flatMap((b) => b.lines.flatMap((l) => l.spans.map((s) => s.fontSize))),
  )
  if (median >= DISPLAY_MEDIAN_FONT_PT || maxFont >= DISPLAY_MAX_FONT_PT) points++
  if (page.bgColor !== undefined || backgroundCoverShare(page) >= BG_COVER_MIN_SHARE) {
    points++
  }
  const pageArea = page.widthPt * page.heightPt
  const inkShare =
    textBlocks.reduce((t, b) => t + rectWidth(b.box) * rectHeight(b.box), 0) / pageArea
  if (textBlocks.length >= ISLANDS_MIN_BLOCKS && inkShare <= ISLANDS_MAX_INK_SHARE) points++
  const overlays = page.blocks.filter(isBehindFloat).map((b) => b.box)
  const overlapsArt = textBlocks.some((b) => {
    const own = rectWidth(b.box) * rectHeight(b.box)
    return own > 0 && overlays.some((o) => overlapArea(b.box, o) >= OVERLAP_MIN_SHARE * own)
  })
  if (overlapsArt || (page.warnings ?? []).some((w) => w.startsWith('overlapping blocks'))) {
    points++
  }
  return points
}

const CONTINUITY_MIN_LINE_FILL = 0.8
const CONTINUITY_MAX_FONT_PT = 14.5
const TERMINAL_PUNCT_RE = /[.。．!！?？…;；:：]["'"』」)】〕]?\s*$/

function jointContinues(prev: IrPage, next: IrPage): boolean {
  const lastText = [...prev.blocks].reverse().find((b): b is TextBlock => b.kind === 'text')
  const firstText = next.blocks.find((b): b is TextBlock => b.kind === 'text')
  if (!lastText || !firstText) return false
  if (lastText.lines.length < 2) return false
  const lastLine = lastText.lines[lastText.lines.length - 1]!
  const lastSpan = lastLine.spans[lastLine.spans.length - 1]
  if (!lastSpan || lastSpan.fontSize > CONTINUITY_MAX_FONT_PT) return false
  if (TERMINAL_PUNCT_RE.test(lastSpan.text)) return false
  const fill = rectWidth(lastLine.box) / Math.max(1, rectWidth(lastText.box))
  if (fill < CONTINUITY_MIN_LINE_FILL) return false
  const nextSpan = firstText.lines[0]?.spans[0]
  if (!nextSpan) return false

  return Math.abs(nextSpan.fontSize - lastSpan.fontSize) <= 2
}

const POINTS_STRONG = 2
const POINTS_WEAK = 3
const POINTS_NONE = 4

const WEAK_PRIOR_SIZE_SHARE = 0.9
const WEAK_PRIOR_MAX_MEDIAN_CHARS = 700
const WEAK_PRIOR_MAX_CONTINUITY = 0.25

const STRONG_PRIOR_MAX_CONTINUITY = 0.3

export function computeCanvasPrior(pages: IrPage[], meta: DocMeta): CanvasDocPrior {
  const flowPages = pages.filter((p) => !p.scanned && !p.degraded)
  const slideSized = flowPages.filter((p) => isSlideSizedPage(p.widthPt, p.heightPt))
  const slideSizeShare = flowPages.length > 0 ? slideSized.length / flowPages.length : 0
  const counts = flowPages.map(pageCharCount).sort((a, b) => a - b)
  const medianPageChars = counts.length > 0 ? counts[Math.floor(counts.length / 2)]! : 0
  let joints = 0
  let continuing = 0
  for (let i = 0; i + 1 < pages.length; i++) {
    const prev = pages[i]!
    const next = pages[i + 1]!
    if (prev.scanned || prev.degraded || next.scanned || next.degraded) continue
    joints++
    if (jointContinues(prev, next)) continuing++
  }
  const continuityShare = joints > 0 ? continuing / joints : 0

  const slideProducer =
    isSlideProducer(meta) ||
    (isTexProducer(meta) &&
      flowPages.length > 0 &&
      flowPages.every((p) => isBeamerPageSize(p.widthPt, p.heightPt)))

  let pointsNeeded = POINTS_NONE
  if (slideProducer) {
    pointsNeeded = continuityShare > STRONG_PRIOR_MAX_CONTINUITY ? POINTS_WEAK : POINTS_STRONG
  } else if (
    slideSizeShare >= WEAK_PRIOR_SIZE_SHARE &&
    medianPageChars <= WEAK_PRIOR_MAX_MEDIAN_CHARS &&
    continuityShare <= WEAK_PRIOR_MAX_CONTINUITY
  ) {
    pointsNeeded = POINTS_WEAK
  }
  return { slideProducer, slideSizeShare, medianPageChars, continuityShare, pointsNeeded }
}

export type PageLayoutClass = 'flow' | 'canvas' | 'scan'

export function classifyPage(page: IrPage, prior: CanvasDocPrior): PageLayoutClass {
  if (page.scanned || page.degraded) return 'scan'

  if (
    !isSlideSizedPage(page.widthPt, page.heightPt) &&
    !(
      prior.slideProducer &&
      (isSlideAspect(page.widthPt, page.heightPt) || isBeamerPageSize(page.widthPt, page.heightPt))
    )
  )
    return 'flow'
  if (pageCharCount(page) > VETO_MAX_CHARS) return 'flow'
  const textLines = page.blocks.reduce((t, b) => t + (b.kind === 'text' ? b.lines.length : 0), 0)
  if (textLines > VETO_MAX_TEXT_LINES) return 'flow'
  return canvasPoints(page) >= prior.pointsNeeded ? 'canvas' : 'flow'
}

const NEWSLETTER_CROSS_RATIO = 0.4
const NEWSLETTER_MIN_SECTIONS = 2

const NEWSLETTER_MIN_COLUMNS = 4

const NEWSLETTER_MIN_CHARS = 100

const NEWSLETTER_MAX_CHARS = 4000
const NEWSLETTER_MAX_TEXT_LINES = 80

const NEWSLETTER_MIN_STRONG_SHARE = 0.2

function crossSectionBacktrackPt(page: IrPage): number {
  let worst = 0
  let prevBottom: number | null = null
  for (const s of page.sections ?? []) {
    const flow = s.columns[0]?.blocks.filter((b) => !isBehindFloat(b)) ?? []
    const first = flow[0]
    if (prevBottom !== null && first !== undefined) {
      worst = Math.max(worst, first.box.y1 - prevBottom)
    }
    prevBottom = s.box.y0
  }
  return worst
}

function newsletterPageShape(page: IrPage): boolean {
  if (page.scanned || page.degraded) return false
  if (isSlideSizedPage(page.widthPt, page.heightPt)) return false
  const secs = page.sections ?? []
  if (secs.length < NEWSLETTER_MIN_SECTIONS) return false
  if (secs.reduce((n, s) => n + s.columns.length, 0) < NEWSLETTER_MIN_COLUMNS) return false
  if (!page.blocks.some((b) => b.kind === 'table')) return false
  const chars = pageCharCount(page)
  if (chars < NEWSLETTER_MIN_CHARS || chars > NEWSLETTER_MAX_CHARS) return false
  const textLines = page.blocks.reduce((t, b) => t + (b.kind === 'text' ? b.lines.length : 0), 0)
  return textLines <= NEWSLETTER_MAX_TEXT_LINES
}

export function isNewsletterStrongPage(page: IrPage): boolean {
  if (!newsletterPageShape(page)) return false
  if (!(page.sections ?? []).some((s) => s.columns.length >= 2)) return false
  return crossSectionBacktrackPt(page) >= NEWSLETTER_CROSS_RATIO * page.heightPt
}

export function classifyPages(pages: IrPage[], meta: DocMeta): CanvasDocPrior {
  const prior = computeCanvasPrior(pages, meta)
  for (const page of pages) {
    if (classifyPage(page, prior) === 'canvas') page.canvas = true
  }

  const live = pages.filter((p) => !p.scanned && !p.degraded)
  const strong = live.filter(isNewsletterStrongPage)
  if (strong.length > 0 && strong.length >= NEWSLETTER_MIN_STRONG_SHARE * live.length) {
    for (const page of live) {
      if (page.canvas !== true && newsletterPageShape(page)) page.canvas = true
    }
  }

  for (const page of pages) {
    if (page.canvas !== true || page.footnotes === undefined) continue
    const markerOf = new Map(page.footnotes.map((f) => [f.id, f.marker]))
    for (const f of page.footnotes) {
      const span = f.blocks[0]?.lines[0]?.spans[0]
      if (f.marker !== undefined && span !== undefined) span.text = `${f.marker} ${span.text}`
      page.blocks.push(...f.blocks)
    }
    const textBlocks: TextBlock[] = []
    for (const b of page.blocks) {
      if (b.kind === 'text') textBlocks.push(b)
      else if (b.kind === 'table')
        for (const row of b.rows) for (const cell of row) textBlocks.push(...cell.blocks)
    }
    for (const b of textBlocks) {
      for (const line of b.lines)
        for (const span of line.spans) {
          if (span.noteRef === undefined) continue
          const marker = markerOf.get(span.noteRef)
          if (span.text === '' && marker !== undefined) span.text = marker
          delete span.noteRef
        }
    }
    delete page.footnotes
  }
  return prior
}
