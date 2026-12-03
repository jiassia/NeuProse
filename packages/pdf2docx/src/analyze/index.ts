import type { ExtractedPage } from '../extract'
import type { Rect } from '../geometry'
import { intersectArea, median, overlapRatio, rectArea, rectUnionAll } from '../geometry'
import type {
  ImageBlock,
  IrPage,
  Line,
  PageBlock,
  PageColumn,
  PageSection,
  PdfChar,
  Stroke,
  TextBlock,
} from '../ir'
import { groupIntoBlocks, bodyContextOf } from './blocks'
import {
  analyzeChars,
  calibrateFontSizes,
  dedupeDoubleDrawnChars,
  normalizeCjkDashes,
  normalizeRegionalFontArtifacts,
} from './chars'
import { isFlowOnlyWarning, pageConfidence } from './confidence'
import { applyDecorBorders } from './decor'
import type { LayoutSection, SectionElement } from './columns'
import { detectSections, mergeTwinSections } from './columns'
import { classifyFloatImages, suppressTextShadowImages } from './floats'
import { detectFootnotes } from './footnotes'
import { extractEmptyFrames } from './frames'
import { detectFormTables } from './form'
import { clusterCombiningMarks, groupIntoLines } from './lines'
import { detectListBlocks, type ListSeq } from './lists'
import { mergeSideBySidePanels } from './panels'
import { encodeRgbaPng } from '../extract/png'
import { normalizeArabicForms } from './rtl'
import {
  extractBackgroundPanels,
  extractFullBleedTiles,
  extractPageBackground,
  extractTextBackdrops,
  hexLuminance,
  isNearWhite,
  normalizeShapes,
} from './shapes'
import { applySpacingChain } from './spacing'
import { detectStreamTables } from './stream'
import { applyTextShapeStyles } from './styling'
import { detectTables, solvePageGrids } from './table'
import {
  detectTocBlocks,
  detectTocRows,
  hasDotLeaderRun,
  LEADER_PAGE_MIN_LINES,
  LEADER_PAGE_MIN_SHARE,
} from './toc'
import { clusterUnitRows, splitIntoUnits, type LineUnit } from './units'
import { detectRuleSeparatedZones } from './zones'

export { analyzeChars, dedupeDoubleDrawnChars, normalizeRegionalFontArtifacts } from './chars'
export { clusterCombiningMarks, groupIntoLines, type RawLine } from './lines'
export {
  groupIntoWords,
  isLetterSpacedLine,
  spaceGapThreshold,
  medianCharGap,
  type Word,
  type WordOptions,
} from './words'
export { buildSpans, isBoldChar } from './spans'
export { groupIntoBlocks, bodyContextOf, type BodyContext } from './blocks'
export {
  extractBackgroundPanels,
  extractFullBleedTiles,
  extractPageBackground,
  extractTextBackdrops,
  hexLuminance,
  isNearWhite,
  normalizeShapes,
  rectOfSubpath,
} from './shapes'
export {
  detectTables,
  detectCellVAlign,
  detectCellHAlign,
  groupStrokes,
  solveGrid,
  layoutCells,
  trimGhostEdgeColumns,
  type TableGrid,
  type CellLayout,
  type DetectedTables,
} from './table'
export { firstStrongDir, lineHasRtl, normalizeArabicForms, reorderVisualToLogical } from './rtl'
export {
  splitIntoUnits,
  clusterUnitRows,
  columnGapThreshold,
  type LineUnit,
  type UnitRow,
} from './units'
export { detectStreamTables, type DetectedStreamTables } from './stream'
export {
  detectSections,
  type SectionElement,
  type LayoutColumn,
  type LayoutSection,
} from './columns'
export { applySpacingChain } from './spacing'
export { classifyFloatImages, suppressTextShadowImages, type ClassifiedImages } from './floats'
export { applyTextShapeStyles, type StyledChars } from './styling'
export { detectFormTables, detectCheckboxSquares, type DetectedFormTables } from './form'
export { detectFootnotes, type DetectedFootnotes } from './footnotes'
export { extractEmptyFrames, type EmptyFrame } from './frames'
export { detectFurniture, type FurniturePage, type FurnitureResult } from './furniture'
export { applyDecorBorders, type DecorResult } from './decor'
export { detectListBlocks, parseListMarker, type ListSeq } from './lists'
export { detectTocBlocks, detectTocRows } from './toc'
export { detectVectorRegions } from './vector'
export { pageConfidence, PAGE_CONFIDENCE_MIN, type ConfidenceSignals } from './confidence'
export {
  classifyPage,
  classifyPages,
  computeCanvasPrior,
  isNewsletterStrongPage,
  isSlideProducer,
  isSlideSizedPage,
  type CanvasDocPrior,
  type DocMeta,
  type PageLayoutClass,
} from './canvas'

function solidPanelImage(box: Rect, color: string, alpha = 255, z?: number): ImageBlock {
  const r = parseInt(color.slice(0, 2), 16)
  const g = parseInt(color.slice(2, 4), 16)
  const b = parseInt(color.slice(4, 6), 16)
  const rgba = new Uint8Array(2 * 2 * 4)
  for (let i = 0; i < rgba.length; i += 4) {
    rgba[i] = r
    rgba[i + 1] = g
    rgba[i + 2] = b
    rgba[i + 3] = alpha
  }
  return {
    kind: 'image',
    box,
    data: encodeRgbaPng(rgba, 2, 2),
    mime: 'image/png',
    pixelWidth: 2,
    pixelHeight: 2,
    float: { wrap: 'behind', xOffsetPt: box.x0 },
    ...(z !== undefined ? { z } : {}),
  }
}

export const FRAME_IMAGE_MAX_PX = 2048

export function frameImage(box: Rect, color: string, widthPt: number): ImageBlock {
  const scale = 2

  const spanX = Number.isFinite(box.x1 - box.x0) ? Math.max(0, box.x1 - box.x0) : 0
  const spanY = Number.isFinite(box.y1 - box.y0) ? Math.max(0, box.y1 - box.y0) : 0
  const shrink = Math.max(
    1,
    (spanX * scale) / FRAME_IMAGE_MAX_PX,
    (spanY * scale) / FRAME_IMAGE_MAX_PX,
  )
  const w = Math.max(2, Math.round((spanX * scale) / shrink))
  const h = Math.max(2, Math.round((spanY * scale) / shrink))
  const bw = Math.max(1, Math.round((Number.isFinite(widthPt) ? widthPt : 0) * scale))
  const r = parseInt(color.slice(0, 2), 16)
  const g = parseInt(color.slice(2, 4), 16)
  const b = parseInt(color.slice(4, 6), 16)
  const rgba = new Uint8Array(w * h * 4)
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const edge = x < bw || x >= w - bw || y < bw || y >= h - bw
      if (!edge) continue
      const o = (y * w + x) * 4
      rgba[o] = r
      rgba[o + 1] = g
      rgba[o + 2] = b
      rgba[o + 3] = 255
    }
  }
  return {
    kind: 'image',
    box,
    data: encodeRgbaPng(rgba, w, h),
    mime: 'image/png',
    pixelWidth: w,
    pixelHeight: h,
    float: { wrap: 'behind', xOffsetPt: box.x0 },
  }
}

const COL_SEP_MIN_SECTION_COVER = 0.6

const ABSOLUTE_STREAM_EVIDENCE_FREE_MAX = 0.7

const MICRO_IMAGE_MAX_PT = 2.5

function mergeBlocks(textBlocks: PageBlock[], floating: PageBlock[]): PageBlock[] {
  const merged: PageBlock[] = [...textBlocks]
  for (const block of floating) {

    const at = merged.findIndex((b) => b.box.y1 < block.box.y1)
    if (at === -1) merged.push(block)
    else merged.splice(at, 0, block)
  }
  return merged
}

function singleSectionOf(blocks: PageBlock[]): PageSection[] {
  if (blocks.length === 0) return []
  const firstText = blocks.find((b): b is TextBlock => b.kind === 'text')
  const box = rectUnionAll(blocks.map((b) => b.box))
  return [
    {
      box,
      columns: [{ box, blocks }],
      gutterWidthsPt: [],
      dir: firstText?.dir ?? 'ltr',
    },
  ]
}

const UNIT_RUN_MAX_GAP_EMS = 2.5

function unitRuns(rowUnits: readonly LineUnit[]): PdfChar[][] {
  const sorted = [...rowUnits].sort((a, b) => a.box.x0 - b.box.x0)
  const runs: PdfChar[][] = []
  let prev: LineUnit | undefined
  for (const unit of sorted) {
    const gap = prev ? unit.box.x0 - prev.box.x1 : 0
    const em = Math.max(prev?.fontSize ?? 0, unit.fontSize, 1)
    if (!prev || gap > UNIT_RUN_MAX_GAP_EMS * em) runs.push([...unit.chars])
    else runs[runs.length - 1]!.push(...unit.chars)
    prev = unit
  }
  return runs
}

const STACK_OVERLAP_MIN = 0.3

const STACK_MAX_GAP_LINES = 1.5

function stackLines(lines: readonly Line[]): Line[][] {
  const sorted = [...lines].sort((a, b) => b.baseline - a.baseline || a.box.x0 - b.box.x0)
  const stacks: { last: Line; lines: Line[] }[] = []
  for (const line of sorted) {
    const h = Math.max(1, line.box.y1 - line.box.y0)
    let best: { stack: (typeof stacks)[number]; overlap: number } | undefined
    for (const stack of stacks) {
      const prev = stack.last
      if (line.box.y1 > prev.box.y1 - 0.5) continue
      if (prev.box.y0 - line.box.y1 > STACK_MAX_GAP_LINES * h) continue
      const overlap = Math.min(line.box.x1, prev.box.x1) - Math.max(line.box.x0, prev.box.x0)
      const narrower = Math.min(line.box.x1 - line.box.x0, prev.box.x1 - prev.box.x0)
      if (overlap < STACK_OVERLAP_MIN * Math.max(1, narrower)) continue
      if (!best || overlap > best.overlap) best = { stack, overlap }
    }
    if (best) {
      best.stack.lines.push(line)
      best.stack.last = line
    } else stacks.push({ last: line, lines: [line] })
  }
  return stacks.map((s) => s.lines)
}

function assembleColumn(
  column: LayoutSection['columns'][number],
  singleColumn: boolean,
  pageWidthPt: number,
  listSeq: ListSeq,
  landscape: boolean,
  pageBodyLeftX0?: number,
  keepUnitGaps = false,
): PageColumn {

  const rows = clusterUnitRows(column.elements.filter((e) => e.unit).map((e) => e.unit!))
  const units = rows.flatMap((row) => row.units)

  const body = {
    bodyLeft: column.box.x0,
    bodyRight: singleColumn ? Math.max(column.box.x1, pageWidthPt - column.box.x0) : column.box.x1,
  }
  const blocksOf = (lines: Line[]): TextBlock[] =>
    detectTocBlocks(
      detectListBlocks(
        groupIntoBlocks(lines, body, { pinOpenLeadedBreaks: landscape }),
        listSeq,
        pageBodyLeftX0,
      ),
    )
  let textBlocks: TextBlock[]
  if (keepUnitGaps) {

    const runs = rows.flatMap((row) => unitRuns(row.units))
    textBlocks = stackLines(runs.flatMap((run) => analyzeChars(run))).flatMap(blocksOf)
  } else {
    textBlocks = blocksOf(analyzeChars(units.flatMap((u) => u.chars)))
  }
  const others = column.elements.filter((e) => e.block).map((e) => e.block!)
  return { box: column.box, blocks: mergeBlocks([...textBlocks], others) }
}

function placeFloat(sections: PageSection[], float: ImageBlock): void {
  const cy = (float.box.y0 + float.box.y1) / 2
  const target =
    sections.find((s) => cy <= s.box.y1 && cy >= s.box.y0) ?? sections[sections.length - 1]
  if (!target) return
  const cx = (float.box.x0 + float.box.x1) / 2
  const overlapW = (c: PageColumn): number =>
    Math.min(c.box.x1, float.box.x1) - Math.max(c.box.x0, float.box.x0)
  let column = target.columns.find((c) => cx >= c.box.x0 && cx <= c.box.x1)
  if (!column) {
    column = [...target.columns].sort((a, b) => overlapW(b) - overlapW(a))[0]!
  }
  const at = column.blocks.findIndex((b) => b.box.y1 < float.box.y1)
  if (at === -1) column.blocks.push(float)
  else column.blocks.splice(at, 0, float)
}

const flattenSections = (sections: PageSection[]): PageBlock[] =>
  sections.flatMap((s) => s.columns.flatMap((c) => c.blocks))

const CARD_MEMBER_COVER_MIN = 0.9

const CARD_PARTIAL_COVER_LO = 0.1

const CARD_FOREIGN_OVERLAP_MAX = 0.3

const CARD_MAX_FILL_LUMA = 0.75
const CARD_LIGHT_TEXT_LUMA = 0.85
const CARD_LIGHT_SHARE_MIN = 0.6

const CARD_MIN_MEMBER_LINES = 2

export interface CardCandidate {
  img: ImageBlock
  box: Rect
  color: string
  rounded: boolean
  z?: number
}

function memberLightShare(members: readonly TextBlock[]): number | undefined {
  let total = 0
  let light = 0
  for (const b of members)
    for (const line of b.lines)
      for (const span of line.spans) {
        const len = span.text.trim().length
        if (len === 0) continue
        total += len
        if (hexLuminance(span.color) >= CARD_LIGHT_TEXT_LUMA) light += len
      }
  return total > 0 ? light / total : undefined
}

export function detectCardRegions(page: IrPage, candidates: readonly CardCandidate[]): void {

  const flow = page.blocks.filter((b) => !(b.kind === 'image' && b.float !== undefined))

  const multiColBoxes = (page.sections ?? []).filter((s) => s.columns.length > 1).map((s) => s.box)
  for (const cand of [...candidates].sort((a, b) => rectArea(a.box) - rectArea(b.box))) {
    if (multiColBoxes.some((b) => overlapRatio(cand.box, b) >= 0.3)) continue
    const members: TextBlock[] = []
    let poisoned = false
    for (const b of flow) {
      const ratio = overlapRatio(b.box, cand.box)
      if (b.kind === 'text') {
        if (b.cardId === undefined && ratio >= CARD_MEMBER_COVER_MIN) {

          if (
            b.border !== undefined ||
            b.tocEntry !== undefined ||
            b.lines.some((l) => l.spans.some((sp) => sp.noteRef !== undefined))
          ) {
            poisoned = true
          }
          members.push(b)
        } else if (ratio > CARD_PARTIAL_COVER_LO) {
          poisoned = true
        }
      } else if (ratio >= CARD_FOREIGN_OVERLAP_MAX) {
        poisoned = true
      }
    }
    if (poisoned || members.length === 0) continue
    if (members.reduce((n, m) => n + m.lines.length, 0) < CARD_MIN_MEMBER_LINES) continue

    const idx = members.map((m) => flow.indexOf(m)).sort((a, b) => a - b)
    if (idx[0]! < 0 || idx[idx.length - 1]! - idx[0]! !== idx.length - 1) continue
    if (hexLuminance(cand.color) > CARD_MAX_FILL_LUMA) continue
    const lightShare = memberLightShare(members)
    if (lightShare === undefined || lightShare < CARD_LIGHT_SHARE_MIN) continue
    const cards = (page.cards ??= [])
    const cardId = cards.length
    cards.push({
      box: cand.box,
      color: cand.color,
      ...(cand.rounded ? { rounded: true } : {}),
      ...(cand.z !== undefined ? { z: cand.z } : {}),
    })
    cand.img.cardId = cardId
    for (const m of members) m.cardId = cardId
  }
}

export interface AnalyzeOptions {

  absoluteLayout?: boolean

  listSeq?: ListSeq
}

export function analyzePage(extracted: ExtractedPage, opts: AnalyzeOptions = {}): IrPage {
  const base: IrPage = {
    index: extracted.index,
    widthPt: extracted.widthPt,
    heightPt: extracted.heightPt,
    rotation: extracted.rotation,
    blocks: [],
    degraded: extracted.degraded,
    scanned: extracted.scanned,
    hasStructTree: extracted.hasStructTree,
    degradedReason: extracted.degradedReason,
    render: extracted.render,
  }

  if (extracted.scanned || extracted.degraded) return base

  dedupeDoubleDrawnChars(extracted.chars)

  calibrateFontSizes(extracted.chars)

  normalizeRegionalFontArtifacts(extracted.chars)
  normalizeCjkDashes(extracted.chars)

  const shapes = normalizeShapes(extracted.paths, {
    roundedRectEdges: extracted.cellData === true,
  })
  base.shapes = shapes

  const bg = extractPageBackground(
    shapes.fills,
    extracted.widthPt,
    extracted.heightPt,
    extracted.contentBox,
  )
  if (bg !== undefined && !isNearWhite(bg)) base.bgColor = bg

  const tiles = extractFullBleedTiles(
    shapes,
    extracted.chars.length,
    extracted.widthPt,
    extracted.heightPt,
  )
  if (tiles.length > 0) {
    base.bgPanels = [
      ...(base.bgPanels ?? []),
      ...tiles.map((t) => solidPanelImage(t.box, t.color, t.alpha, t.z)),
    ]
  }

  const panels = extractBackgroundPanels(
    shapes.fills,
    extracted.chars.map((c) => c.box),
    extracted.widthPt,
    extracted.heightPt,
    extracted.contentBox,
  )
  if (panels.length > 0) {
    base.bgPanels = panels.map((p) => solidPanelImage(p.box, p.color, p.alpha, p.z))
  }

  if (extracted.bgRender) base.bgRender = extracted.bgRender

  if (extracted.decorImages?.length) {
    base.decorImages = extracted.decorImages.map((img) => ({
      kind: 'image' as const,
      box: img.box,
      data: img.data,
      mime: img.mime,
      pixelWidth: img.pixelWidth,
      pixelHeight: img.pixelHeight,
      float: { wrap: 'behind' as const, xOffsetPt: img.box.x0 },
      ...(img.z !== undefined ? { z: img.z } : {}),
    }))
  }

  const noted = detectFootnotes(
    extracted.chars,
    shapes,
    extracted.index,
    extracted.widthPt,
    extracted.heightPt,
  )
  if (noted.footnotes.length > 0) base.footnotes = noted.footnotes

  const gridBoxes: Rect[] = solvePageGrids(shapes).map((g) => g.box)

  const backdrops = extractTextBackdrops(
    shapes.fills,
    noted.bodyChars,
    gridBoxes,
    extracted.widthPt,
    extracted.heightPt,
    shapes.curvedFills ?? [],

    base.bgRender !== undefined || base.bgColor !== undefined || (base.bgPanels?.length ?? 0) > 0,
  )
  const cardCandidates: CardCandidate[] = []
  if (backdrops.length > 0) {
    const curved = new Set(shapes.curvedFills ?? [])
    const imgs = backdrops.map((p) => solidPanelImage(p.box, p.color, p.alpha, p.z))

    imgs.forEach((img, i) => {
      const p = backdrops[i]!
      if (p.alpha === undefined) {
        cardCandidates.push({
          img,
          box: p.box,
          color: p.color,
          rounded: curved.has(p),
          ...(p.z !== undefined ? { z: p.z } : {}),
        })
      }
    })
    base.bgPanels = [...(base.bgPanels ?? []), ...imgs]

    if (shapes.curvedFills) {
      const consumed = new Set(backdrops)
      shapes.curvedFills = shapes.curvedFills.filter((f) => !consumed.has(f))
    }
  }

  const frames = extractEmptyFrames(shapes.strokes, noted.bodyChars, gridBoxes)
  if (frames.length > 0) {
    base.bgPanels = [
      ...(base.bgPanels ?? []),
      ...frames.map((f) => frameImage(f.box, f.color, f.widthPt)),
    ]
  }

  const styled = applyTextShapeStyles(
    noted.bodyChars,
    shapes,
    gridBoxes,
    extracted.widthPt * extracted.heightPt,
  )
  const { tables: latticeTables, remainingChars } = detectTables(
    shapes,
    styled.chars,
    extracted.heightPt,
    extracted.widthPt,
  )

  const prepped = clusterCombiningMarks(normalizeArabicForms(remainingChars))
  const rawLines = groupIntoLines(prepped)
  const units = splitIntoUnits(rawLines)

  const latticeBoxes = latticeTables.map((t) => t.box)
  const { tables: formTables, remainingUnits: unitsAfterForms } = detectFormTables(
    units,
    shapes,
    latticeBoxes,
  )

  const { blocks: tocRowBlocks, remainingUnits: unitsAfterToc } = detectTocRows(unitsAfterForms)

  const {
    tables: zoneTables,
    remainingUnits: unitsAfterZones,
    consumedStrokes: zoneStrokes,
  } = detectRuleSeparatedZones(
    unitsAfterToc,
    shapes,
    [...latticeBoxes, ...formTables.map((t) => t.box)],
    { pageWidthPt: extracted.widthPt, pageHeightPt: extracted.heightPt },
  )
  const stream = detectStreamTables(
    unitsAfterZones,
    shapes,
    [...latticeBoxes, ...formTables.map((t) => t.box), ...zoneTables.map((t) => t.box)],

    {
      slideRegions: extracted.widthPt > extracted.heightPt,
      relaxKeyValue: extracted.cellData === true,
    },
  )
  let streamTables = stream.tables
  let remainingUnits = stream.remainingUnits

  if (opts.absoluteLayout) {
    const weak = streamTables.filter(
      (t) => (t.confidence ?? 1) <= ABSOLUTE_STREAM_EVIDENCE_FREE_MAX,
    )
    if (weak.length > 0) {
      const kept = new Set(remainingUnits)
      const inWeak = (u: LineUnit): boolean => {
        const cx = (u.box.x0 + u.box.x1) / 2
        const cy = (u.box.y0 + u.box.y1) / 2
        return weak.some(
          (t) => cx >= t.box.x0 && cx <= t.box.x1 && cy >= t.box.y0 && cy <= t.box.y1,
        )
      }
      streamTables = streamTables.filter((t) => !weak.includes(t))
      remainingUnits = unitsAfterZones.filter((u) => kept.has(u) || inWeak(u))
    }
  }

  const imageBlocks: ImageBlock[] = extracted.images
    .filter(
      (img) =>
        img.box.x1 - img.box.x0 >= MICRO_IMAGE_MAX_PT ||
        img.box.y1 - img.box.y0 >= MICRO_IMAGE_MAX_PT,
    )
    .map((img) => ({
      kind: 'image' as const,
      box: img.box,
      data: img.data,
      mime: img.mime,
      pixelWidth: img.pixelWidth,
      pixelHeight: img.pixelHeight,
      ...(img.z !== undefined ? { z: img.z } : {}),
      ...(img.synthetic ? { synthetic: true as const } : {}),
    }))
  const { floats, inline } = classifyFloatImages(
    suppressTextShadowImages(imageBlocks, remainingUnits),
    remainingUnits,
    extracted.widthPt * extracted.heightPt,
    { x0: 0, y0: 0, x1: extracted.widthPt, y1: extracted.heightPt },
  )

  if (extracted.widthPt > extracted.heightPt) {
    for (const img of inline) {
      img.float = { wrap: 'behind', xOffsetPt: img.box.x0 }
      floats.push(img)
    }
    inline.length = 0
  }

  const { tables: panelTables, notes: panelNotes } = mergeSideBySidePanels(latticeTables)
  const tables = [...panelTables, ...formTables, ...zoneTables, ...streamTables]

  const CELL_OVERLAY_MIN_SHARE = 0.35
  const isCellTextOverlay = (img: ImageBlock): boolean => {
    const cx = (img.box.x0 + img.box.x1) / 2
    const cy = (img.box.y0 + img.box.y1) / 2
    const imgArea = Math.max(1, rectArea(img.box))
    for (const t of tables) {
      if (t.confidence !== undefined) continue
      if (cx < t.box.x0 || cx > t.box.x1 || cy < t.box.y0 || cy > t.box.y1) continue
      for (const row of t.rows) {
        for (const cell of row) {
          if (cell.vMerge === 'continue') continue
          const b = cell.box
          if (cx < b.x0 || cx > b.x1 || cy < b.y0 || cy > b.y1) continue
          let overlap = 0
          for (const block of cell.blocks) {
            for (const line of block.lines) {
              overlap += intersectArea(img.box, line.box)
            }
          }
          return overlap >= CELL_OVERLAY_MIN_SHARE * imgArea
        }
      }
    }
    return false
  }
  for (const list of [floats, inline]) {
    const keep = list.filter((img) => !isCellTextOverlay(img))
    if (keep.length !== list.length) list.splice(0, list.length, ...keep)
  }

  const insideLattice = (img: ImageBlock): boolean => {
    const cx = (img.box.x0 + img.box.x1) / 2
    const cy = (img.box.y0 + img.box.y1) / 2
    return tables.some(
      (t) =>
        t.confidence === undefined &&
        cx >= t.box.x0 &&
        cx <= t.box.x1 &&
        cy >= t.box.y0 &&
        cy <= t.box.y1,
    )
  }
  for (const img of [...inline]) {
    if (!insideLattice(img)) continue
    img.float = { wrap: 'behind', xOffsetPt: img.box.x0 }
    floats.push(img)
    inline.splice(inline.indexOf(img), 1)
  }

  const elements: SectionElement[] = [
    ...remainingUnits.map((u) => ({ box: u.box, unit: u })),
    ...tables.map((t) => ({ box: t.box, block: t })),
    ...tocRowBlocks.map((b) => ({ box: b.box, block: b })),
    ...inline.map((img) => ({ box: img.box, block: img })),
  ]

  const leaderLineCount = rawLines.filter((l) => hasDotLeaderRun(l.chars)).length
  const leaderIndexPage =
    extracted.widthPt < extracted.heightPt &&
    leaderLineCount >= LEADER_PAGE_MIN_LINES &&
    leaderLineCount >= LEADER_PAGE_MIN_SHARE * Math.max(1, rawLines.length)
  let layout: LayoutSection[]
  if (leaderIndexPage && elements.length > 0) {
    const pageBox = rectUnionAll(elements.map((e) => e.box))
    layout = [
      {
        box: pageBox,
        columns: [{ box: pageBox, elements: [...elements] }],
        gutters: [],
        dir: 'ltr',
      },
    ]
  } else {
    layout = detectSections(elements, extracted.heightPt, extracted.widthPt)

    if (extracted.widthPt < extracted.heightPt) layout = mergeTwinSections(layout)
  }

  const plainPage =
    !opts.absoluteLayout &&
    layout.every((s) => s.columns.length === 1) &&
    streamTables.length === 0 &&
    zoneTables.length === 0 &&
    formTables.length === 0 &&
    tocRowBlocks.length === 0 &&
    floats.length === 0

  const listSeq: ListSeq = opts.listSeq ?? { next: 0 }
  const carriedRun = listSeq.lastOrdered

  const sepStrokes = new Set<Stroke>()
  let sections: PageSection[]
  if (plainPage) {

    const lines = analyzeChars(remainingChars).sort(
      (a, b) => b.baseline - a.baseline || a.box.x0 - b.box.x0,
    )
    let body: ReturnType<typeof bodyContextOf> | undefined
    if (lines.length > 0) {
      const content = bodyContextOf(lines)

      body = {
        bodyLeft: content.bodyLeft,
        bodyRight: Math.max(content.bodyRight, extracted.widthPt - content.bodyLeft),
      }
    }
    const textBlocks: TextBlock[] = detectTocBlocks(
      detectListBlocks(
        groupIntoBlocks(lines, body, {
          pinOpenLeadedBreaks: extracted.widthPt > extracted.heightPt,
        }),
        listSeq,
      ),
    )
    sections = singleSectionOf(mergeBlocks([...textBlocks], [...inline, ...tables]))
  } else {

    const singleColumnX0s = layout
      .filter((ls) => ls.columns.length === 1)
      .map((ls) => ls.columns[0]!.box.x0)
    const pageBodyLeftX0 = singleColumnX0s.length > 0 ? median(singleColumnX0s) : undefined
    sections = layout.map((ls) => {
      const orderedColumns = ls.dir === 'rtl' ? [...ls.columns].reverse() : ls.columns
      return {
        box: ls.box,
        columns: orderedColumns.map((c) =>
          assembleColumn(
            c,
            ls.columns.length === 1,
            extracted.widthPt,
            listSeq,
            extracted.widthPt > extracted.heightPt,
            ls.columns.length > 1 ? c.box.x0 : (pageBodyLeftX0 ?? c.box.x0),
            opts.absoluteLayout === true,
          ),
        ),
        gutterWidthsPt: ls.gutters.map((g) => g.hi - g.lo),
        dir: ls.dir,
      }
    })
    if (sections.length === 0 && floats.length > 0) {

      sections = singleSectionOf([...floats])
    } else {
      for (const float of floats) placeFloat(sections, float)
    }
  }
  if (sections.length === 0 && (base.bgPanels?.length ?? 0) > 0) {

    const pageBox: Rect = { x0: 0, y0: 0, x1: extracted.widthPt, y1: extracted.heightPt }
    sections = [
      { box: pageBox, columns: [{ box: pageBox, blocks: [] }], gutterWidthsPt: [], dir: 'ltr' },
    ]
  }
  {

    for (const [i, ls] of layout.entries()) {
      const section = sections[i]
      if (!section || ls.gutters.length === 0) continue
      const sectionH = ls.box.y1 - ls.box.y0
      for (const stroke of shapes.strokes) {
        if (stroke.orientation !== 'v' || sepStrokes.has(stroke)) continue
        const x = (stroke.box.x0 + stroke.box.x1) / 2
        if (!ls.gutters.some((g) => x >= g.lo && x <= g.hi)) continue
        const overlap = Math.min(stroke.box.y1, ls.box.y1) - Math.max(stroke.box.y0, ls.box.y0)
        if (overlap < COL_SEP_MIN_SECTION_COVER * sectionH) continue
        section.colSep = true
        sepStrokes.add(stroke)
      }
    }
  }

  const decor = applyDecorBorders(
    sections,
    shapes.strokes,
    [...gridBoxes, ...tables.map((t) => t.box)],
    sepStrokes.size > 0 || zoneStrokes.size > 0
      ? new Set([...styled.consumedStrokes, ...sepStrokes, ...zoneStrokes])
      : styled.consumedStrokes,
  )
  if (decor.ignoredVertical + decor.droppedBars > 0) {
    base.ignoredVerticalDecor = decor.ignoredVertical + decor.droppedBars
  }

  const warnings = [...styled.warnings, ...panelNotes, ...applySpacingChain(sections)]
  if (warnings.length > 0) base.warnings = warnings
  base.sections = sections
  base.blocks = flattenSections(sections)

  if (listSeq.lastOrdered === carriedRun) listSeq.lastOrdered = undefined

  if (extracted.widthPt < extracted.heightPt && cardCandidates.length > 0) {
    detectCardRegions(base, cardCandidates)
  }
  base.confidence = pageConfidence({
    badUnicodeRatio: extracted.badUnicodeRatio,
    streamTableConfidences: [...formTables, ...zoneTables, ...streamTables]
      .map((t) => t.confidence)
      .filter((c): c is number => c !== undefined),
    warningCount: opts.absoluteLayout
      ? warnings.filter((w) => !isFlowOnlyWarning(w)).length
      : warnings.length,
  })
  return base
}
