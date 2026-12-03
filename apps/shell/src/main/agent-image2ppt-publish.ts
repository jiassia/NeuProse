import { createHash, randomUUID } from 'node:crypto'
import { linkSync, readFileSync, rmSync } from 'node:fs'
import { open, readFile } from 'node:fs/promises'
import { basename, dirname, extname, isAbsolute, join, resolve } from 'node:path'
import {
  commitSaved,
  editChartElement,
  editTableCellText,
  getSlideNotes,
  markChartEditable,
  openPptx,
  PackageArchive,
  savePptx,
  type ChartElement,
  type Fill,
  type OpenedPptx,
  type PictureElement,
  type SlideElement,
  type TableElement,
  type TextElement,
} from '@neuprose/pptx-engine'
import {
  ledgerHash,
  sourceTableHash,
  type SceneDataset,
  type SceneRequirement,
  type TrustedLedger,
} from '@neuprose/pipelines/slides'
import { buildRenderSlide, type RenderNode } from '@neuprose/pptx-render'
import { chartWorkbookParts, colLetter } from '../../../../packages/pptx-engine/src/chart-workbook'
import { reserveNativeDocumentSave } from '../../../../packages/electron-utils/src/agent-native-save-main'
import { slidesAuthorityRevision } from '../../../slides/src/main/agent-workspace'
import { recordSlidesNativeDiskBaseline } from '../../../slides/src/main/native-save-baseline'
import {
  markMetaDirty,
  getFontMetrics,
  pushHistory,
  scheduleDeckBroadcast,
  type Session,
} from '../../../slides/src/main/session-state'
import { syncAttachedPaths } from '../../../slides/src/main/slides-main'
import { rectIntersection } from './agent-image2ppt-workflow'

export type Image2PptPublishStage =
  'prepare' | 'before-file-commit' | 'after-file-commit' | 'after-session-commit'

export interface TrustedImage2PptPlan {
  orderedSlideIds: readonly string[]
  ledger: TrustedLedger
  ledgerSha256: string

  assets?: readonly { id: string; sha256: string; preserveOriginal: boolean }[]
}

export interface TrustedImage2PptPublishInput {

  bytes: Uint8Array
  sha256: string
  expectedRevision: string
  target: Session

  destination: { defaultDirectory: string; newPath: string }
  expectedPageCount: number
  expectedNotes: readonly string[]

  sourceImageSha256s: readonly string[]

  plan: TrustedImage2PptPlan
  signal: AbortSignal

  assertCurrent(stage: Image2PptPublishStage): void
}

export interface Image2PptPublishReceipt {
  state: 'saved'
  filePath: string
  fileSha256: string
  reviewedRevision: string
  targetRevision: string
  pageCount: number
  editableObjectsPerPage: number[]
  ledgerSha256: string
  verifiedRequirements: number
  reopenedSuccessfully: true
}

export type Image2PptFailureState = 'not_committed' | 'commit_uncertain' | 'committed_incomplete'
export interface Image2PptFailureEvidence {
  state: Image2PptFailureState
  filePath: string
  expectedSha256: string

  observedSha256?: string
  reviewedRevision: string
  targetRevision?: string
  stage: string
  temporaryPath?: string
  cleanupErrors?: string[]
}

export class Image2PptPublishError extends Error {
  constructor(
    public readonly code: string,
    message: string,
    public readonly evidence: Image2PptFailureEvidence,
    options?: ErrorOptions,
  ) {
    super(message, options)
    this.name = 'Image2PptPublishError'
  }
}

export interface Image2PptPublishDependencies {
  authorityRevision(session: Session): string
  pushHistory(session: Session): void
  markMetaDirty(session: Session): void
  recordBaseline(session: Session, path: string, bytes: Uint8Array): void
  syncPaths(session: Session, path: string): void
  broadcast(session: Session): void
  reserveSave(path: string, owner: string): () => void
}

const defaultDependencies: Image2PptPublishDependencies = {
  authorityRevision: slidesAuthorityRevision,
  pushHistory,
  markMetaDirty,
  recordBaseline: recordSlidesNativeDiskBaseline,
  syncPaths: syncAttachedPaths,
  broadcast: (session) => scheduleDeckBroadcast(session, true),
  reserveSave: reserveNativeDocumentSave,
}

const sha256 = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex')
const pathKey = (path: string) => {
  const normalized = resolve(path)
  return process.platform === 'win32' ? normalized.toLowerCase() : normalized
}

function error(code: string, message: string): Error & { code: string } {
  return Object.assign(new Error(message), { code })
}

type Rect = { x: number; y: number; cx: number; cy: number }
type Mapping = { sx: number; sy: number; x: number; y: number }

function mappedRect(rect: Rect, map: Mapping): Rect {
  return {
    x: map.x + rect.x * map.sx,
    y: map.y + rect.y * map.sy,
    cx: rect.cx * map.sx,
    cy: rect.cy * map.sy,
  }
}

function coversSlide(rect: Rect, width: number, height: number): boolean {
  const left = Math.max(0, rect.x),
    top = Math.max(0, rect.y)
  const right = Math.min(width, rect.x + rect.cx),
    bottom = Math.min(height, rect.y + rect.cy)
  return Math.max(0, right - left) * Math.max(0, bottom - top) >= width * height * 0.9
}

function visibleColor(color: string): boolean {
  const normalized = color.toLowerCase()
  return (
    normalized !== 'none' && normalized !== 'transparent' && !/^#[0-9a-f]{6}00$/.test(normalized)
  )
}

function visibleNativeFill(fill: Fill | undefined): boolean {
  if (!fill || fill.type === 'none' || fill.type === 'image') return false
  if (fill.type === 'solid') return visibleColor(fill.color)
  if (fill.type === 'gradient') return fill.stops.some((stop) => visibleColor(stop.color))
  return visibleColor(fill.fg) || visibleColor(fill.bg)
}

function solidRgb(color: string | undefined): [number, number, number, number] | undefined {
  if (!color || !/^#[a-f\d]{6}(?:[a-f\d]{2})?$/i.test(color)) return undefined
  return [1, 3, 5, 7].map((start) =>
    start === 7 && color.length === 7 ? 1 : parseInt(color.slice(start, start + 2), 16) / 255,
  ) as [number, number, number, number]
}

function enoughContrast(foreground: string | undefined, background: string | undefined): boolean {
  const fg = solidRgb(foreground)
  const bg = solidRgb(background)
  if (!fg || !bg || bg[3] !== 1) return true
  const channel = (value: number) =>
    value <= 0.04045 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4
  const lum = (rgb: readonly number[]) =>
    rgb
      .slice(0, 3)
      .reduce((sum, value, index) => sum + channel(value) * [0.2126, 0.7152, 0.0722][index]!, 0)
  const blended = fg.slice(0, 3).map((value, index) => value * fg[3] + bg[index]! * (1 - fg[3]))
  const l1 = lum(blended),
    l2 = lum(bg)
  return (Math.max(l1, l2) + 0.05) / (Math.min(l1, l2) + 0.05) >= 3
}

type TextBackground =
  | { kind: 'solid'; color: string }
  | { kind: 'gradient'; stops: readonly string[] }
  | { kind: 'image' }

function parseTextBackground(fill: Fill | undefined): TextBackground | undefined {
  if (fill?.type === 'solid' && visibleColor(fill.color)) return { kind: 'solid', color: fill.color }
  if (fill?.type === 'gradient') {
    const stops = fill.stops.map((stop) => stop.color).filter(visibleColor)
    if (stops.length) return { kind: 'gradient', stops }
  }
  if (fill?.type === 'image') return { kind: 'image' }
  return undefined
}

function hasEnoughContrast(
  foreground: string | undefined,
  background: TextBackground | undefined,
): boolean {
  if (!background || background.kind === 'image') return true
  if (background.kind === 'solid')
    return visibleColor(background.color) && enoughContrast(foreground, background.color)
  return background.stops.some((stop) => enoughContrast(foreground, stop))
}

function scaleRect(rect: Rect, factor: number): Rect {
  return { x: rect.x * factor, y: rect.y * factor, cx: rect.cx * factor, cy: rect.cy * factor }
}

function supportsTextRect(background: Rect, text: Rect): boolean {
  const right = background.x + background.cx
  const bottom = background.y + background.cy
  const textRight = text.x + text.cx
  const textBottom = text.y + text.cy
  if (background.x <= text.x && background.y <= text.y && right >= textRight && bottom >= textBottom)
    return true

  const centerX = text.x + text.cx / 2
  const centerY = text.y + text.cy / 2
  if (centerX <= background.x || centerX >= right || centerY <= background.y || centerY >= bottom)
    return false
  const { w, h } = rectIntersection(background, text)
  return w * h >= text.cx * text.cy * 0.8
}

function opaqueOrPotentialCover(element: SlideElement): boolean {
  if (element.type === 'picture') return element.opacity === undefined || element.opacity > 0
  if (element.type === 'text' || element.type === 'shape')
    return element.fill?.type === 'image' || visibleNativeFill(element.fill)
  return true
}

function intersects(a: Rect, b: Rect): boolean {
  return (
    a.cx > 0 &&
    a.cy > 0 &&
    b.cx > 0 &&
    b.cy > 0 &&
    a.x < b.x + b.cx &&
    a.x + a.cx > b.x &&
    a.y < b.y + b.cy &&
    a.y + a.cy > b.y
  )
}

function ownHidden(element: SlideElement): boolean {
  const ownProperties = /<p:cNvPr\b[^>]*>/i.exec(element.anchor.originalXml)?.[0] ?? ''
  return /\bhidden=["'](?:1|true)["']/i.test(ownProperties)
}

interface VisibleNativeText {
  id: string
  value: string
  minFontPt: number
}

function visibleNativeTexts(opened: OpenedPptx, index: number): VisibleNativeText[] {
  return collectVisibleNativeTexts(opened, index).texts
}

function collectVisibleNativeTexts(
  opened: OpenedPptx,
  index: number,
): { texts: VisibleNativeText[]; rejectedReasons: Map<string, string> } {
  const slide = opened.deck.slides[index]!
  const { cx: width, cy: height } = opened.deck.size
  const slideOpen = /<p:sld\b[^>]*>/i.exec(slide.bodyPrefix)?.[0] ?? ''
  const texts: VisibleNativeText[] = []
  const rejectedReasons = new Map<string, string>()
  if (/\bshow=["'](?:0|false)["']/i.test(slideOpen)) return { texts, rejectedReasons }
  const fitWidthPx = 1280
  const pxPerEmu = fitWidthPx / width
  const rendered = buildRenderSlide(slide, opened.deck.size, {
    fitWidthPx,
    metrics: getFontMetrics(),
    slideNo: index + 1,
  })
  const nodes = new Map<string, { node: RenderNode; x: number; y: number }>()
  const indexNodes = (items: readonly RenderNode[], parentX = 0, parentY = 0) => {
    for (const node of items) {

      const x = parentX + node.box.x
      const y = parentY + node.box.y
      if (!node.decoration) nodes.set(node.sourceId, { node, x, y })
      if (node.type === 'group') indexNodes(node.children, x, y)
    }
  }
  indexNodes(rendered.nodes)
  const visit = (
    elements: readonly SlideElement[],
    map: Mapping,
    inheritedCovers: readonly { id: string; rect: Rect }[],
    parentRotatedOrFlipped = false,
  ) => {
    for (const [i, element] of elements.entries()) {
      if (ownHidden(element)) continue
      if (
        parentRotatedOrFlipped || element.transform.rot || element.transform.flipH || element.transform.flipV
      ) {
        if (element.type === 'text' || element.type === 'shape')
          rejectedReasons.set(element.id, 'rotated_or_flipped')
        else if (element.type === 'group') visit(element.children, map, inheritedCovers, true)
        continue
      }
      const rect = mappedRect(element.transform.offset, map)
      const laterCovers = elements
        .slice(i + 1)
        .filter((later) => !ownHidden(later) && opaqueOrPotentialCover(later))
        .map((later) => ({ id: later.id, rect: mappedRect(later.transform.offset, map) }))
      const covers = [...inheritedCovers, ...laterCovers]
      if (element.type === 'group') {
        const offset = element.transform.offset
        const child = element.childOffset ?? offset
        const sx = child.cx ? offset.cx / child.cx : 1
        const sy = child.cy ? offset.cy / child.cy : 1
        visit(
          element.children,
          {
            sx: map.sx * sx,
            sy: map.sy * sy,
            x: map.x + map.sx * (offset.x - child.x * sx),
            y: map.y + map.sy * (offset.y - child.y * sy),
          },
          covers,
        )
        continue
      }
      if (element.type !== 'text' && element.type !== 'shape') continue
      const text = element as TextElement
      if (!text.text) continue
      if (
        rect.cx <= 0 ||
        rect.cy <= 0 ||
        rect.x < 0 ||
        rect.y < 0 ||
        rect.x + rect.cx > width ||
        rect.y + rect.cy > height
      ) {
        rejectedReasons.set(element.id, 'off_slide')
        continue
      }
      const cover = covers.find((candidate) => intersects(rect, candidate.rect))
      if (cover) {
        rejectedReasons.set(element.id, `occluded_by_later_shape:${cover.id}`)
        continue
      }
      const positioned = nodes.get(element.id)
      const node = positioned?.node

      const metricTolX = node ? Math.min(48, Math.max(8, node.box.w * 0.08)) : 1
      const metricTolY = node ? Math.min(36, Math.max(8, node.box.h * 0.12)) : 1
      if (
        !positioned ||
        !node ||
        (node.type !== 'text' && node.type !== 'shape') ||
        !node.text ||
        !node.text.lines.length ||
        node.text.lines.some(
          (line) =>
            line.top < -metricTolY ||
            line.top + line.height > node.box.h + metricTolY ||
            line.runs.some(
              (run) =>
                !!run.text && (run.x < -metricTolX || run.x + run.widthPx > node.box.w + metricTolX),
            ),
        )
      ) {
        rejectedReasons.set(element.id, 'text_overflow_box')
        continue
      }

      if (
        /<a:(rPr|defRPr)\b(?![^>]*\/>)[^>]*>(?:(?!<\/a:\1>)[\s\S])*?<a:noFill\s*\/>/i.test(
          text.anchor.originalXml,
        )
      ) {
        rejectedReasons.set(element.id, 'no_fill_text')
        continue
      }
      const paragraphs = text.text.paragraphs
      const runs = paragraphs.flatMap((paragraph) =>
        paragraph.runs
          .filter((run) => run.text)
          .map((run) => ({
            run,
            size: run.fontSize ?? paragraph.defRPr?.fontSize,
            color: run.color ?? paragraph.defRPr?.color ?? '#000000',
          })),
      )
      const actual = paragraphs
        .map((paragraph) => paragraph.runs.map((run) => run.text).join(''))
        .join('\n')
      if (!actual.trim() || !runs.length) continue
      if (runs.some(({ color }) => !visibleColor(color))) {
        rejectedReasons.set(element.id, 'no_fill_text')
        continue
      }
      if (text.text.autofit === 'shrink' && text.text.fontScale === undefined) {
        rejectedReasons.set(element.id, 'shrink_without_scale')
        continue
      }
      const scale = text.text.fontScale ?? 1
      if (
        !Number.isFinite(scale) ||
        scale <= 0 ||
        scale > 1 ||
        runs.some(({ size }) => size === undefined || !Number.isFinite(size) || size <= 0)
      ) {
        rejectedReasons.set(element.id, 'font_size_invalid')
        continue
      }
      if (runs.some(({ run }) => run.rawXml || run.equation)) continue

      let background = parseTextBackground(slide.background)
      const nonBackingSiblings: { element: TextElement | PictureElement; pxRect: Rect }[] = []
      for (const previous of elements.slice(0, i)) {
        if (
          (previous.type !== 'text' && previous.type !== 'shape' && previous.type !== 'picture') ||
          ownHidden(previous)
        )
          continue
        const prevRect = mappedRect(previous.transform.offset, map)
        if (!supportsTextRect(prevRect, rect)) {
          nonBackingSiblings.push({ element: previous, pxRect: scaleRect(prevRect, pxPerEmu) })
          continue
        }
        if (previous.type === 'picture' && (previous.opacity === undefined || previous.opacity > 0))
          background = { kind: 'image' }
        else if (previous.type === 'text' || previous.type === 'shape')
          background = parseTextBackground(previous.fill) ?? background
      }
      background = parseTextBackground(text.fill) ?? background
      const lowContrastRun = runs.find(({ color }) => !hasEnoughContrast(color, background))
      if (lowContrastRun && background && background.kind !== 'image') {
        const bgDesc = background.kind === 'solid'
          ? background.color
          : `gradient(${background.stops.join(',')})`
        rejectedReasons.set(element.id, `low_contrast(fg=${lowContrastRun.color},bg=${bgDesc})`)
        continue
      }
      const lineRects = node.text.lines.flatMap((line): Rect[] => {
        const activeRuns = line.runs.filter((run) => run.text.length > 0)
        if (!activeRuns.length) return []
        const minX = Math.min(...activeRuns.map((run) => run.x))
        const maxRight = Math.max(...activeRuns.map((run) => run.x + run.widthPx))
        return [{
          x: positioned.x + minX,
          y: positioned.y + line.top,
          cx: Math.max(0, maxRight - minX),
          cy: Math.max(0, line.height),
        }]
      })
      let collision: string | undefined
      for (const sibling of nonBackingSiblings) {
        const previous = sibling.element
        const overlapsLine = (minimumPx: number) => lineRects.some((lineRect) => {
          const { w, h } = rectIntersection(lineRect, sibling.pxRect)
          return w >= minimumPx && h >= minimumPx
        })
        if (previous.type === 'picture') {
          if ((previous.opacity === undefined || previous.opacity > 0) && overlapsLine(16))
            collision = `collides_with_picture:${previous.id}`
        } else {
          const prevBg = parseTextBackground(previous.fill)
          if (prevBg && overlapsLine(10) && runs.some(({ color }) => !hasEnoughContrast(color, prevBg)))
            collision = `collides_with_same_color_shape:${previous.id}`
        }
        if (collision) break
      }
      if (collision) {
        rejectedReasons.set(element.id, collision)
        continue
      }
      const fontSizes = runs.map(({ run, size }) => size! * scale * (run.baseline ? 2 / 3 : 1))
      texts.push({ id: element.id, value: actual, minFontPt: Math.min(...fontSizes) })
    }
  }
  visit(slide.elements, { sx: 1, sy: 1, x: 0, y: 0 }, [])
  return { texts, rejectedReasons }
}

function validatePlan(
  input: TrustedImage2PptPlan | undefined,
  pageCount: number,
): TrustedImage2PptPlan {
  const fail = () => {
    throw error('INVALID_TRUSTED_PLAN', 'Registered plan or ledger is invalid or changed')
  }
  if (
    !input ||
    !input.ledger ||
    !Array.isArray(input.orderedSlideIds) ||
    !Array.isArray(input.ledger.slideOrder) ||
    !Array.isArray(input.ledger.requirements) ||
    !Array.isArray(input.ledger.claims) ||
    !Array.isArray(input.ledger.sources) ||
    !Array.isArray(input.ledger.datasets) ||
    (input.ledger.sourceTables !== undefined && !Array.isArray(input.ledger.sourceTables)) ||
    (input.assets !== undefined && !Array.isArray(input.assets)) ||
    input.ledger.schemaVersion !== '1.0' ||
    !/^[a-f0-9]{64}$/.test(input.ledgerSha256) ||
    input.orderedSlideIds.length !== pageCount ||
    input.ledger.slideOrder.length !== pageCount ||
    new Set(input.orderedSlideIds).size !== pageCount ||
    input.orderedSlideIds.some(
      (id, i) => typeof id !== 'string' || !id || id !== input.ledger.slideOrder[i],
    )
  )
    return fail()
  try {
    if (ledgerHash(input.ledger) !== input.ledgerSha256) return fail()
  } catch {
    return fail()
  }
  const claims = new Map(input.ledger.claims.map((claim) => [claim.id, claim]))
  const datasets = new Map(input.ledger.datasets.map((dataset) => [dataset.id, dataset]))
  const tables = new Map((input.ledger.sourceTables ?? []).map((table) => [table.id, table]))
  const assets = new Map((input.assets ?? []).map((asset) => [asset.id, asset]))
  const sourceIds = new Set(input.ledger.sources.map((source) => source.id))
  if (
    claims.size !== input.ledger.claims.length ||
    datasets.size !== input.ledger.datasets.length ||
    tables.size !== (input.ledger.sourceTables ?? []).length ||
    assets.size !== (input.assets ?? []).length ||
    !claims.size ||
    !input.ledger.requirements.length
  )
    return fail()
  const ids = new Set<string>()
  const elementKinds = new Map<string, string>()
  for (const requirement of input.ledger.requirements) {
    if (
      !requirement ||
      typeof requirement.id !== 'string' ||
      !requirement.id ||
      ids.has(requirement.id) ||
      !input.orderedSlideIds.includes(requirement.slideId) ||
      typeof requirement.elementId !== 'string' ||
      !requirement.elementId ||
      !claims.has(requirement.claimId)
    )
      return fail()
    ids.add(requirement.id)
    const binding = JSON.stringify([requirement.slideId, requirement.elementId])
    if (elementKinds.has(binding) && elementKinds.get(binding) !== requirement.kind) return fail()
    elementKinds.set(binding, requirement.kind)
    if (requirement.kind === 'exact-text') {
      if (requirement.containerId !== undefined)
        throw error(
          'CAPABILITY_UNSUPPORTED',
          `Ledger requirement ${requirement.id} requires an unsupported container binding`,
        )
      if (
        typeof requirement.expectedText !== 'string' ||
        !requirement.expectedText.trim() ||
        !Number.isFinite(requirement.minFontPt) ||
        requirement.minFontPt <= 0 ||
        claims.get(requirement.claimId)?.text !== requirement.expectedText
      )
        return fail()
    } else if (requirement.kind === 'table-row') {
      const table = tables.get(requirement.sourceTableId)
      const claim = claims.get(requirement.claimId)
      if (
        !table ||
        !Array.isArray(table.rows) ||
        table.headerRows !== 1 ||
        requirement.headerRows !== 1 ||
        !Number.isSafeInteger(requirement.rowIndex) ||
        requirement.rowIndex < 0 ||
        !Array.isArray(requirement.expectedCells) ||
        !Number.isFinite(requirement.minFontPt) ||
        requirement.minFontPt <= 0 ||
        !table.rows.length ||
        table.rows.some(
          (row) =>
            !Array.isArray(row) ||
            row.length !== table.rows[0]!.length ||
            row.some((cell) => typeof cell !== 'string'),
        ) ||
        !table.rows[0]!.length ||
        table.sourceId !== requirement.sourceId ||
        !sourceIds.has(table.sourceId) ||
        !/^[a-f0-9]{64}$/.test(table.sourceHash) ||
        table.tableHash !== requirement.sourceTableHash ||
        table.tableHash !== sourceTableHash(table.rows, table.headerRows) ||
        JSON.stringify(table.rows[requirement.rowIndex]) !==
          JSON.stringify(requirement.expectedCells) ||
        claim?.tableRow?.tableId !== table.id ||
        claim.tableRow.rowIndex !== requirement.rowIndex ||
        !claim.sourceIds.includes(table.sourceId)
      )
        return fail()
    } else if (requirement.kind === 'chart-data') {
      const dataset = datasets.get(requirement.dataRef)
      if (
        !dataset ||
        !Array.isArray(dataset.categories) ||
        !dataset.categories.length ||
        dataset.categories.some((category) => typeof category !== 'string') ||
        !Array.isArray(dataset.series) ||
        !dataset.series.length ||
        typeof dataset.unit !== 'string' ||
        !Array.isArray(dataset.sourceIds) ||
        !dataset.sourceIds.length ||
        dataset.sourceIds.some((id) => !sourceIds.has(id)) ||
        dataset.series.some(
          (series) =>
            typeof series.name !== 'string' ||
            !Array.isArray(series.values) ||
            series.values.length !== dataset.categories.length ||
            series.values.some((value) => value !== null && !Number.isFinite(value)),
        )
      )
        return fail()
      if (
        dataset.series.some(
          (series) => series.xValues !== undefined || series.values.some((value) => value === null),
        )
      )
        throw error(
          'CAPABILITY_UNSUPPORTED',
          `Ledger requirement ${requirement.id} has unsupported chart gaps or independent x values`,
        )
    } else if (requirement.kind === 'source-image') {
      const asset = assets.get(requirement.assetRef)
      if (!asset || asset.preserveOriginal !== true || !/^[a-f0-9]{64}$/.test(asset.sha256))
        throw error(
          'CAPABILITY_UNSUPPORTED',
          `Ledger requirement ${requirement.id} lacks a trusted original image hash`,
        )
    } else {
      throw error(
        'CAPABILITY_UNSUPPORTED',
        `Ledger requirement ${requirement.id} of type ${requirement.kind} cannot yet be verified`,
      )
    }
  }
  if (
    input.ledger.claims.some(
      (claim) =>
        claim.required &&
        !input.ledger.requirements.some((requirement) => requirement.claimId === claim.id),
    )
  )
    return fail()
  return input
}

function matchesLedgerText(actual: string, expected: string): boolean {
  if (actual === expected) return true
  const normalize = (value: string) =>
    value
      .replace(/([^\x00-\x7F])\s*\r?\n\s*([^\x00-\x7F])/g, '$1$2')
      .replace(/\s*\r?\n\s*/g, ' ')
      .replace(/\s+/g, ' ')
      .trim()
  return normalize(actual) === normalize(expected)
}

function matchesSplitEnumeration(
  targetText: string,
  minFontPt: number,
  texts: readonly { value: string; minFontPt: number }[],
): boolean {
  const segments = targetText
    .split(/[、，,]+|(?<=[\p{Script=Han}])(?:与|和|及)(?=[\p{Script=Han}])/u)
    .map((segment) => segment.trim())
    .filter(Boolean)
  if (!(segments.length >= 2 && segments.every((segment) => [...segment].length >= 2)))
    return false
  return segments.every((segment) =>
    texts.some((entry) => entry.minFontPt >= minFontPt && (
      matchesLedgerText(entry.value, segment) || entry.value.includes(segment)
    )),
  )
}

export function validatePlanText(opened: OpenedPptx, plan: TrustedImage2PptPlan): void {
  for (const [pageIndex, slideId] of plan.orderedSlideIds.entries()) {
    const requirements = plan.ledger.requirements.filter(
      (requirement) => requirement.slideId === slideId,
    )
    const groups = new Map<string, { text: string; minFontPt: number; ids: string[] }>()
    for (const requirement of requirements) {
      if (requirement.kind !== 'exact-text') continue
      const previous = groups.get(requirement.elementId)
      if (previous && previous.text !== requirement.expectedText)
        throw error('INVALID_TRUSTED_PLAN', `Conflicting requirements for ${requirement.elementId}`)
      if (previous) {
        previous.minFontPt = Math.max(previous.minFontPt, requirement.minFontPt)
        previous.ids.push(requirement.id)
      } else
        groups.set(requirement.elementId, {
          text: requirement.expectedText,
          minFontPt: requirement.minFontPt,
          ids: [requirement.id],
        })
    }
    const { texts, rejectedReasons } = collectVisibleNativeTexts(opened, pageIndex)
    const items = [...groups.values()]
      .map((group) => ({
        ...group,
        matches: texts.flatMap((text, index) =>
          matchesLedgerText(text.value, group.text) && text.minFontPt >= group.minFontPt ? [index] : [],
        ),
      }))
      .sort((a, b) => a.matches.length - b.matches.length)
    const matched = new Map<number, number>()
    const assign = (item: number, visited: Set<number>): boolean => {
      for (const index of items[item]!.matches) {
        if (visited.has(index)) continue
        visited.add(index)
        const previous = matched.get(index)
        if (previous === undefined || assign(previous, visited)) {
          matched.set(index, item)
          return true
        }
      }
      return false
    }
    for (let item = 0; item < items.length; item++)
      if (!assign(item, new Set())) {
        const { text: targetText, minFontPt } = items[item]!
        if (matchesSplitEnumeration(targetText, minFontPt, texts)) continue
        const rawMatches: string[] = []
        const reasons = new Set<string>()
        const scan = (els: readonly SlideElement[]) => {
          for (const el of els) {
            if (el.type === 'group') scan(el.children)
            else if ((el.type === 'text' || el.type === 'shape') && el.text?.paragraphs) {
              const raw = el.text.paragraphs
                .map((p) => p.runs.map((r) => r.text).join(''))
                .join('\n')
              const exact = matchesLedgerText(raw, targetText)
              if (!exact && !raw.includes(targetText)) continue
              const reason = rejectedReasons.get(el.id) ??
                (exact && texts.some((text) => text.id === el.id && text.minFontPt < minFontPt)
                  ? 'font_size_invalid'
                  : undefined)
              if (reason) reasons.add(reason)
              rawMatches.push(reason ? `${el.id}(${reason})` : el.id)
            }
          }
        }
        scan(opened.deck.slides[pageIndex]!.elements)
        const guidance: string[] = []
        if ([...reasons].some((reason) => reason.startsWith('low_contrast(')))
          guidance.push(
            'adjust text color for >=3:1 contrast OR inset text box_px cleanly inside its dark fill shape',
          )
        if ([...reasons].some((reason) => reason.startsWith('occluded_by_later_shape:')))
          guidance.push('remove overlapping top shape or reorder shapes before text_boxes')
        if ([...reasons].some((reason) =>
          reason.startsWith('collides_with_same_color_shape:') || reason.startsWith('collides_with_picture:'),
        ))
          guidance.push('use explicit \\n line breaks or narrow/move box_px to keep >=12px clearance from the colliding shape or picture')
        if (
          ['text_overflow_box', 'font_size_invalid', 'shrink_without_scale'].some((reason) => reasons.has(reason))
        )
          guidance.push('widen/enlarge box_px with 20% padding and specify font_size >= 10 in pt')
        const hint = rawMatches.length
          ? ` (an unverified element with matching text exists [${rawMatches.join(', ')}]${guidance.length ? `; ${guidance.join('; ')}` : ''})`
          : ''
        throw error(
          'LEDGER_CONTENT_MISMATCH',
          `Slide ${slideId} cannot verify exact text requirement ${items[item]!.ids.join(', ')} (expectedText="${targetText}", minFontPt>=${items[item]!.minFontPt})${hint}`,
        )
      }
  }
}

interface SemanticObject {
  index: number
  element: TableElement | ChartElement | PictureElement
  node: RenderNode
}

function visibleSemanticObjects(opened: OpenedPptx, pageIndex: number): SemanticObject[] {
  const slide = opened.deck.slides[pageIndex]!
  const openTag = /<p:sld\b[^>]*>/i.exec(slide.bodyPrefix)?.[0] ?? ''
  if (/\bshow=["'](?:0|false)["']/i.test(openTag)) return []
  const rendered = buildRenderSlide(slide, opened.deck.size, {
    fitWidthPx: 1280,
    metrics: getFontMetrics(),
    slideNo: pageIndex + 1,
  })
  const { cx: width, cy: height } = opened.deck.size
  const result: SemanticObject[] = []
  for (const [index, element] of slide.elements.entries()) {
    if (element.type !== 'table' && element.type !== 'chart' && element.type !== 'picture') continue
    const rect = element.transform.offset
    if (
      ownHidden(element) ||
      element.transform.rot ||
      element.transform.flipH ||
      element.transform.flipV ||
      rect.cx <= 0 ||
      rect.cy <= 0 ||
      rect.x < 0 ||
      rect.y < 0 ||
      rect.x + rect.cx > width ||
      rect.y + rect.cy > height ||
      slide.elements
        .slice(index + 1)
        .some(
          (later) =>
            !ownHidden(later) &&
            opaqueOrPotentialCover(later) &&
            intersects(rect, later.transform.offset),
        )
    )
      continue
    const node = rendered.nodes.find(
      (candidate) =>
        !candidate.decoration &&
        candidate.sourceId === element.id &&
        candidate.type === element.type,
    )
    if (node) result.push({ index, element, node })
  }
  return result
}

function tableMatches(
  element: TableElement,
  node: RenderNode,
  rows: readonly string[][],
  minFontPt: number,
  slideBackground?: string,
): boolean {
  if (
    node.type !== 'table' ||
    !element.styleFlags?.firstRow ||
    element.rows.length !== rows.length ||
    /<a:(rPr|defRPr)\b(?![^>]*\/>)[^>]*>(?:(?!<\/a:\1>)[\s\S])*?<a:noFill\s*\/>/i.test(
      element.anchor.originalXml,
    )
  )
    return false
  for (const [rowIndex, row] of rows.entries()) {
    const cells = element.rows[rowIndex]
    if (!cells || cells.length !== row.length) return false
    for (const [column, expected] of row.entries()) {
      const cell = cells[column]!
      if (cell.merged || (cell.gridSpan ?? 1) !== 1 || (cell.rowSpan ?? 1) !== 1) return false
      const paragraphs = cell.text?.paragraphs ?? []
      const actual = paragraphs
        .map((paragraph) => paragraph.runs.map((run) => run.text).join(''))
        .join('\n')
      if (actual !== expected) return false
      if (!expected) continue
      const renderedCell = node.cells.find((item) => item.row === rowIndex && item.col === column)
      if (
        !renderedCell?.text?.lines.length ||
        renderedCell.w <= 0 ||
        renderedCell.h <= 0 ||
        renderedCell.text.lines.some(
          (line) =>
            line.top < -1 ||
            line.top + line.height > renderedCell.h + 1 ||
            line.runs.some(
              (run) => !!run.text && (run.x < -1 || run.x + run.widthPx > renderedCell.w + 1),
            ),
        )
      )
        return false
      if (cell.text?.autofit === 'shrink' && cell.text.fontScale === undefined) return false
      const scale = cell.text?.fontScale ?? 1
      if (!Number.isFinite(scale) || scale <= 0 || scale > 1) return false
      const background =
        renderedCell.fill.kind === 'solid'
          ? renderedCell.fill.color
          : node.bgFill?.kind === 'solid'
            ? node.bgFill.color
            : slideBackground
      for (const paragraph of paragraphs)
        for (const run of paragraph.runs) {
          if (!run.text) continue
          const size = run.fontSize ?? paragraph.defRPr?.fontSize
          const color = run.color ?? paragraph.defRPr?.color ?? '#000000'
          if (
            run.rawXml ||
            run.equation ||
            !Number.isFinite(size) ||
            size! <= 0 ||
            size! * scale * (run.baseline ? 2 / 3 : 1) < minFontPt ||
            !visibleColor(color) ||
            !enoughContrast(color, background)
          )
            return false
        }
    }
  }
  return true
}

function resolveInternalPart(base: string, target: string): string | undefined {
  if (!target || /^[a-z][a-z0-9+.-]*:/i.test(target)) return undefined
  let decoded: string
  try {
    decoded = decodeURIComponent(target).replace(/\\/g, '/')
  } catch {
    return undefined
  }
  const parts = decoded.startsWith('/') ? [] : base.split('/').slice(0, -1)
  for (const part of decoded.split('/')) {
    if (!part || part === '.') continue
    if (part === '..') {
      if (!parts.length) return undefined
      parts.pop()
    } else parts.push(part)
  }
  return parts.join('/')
}

async function chartMatches(
  opened: OpenedPptx,
  pageIndex: number,
  element: ChartElement,
  node: RenderNode,
  dataset: SceneDataset,
): Promise<'match' | 'mismatch' | 'unsupported'> {
  if (
    node.type !== 'chart' ||
    element.chart.kind === 'unknown' ||
    element.chart.kind === 'scatter' ||
    element.chart.series.some(
      (series) => series.noFill || (series.color && !visibleColor(series.color)),
    ) ||
    JSON.stringify(element.chart.categories) !== JSON.stringify(dataset.categories) ||
    element.chart.series.length !== dataset.series.length ||
    element.chart.series.some(
      (series, index) =>
        (series.name ?? '') !== dataset.series[index]!.name ||
        JSON.stringify(series.values) !== JSON.stringify(dataset.series[index]!.values),
    ) ||
    (dataset.unit && element.chart.valAxis?.title !== dataset.unit)
  )
    return 'mismatch'
  if (
    !node.bars.length &&
    !node.polylines.length &&
    !node.markers.length &&
    !node.wedges?.length &&
    !node.paths?.length
  )
    return 'mismatch'
  if (
    dataset.categories.some((category) => !category) ||
    dataset.series.some((series) => !series.name)
  )
    return 'unsupported'
  const slide = opened.deck.slides[pageIndex]!
  const chartId = /<c:chart\b[^>]*\br:id=["']([^"']+)["']/i.exec(element.anchor.originalXml)?.[1]
  const chartRel = chartId ? opened.archive.readRels(slide.path).get(chartId) : undefined
  const chartPath =
    chartRel && chartRel.targetMode !== 'External' && chartRel.type.endsWith('/chart')
      ? resolveInternalPart(slide.path, chartRel.target)
      : undefined
  const chartXml = chartPath ? opened.archive.readText(chartPath) : undefined
  if (!chartPath || !chartXml) return 'unsupported'
  const seriesBlocks = [...chartXml.matchAll(/<c:ser\b[^>]*>([\s\S]*?)<\/c:ser>/g)].map(
    (match) => match[1]!,
  )
  if (seriesBlocks.length !== dataset.series.length) return 'unsupported'
  for (const [index, block] of seriesBlocks.entries()) {
    const formula = (tag: string) =>
      new RegExp(`<c:${tag}\\b[^>]*>[\\s\\S]*?<c:f>([^<]+)<\\/c:f>[\\s\\S]*?<\\/c:${tag}>`).exec(
        block,
      )?.[1]
    const column = colLetter(index),
      last = dataset.categories.length + 1
    if (
      formula('tx') !== `Sheet1!$${column}$1` ||
      formula('cat') !== `Sheet1!$A$2:$A$${last}` ||
      formula('val') !== `Sheet1!$${column}$2:$${column}$${last}`
    )
      return 'unsupported'
  }
  const dataId = /<c:externalData\b[^>]*\br:id=["']([^"']+)["']/i.exec(chartXml)?.[1]
  const workbookRel = dataId ? opened.archive.readRels(chartPath).get(dataId) : undefined
  const workbookPath =
    workbookRel && workbookRel.targetMode !== 'External' && workbookRel.type.endsWith('/package')
      ? resolveInternalPart(chartPath, workbookRel.target)
      : undefined
  const workbookBytes = workbookPath ? opened.archive.readBytes(workbookPath) : undefined
  if (!workbookBytes) return 'unsupported'
  try {
    const workbook = await PackageArchive.open(workbookBytes)
    const expected = chartWorkbookParts({
      categories: dataset.categories,
      series: dataset.series.map((series) => ({ name: series.name, values: series.values })),
    })
    for (const [path, content] of Object.entries(expected))
      if (workbook.readText(path) !== content) return 'unsupported'
    return 'match'
  } catch {
    return 'unsupported'
  }
}

function sourceImageMatches(
  opened: OpenedPptx,
  element: PictureElement,
  expectedHash: string,
): boolean {
  const media = opened.archive.readBytes(element.mediaRef)
  return (
    !!media &&
    sha256(media) === expectedHash &&
    !element.media &&
    !element.model3d &&
    !element.tile &&
    (!element.srcRect || Object.values(element.srcRect).every((value) => value === 0)) &&
    (element.opacity === undefined || element.opacity === 1) &&
    (!element.presetGeometry || element.presetGeometry === 'rect') &&
    !element.customGeometry
  )
}

async function validatePlanSemantics(
  opened: OpenedPptx,
  bytes: Uint8Array,
  plan: TrustedImage2PptPlan,
  signal: AbortSignal,
): Promise<void> {
  const assets = new Map((plan.assets ?? []).map((asset) => [asset.id, asset]))
  const tables = new Map((plan.ledger.sourceTables ?? []).map((table) => [table.id, table]))
  const datasets = new Map(plan.ledger.datasets.map((dataset) => [dataset.id, dataset]))
  for (const [pageIndex, slideId] of plan.orderedSlideIds.entries()) {
    const groups = new Map<string, SceneRequirement[]>()
    for (const requirement of plan.ledger.requirements) {
      if (requirement.slideId !== slideId || requirement.kind === 'exact-text') continue
      const list = groups.get(requirement.elementId) ?? []
      list.push(requirement)
      groups.set(requirement.elementId, list)
    }
    if (!groups.size) continue
    const objects = visibleSemanticObjects(opened, pageIndex)
    const items: Array<{
      requirements: SceneRequirement[]
      matches: number[]
      unsupported: boolean
    }> = []
    for (const requirements of groups.values()) {
      const matches: number[] = []
      let unsupported = false
      for (const object of objects) {
        if (signal.aborted) throw error('TASK_STOPPING', 'Task was cancelled')
        let passed = true
        for (const requirement of requirements) {
          if (requirement.kind === 'table-row' && object.element.type === 'table') {
            const table = tables.get(requirement.sourceTableId)!
            const background = opened.deck.slides[pageIndex]!.background
            if (
              !tableMatches(
                object.element,
                object.node,
                table.rows,
                requirement.minFontPt,
                background?.type === 'solid' ? background.color : undefined,
              ) ||
              !(await probeEditableObject(bytes, pageIndex, {
                kind: 'table',
                elementIndex: object.index,
                row: requirement.rowIndex,
                column: 0,
              }))
            ) {
              passed = false
              break
            }
          } else if (requirement.kind === 'chart-data' && object.element.type === 'chart') {
            const outcome = await chartMatches(
              opened,
              pageIndex,
              object.element,
              object.node,
              datasets.get(requirement.dataRef)!,
            )
            if (outcome === 'unsupported') unsupported = true
            if (outcome !== 'match') {
              passed = false
              break
            }
            const series = object.element.chart.series.findIndex(
              (item) => !item.noFill && item.values.some(Number.isFinite),
            )
            const value =
              series < 0
                ? -1
                : object.element.chart.series[series]!.values.findIndex(Number.isFinite)
            if (
              series < 0 ||
              value < 0 ||
              !(await probeEditableObject(bytes, pageIndex, {
                kind: 'chart',
                elementIndex: object.index,
                series,
                value,
              }))
            ) {
              unsupported = true
              passed = false
              break
            }
          } else if (requirement.kind === 'source-image' && object.element.type === 'picture') {
            if (
              !sourceImageMatches(opened, object.element, assets.get(requirement.assetRef)!.sha256)
            ) {
              passed = false
              break
            }
          } else {
            passed = false
            break
          }
          if (signal.aborted) throw error('TASK_STOPPING', 'Task was cancelled')
        }
        if (passed) matches.push(object.index)
      }
      items.push({ requirements, matches, unsupported })
    }
    items.sort((a, b) => a.matches.length - b.matches.length)
    const matched = new Map<number, number>()
    const assign = (item: number, visited: Set<number>): boolean => {
      for (const index of items[item]!.matches) {
        if (visited.has(index)) continue
        visited.add(index)
        const previous = matched.get(index)
        if (previous === undefined || assign(previous, visited)) {
          matched.set(index, item)
          return true
        }
      }
      return false
    }
    for (let item = 0; item < items.length; item++)
      if (!assign(item, new Set())) {
        const current = items[item]!
        const ids = current.requirements.map((requirement) => requirement.id).join(', ')
        if (!current.matches.length && current.unsupported)
          throw error(
            'CAPABILITY_UNSUPPORTED',
            `Slide ${slideId} cannot verify chart formulas, embedded workbook or native data editing for ${ids}`,
          )
        const kind = current.requirements[0]!.kind
        const detail =
          kind === 'table-row'
            ? 'a complete visible unmerged native table with matching cells and font sizes'
            : kind === 'chart-data'
              ? 'a visible native chart with matching categories, series, values and unit'
              : 'a visible uncropped native picture with the exact original asset bytes'
        throw error('LEDGER_CONTENT_MISMATCH', `Slide ${slideId} lacks ${detail} for ${ids}`)
      }
  }
}

function inspectPageImage(
  opened: OpenedPptx,
  mediaRef: string,
  sources: ReadonlySet<string>,
  index: number,
): void {
  const media = opened.archive.readBytes(mediaRef)
  if (!media)
    throw error('IMAGE_UNVERIFIABLE', `Slide ${index + 1} has an unreadable full-page image`)
  if (sources.has(sha256(media)))
    throw error(
      'FULL_PAGE_SOURCE_IMAGE',
      `Slide ${index + 1} contains a full-page confirmed preview image`,
    )
}

type ProbeCandidate =
  | { kind: 'table'; elementIndex: number; row: number; column: number }
  | { kind: 'chart'; elementIndex: number; series: number; value: number }

interface InspectedPage {
  nativeCount: number
  candidates: ProbeCandidate[]
}

function intersectsSlide(rect: Rect, width: number, height: number): boolean {
  return (
    rect.cx > 0 &&
    rect.cy > 0 &&
    rect.x < width &&
    rect.y < height &&
    rect.x + rect.cx > 0 &&
    rect.y + rect.cy > 0
  )
}

function inspectEditablePage(
  opened: OpenedPptx,
  index: number,
  sources: ReadonlySet<string>,
): InspectedPage {
  const slide = opened.deck.slides[index]!
  const { cx: width, cy: height } = opened.deck.size
  if (!(width > 0 && height > 0)) throw error('INVALID_PPTX', 'Slide dimensions are invalid')
  if (slide.background?.type === 'image')
    inspectPageImage(opened, slide.background.mediaRef, sources, index)
  let count = 0
  const candidates: ProbeCandidate[] = []
  const visit = (
    elements: readonly SlideElement[],
    map: Mapping,
    ancestorHidden = false,
    topLevel = true,
  ) => {
    for (const [elementIndex, element] of elements.entries()) {
      const ownProperties = /<p:cNvPr\b[^>]*>/i.exec(element.anchor.originalXml)?.[0] ?? ''
      const hidden = ancestorHidden || /\bhidden=["'](?:1|true)["']/i.test(ownProperties)
      const rect = mappedRect(element.transform.offset, map)
      if (element.type === 'group') {
        const offset = element.transform.offset
        const child = element.childOffset ?? offset
        const sx = child.cx ? offset.cx / child.cx : 1
        const sy = child.cy ? offset.cy / child.cy : 1
        visit(
          element.children,
          {
            sx: map.sx * sx,
            sy: map.sy * sy,
            x: map.x + map.sx * (offset.x - child.x * sx),
            y: map.y + map.sy * (offset.y - child.y * sy),
          },
          hidden,
          false,
        )
        continue
      }
      if (!hidden && coversSlide(rect, width, height)) {
        if (element.type === 'picture') inspectPageImage(opened, element.mediaRef, sources, index)
        else if (
          (element.type === 'shape' || element.type === 'text') &&
          element.fill?.type === 'image'
        )
          inspectPageImage(opened, element.fill.mediaRef, sources, index)
      }
      if (!hidden && topLevel && intersectsSlide(rect, width, height)) {
        if (element.type === 'table') {
          const visible =
            !!element.styleId ||
            visibleNativeFill(element.bgFill) ||
            element.rows.some((row) =>
              row.some(
                (cell) =>
                  !cell.merged &&
                  (cell.text?.paragraphs.some((paragraph) =>
                    paragraph.runs.some(
                      (run) => !!run.text.trim() && (!run.color || visibleColor(run.color)),
                    ),
                  ) ||
                    visibleNativeFill(cell.fill) ||
                    Object.values(cell.borders ?? {}).some(
                      (stroke) => !!stroke && stroke.width > 0 && visibleNativeFill(stroke.fill),
                    )),
              ),
            )
          const row = element.rows.findIndex((cells) => cells.some((cell) => !cell.merged))
          const column = row < 0 ? -1 : element.rows[row]!.findIndex((cell) => !cell.merged)
          if (visible && row >= 0 && column >= 0)
            candidates.push({ kind: 'table', elementIndex, row, column })
        } else if (element.type === 'chart' && element.chart.kind !== 'unknown') {
          const series = element.chart.series.findIndex(
            (item) => !item.noFill && item.values.some(Number.isFinite),
          )
          const value =
            series < 0 ? -1 : element.chart.series[series]!.values.findIndex(Number.isFinite)
          if (series >= 0 && value >= 0)
            candidates.push({ kind: 'chart', elementIndex, series, value })
        }
      }
      if (hidden || (element.type !== 'text' && element.type !== 'shape')) continue
      const text = element.text?.paragraphs.some((paragraph) =>
        paragraph.runs.some((run) => !!run.text.trim() && (!run.color || visibleColor(run.color))),
      )
      const visibleShape =
        element.type === 'shape' &&
        (visibleNativeFill(element.fill) ||
          (!!element.stroke && element.stroke.width > 0 && visibleNativeFill(element.stroke.fill)))
      if ((text || visibleShape) && intersectsSlide(rect, width, height)) count++
    }
  }
  visit(slide.elements, { sx: 1, sy: 1, x: 0, y: 0 })
  return { nativeCount: count, candidates }
}

async function probeEditableObject(
  bytes: Uint8Array,
  index: number,
  candidate: ProbeCandidate,
): Promise<boolean> {
  try {
    const probe = await openPptx(bytes)
    const slide = probe.deck.slides[index]
    const element = slide?.elements[candidate.elementIndex]
    if (!slide || !element || element.type !== candidate.kind) return false
    const marker = `Image2PptProbe-${randomUUID()}`
    let expectedValue: number | undefined
    if (candidate.kind === 'table' && element.type === 'table') {
      if (
        !editTableCellText(slide, element.id, candidate.row, candidate.column, [
          { runs: [{ text: marker }] },
        ])
      )
        return false
    } else if (candidate.kind === 'chart' && element.type === 'chart') {
      const series = element.chart.series.map((item) => ({
        name: item.name ?? '',
        values: item.values.map((value) => value ?? 0),
      }))
      const oldValue = series[candidate.series]?.values[candidate.value]
      if (oldValue === undefined || !Number.isFinite(oldValue)) return false
      expectedValue = oldValue === 0 ? 1 : 0
      series[candidate.series]!.values[candidate.value] = expectedValue

      if (
        !markChartEditable(slide, element.id) ||
        !editChartElement(probe, index, element.id, { series })
      )
        return false
    } else return false
    const reopened = await openPptx(await savePptx(probe))
    const updated = reopened.deck.slides[index]?.elements[candidate.elementIndex]
    if (candidate.kind === 'table' && updated?.type === 'table') {
      const text = updated.rows[candidate.row]?.[candidate.column]?.text?.paragraphs
        .flatMap((paragraph) => paragraph.runs.map((run) => run.text))
        .join('')
      return text === marker
    }
    if (candidate.kind === 'chart' && updated?.type === 'chart')
      return updated.chart.series[candidate.series]?.values[candidate.value] === expectedValue
    return false
  } catch {
    return false
  }
}

async function validateOpened(
  opened: OpenedPptx,
  bytes: Uint8Array,
  pages: number,
  notes: readonly string[],
  sources: ReadonlySet<string>,
  signal: AbortSignal,
  plan: TrustedImage2PptPlan,
): Promise<number[]> {
  if (opened.deck.slides.length !== pages)
    throw error(
      'PAGE_COUNT_MISMATCH',
      'Final presentation page count does not match the reviewed request',
    )
  const inspected = opened.deck.slides.map((slide, index) => {
    if (getSlideNotes(opened.archive, slide.path) !== notes[index])
      throw error('NOTES_MISMATCH', `Slide ${index + 1} notes did not round-trip`)
    return inspectEditablePage(opened, index, sources)
  })
  const counts: number[] = []
  for (const [index, page] of inspected.entries()) {
    let count = page.nativeCount
    if (!count)
      for (const candidate of page.candidates) {
        if (signal.aborted) throw error('TASK_STOPPING', 'Task was cancelled')
        const passed = await probeEditableObject(bytes, index, candidate)
        if (signal.aborted) throw error('TASK_STOPPING', 'Task was cancelled')
        if (passed) {
          count = 1
          break
        }
      }
    if (!count)
      throw error('NO_EDITABLE_CONTENT', `Slide ${index + 1} has no verified editable content`)
    counts.push(count)
  }
  validatePlanText(opened, plan)
  await validatePlanSemantics(opened, bytes, plan, signal)
  return counts
}

async function stageFile(path: string, bytes: Uint8Array, onCreated: () => void): Promise<void> {
  const handle = await open(path, 'wx', 0o600)
  onCreated()
  try {
    await handle.writeFile(bytes)
    await handle.sync()
  } finally {
    await handle.close()
  }
}

export function createImage2PptPublisher(overrides: Partial<Image2PptPublishDependencies> = {}) {
  const deps = { ...defaultDependencies, ...overrides }
  return async (input: TrustedImage2PptPublishInput): Promise<Image2PptPublishReceipt> => {
    const target = input.target
    const originalPath = target.path
    const bytes = Uint8Array.from(input.bytes)
    const notes = [...input.expectedNotes]
    const sourceHashes = Array.isArray(input.sourceImageSha256s)
      ? [...input.sourceImageSha256s]
      : []
    const sources = new Set(sourceHashes)
    const expectedHash = input.sha256
    const reviewedRevision = input.expectedRevision
    const pageCount = input.expectedPageCount
    let planCopy: TrustedImage2PptPlan | undefined
    try {
      planCopy = structuredClone(input.plan)
    } catch {

    }
    const signal = input.signal
    const assertCurrent = input.assertCurrent
    const destinationPath = input.destination.newPath
    const destinationDirectory = input.destination.defaultDirectory
    const filePath = resolve(destinationPath)
    const defaultDirectory = resolve(destinationDirectory)
    let stage: string = 'validate-input'
    let commitAttempted = false
    let fileCommitted = false
    let targetRevision: string | undefined
    let release: (() => void) | undefined
    let temporary: string | undefined
    let temporaryOwned = false
    let receipt: Image2PptPublishReceipt | undefined
    let failure: unknown
    let failed = false
    const cleanupErrors: string[] = []

    const current = (phase: Image2PptPublishStage, checkPreviewRevision: boolean) => {
      stage = phase
      if (signal.aborted) throw error('TASK_STOPPING', 'Task was cancelled')
      const result: unknown = assertCurrent(phase)
      if (result !== undefined)
        throw error(
          'INVALID_AUTHORITY_CHECK',
          'Authority callback must synchronously throw or return void',
        )
      if (signal.aborted) throw error('TASK_STOPPING', 'Task was cancelled')
      if (
        checkPreviewRevision &&
        (target.path !== originalPath || deps.authorityRevision(target) !== reviewedRevision)
      )
        throw error('REVISION_CONFLICT', 'The reviewed presentation changed before publication')
    }
    try {
      if (
        typeof assertCurrent !== 'function' ||
        !signal ||
        !isAbsolute(destinationPath) ||
        !isAbsolute(destinationDirectory) ||
        pathKey(dirname(filePath)) !== pathKey(defaultDirectory) ||
        extname(filePath).toLowerCase() !== '.pptx' ||
        !basename(filePath, extname(filePath)) ||
        !/^[a-f0-9]{64}$/.test(expectedHash) ||
        sha256(bytes) !== expectedHash ||
        !reviewedRevision ||
        !Number.isSafeInteger(pageCount) ||
        pageCount < 1 ||
        notes.length !== pageCount ||
        notes.some((note) => typeof note !== 'string') ||
        sourceHashes.length < pageCount ||
        sourceHashes.some((hash) => typeof hash !== 'string' || !/^[a-f0-9]{64}$/.test(hash))
      )
        throw error('INVALID_ARGUMENT', 'Invalid trusted publication input or final artifact hash')
      const plan = validatePlan(planCopy, pageCount)
      current('prepare', true)
      release = deps.reserveSave(filePath, `image2ppt:${randomUUID()}`)
      temporary = join(defaultDirectory, `.${basename(filePath)}.${randomUUID()}.tmp`)
      stage = 'stage-file'
      await stageFile(temporary, bytes, () => {
        temporaryOwned = true
      })
      const stagedBytes = new Uint8Array(await readFile(temporary))
      if (sha256(stagedBytes) !== expectedHash)
        throw error('ARTIFACT_HASH_MISMATCH', 'Staged presentation bytes changed')
      const staged = await openPptx(stagedBytes)
      await validateOpened(staged, stagedBytes, pageCount, notes, sources, signal, plan)
      current('before-file-commit', true)
      stage = 'file-commit'
      commitAttempted = true
      try {

        linkSync(temporary, filePath)
        fileCommitted = true
      } catch (cause) {
        if ((cause as NodeJS.ErrnoException)?.code === 'EEXIST') {
          commitAttempted = false
          throw error('SAVE_TARGET_EXISTS', 'The allocated presentation path already exists')
        }
        throw cause
      }
      current('after-file-commit', true)
      stage = 'reopen-file'
      const savedBytes = new Uint8Array(await readFile(filePath))
      if (sha256(savedBytes) !== expectedHash)
        throw error('SAVE_HASH_MISMATCH', 'Saved presentation hash differs from final QA bytes')
      const reopened = await openPptx(savedBytes)
      const editableObjectsPerPage = await validateOpened(
        reopened,
        savedBytes,
        pageCount,
        notes,
        sources,
        signal,
        plan,
      )
      current('after-file-commit', true)
      if (sha256(readFileSync(filePath)) !== expectedHash)
        throw error('SAVE_HASH_MISMATCH', 'Saved presentation changed before session publication')
      stage = 'session-commit'
      deps.pushHistory(target)

      for (const snapshot of target.undoStack) snapshot.metaDirty = true
      if (target.historyBatch) target.historyBatch.before.metaDirty = true
      for (const snapshot of target.aiSnapshots?.values() ?? []) snapshot.metaDirty = true
      target.opened = reopened
      target.presentationPublication = undefined
      deps.markMetaDirty(target)
      commitSaved(target.opened)
      target.metaDirty = false
      target.path = filePath
      deps.recordBaseline(target, filePath, savedBytes)
      targetRevision = deps.authorityRevision(target)
      deps.syncPaths(target, filePath)
      deps.broadcast(target)
      current('after-session-commit', false)
      if (
        target.path !== filePath ||
        deps.authorityRevision(target) !== targetRevision ||
        sha256(readFileSync(filePath)) !== expectedHash
      )
        throw error('COMMIT_CHANGED', 'The file or session changed during publication')
      receipt = {
        state: 'saved',
        filePath,
        fileSha256: expectedHash,
        reviewedRevision,
        targetRevision,
        pageCount,
        editableObjectsPerPage,
        ledgerSha256: plan.ledgerSha256,
        verifiedRequirements: plan.ledger.requirements.length,
        reopenedSuccessfully: true,
      }
    } catch (cause) {
      failed = true
      failure = cause
    } finally {
      if (temporary && temporaryOwned) {
        try {
          rmSync(temporary, { force: true })
        } catch (cause) {
          cleanupErrors.push(
            `Temporary file: ${cause instanceof Error ? cause.message : String(cause)}`,
          )
        }
      }
      try {
        release?.()
      } catch (cause) {
        cleanupErrors.push(
          `Save reservation: ${cause instanceof Error ? cause.message : String(cause)}`,
        )
      }
    }
    if (failed || cleanupErrors.length) {
      const cause = failure ?? error('CLEANUP_FAILED', 'Publication cleanup failed')
      let observedSha256: string | undefined
      if (fileCommitted || commitAttempted) {
        try {
          observedSha256 = sha256(readFileSync(filePath))
        } catch {

        }
      }
      const state: Image2PptFailureState = fileCommitted
        ? 'committed_incomplete'
        : commitAttempted
          ? 'commit_uncertain'
          : 'not_committed'
      const code =
        typeof (cause as { code?: unknown })?.code === 'string'
          ? (cause as { code: string }).code
          : cause instanceof Error
            ? (/^([A-Z][A-Z_]+):/.exec(cause.message)?.[1] ?? 'IMAGE2PPT_PUBLISH_FAILED')
            : 'IMAGE2PPT_PUBLISH_FAILED'
      const message = cause instanceof Error ? cause.message : String(cause)
      throw new Image2PptPublishError(
        code,
        message,
        {
          state,
          filePath,
          expectedSha256: expectedHash,
          observedSha256,
          reviewedRevision,
          ...(targetRevision ? { targetRevision } : {}),
          stage,
          ...(cleanupErrors.length
            ? { temporaryPath: temporaryOwned ? temporary : undefined, cleanupErrors }
            : {}),
        },
        { cause },
      )
    }
    return receipt!
  }
}
