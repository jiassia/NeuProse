import { type ResearchLocation, type SlideSourceExcerpt, readResearchLocation, publishedSourceReference, readSlideSourceExcerpts, setSlideSourceExcerpts, slideSourceExcerpts } from './slide-evidence'
import { buildAcademicSlideNotes, type AcademicAssetEvidence } from './academic-notes'
import { createHash } from 'node:crypto'
import { posix } from 'node:path'
import {
  addElement,
  addChart,
  addPicture,
  addTable,
  createBlankPptx,
  openPptx,
  savePptx,
  insertBlankSlide,
  readTemplateGeometry,
  reserveTemplateSlides,
  templateElementBounds,
  templateSlideElementXml,
  setSlideSize,
  setSlideBackground,
  setSlideNotes,
  getSlideNotes,
  getSlideAnimations,
  elementSpid,
  editTableCellText,
  editPictureSrcRect,
  setElementConnection,
  connectionSiteForSide,
  editTableStyle,
  elementDurableId,
  matchesElementRef,
  slideDurableId,
  deleteElement,
  type OpenedPptx,
  type Slide,
  type Paragraph,
  type SlideElement,
  type TextElement,
  type EmuRect,
  type TemplateBox,
} from '@neuprose/pptx-engine'
import { originalWordEquationRun, runTxn } from '@neuprose/pptx-ops'
import {
  buildRenderSlide,
  type FontMetricsProvider,
  type RenderNode,
  type RenderSlide,
} from '@neuprose/pptx-render'
import { parseScene, type Scene, type SceneElement, type TrustedLedger } from './scene-contract'
import {
  inspectSourceImage,
  freezeSourceCrop,
  type SourceAssetCrop,
  type SourceImageMime,
} from './source-assets'

export const SCENE_COMPILER_VERSION = 'neuprose-native/2.0.0'
const CHART_SERIES_COLORS = [
  '#D55E00', '#0072B2', '#009E73', '#CC79A7', '#E69F00', '#56B4E9',
  '#6D6D6D', '#7A4E00', '#8C4799', '#B64956', '#4F5745', '#2D4644',
]
export const SCENE_COMPILER_CAPABILITIES = Object.freeze({
  elements: ['text', 'shape', 'image', 'chart', 'table', 'connector', 'equation'],
  charts: ['column', 'bar', 'line', 'pie', 'area'],
  chartValueAxisBounds: ['column', 'bar', 'line', 'area'],
  chartTitle: true,
  chartDataLabels: true,
  chartTextColorFromForeground: true,
  chartTypography: { fontSizePt: true, fontFamily: true, defaults: 'scene-body-tokens' },
  chartCategoryAxisReversed: ['bar'],
  table: {
    rectangular: true,
    mergedCells: false,
    explicitTextColor: true,
    explicitCellFill: true,
    explicitHeaderTextColor: true,
    explicitHeaderFill: true,
    explicitCellBorders: true,
    verticalAlign: ['top', 'middle', 'bottom'],
    sourceRowFacts: true,
    sourceRowHeaderRows: [1],
  },
  equation: { format: 'OMML', preview: 'linear-fallback-requires-typeset-host-check' },
  animations: {
    triggers: ['onClick', 'withPrev', 'afterPrev'],
    directions: ['top', 'bottom', 'left', 'right'],
    motionPath: true,
    paragraph: true,
  },
  unit: 'pt',
  protocol: 2,
  scene: '2.0',
})

export class SceneCompileError extends Error {
  constructor(
    readonly code: string,
    message: string,
    readonly elementId?: string,
  ) {
    super(message)
    this.name = 'SceneCompileError'
  }
}
export interface ResolvedSceneAsset {
  research?: ResearchLocation
  bytes: Uint8Array
  mime: SourceImageMime | 'image/tiff'

  cropSource?: SourceAssetCrop
}
export interface SceneNativeDeps {
  /** Verified, user-selected school/lab package for a new deck and its staging revisions. */
  templateBytes?: Uint8Array
  resolveWordEquation?: (slideId: string, elementId: string) => { omml: string; research: ResearchLocation } | undefined
  resolveDatasetSource?: (id: string) => ResearchLocation | undefined
  /** Resolve an already verified source grid behind a table on this page. */
  resolveTableSource?: (slideId: string, elementId: string) => ResearchLocation | undefined
  /** Resolve an admitted claim source to its verified revision and locator. */
  resolveClaimSource?: (sourceId: string) => ResearchLocation | undefined
  /** Host-verified, per-page source bindings for tables, text, and equations. */
  pageSources?: Readonly<Record<string, readonly SlideSourceExcerpt[]>>
  /** Write timed speaker notes and source-backed defense rehearsal for each selected slide. */
  academicNotes?: boolean

  resolveAsset?: (resourceId: string) => Promise<ResolvedSceneAsset>
  metrics?: FontMetricsProvider
  fontManifestHash?: string

  renderMetricsCacheKey?: string

  renderMediaResolver?: (opened: OpenedPptx, slidePath: string) =>
    (mediaRef: string) => string | undefined

  renderTreeCache?: SceneRenderTreeCache
  signal?: AbortSignal

  base?: {
    bytes: Uint8Array
    slideMap: Readonly<Record<string, string>>
    deckId: string
    artifactHash: string
    generationId: string
    hostRevision: string
    authorizedSlideIds: readonly string[]
  }

  targetSlideIds?: readonly string[]
}
export interface NativeObjectMapping {
  slideId: string
  nativeSlideId: string
  semanticId: string
  nativeId: string
  kind: SceneElement['type']
}
export interface SceneNativeResult {
  stageOnly: true
  scene: Scene
  opened: OpenedPptx
  bytes: Uint8Array
  artifactHash: string
  sceneHash: string
  objectMap: NativeObjectMapping[]
  compiledSlideIds: string[]
  slideMap: Record<string, string>
  renderTrees: { slideId: string; tree: RenderSlide; mediaOwner?: OpenedPptx }[]
  diagnostics: { code: string; slideId?: string; elementId?: string; message: string }[]
  checks: {
    nativeReadback: 'passed'
    serializedReopen: 'passed'
    relationships: 'passed'
    notes: 'passed'
    pixelRender: 'not-run'
    visualReview: 'not-run'
    fontMeasurement: 'host-provided' | 'heuristic'
    preservedParts: 'passed' | 'not-applicable'
  }
}
interface CachedSceneRenderTree {
  tree: RenderSlide
  sourceIds: string[]
  mediaOwner?: OpenedPptx
}

function normalizeRenderSourceIds(slide: Slide): { slide: Slide; sourceIds: string[] } {
  const copy = structuredClone(slide)
  const sourceIds: string[] = []
  const visit = (element: SlideElement) => {
    sourceIds.push(element.id)
    element.id = `cached-source-${sourceIds.length}`
    if (element.type === 'group') element.children.forEach(visit)
    if (element.type === 'passthrough') {
      element.previewShapes?.forEach(visit)
      if (element.previewPicture) visit(element.previewPicture)
    }
  }
  copy.decorations?.forEach(visit)
  copy.elements.forEach(visit)
  return { slide: copy, sourceIds }
}

function rebindRenderSourceIds(
  tree: RenderSlide,
  previous: readonly string[],
  current: readonly string[],
): boolean {
  if (previous.length !== current.length || new Set(previous).size !== previous.length ||
      new Set(current).size !== current.length) return false
  const ids = new Map(previous.map((id, index) => [id, current[index]!]))
  const visit = (node: RenderNode): boolean => {
    const replacement = ids.get(node.sourceId)
    if (!replacement || node.id !== `r_${node.sourceId}`) return false
    node.sourceId = replacement
    node.id = `r_${replacement}`
    return node.type !== 'group' || node.children.every(visit)
  }
  return tree.nodes.every(visit)
}

export class SceneRenderTreeCache {
  private readonly entries = new Map<string, CachedSceneRenderTree>()
  private readonly identities = new WeakMap<object, number>()
  private nextIdentity = 1

  constructor(private readonly maxEntries = 128) {}

  identity(value: object | undefined): string {
    if (!value) return 'default'
    let id = this.identities.get(value)
    if (id === undefined) {
      id = this.nextIdentity++
      this.identities.set(value, id)
    }
    return String(id)
  }

  get(key: string): CachedSceneRenderTree | undefined {
    const value = this.entries.get(key)
    if (!value) return undefined
    this.entries.delete(key)
    this.entries.set(key, value)
    return { ...value, tree: structuredClone(value.tree) }
  }

  set(key: string, value: CachedSceneRenderTree): void {
    if (this.maxEntries <= 0) return
    this.entries.delete(key)
    this.entries.set(key, { ...value, tree: structuredClone(value.tree) })
    while (this.entries.size > this.maxEntries) this.entries.delete(this.entries.keys().next().value!)
  }
}

const emu = (pt: number) => Math.round(pt * 12700)
const rect = (b: SceneElement['box']): EmuRect => ({
  x: emu(b.x),
  y: emu(b.y),
  cx: emu(b.width),
  cy: emu(b.height),
})
const sha = (bytes: Uint8Array | string) => createHash('sha256').update(bytes).digest('hex')
const canonical = (value: unknown): string =>
  Array.isArray(value)
    ? `[${value.map(canonical).join(',')}]`
    : value !== null && typeof value === 'object'
      ? `{${Object.keys(value)
          .sort()
          .map((k) => `${JSON.stringify(k)}:${canonical((value as Record<string, unknown>)[k])}`)
          .join(',')}}`
      : JSON.stringify(value)
function abort(signal?: AbortSignal) {
  if (signal?.aborted) throw new SceneCompileError('CANCELLED', 'Compilation was cancelled.')
}
function need<T>(value: T | null | undefined | false, message: string): T {
  if (value == null || value === false)
    throw new SceneCompileError('NATIVE_COMPILE_FAILED', message)
  return value as T
}
function paras(
  text: string,
  size: number,
  family: string,
  color: string,
  bold = false,
): Paragraph[] {
  return text.split('\n').map((line) => ({
    runs: [{ text: line, fontSize: size, fontFamily: family, color, bold, lang: 'zh-CN' }],
  }))
}
function nativeText(el: SlideElement): string {
  if (el.type !== 'text' && el.type !== 'shape') return ''
  return el.text?.paragraphs.map((p) => p.runs.map((r) => r.text).join('')).join('\n') ?? ''
}
type SceneTable = Extract<SceneElement, { type: 'table' }>
type NativeTable = Extract<SlideElement, { type: 'table' }>
function tableRows(table: NativeTable): string[][] {
  return table.rows.map((row) =>
    row.map(
      (cell) =>
        cell.text?.paragraphs
          .map((paragraph) => paragraph.runs.map((run) => run.text).join(''))
          .join('\n') ?? '',
    ),
  )
}
function tableContrast(foreground: string, background: string): number {
  const luminance = (color: string) => {
    if (!/^#[a-f0-9]{6}$/i.test(color)) return NaN
    const channels = [1, 3, 5].map((index) => {
      const value = parseInt(color.slice(index, index + 2), 16) / 255
      return value <= 0.04045 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4
    })
    return 0.2126 * channels[0]! + 0.7152 * channels[1]! + 0.0722 * channels[2]!
  }
  const a = luminance(foreground),
    b = luminance(background)
  return (Math.max(a, b) + 0.05) / (Math.min(a, b) + 0.05)
}
function assertNativeTableReadback(
  scene: Scene,
  ledger: TrustedLedger,
  page: Scene['slides'][number],
  element: SceneTable,
  native: NativeTable,
  nativePage: OpenedPptx['deck']['slides'][number],
): void {
  const failTable = (detail: string): never => {
    throw new SceneCompileError(
      'NATIVE_READBACK_FAILED',
      `Table ${element.id}: ${detail}`,
      element.id,
    )
  }
  const rows = tableRows(native)
  if (JSON.stringify(rows) !== JSON.stringify(element.rows))
    failTable('serialized cell text changed')
  if (!!native.styleFlags?.firstRow !== element.headerRows > 0)
    failTable('serialized header flag changed')
  const requirements = ledger.requirements.filter(
    (req) => req.kind === 'table-row' && req.slideId === page.id && req.elementId === element.id,
  )
  for (const req of requirements) {
    if (req.kind !== 'table-row') continue
    const source = ledger.sourceTables?.find((table) => table.id === req.sourceTableId)
    const claim = ledger.claims.find((item) => item.id === req.claimId)
    if (
      !source ||
      source.sourceId !== req.sourceId ||
      source.tableHash !== req.sourceTableHash ||
      source.headerRows !== req.headerRows ||
      req.headerRows !== 1 ||
      element.headerRows !== 1 ||
      claim?.tableRow?.tableId !== source.id ||
      claim.tableRow.rowIndex !== req.rowIndex ||
      !claim.sourceIds.includes(req.sourceId) ||
      JSON.stringify(source.rows[req.rowIndex]) !== JSON.stringify(req.expectedCells) ||
      JSON.stringify(rows[req.rowIndex]) !== JSON.stringify(req.expectedCells) ||
      JSON.stringify(rows) !== JSON.stringify(source.rows)
    )
      failTable(`source row requirement changed: ${req.id}`)
  }
  const typed = requirements.length > 0
  if (typed && (element.color === undefined || element.fill === undefined))
    failTable('source row facts require explicit cell text and fill colors')
  if (
    typed &&
    (native.transform.rot !== 0 || native.transform.flipH || native.transform.flipV || native.rtl)
  )
    failTable('source row facts require the declared unrotated native grid')
  if (
    typed &&
    (native.rowHeights.length !== rows.length ||
      native.colWidths.length !== rows[0]!.length ||
      [...native.rowHeights, ...native.colWidths].some(
        (value) => !Number.isFinite(value) || value <= 0,
      ))
  )
    failTable('serialized source grid dimensions changed')
  const minimum = Math.max(
    0,
    ...requirements.map((req) => (req.kind === 'table-row' ? req.minFontPt : 0)),
  )
  const expectedSize = Math.round(element.fontSizePt * 100) / 100
  const tableIndex = nativePage.elements.indexOf(native)
  let y = native.transform.offset.y
  for (const [rowIndex, row] of native.rows.entries()) {
    let x = native.transform.offset.x
    for (const [columnIndex, cell] of row.entries()) {
      const runs = cell.text?.paragraphs.flatMap((paragraph) => paragraph.runs) ?? []
      const header = rowIndex < element.headerRows
      const expectedFill = header ? (element.headerFill ?? element.fill) : element.fill
      const expectedColor = header ? (element.headerColor ?? element.color) : element.color
      if (
        element.verticalAlign !== undefined &&
        (!cell.text || (cell.text.anchor ?? 'top') !== element.verticalAlign)
      )
        failTable(`serialized cell vertical alignment changed at ${rowIndex}/${columnIndex}`)
      if (
        expectedFill !== undefined &&
        (cell.fill?.type !== 'solid' ||
          cell.fill.color.toUpperCase() !== expectedFill.toUpperCase())
      )
        failTable(`serialized cell fill changed at ${rowIndex}/${columnIndex}`)
      if (
        expectedColor !== undefined &&
        runs.some((run) => run.color?.toUpperCase() !== expectedColor.toUpperCase())
      )
        failTable(`serialized cell text color changed at ${rowIndex}/${columnIndex}`)
      if (element.borderColor !== undefined) {
        const expectedWidth = Math.round((element.borderWidthPt ?? 1) * 12700)

        const insets = cell.text?.insets
        for (const side of ['l', 'r', 't', 'b'] as const) {
          const border = cell.borders?.[side]
          if (
            !border ||
            border.fill.type !== 'solid' ||
            border.fill.color.toUpperCase() !== element.borderColor.toUpperCase() ||
            border.width !== expectedWidth ||
            !Number.isFinite(border.width) ||
            border.width <= 0
          )
            return failTable(`serialized cell border changed at ${rowIndex}/${columnIndex}/${side}`)
          const inset = insets?.[side]
          if (
            inset === undefined ||
            !Number.isFinite(inset) ||
            inset < 0 ||
            border.width / 2 > inset
          )
            failTable(
              `serialized cell border enters text inset at ${rowIndex}/${columnIndex}/${side}`,
            )
        }
      }
      if (typed) {
        if (cell.merged || (cell.gridSpan ?? 1) !== 1 || (cell.rowSpan ?? 1) !== 1 || !runs.length)
          failTable(`source cell is merged or lacks native runs at ${rowIndex}/${columnIndex}`)
        for (const run of runs) {
          if (
            run.fontSize !== expectedSize ||
            run.fontSize < minimum ||
            run.fontFamily !== scene.tokens.fontFamily ||
            !!run.bold !== rowIndex < element.headerRows
          )
            failTable(`serialized source cell font/header changed at ${rowIndex}/${columnIndex}`)
          if (
            cell.fill?.type !== 'solid' ||
            !run.color ||
            !(tableContrast(run.color, cell.fill.color) >= 3)
          )
            failTable(
              `serialized source cell contrast is insufficient at ${rowIndex}/${columnIndex}`,
            )
        }
        const width = native.colWidths[columnIndex]!,
          height = native.rowHeights[rowIndex]!
        if (
          x < 0 ||
          y < 0 ||
          x + width > emu(scene.canvas.width) ||
          y + height > emu(scene.canvas.height)
        )
          failTable(`serialized source cell is outside the canvas at ${rowIndex}/${columnIndex}`)
        for (const cover of nativePage.elements.slice(tableIndex + 1)) {
          const opaque =
            ['picture', 'table', 'chart'].includes(cover.type) ||
            (cover.type === 'shape' &&
              cover.fill?.type === 'solid' &&
              /^#[a-f0-9]{6}(?:ff)?$/i.test(cover.fill.color))
          const box = cover.transform.offset
          if (
            opaque &&
            box.x <= x &&
            box.y <= y &&
            box.x + box.cx >= x + width &&
            box.y + box.cy >= y + height
          )
            failTable(`serialized source cell is covered at ${rowIndex}/${columnIndex}`)
        }
      }
      x += native.colWidths[columnIndex]!
    }
    y += native.rowHeights[rowIndex]!
  }
}
function assertRelationships(opened: OpenedPptx) {
  for (const path of opened.archive.entries.keys()) {
    if (!path.endsWith('.rels')) continue
    const source =
      path === '_rels/.rels'
        ? ''
        : path
            .replace(/(?:^|\/)_rels\//, '/')
            .replace(/^\//, '')
            .replace(/\.rels$/, '')
    for (const rel of opened.archive.readRels(source).values()) {
      if (rel.targetMode === 'External') continue
      const target = rel.target.startsWith('/')
        ? rel.target.slice(1)
        : posix.normalize(posix.join(posix.dirname(source), rel.target))
      if (!opened.archive.entries.has(target))
        throw new SceneCompileError(
          'RELATIONSHIP_MISSING',
          `${source}: missing relationship target ${target}`,
        )
    }
  }
}

function relationshipPath(part: string): string {
  return posix.join(posix.dirname(part), '_rels', posix.basename(part) + '.rels')
}

function retainedParts(
  opened: OpenedPptx,
  roots: readonly string[],
  hashes = new Map<string, string>(),
): Map<string, string> {
  const parts = new Map<string, string>()
  const partHash = (path: string, bytes: Uint8Array) => {
    let value = hashes.get(path)
    if (!value) {
      value = sha(bytes)
      hashes.set(path, value)
    }
    return value
  }
  const pending = [...roots]
  while (pending.length) {
    const path = pending.pop()!
    if (parts.has(path)) continue
    const bytes = opened.archive.readBytes(path)
    if (!bytes)
      throw new SceneCompileError('RELATIONSHIP_MISSING', `Retained part missing: ${path}`)
    parts.set(path, partHash(path, bytes))
    const relPath = relationshipPath(path)
    const relBytes = opened.archive.readBytes(relPath)
    if (relBytes) parts.set(relPath, partHash(relPath, relBytes))
    for (const rel of opened.archive.readRels(path).values()) {
      if (rel.targetMode === 'External') continue
      pending.push(
        rel.target.startsWith('/')
          ? rel.target.slice(1)
          : posix.normalize(posix.join(posix.dirname(path), rel.target)),
      )
    }
  }
  return parts
}

function assertTemplateBounds(
  pageId: string,
  elementId: string,
  box: TemplateBox,
  area: TemplateBox,
): void {
  const tolerancePt = 0.01
  if (
    box.x < area.x - tolerancePt || box.y < area.y - tolerancePt ||
    box.x + box.width > area.x + area.width + tolerancePt ||
    box.y + box.height > area.y + area.height + tolerancePt
  )
    throw new SceneCompileError(
      'TEMPLATE_CONTENT_OUT_OF_BOUNDS',
      `Page ${pageId}, element ${elementId}: keep the entire object inside the template's safe area in pt ${JSON.stringify(area)}.`,
      elementId,
    )
}

function assertTemplateFrame(slide: Slide, original: Slide, retainedElements: ReadonlySet<string>) {
  const slideElements = new Set(slide.elements.map((element) => element.anchor.originalXml))
  if (
    slide.layoutPath !== original.layoutPath || slide.masterPath !== original.masterPath ||
    slide.masterSpHidden !== original.masterSpHidden || slide.bgOwn !== original.bgOwn ||
    JSON.stringify(slide.background) !== JSON.stringify(original.background) ||
    [...retainedElements].some((xml) => !slideElements.has(xml))
  )
    throw new SceneCompileError('PRESERVATION_FAILED', `Template appearance changed on ${slide.path}.`)
}

export async function compileSceneNative(
  raw: string | unknown,
  trustedLedger: TrustedLedger,
  deps: SceneNativeDeps = {},
): Promise<SceneNativeResult> {
  const scene = parseScene(raw, trustedLedger)

  const rowLedger = trustedLedger.requirements.some((req) => req.kind === 'table-row')
    ? structuredClone(trustedLedger)
    : trustedLedger
  abort(deps.signal)
  const base = deps.base
    ? {
        ...deps.base,
        bytes: deps.base.bytes.slice(),
        slideMap: { ...deps.base.slideMap },
        authorizedSlideIds: [...deps.base.authorizedSlideIds],
      }
    : undefined
  const allSlideIds = scene.slides.map((page) => page.id)
  const targets = [...(deps.targetSlideIds ?? (base ? [] : allSlideIds))]
  if (
    !targets.length ||
    new Set(targets).size !== targets.length ||
    targets.some((id) => !allSlideIds.includes(id))
  )
    throw new SceneCompileError(
      'INVALID_TARGET_SCOPE',
      'Targets must be a nonempty unique set of planned slide IDs.',
    )
  if (
    !base &&
    (targets.length !== allSlideIds.length || allSlideIds.some((id) => !targets.includes(id)))
  )
    throw new SceneCompileError(
      'BASE_REQUIRED',
      'Partial compilation requires an authorized native staging snapshot.',
    )
  if (
    base &&
    (!base.generationId ||
      !base.hostRevision ||
      base.deckId !== scene.deckId ||
      !/^[a-f0-9]{64}$/.test(base.artifactHash) ||
      sha(base.bytes) !== base.artifactHash)
  )
    throw new SceneCompileError(
      'BASE_IDENTITY_MISMATCH',
      'The native staging snapshot does not match its host-bound identity/hash.',
    )
  if (
    base &&
    (new Set(base.authorizedSlideIds).size !== base.authorizedSlideIds.length ||
      base.authorizedSlideIds.some((id) => !allSlideIds.includes(id)) ||
      targets.some((id) => !base.authorizedSlideIds.includes(id)))
  )
    throw new SceneCompileError(
      'TARGET_NOT_AUTHORIZED',
      'Only explicitly authorized generated pages may be replaced.',
    )
  const selected = new Set(targets)
  const template = deps.templateBytes ? await openPptx(deps.templateBytes) : undefined
  if (template && !template.deck.slides.length)
    throw new SceneCompileError('INVALID_CANVAS', 'Template requires at least one example slide.')
  const geometry = template ? readTemplateGeometry(template, scene.slides.length) : undefined
  if (geometry && (
    emu(geometry.canvas.width) !== emu(scene.canvas.width) ||
    emu(geometry.canvas.height) !== emu(scene.canvas.height)
  ))
    throw new SceneCompileError('INVALID_CANVAS', 'Scene canvas must match the template dimensions.')
  for (const [index, page] of scene.slides.entries()) {
    const templatePage = geometry?.pages[index]
    if (!templatePage || !selected.has(page.id)) continue
    for (const element of page.elements)
      assertTemplateBounds(page.id, element.id, element.box, templatePage.safeArea)
  }
  const templatePages = template
    ? scene.slides.map((_, index) => {
        const original = template.deck.slides[Math.min(index, template.deck.slides.length - 1)]!
        return {
          original,
          retainedElements: new Set(templateSlideElementXml(original, template.deck.size, index + 1)),
        }
      })
    : undefined
  const templateParts = template
    ? retainedParts(template, [...template.archive.entries.keys()].filter(
        (path) => /^ppt\/(?:slideMasters|slideLayouts|theme)\/(?!_rels\/).+\.xml$/.test(path),
      ))
    : new Map<string, string>()
  const images = new Map<string, ResolvedSceneAsset & { width: number; height: number }>()
  for (const asset of scene.assets) {
    if (
      !scene.slides.some(
        (s) =>
          selected.has(s.id) &&
          s.elements.some((e) => e.type === 'image' && e.assetRef === asset.id),
      )
    )
      continue
    if (!deps.resolveAsset)
      throw new SceneCompileError(
        'CAPABILITY_MISSING',
        `Asset resolver is unavailable: ${asset.resourceId}`,
      )
    const supplied = await deps.resolveAsset(asset.resourceId)
    const resolved = {
      ...supplied,
      bytes: supplied.bytes.slice(),
      ...(supplied.cropSource ? { cropSource: freezeSourceCrop(supplied.cropSource) } : {}),
    }
    abort(deps.signal)
    if (sha(resolved.bytes) !== asset.sha256)
      throw new SceneCompileError('ASSET_HASH_MISMATCH', `Asset changed: ${asset.id}`)
    const metadata = inspectSourceImage(resolved.bytes)
    if (resolved.mime !== metadata.mime)
      throw new SceneCompileError(
        'ASSET_MIME_MISMATCH',
        `Image MIME does not match its bytes: ${asset.id}`,
      )
    images.set(asset.id, { ...resolved, width: metadata.width, height: metadata.height })
  }
  const opened = base ? await openPptx(base.bytes) : (template ?? await openPptx(await createBlankPptx()))
  if (!base && template)
    need(reserveTemplateSlides(opened, scene.slides.length), 'Cannot reserve template pages.')
  if (!base && !template) setSlideSize(opened, emu(scene.canvas.width), emu(scene.canvas.height))
  if (
    opened.deck.size.cx !== emu(scene.canvas.width) ||
    opened.deck.size.cy !== emu(scene.canvas.height)
  )
    throw new SceneCompileError('INVALID_CANVAS', 'Cannot set canvas size.')
  if (!base)
    while (opened.deck.slides.length < scene.slides.length)
      need(insertBlankSlide(opened, opened.deck.slides.length - 1), 'Cannot reserve slide.')
  if (opened.deck.slides.length !== scene.slides.length)
    throw new SceneCompileError(
      'BASE_PAGE_ORDER_MISMATCH',
      'Native staging page count differs from the fixed plan.',
    )
  const slideMap = Object.fromEntries(
    scene.slides.map((page, index) => [page.id, slideDurableId(opened.deck.slides[index]!)]),
  )
  if (
    base &&
    (Object.keys(base.slideMap).length !== allSlideIds.length ||
      allSlideIds.some((id) => base.slideMap[id] !== slideMap[id]) ||
      new Set(Object.values(base.slideMap)).size !== allSlideIds.length)
  )
    throw new SceneCompileError(
      'BASE_PAGE_ORDER_MISMATCH',
      'Host slide mapping must match the full native page order exactly.',
    )
  assertRelationships(opened)
  const preserved = base
    ? retainedParts(
        opened,
        opened.deck.slides
          .filter((_, index) => !selected.has(scene.slides[index]!.id))
          .map((slide) => slide.path),
      )
    : new Map<string, string>()
  const expectedPageSources = new Map<string, SlideSourceExcerpt[]>()
  const expectedPageNotes = new Map<string, string>()
  const objectMap: NativeObjectMapping[] = []
  const diagnostics: SceneNativeResult['diagnostics'] = []
  for (const [index, page] of scene.slides.entries()) {
    if (!selected.has(page.id)) continue
    abort(deps.signal)
    const frame = templatePages?.[index]
    const templatePage = geometry?.pages[index]
    const existingSlide = opened.deck.slides[index]!
    if (frame) assertTemplateFrame(existingSlide, frame.original, frame.retainedElements)
    if (templatePage?.geometryStatus === 'partial')
      diagnostics.push({
        code: 'TEMPLATE_GEOMETRY_PARTIAL',
        slideId: page.id,
        message: 'The safe area accounts for measured template shapes. Some inherited content requires visual verification.',
      })
    if (base) {
      for (const element of [...existingSlide.elements]) {
        if (frame?.retainedElements.has(element.anchor.originalXml)) continue
        need(
          deleteElement(opened, existingSlide, element.id),
          `Cannot clear generated object ${element.id}`,
        )
      }
    }
    if (!template) setSlideBackground(opened, existingSlide, scene.tokens.background)
    const created = new Map<string, string>()
    const ordered = [...page.elements].sort((a, b) => a.z - b.z)

    for (const element of [
      ...ordered.filter((e) => e.type !== 'connector'),
      ...ordered.filter((e) => e.type === 'connector'),
    ]) {
      abort(deps.signal)
      let slide = opened.deck.slides[index]!
      const box = rect(element.box)
      let id: string
      if (element.type === 'text') {
        const runs = element.runs.map((r) => ({
          ...r,
          fontSize: element.fontSizePt,
          fontFamily: element.fontFamily,
          color: r.color ?? element.color,
          lang: 'zh-CN',
        }))
        const padding = emu(element.paddingPt ?? 0)
        const el = addElement(slide, {
          kind: 'textbox',
          offset: box,
          paragraphs: [
            {
              align: element.align,
              runs,
              ...(element.lineHeight ? { lineSpacingPct: element.lineHeight * 100 } : {}),
            },
          ],
          bodyPr: { wrap: 'square', insetsEmu: { l: padding, t: padding, r: padding, b: padding } },
        })
        id = el.id
      } else if (element.type === 'shape') {
        id = addElement(slide, {
          kind: element.shape,
          offset: box,
          fillColor: element.fill,
          ...(element.stroke
            ? { stroke: { color: element.stroke, widthEmu: emu(element.strokeWidthPt ?? 1) } }
            : {}),
        }).id
      } else if (element.type === 'table') {
        if (
          element.borderColor !== undefined &&
          Math.round((element.borderWidthPt ?? 1) * 12700) <= 0
        )
          throw new SceneCompileError(
            'CAPABILITY_MISSING',
            'Table border width must be representable as positive whole EMU.',
            element.id,
          )
        if (
          rowLedger.requirements.some(
            (req) =>
              req.kind === 'table-row' && req.slideId === page.id && req.elementId === element.id,
          ) &&
          element.headerRows !== 1
        )
          throw new SceneCompileError(
            'CAPABILITY_MISSING',
            'Source-row tables support exactly one native header row.',
            element.id,
          )
        const cellAnchor =
          element.verticalAlign === 'middle' ? 'ctr' : element.verticalAlign === 'bottom' ? 'b' : 't'
        const result = need(
          addTable(opened, index, {
            rows: element.rows.length,
            cols: element.rows[0]!.length,
            offset: box,
            colWidthsEmu: element.columnWidthsPt.map(emu),
            rowHeightsEmu: element.rows.map(() => Math.floor(box.cy / element.rows.length)),
            ...(element.verticalAlign !== undefined
              ? { cellProps: element.rows.map((row) => row.map(() => ({ anchor: cellAnchor }))) }
              : {}),
          }),
          `Cannot create table ${element.id}`,
        )
        slide = result.slide
        id = result.elementId
        need(
          editTableStyle(slide, id, {
            firstRow: element.headerRows > 0,
            ...(element.fill !== undefined ? { shadingColor: element.fill } : {}),
            ...(element.borderColor !== undefined
              ? {
                  borderPreset: 'all',
                  borderColor: element.borderColor,
                  borderWidthEmu: Math.round((element.borderWidthPt ?? 1) * 12700),
                }
              : {}),
          }),
          `Cannot write table style ${element.id}`,
        )
        if (element.headerFill !== undefined)
          need(
            editTableStyle(slide, id, {
              shadingColor: element.headerFill,
              cells: element.rows
                .slice(0, element.headerRows)
                .flatMap((row, rowIndex) => row.map((_, col) => ({ row: rowIndex, col }))),
            }),
            `Cannot write table header fill ${element.id}`,
          )
        for (const [row, cells] of element.rows.entries())
          for (const [col, value] of cells.entries()) {
            need(
              editTableCellText(
                slide,
                id,
                row,
                col,
                paras(
                  value,
                  element.fontSizePt,
                  scene.tokens.fontFamily,
                  (row < element.headerRows ? element.headerColor : undefined) ??
                    element.color ??
                    scene.tokens.foreground,
                  row < element.headerRows,
                ),
              ),
              `Cannot write table cell ${element.id}/${row}/${col}`,
            )
          }
      } else if (element.type === 'chart') {
        const data = need(
          scene.datasets.find((d) => d.id === element.dataRef),
          `Dataset missing: ${element.dataRef}`,
        )
        if (element.chartType === 'scatter')
          throw new SceneCompileError(
            'CAPABILITY_MISSING',
            'Scatter series with independent x values are not supported by this compiler.',
            element.id,
          )
        if (data.series.some((s) => s.values.some((v) => v === null)))
          throw new SceneCompileError(
            'CAPABILITY_MISSING',
            'Chart datasets with missing values require an explicit supported gap representation.',
            element.id,
          )
        if (
          element.chartType === 'pie' &&
          (element.valueAxisMin !== undefined || element.valueAxisMax !== undefined)
        )
          throw new SceneCompileError(
            'CAPABILITY_MISSING',
            'Pie charts do not have a value axis for explicit bounds.',
            element.id,
          )
        const result = need(
          addChart(opened, index, {
            kind:
              element.chartType === 'column' || element.chartType === 'bar'
                ? 'bar'
                : element.chartType,
            barDir: element.chartType === 'bar' ? 'bar' : 'col',
            categories: data.categories,
            series: data.series.map((s) => ({ name: s.name, values: s.values as number[] })),
            offset: box,
            legendPos: element.showLegend ? 'b' : 'none',
            catAxisTitle: element.categoryAxisTitle,
            valAxisTitle: element.valueAxisTitle ?? data.unit,
            ...(element.title !== undefined ? { title: element.title } : {}),
            ...(element.dataLabels !== undefined ? { dataLabels: element.dataLabels } : {}),
            ...(element.valueAxisMin !== undefined ? { valueAxisMin: element.valueAxisMin } : {}),
            ...(element.valueAxisMax !== undefined ? { valueAxisMax: element.valueAxisMax } : {}),
            ...(element.categoryAxisReversed !== undefined
              ? {
                  categoryAxisReversed: element.categoryAxisReversed,
                  ...(element.categoryAxisReversed ? { valueAxisCrosses: 'max' } : {}),
                }
              : {}),
            textColor: scene.tokens.foreground,
            fontSizePt: element.fontSizePt ?? scene.tokens.bodyPt,
            fontFamily: element.fontFamily ?? scene.tokens.fontFamily,
            colorScheme: [...new Set([scene.tokens.accent.toUpperCase(), ...CHART_SERIES_COLORS])],
          }),
          `Cannot create chart ${element.id}`,
        )
        id = result.elementId
      } else if (element.type === 'image') {
        const asset = need(images.get(element.assetRef), `Asset missing: ${element.assetRef}`)
        const source = scene.assets.find((item) => item.id === element.assetRef)!
        const preservedCrop = source.preserveOriginal ? asset.cropSource : undefined
        if (
          preservedCrop?.tile ||
          (preservedCrop?.fillRect &&
            Object.values(preservedCrop.fillRect).some((value) => value !== 0))
        )
          throw new SceneCompileError(
            'CAPABILITY_MISSING',
            'Original tiled or inset fill placement requires a validated native fill compiler; source pixels and metadata remain available.',
            element.id,
          )
        const extension = {
          'image/png': 'png',
          'image/jpeg': 'jpg',
          'image/gif': 'gif',
          'image/webp': 'webp',
          'image/bmp': 'bmp',
          'image/tiff': 'tif',
        }[asset.mime]
        const aspect = asset.width / asset.height,
          frameAspect = box.cx / box.cy
        let destination = box
        if (!preservedCrop && element.fit === 'contain') {
          const width = aspect > frameAspect ? box.cx : box.cy * aspect
          const height = aspect > frameAspect ? box.cx / aspect : box.cy
          destination = {
            x: Math.round(box.x + (box.cx - width) / 2),
            y: Math.round(box.y + (box.cy - height) / 2),
            cx: Math.round(width),
            cy: Math.round(height),
          }
        }
        const picture = need(
          addPicture(opened, slide, {
            bytes: asset.bytes,
            ext: extension,
            offset: destination,
            descr: element.alt,
          }),
          `Cannot create image ${element.id}`,
        )
        id = picture.id
        if (preservedCrop) {
          need(
            editPictureSrcRect(
              slide,
              id,
              preservedCrop.srcRect ? { ...preservedCrop.srcRect } : null,
            ),
            `Cannot preserve original crop ${element.id}`,
          )
          picture.transform.rot = Math.round(preservedCrop.rotationDegrees * 60000)
          picture.transform.flipH = preservedCrop.flipH
          picture.transform.flipV = preservedCrop.flipV
          picture.dirtyTransform = true
          if (preservedCrop.opacity !== undefined) {
            picture.opacity = preservedCrop.opacity
            picture.anchor.originalXml = picture.anchor.originalXml.replace(
              /<a:blip\b([^>]*)\/>/,
              `<a:blip$1><a:alphaModFix amt="${Math.round(preservedCrop.opacity * 100000)}"/></a:blip>`,
            )
          }
          if (preservedCrop.coordinateSpace === 'group' || preservedCrop.groupChain?.length)
            diagnostics.push({
              code: 'SOURCE_GROUP_RELAYOUT',
              slideId: page.id,
              elementId: element.id,
              message:
                'Original pixels and leaf crop/flip/rotation are preserved; the new layout places this independent asset in its Scene frame rather than reconstructing the source group.',
            })
        } else if (element.fit === 'cover') {
          const cropX = aspect > frameAspect ? (1 - frameAspect / aspect) / 2 : 0
          const cropY = aspect < frameAspect ? (1 - aspect / frameAspect) / 2 : 0
          need(
            editPictureSrcRect(slide, id, { l: cropX, r: cropX, t: cropY, b: cropY }),
            `Cannot crop image ${element.id}`,
          )
        }
      } else if (element.type === 'equation') {
        const original = deps.resolveWordEquation?.(page.id, element.id)
        if (original) {
          try {
            const run = originalWordEquationRun(original.omml, { fontSizePt: element.fontSizePt, color: element.color })
            id = addElement(slide, {
              kind: 'textbox',
              offset: box,
              paragraphs: [{
                align: 'center',
                // PowerPoint sizes editable OMML from the paragraph default, not the fallback run.
                defRPr: { fontSize: element.fontSizePt, latinFont: 'Cambria Math' },
                runs: [run],
              }],
            }).id
          } catch (err) {
            throw new SceneCompileError('EQUATION_UNSUPPORTED', err instanceof Error ? err.message : 'Unsupported Word OMML', element.id)
          }
        } else {
          const result = runTxn(opened, {
            ops: [{ op: 'insertEquation', target: { slide: index }, latex: element.latex, box }],
          })
          if (!result.applied)
            throw new SceneCompileError(
              'EQUATION_UNSUPPORTED',
              result.failures?.map((f) => f.error).join('; ') ?? 'Equation conversion failed.',
              element.id,
            )
          id = need(
            result.records?.[0]?.created?.[0],
            `Equation has no native identity: ${element.id}`,
          )
        }
        const equation = opened.deck.slides[index]!.elements.find((e) => e.id === id) as TextElement
        for (const p of equation.text?.paragraphs ?? [])
          for (const run of p.runs) {
            run.fontSize = element.fontSizePt
            run.color = element.color
            run.fontFamily = scene.tokens.fontFamily
          }
        diagnostics.push({
          code: 'EQUATION_PREVIEW_REQUIRED',
          slideId: page.id,
          elementId: element.id,
          message:
            'OMML is editable; the built-in render tree uses linear fallback. A typeset preview check is required before visual acceptance.',
        })
      } else {
        if (
          !Number.isFinite(box.cx) ||
          !Number.isFinite(box.cy) ||
          box.cx < 0 ||
          box.cy < 0 ||
          (box.cx === 0 && box.cy === 0)
        )
          throw new SceneCompileError(
            'CAPABILITY_MISSING',
            'At least one connector axis must be representable as positive whole EMU.',
            element.id,
          )
        const fromId = need(
          created.get(element.fromId),
          `Connector source missing: ${element.fromId}`,
        )
        const toId = need(created.get(element.toId), `Connector target missing: ${element.toId}`)
        const from = need(
          slide.elements.find((e) => matchesElementRef(e, fromId)),
          `Native connector source missing: ${element.fromId}`,
        )
        const to = need(
          slide.elements.find((e) => matchesElementRef(e, toId)),
          `Native connector target missing: ${element.toId}`,
        )
        const connector = addElement(slide, {
          kind:
            element.routing === 'orthogonal'
              ? element.arrowEnd
                ? 'lineBentArrow'
                : 'lineBent'
              : element.arrowEnd
                ? 'lineArrow'
                : 'line',
          offset: box,
          stroke: { color: element.color, widthEmu: emu(element.widthPt) },
        })
        id = connector.id
        const spid = (e: SlideElement) =>
          Number(/<p:cNvPr\b[^>]*\bid="(\d+)"/.exec(e.anchor.originalXml)?.[1])
        const anchor = (side: string) =>
          side === 'auto' ? 'right' : (side as 'left' | 'right' | 'top' | 'bottom')
        need(
          setElementConnection(slide, id, {
            start: { id: spid(from), idx: connectionSiteForSide(from, anchor(element.fromAnchor)) },
            end: {
              id: spid(to),
              idx: connectionSiteForSide(
                to,
                element.toAnchor === 'auto' ? 'left' : element.toAnchor,
              ),
            },
          }),
          `Cannot attach connector ${element.id}`,
        )
      }
      const native = need(
        opened.deck.slides[index]!.elements.find((e) => e.id === id),
        `Native object missing: ${element.id}`,
      )
      const stable = elementDurableId(native) ?? id
      created.set(element.id, stable)
      objectMap.push({
        slideId: page.id,
        nativeSlideId: slideDurableId(opened.deck.slides[index]!),
        semanticId: element.id,
        nativeId: stable,
        kind: element.type,
      })
    }
    const pageNative = opened.deck.slides[index]!
    const zOrder = new Map(ordered.map((e, z) => [created.get(e.id), z]))
    pageNative.elements.sort(
      (a, b) =>
        (zOrder.get(elementDurableId(a) ?? a.id) ?? -1) -
        (zOrder.get(elementDurableId(b) ?? b.id) ?? -1),
    )
    const citations = slideSourceExcerpts(trustedLedger, page, deps.resolveClaimSource)
    const boundExcerpts = deps.pageSources && Object.hasOwn(deps.pageSources, page.id)
      ? deps.pageSources[page.id]!
      : []
    for (const item of boundExcerpts) {
      const research = readResearchLocation(item.research)
      const excerpt = item.excerpt.slice(0, 1200)
      if (research && !citations.some(entry =>
        entry.excerpt === excerpt && entry.research?.sourcePath === research.sourcePath &&
        entry.research.sha256 === research.sha256 && entry.research.anchor === research.anchor,
      )) {
        citations.push({ document: research.sourcePath.split('/').at(-1)!, excerpt, research })
      }
    }
    const verifiedPassages = citations.filter(citation => citation.research)
    const verifiedAssets: AcademicAssetEvidence[] = []
    for (const element of page.elements) {
      let location: ResearchLocation | undefined
      switch (element.type) {
        case 'image': location = images.get(element.assetRef)?.research; break
        case 'chart': location = deps.resolveDatasetSource?.(element.dataRef); break
        case 'equation': location = deps.resolveWordEquation?.(page.id, element.id)?.research; break
        case 'table': {
          location = deps.resolveTableSource?.(page.id, element.id)
          if (location) break
          const row = trustedLedger.requirements.find(requirement => requirement.kind === 'table-row' &&
            requirement.slideId === page.id && requirement.elementId === element.id)
          if (row?.kind === 'table-row') location = deps.resolveClaimSource?.(row.sourceId)
          break
        }
      }
      const research = readResearchLocation(location)
      if (research && !citations.some(item => item.research?.sourcePath === research.sourcePath && item.research.anchor === research.anchor && item.research.label === research.label))
        citations.push({ document: research.sourcePath.split('/').at(-1)!, excerpt: research.label ?? '', research })
      if (!research || trustedLedger.sourceStatus !== 'source-grounded') continue
      if (element.type === 'chart') {
        const data = trustedLedger.datasets.find(dataset => dataset.id === element.dataRef)
        if (data) verifiedAssets.push({ kind: 'chart', data, source: research })
      } else if (element.type === 'image' || element.type === 'equation' || element.type === 'table') {
        verifiedAssets.push({ kind: element.type, source: research })
      }
    }
    if (citations.length > 48) throw new SceneCompileError('INVALID_SCENE', 'A slide exceeds its source citation budget')
    expectedPageSources.set(page.id, citations)
    pageNative.bodySuffix = setSlideSourceExcerpts(pageNative.bodySuffix, citations)
    pageNative.structureDirty = true
    const sources = page.notes.sourceIds
      .map((id) => scene.sources.find((s) => s.id === id)!)
      .map(publishedSourceReference)
      .join('\n')
    const notes = deps.academicNotes || page.notes.academic
      ? buildAcademicSlideNotes(page, verifiedPassages, sources, verifiedAssets).text
      : page.notes.text + (sources ? '\n\n' + sources : '')
    expectedPageNotes.set(page.id, notes.replace(/\n+$/, ''))
    need(setSlideNotes(opened, index, notes), `Cannot write notes: ${page.id}`)

    const animItems = (page.animations ?? []).map((anim) => ({
      sourceId: need(created.get(anim.elementId), `Animation target missing: ${anim.elementId}`),
      effect: anim.effect,
      trigger: anim.trigger,
      durationMs: anim.durationMs,
      delayMs: anim.delayMs,
      ...(anim.direction !== undefined ? { direction: anim.direction } : {}),
      ...(anim.paragraph !== undefined ? { paragraph: anim.paragraph } : {}),
      ...(anim.motionPath !== undefined ? { motionPath: anim.motionPath } : {}),
    }))
    if (animItems.length > 0 || base) {
      const animResult = runTxn(opened, {
        ops: [{ op: 'setAnimations', target: { slide: index }, items: animItems }],
      })
      if (!animResult.applied)
        throw new SceneCompileError(
          'ANIMATION_WRITE_FAILED',
          animResult.failures?.map((f) => f.error).join('; ') ?? `Cannot write animations: ${page.id}`,
        )
    }
  }
  abort(deps.signal)
  const bytes = await savePptx(opened)
  const reopened = await openPptx(bytes)
  assertRelationships(reopened)
  for (const [path, fingerprint] of templateParts) {
    const data = reopened.archive.readBytes(path)
    if (!data || sha(data) !== fingerprint)
      throw new SceneCompileError('PRESERVATION_FAILED', `A template dependency changed: ${path}`)
  }
  for (const [path, fingerprint] of preserved) {
    const bytes = reopened.archive.readBytes(path)
    if (!bytes || sha(bytes) !== fingerprint)
      throw new SceneCompileError(
        'PRESERVATION_FAILED',
        `An unselected page dependency changed: ${path}`,
      )
  }
  for (const [index, page] of scene.slides.entries()) {
    if (!selected.has(page.id)) continue
    const slide = reopened.deck.slides[index]!
    const frame = templatePages?.[index]
    if (frame) assertTemplateFrame(slide, frame.original, frame.retainedElements)
    const excerpts = readSlideSourceExcerpts(slide.originalXml)
    if (JSON.stringify(excerpts) !== JSON.stringify(expectedPageSources.get(page.id)))
      throw new SceneCompileError('SOURCE_READBACK_FAILED', page.id)
    if (getSlideNotes(reopened.archive, slide.path) !== expectedPageNotes.get(page.id))
      throw new SceneCompileError('NOTES_READBACK_FAILED', page.id)
    for (const element of page.elements) {
      const mapping = objectMap.find((m) => m.slideId === page.id && m.semanticId === element.id)!
      const native = need(
        slide.elements.find((e) => matchesElementRef(e, mapping.nativeId)),
        `Object lost after serialization: ${element.id}`,
      )
      const templatePage = geometry?.pages[index]
      const paintedBounds = templatePage ? templateElementBounds(native) : undefined
      if (templatePage && paintedBounds)
        assertTemplateBounds(page.id, element.id, paintedBounds, templatePage.safeArea)
      if (
        element.type === 'text' &&
        nativeText(native) !== element.runs.map((r) => r.text).join('')
      )
        throw new SceneCompileError('NATIVE_READBACK_FAILED', `Text changed: ${element.id}`)
      if (element.type === 'chart') {
        const data = scene.datasets.find((d) => d.id === element.dataRef)!
        if (
          native.type !== 'chart' ||
          JSON.stringify(native.chart.categories) !== JSON.stringify(data.categories) ||
          JSON.stringify(native.chart.series.map((s) => ({ name: s.name, values: s.values }))) !==
            JSON.stringify(data.series.map((s) => ({ name: s.name, values: s.values })))
        )
          throw new SceneCompileError('NATIVE_READBACK_FAILED', `Chart changed: ${element.id}`)
        if (
          native.type === 'chart' &&
          ((element.title !== undefined && native.chart.title !== element.title) ||
            (element.dataLabels !== undefined && !!native.chart.dataLabels !== element.dataLabels))
        )
          throw new SceneCompileError(
            'NATIVE_READBACK_FAILED',
            `Chart title or data labels changed: ${element.id}`,
            element.id,
          )
        if (
          native.type === 'chart' &&
          element.categoryAxisReversed !== undefined &&
          (!!native.chart.catAxis?.reversed !== element.categoryAxisReversed ||
            native.chart.valAxis?.crosses !== (element.categoryAxisReversed ? 'max' : undefined))
        )
          throw new SceneCompileError(
            'NATIVE_READBACK_FAILED',
            `Chart category axis direction or crossing changed: ${element.id}`,
            element.id,
          )
        if (
          native.type === 'chart' &&
          native.chart.defaultTextColor?.toUpperCase() !== scene.tokens.foreground.toUpperCase()
        )
          throw new SceneCompileError(
            'NATIVE_READBACK_FAILED',
            `Chart text color changed: ${element.id}`,
            element.id,
          )
        if (
          native.type === 'chart' &&
          (native.chart.defaultTextPt !==
            Math.round((element.fontSizePt ?? scene.tokens.bodyPt) * 100) / 100 ||
            native.chart.fontFamily !== (element.fontFamily ?? scene.tokens.fontFamily))
        )
          throw new SceneCompileError(
            'NATIVE_READBACK_FAILED',
            `Chart typography changed: ${element.id}`,
            element.id,
          )
      }
      if (element.type === 'table') {
        if (native.type !== 'table')
          throw new SceneCompileError(
            'NATIVE_READBACK_FAILED',
            `Table lost: ${element.id}`,
            element.id,
          )
        assertNativeTableReadback(scene, rowLedger, page, element, native, slide)
      }
      if (element.type === 'equation' && !native.anchor.originalXml.includes('m:oMath'))
        throw new SceneCompileError('NATIVE_READBACK_FAILED', `OMML missing: ${element.id}`)
      if (element.type === 'image') {
        const source = scene.assets.find((item) => item.id === element.assetRef)!
        const asset = images.get(element.assetRef)!
        if (
          native.type !== 'picture' ||
          !reopened.archive.readBytes(native.mediaRef) ||
          sha(reopened.archive.readBytes(native.mediaRef)!) !== source.sha256
        )
          throw new SceneCompileError(
            'NATIVE_READBACK_FAILED',
            `Original image bytes changed: ${element.id}`,
          )
        if (source.preserveOriginal && asset.cropSource) {
          const crop = asset.cropSource
          const expected = crop.srcRect ?? { l: 0, t: 0, r: 0, b: 0 },
            actual = native.srcRect ?? { l: 0, t: 0, r: 0, b: 0 }
          if (
            Object.keys(expected).some(
              (key) =>
                Math.abs(
                  expected[key as keyof typeof expected] - actual[key as keyof typeof actual],
                ) > 0.00001,
            ) ||
            native.transform.rot !== Math.round(crop.rotationDegrees * 60000) ||
            native.transform.flipH !== crop.flipH ||
            native.transform.flipV !== crop.flipV ||
            (crop.opacity !== undefined && Math.abs((native.opacity ?? 1) - crop.opacity) > 0.00001)
          )
            throw new SceneCompileError(
              'NATIVE_READBACK_FAILED',
              `Original image crop/transform changed: ${element.id}`,
            )
        }
      }
      if (element.type === 'connector' && (!native.connection?.start || !native.connection.end))
        throw new SceneCompileError(
          'NATIVE_READBACK_FAILED',
          `Connector endpoints missing: ${element.id}`,
        )
    }

    const expectedAnims = page.animations ?? []
    const actualAnims = getSlideAnimations(slide)
    if (actualAnims.length !== expectedAnims.length)
      throw new SceneCompileError(
        'NATIVE_READBACK_FAILED',
        `Animation count mismatch on ${page.id}: expected ${expectedAnims.length}, got ${actualAnims.length}`,
      )

    for (const [animIdx, expected] of expectedAnims.entries()) {
      const actual = actualAnims[animIdx]!
      const mapping = objectMap.find((m) => m.slideId === page.id && m.semanticId === expected.elementId)
      const native = mapping
        ? slide.elements.find((e) => matchesElementRef(e, mapping.nativeId))
        : undefined
      const expectedSpid = native ? elementSpid(native) : null
      const expectedEffect = expected.effect === 'wipeDown' ? 'wipe' : expected.effect
      const expectedDirection =
        expected.effect === 'wipeDown'
          ? 'top'
          : expected.direction === 'bottom'
            ? undefined
            : expected.direction
      if (
        expectedSpid == null ||
        actual.spid !== expectedSpid ||
        actual.effect !== expectedEffect ||
        actual.direction !== expectedDirection ||
        actual.trigger !== expected.trigger ||
        actual.durationMs !== expected.durationMs ||
        actual.delayMs !== expected.delayMs ||
        actual.paragraph !== expected.paragraph ||
        actual.motionPath !== expected.motionPath
      ) {
        throw new SceneCompileError(
          'NATIVE_READBACK_FAILED',
          `Animation readback mismatch on ${page.id}[${animIdx}] (${expected.elementId})`,
          expected.elementId,
        )
      }
    }
  }
  const cache = base && (!deps.metrics || deps.fontManifestHash) ? deps.renderTreeCache : undefined
  const globalParts = cache
    ? ['ppt/presentation.xml', 'ppt/_rels/presentation.xml.rels', 'ppt/tableStyles.xml']
        .map((path) => [path, reopened.archive.readBytes(path) ? sha(reopened.archive.readBytes(path)!) : null])
    : []
  const partHashes = new Map<string, string>()
  const renderTrees = reopened.deck.slides.map((slide, index) => {
    const slideId = scene.slides[index]!.id
    const normalized = cache ? normalizeRenderSourceIds(slide) : undefined
    const key = cache && sha(canonical({
      deckId: scene.deckId,
      generationId: base!.generationId,
      hostRevision: base!.hostRevision,
      slideId,
      slideNo: index + 1,
      size: reopened.deck.size,
      fitWidthPx: (scene.canvas.width * 4) / 3,
      fontManifestHash: deps.fontManifestHash ?? null,
      metrics: deps.metrics && deps.renderMetricsCacheKey
        ? `host:${deps.renderMetricsCacheKey}`
        : `identity:${cache.identity(deps.metrics)}`,
      media: cache.identity(deps.renderMediaResolver),
      globalParts,
      slide: normalized!.slide,
      parts: [...retainedParts(reopened, [slide.path], partHashes)].sort(([a], [b]) => a.localeCompare(b)),
    }))
    const cached = key ? cache!.get(key) : undefined
    if (cached && rebindRenderSourceIds(cached.tree, cached.sourceIds, normalized!.sourceIds))
      return { slideId, tree: cached.tree, ...(cached.mediaOwner ? { mediaOwner: cached.mediaOwner } : {}) }
    const media = deps.renderMediaResolver?.(reopened, slide.path)
    const entry: CachedSceneRenderTree = {
      sourceIds: normalized?.sourceIds ?? [],
      tree: buildRenderSlide(slide, reopened.deck.size, {
        fitWidthPx: (scene.canvas.width * 4) / 3,
        metrics: deps.metrics,
        ...(media ? { media } : {}),
        slideNo: index + 1,
        defaultEaLang: 'sc',
      }),
      ...(media ? { mediaOwner: reopened } : {}),
    }
    if (key) cache!.set(key, entry)
    return { slideId, tree: entry.tree, ...(entry.mediaOwner ? { mediaOwner: entry.mediaOwner } : {}) }
  })
  abort(deps.signal)
  return {
    stageOnly: true,
    scene,
    opened: reopened,
    bytes,
    sceneHash: sha(canonical(scene)),
    artifactHash: sha(bytes),
    objectMap,
    compiledSlideIds: allSlideIds.filter((id) => selected.has(id)),
    slideMap,
    renderTrees,
    diagnostics,
    checks: {
      nativeReadback: 'passed',
      serializedReopen: 'passed',
      relationships: 'passed',
      notes: 'passed',
      pixelRender: 'not-run',
      visualReview: 'not-run',
      fontMeasurement: deps.metrics ? 'host-provided' : 'heuristic',
      preservedParts: base || template ? 'passed' : 'not-applicable',
    },
  }
}
