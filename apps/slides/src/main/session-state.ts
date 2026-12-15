import { BrowserWindow, webContents } from 'electron'
import type { WebContents } from 'electron'
import { join } from 'node:path'
import { randomUUID } from 'node:crypto'
import {
  materializeSlide,
  openPptx,
  parseClrMap,
  parseTheme,
  resolveSchemeColor,
  type OpenedPptx,
  type Slide,
  type SlideElement,
  type TextElement,
} from '@neuprose/pptx-engine'
import {
  buildRenderSlide,
  type FontMetricsProvider,
  type RenderSlide,
} from '@neuprose/pptx-render'
import { createSystemFontMetrics, resetFontRegistry } from './fonts'
import { tiffToPng } from './tiff-decode'
import { neutralizeJpegOrientation } from './jpeg-orientation'
import { displayMime } from './media-mime'
import type { NativeDraftPreview, ResearchDemoGuidePages, SlideEvidenceStatus, SlideUpdate } from '../shared/ipc'
import type { NativeDraftPreviewState } from './native-draft-preview'

export interface RuntimePaths {
  preloadPath: string
  rendererDevUrl?: string | undefined
  rendererFilePath?: string | undefined

  openEvidence?: (deckPath: string, source: import('@neuprose/pipelines/slides').ResearchLocation, sender: WebContents) => Promise<SlideEvidenceStatus>
  researchDemoGuide?: (deckPath: string) => ResearchDemoGuidePages | null
  openGeneratedPath?: (path: string) => boolean
}

export const runtime: RuntimePaths = {
  preloadPath: join(__dirname, '../preload/index.js'),
  rendererDevUrl: process.env.ELECTRON_RENDERER_URL,
  rendererFilePath: join(__dirname, '../renderer/index.html'),
}

export function configureSlidesRuntime(paths: RuntimePaths): void {
  runtime.preloadPath = paths.preloadPath
  runtime.rendererDevUrl = paths.rendererDevUrl
  runtime.rendererFilePath = paths.rendererFilePath
  runtime.openEvidence = paths.openEvidence
  runtime.researchDemoGuide = paths.researchDemoGuide
  runtime.openGeneratedPath = paths.openGeneratedPath
}

export interface Session {
  path: string
  opened: OpenedPptx

  nativeSaveNeedsReopen?: string
  nativeSaveCommittedPath?: string
  nativeDiskBaseline?: { path: string; sha256: string }

  presentationPublication?: PresentationPublication

  nativeDraftPreviewState?: NativeDraftPreviewState
  nativeDraftPreviewBroadcast?: {
    frame: NativeDraftPreview | null
    state?: NativeDraftPreviewState
    agentRevision: number
    opened: OpenedPptx
    isCurrent?: () => boolean
  }

  agentRevision?: number
  fitWidthPx: number
  undoStack: HistorySnapshot[]
  redoStack: HistorySnapshot[]

  historyBatch?: {
    depth: number
    undoStart: number
    before: HistorySnapshot
  }

  aiSnapshots?: Map<number, HistorySnapshot>

  metaDirty?: boolean

  metaRev?: number

  transformPreview?: boolean

  previewRedo?: HistorySnapshot[]

  masterEdit?: { partPath: string; slide: Slide } | null

  historyNotifyScheduled?: boolean

  deckBroadcastScheduled?: boolean

  forceDeckBroadcast?: boolean

  deckBroadcastUpdates?: Array<SlideUpdate | null>

  opSeq?: number

  opLog?: OpLogEntry[]
}
export interface PresentationPublication {
  draftId: string
  nativeRef: string
  draftRevision: number
  publicationRevision: string
}
export const sessions = new Map<number, Session>()

export function markMetaDirty(session: Session): void {
  clearNativeDraftPreview(session)
  session.agentRevision = (session.agentRevision ?? 0) + 1
  session.metaDirty = true
  session.metaRev = (session.metaRev ?? 0) + 1
}

export interface OpLogEntry {
  seq: number
  source: 'edit' | 'batch' | 'script' | 'generate' | 'reset'
  ops: Array<{ op: { op: string; [k: string]: unknown }; slideId?: string; created?: string[] }>
}
const OP_LOG_MAX = 200

export function journalOps(
  session: Session,
  source: Exclude<OpLogEntry['source'], 'reset'>,
  records: Array<{
    op: { op: string; [k: string]: unknown }
    slideId?: string
    created?: string[]
  }>,
): void {
  if (records.length === 0) return
  const seq = (session.opSeq = (session.opSeq ?? 0) + 1)
  const log = (session.opLog ??= [])
  log.push({
    seq,
    source,
    ops: records.map((r) => ({
      op: r.op,
      ...(r.slideId ? { slideId: r.slideId } : {}),
      ...(r.created ? { created: r.created } : {}),
    })),
  })
  while (log.length > OP_LOG_MAX) log.shift()
}

export interface HistorySnapshot {
  slides: Slide[]
  entries: Map<string, Uint8Array>
  size: { cx: number; cy: number }

  metaDirty: boolean
  presentationPublication?: PresentationPublication
}
const MAX_HISTORY = 50

function trimHistory(stack: HistorySnapshot[]): void {
  while (stack.length > MAX_HISTORY) stack.shift()
}

export function takeSnapshot(session: Session): HistorySnapshot {
  return {
    slides: structuredClone(session.opened.deck.slides),
    entries: new Map(session.opened.archive.entries),
    size: { ...session.opened.deck.size },
    metaDirty: !!session.metaDirty,
    ...(session.presentationPublication ? { presentationPublication: { ...session.presentationPublication } } : {}),
  }
}

function cloneSnapshot(snap: HistorySnapshot): HistorySnapshot {
  return {
    slides: structuredClone(snap.slides),
    entries: new Map(snap.entries),
    size: { ...snap.size },
    metaDirty: snap.metaDirty,
    ...(snap.presentationPublication ? { presentationPublication: { ...snap.presentationPublication } } : {}),
  }
}

export function scheduleHistoryNotify(session: Session): void {
  if (session.historyNotifyScheduled) return
  session.historyNotifyScheduled = true
  setImmediate(() => {
    session.historyNotifyScheduled = false
    pruneMediaSources(session)

    for (const id of attachedIds(session)) {
      webContents.fromId(id)?.send('slides:history-changed', {
        canUndo: session.undoStack.length > 0,
        canRedo: session.redoStack.length > 0,
      })
    }
  })
}

export function attachedIds(session: Session): number[] {
  const ids: number[] = []
  for (const [id, s] of sessions) if (s === session) ids.push(id)
  return ids
}

export const viewerWcIds = new Set<number>()

export function editorAttachedIds(session: Session): number[] {
  return attachedIds(session).filter((id) => !viewerWcIds.has(id))
}

export function scheduleDeckBroadcast(session: Session, includeSingleEditor = false): void {
  clearNativeDraftPreview(session)
  if (includeSingleEditor) session.forceDeckBroadcast = true
  ;(session.deckBroadcastUpdates ??= []).push(null)
  if (session.deckBroadcastScheduled) return
  session.deckBroadcastScheduled = true
  setImmediate(() => {
    session.deckBroadcastScheduled = false
    const updates = session.deckBroadcastUpdates ?? []
    session.deckBroadcastUpdates = undefined
    const ids = attachedIds(session)
    const force = session.forceDeckBroadcast
    session.forceDeckBroadcast = false
    if (!ids.length || (ids.length < 2 && !force)) return
    const last = updates.at(-1)
    const partial = last && updates.every((update) => update !== null)
    const changed = new Map<string | undefined, RenderSlide>()
    if (partial) {
      for (const update of updates) {
        for (const slide of update!.slides) changed.set(slide.partPath, slide)
      }
    }
    const payload = {
      ...(partial ? { order: last.order } : {}),
      slides: partial
        ? [...changed.values()].filter((s) => last.order.includes(s.partPath!))
        : buildAllRenderSlides(session.opened, session.fitWidthPx),
      size: { cx: session.opened.deck.size.cx, cy: session.opened.deck.size.cy },
    }
    for (const id of ids) webContents.fromId(id)?.send('slides:deck-changed', payload)
  })
}

export function broadcastProgressiveSlidesPreview(
  session: Session,
  slides: RenderSlide[],
  size?: { cx: number; cy: number },
): void {
  const ids = attachedIds(session)
  if (!ids.length || !slides.length) return
  const payload = {
    slides,
    size: size ?? { cx: session.opened.deck.size.cx, cy: session.opened.deck.size.cy },
  }
  for (const id of ids) webContents.fromId(id)?.send('slides:deck-changed', payload)
}

function queueNativeDraftPreview(
  session: Session,
  frame: NativeDraftPreview | null,
  state?: NativeDraftPreviewState,
  isCurrent?: () => boolean,
): void {
  const queued = session.nativeDraftPreviewBroadcast
  const next = {
    frame, state, agentRevision: session.agentRevision ?? 0, opened: session.opened, isCurrent,
  }
  session.nativeDraftPreviewBroadcast = next
  if (queued) return
  setImmediate(() => {
    const pending = session.nativeDraftPreviewBroadcast
    session.nativeDraftPreviewBroadcast = undefined
    if (!pending) return
    let current: boolean
    try {
      current = pending.isCurrent?.() ?? true
    } catch {
      current = false
    }
    if (pending.frame && (!current || session.nativeDraftPreviewState !== pending.state ||
        pending.state?.runId !== pending.frame.runId ||
        pending.state?.draftId !== pending.frame.draftId ||
        pending.state?.latestRevision !== pending.frame.revision ||
        pending.agentRevision !== (session.agentRevision ?? 0) ||
        pending.opened !== session.opened)) {
      if (session.nativeDraftPreviewState === pending.state && pending.state) {
        pending.state.visible = false
        for (const id of editorAttachedIds(session))
          webContents.fromId(id)?.send('slides:native-draft-preview', null)
      }
      return
    }
    for (const id of editorAttachedIds(session))
      webContents.fromId(id)?.send('slides:native-draft-preview', pending.frame)
  })
}

export function broadcastNativeDraftPreview(
  session: Session,
  preview: NativeDraftPreview,
  isCurrent?: () => boolean,
): boolean {
  const ids = editorAttachedIds(session)
  const state = session.nativeDraftPreviewState
  if (!ids.length || !preview.pages.length || !state || state.runId !== preview.runId ||
      state.draftId !== preview.draftId || state.latestRevision !== preview.revision) return false
  state.visible = true
  queueNativeDraftPreview(session, preview, state, isCurrent)
  return true
}

export function clearNativeDraftPreview(session: Session, runId?: string): void {
  const state = session.nativeDraftPreviewState
  if (!state || (runId !== undefined && state.runId !== runId)) return
  hideNativeDraftPreview(session)
  session.nativeDraftPreviewState = undefined
}

export function hideNativeDraftPreview(session: Session): void {
  const state = session.nativeDraftPreviewState
  if (!state?.visible) return
  state.visible = false
  queueNativeDraftPreview(session, null)
}

export async function openAndBuildProgressiveSlides(
  bytes: Uint8Array,
  fitWidthPx: number,
): Promise<{ opened: OpenedPptx; slides: RenderSlide[]; size: { cx: number; cy: number } }> {
  const opened = await openPptx(bytes)
  return {
    opened,
    slides: buildAllRenderSlides(opened, fitWidthPx),
    size: { cx: opened.deck.size.cx, cy: opened.deck.size.cy },
  }
}

export function pushHistory(session: Session): void {
  clearNativeDraftPreview(session)
  session.agentRevision = (session.agentRevision ?? 0) + 1
  session.undoStack.push(takeSnapshot(session))
  trimHistory(session.undoStack)
  session.redoStack = []
  scheduleHistoryNotify(session)
}

export function beginHistoryBatch(session: Session): void {
  if (session.historyBatch) {
    session.historyBatch.depth += 1
    return
  }
  session.historyBatch = {
    depth: 1,
    undoStart: session.undoStack.length,
    before: takeSnapshot(session),
  }
}

export function endHistoryBatch(session: Session): HistorySnapshot | null {
  const batch = session.historyBatch
  if (!batch) return null
  batch.depth -= 1
  if (batch.depth > 0) return null
  session.historyBatch = undefined
  if (session.undoStack.length <= batch.undoStart) return null
  session.undoStack.splice(batch.undoStart)
  session.undoStack.push(batch.before)
  trimHistory(session.undoStack)
  scheduleHistoryNotify(session)
  return batch.before
}

export function carryHistoryForReplacement(
  previous: Session | undefined,
  replacement: Session,
): void {
  if (!previous) return
  replacement.agentRevision = (previous.agentRevision ?? 0) + 1
  pushHistory(previous)
  replacement.undoStack = previous.undoStack
  replacement.redoStack = previous.redoStack
  replacement.historyBatch = previous.historyBatch
  replacement.aiSnapshots = previous.aiSnapshots
  scheduleHistoryNotify(replacement)
}

const MAX_AI_SNAPSHOTS = 20
let nextAiSnapshotId = 1

export function registerAiSnapshot(session: Session, snap: HistorySnapshot): number {
  const map = (session.aiSnapshots ??= new Map())
  const id = nextAiSnapshotId++
  map.set(id, cloneSnapshot(snap))
  while (map.size > MAX_AI_SNAPSHOTS) map.delete(map.keys().next().value as number)
  return id
}

export function restoreAiSnapshot(session: Session, id: number): boolean {
  const snap = session.aiSnapshots?.get(id)
  if (!snap) return false
  pushHistory(session)
  restoreSnapshot(session, snap)
  session.aiSnapshots?.delete(id)
  return true
}

export function restoreSnapshot(session: Session, snap: HistorySnapshot): void {
  clearNativeDraftPreview(session)
  session.agentRevision = (session.agentRevision ?? 0) + 1

  const fresh = cloneSnapshot(snap)
  session.opened.deck.slides = fresh.slides
  session.opened.deck.size = fresh.size
  session.metaDirty = fresh.metaDirty
  session.presentationPublication = fresh.presentationPublication
  const entries = session.opened.archive.entries
  entries.clear()
  for (const [k, v] of fresh.entries) entries.set(k, v)

  if (session.opLog?.length) {
    const seq = (session.opSeq = (session.opSeq ?? 0) + 1)
    session.opLog.push({ seq, source: 'reset', ops: [] })
    while (session.opLog.length > OP_LOG_MAX) session.opLog.shift()
  }
}

export function settleStaleHistoryBatch(session: Session): void {
  while (session.historyBatch) {
    const collapsed = endHistoryBatch(session)
    if (collapsed) registerAiSnapshot(session, collapsed)
  }
}

export const windowRefs = {

  shellWindow: null as BrowserWindow | null,

  activeWebContents: null as WebContents | null,
}

export function setSlidesShellWindow(win: BrowserWindow | null): void {
  windowRefs.shellWindow = win
}

export const showChrome = {
  setBleed: null as ((wc: WebContents, on: boolean) => void) | null,

  hostWindow: null as ((wc: WebContents) => BrowserWindow | undefined) | null,
}

export function setSlidesShowBleed(cb: (wc: WebContents, on: boolean) => void): void {
  showChrome.setBleed = cb
}

export function setSlidesHostWindowHook(
  fn: ((wc: WebContents) => BrowserWindow | undefined) | null,
): void {
  showChrome.hostWindow = fn
}

export function hostWindowFor(wc: WebContents): BrowserWindow | undefined {
  const own = BrowserWindow.fromWebContents(wc) ?? showChrome.hostWindow?.(wc)
  if (own && !own.isDestroyed()) return own
  return windowRefs.shellWindow && !windowRefs.shellWindow.isDestroyed()
    ? windowRefs.shellWindow
    : undefined
}

export function setActiveSlidesWebContents(wc: WebContents | null): void {
  windowRefs.activeWebContents = wc
}

export function dialogParent(): BrowserWindow | undefined {

  return BrowserWindow.getFocusedWindow() ?? windowRefs.shellWindow ?? undefined
}

let fontMetrics: FontMetricsProvider | null = null
export function getFontMetrics(): FontMetricsProvider {
  if (!fontMetrics) fontMetrics = createSystemFontMetrics()
  return fontMetrics
}

export function resetFontMetrics(): void {
  resetFontRegistry()
  fontMetrics = null
}

export function buildAllRenderSlides(opened: OpenedPptx, fitWidthPx: number): RenderSlide[] {
  return opened.deck.slides.map((s, i) =>
    buildRenderSlide(s, opened.deck.size, {
      fitWidthPx,
      media: makeMediaResolver(opened, s.path),
      metrics: getFontMetrics(),
      slideNo: i + 1,
    }),
  )
}

export function buildSlideUpdate(session: Session, before: string[], changed: number[] = []) {
  const previous = new Map(before.map((path, i) => [path, i]))
  const hasNumber = (el: SlideElement): boolean =>
    el.type === 'group'
      ? el.children.some(hasNumber)
      : !!(el as TextElement).text?.paragraphs.some((p) =>
          p.runs.some((r) => r.field === 'slidenum'),
        )
  const update: SlideUpdate = {
    order: session.opened.deck.slides.map((s) => s.path),
    slides: session.opened.deck.slides.flatMap((s, i) => {
      const oldIndex = previous.get(s.path)
      const renumber =
        oldIndex !== undefined &&
        oldIndex !== i &&
        [...s.elements, ...(s.decorations ?? [])].some(hasNumber)
      return oldIndex === undefined || changed.includes(i) || renumber
        ? [rebuildSlide(session, i)!]
        : []
    }),
  }

  const pending = session.deckBroadcastUpdates
  if (pending?.length) pending[pending.length - 1] = update
  return update
}

const SVG_THEME_SLOTS: Record<string, string> = {
  background1: 'bg1',
  text1: 'tx1',
  background2: 'bg2',
  text2: 'tx2',
  accent1: 'accent1',
  accent2: 'accent2',
  accent3: 'accent3',
  accent4: 'accent4',
  accent5: 'accent5',
  accent6: 'accent6',
  hyperlink: 'hlink',
  followedhyperlink: 'folHlink',
}

export function retintThemedSvg(svg: string, opened: OpenedPptx, slidePath?: string): string {
  const path = slidePath ?? opened.deck.slides[0]?.path
  if (!path) return svg
  let theme
  try {
    const chain = opened.archive.resolveSlideChain(path)
    const themeXml = chain.themePath ? opened.archive.readText(chain.themePath) : null
    if (!themeXml) return svg
    theme = parseTheme(themeXml)
    const masterXml = chain.masterPath ? opened.archive.readText(chain.masterPath) : undefined
    const layoutXml = chain.layoutPath ? opened.archive.readText(chain.layoutPath) : undefined
    theme.clrMap = parseClrMap(
      masterXml ?? undefined,
      layoutXml ?? undefined,
      opened.archive.readText(path) ?? undefined,
    )
  } catch {
    return svg
  }
  return svg.replace(
    /\.MsftOfcThm_(\w+?)_(Fill|Stroke)\w*\s*\{[^}]*\}/g,
    (rule, slot: string, kind: string) => {
      const scheme = SVG_THEME_SLOTS[slot.toLowerCase()]
      const color = scheme ? resolveSchemeColor(scheme, theme) : undefined
      if (!color) return rule
      const prop = kind === 'Stroke' ? 'stroke' : 'fill'
      return rule.replace(new RegExp(`${prop}\\s*:\\s*[^;}]+`, 'g'), `${prop}:${color}`)
    },
  )
}

type MediaSource = {
  opened: WeakRef<OpenedPptx>
  bytes: WeakRef<Uint8Array>
  mediaRef: string
  slidePath?: string
}
const mediaSources = new Map<string, MediaSource>()
const mediaUrls = new WeakMap<OpenedPptx, Map<string, string>>()
const mediaCleanup = new FinalizationRegistry<Map<string, string>>((urls) => {
  for (const url of urls.values()) mediaSources.delete(url)
})
const byteVersions = new WeakMap<Uint8Array, number>()
let nextByteVersion = 0
function byteVersion(bytes: Uint8Array | null): number {
  if (!bytes) return 0
  let version = byteVersions.get(bytes)
  if (version === undefined) byteVersions.set(bytes, (version = ++nextByteVersion))
  return version
}

export function pruneMediaSources(session: Session): void {
  const urls = mediaUrls.get(session.opened)
  if (!urls) return
  const snapshots = [
    ...session.undoStack,
    ...session.redoStack,
    ...(session.previewRedo ?? []),
    ...(session.historyBatch ? [session.historyBatch.before] : []),
    ...(session.aiSnapshots?.values() ?? []),
  ]
  const retained = new Set(session.opened.archive.entries.values())
  for (const snapshot of snapshots)
    for (const bytes of snapshot.entries.values()) retained.add(bytes)
  for (const [key, url] of urls) {
    const bytes = mediaSources.get(url)?.bytes.deref()
    if (!bytes || !retained.has(bytes)) {
      urls.delete(key)
      mediaSources.delete(url)
    }
  }
}

export function makeMediaResolver(opened: OpenedPptx, slidePath?: string) {
  return (mediaRef: string): string | undefined => {
    const bytes = opened.archive.readBytes(mediaRef)
    if (!bytes) return undefined
    const mime = displayMime(mediaRef, bytes)
    let context = ''

    if (mime === 'image/svg+xml') {
      const path = slidePath ?? opened.deck.slides[0]?.path
      if (path) {
        const chain = opened.archive.resolveSlideChain(path)
        context = [path, chain.layoutPath, chain.masterPath, chain.themePath]
          .map((p) => `${p}:${byteVersion(p ? opened.archive.readBytes(p) : null)}`)
          .join('|')
      }
    }
    let urls = mediaUrls.get(opened)
    if (!urls) {
      urls = new Map()
      mediaUrls.set(opened, urls)
      mediaCleanup.register(opened, urls)
    }
    const key = `${byteVersion(bytes)}:${mime}:${context}`
    let url = urls.get(key)
    if (!url) {
      url = `neuprose-slide-media://archive/${randomUUID()}?mime=${encodeURIComponent(mime)}`
      urls.set(key, url)
      mediaSources.set(url, {
        opened: new WeakRef(opened),
        bytes: new WeakRef(bytes),
        mediaRef,
        ...(slidePath ? { slidePath } : {}),
      })
    }
    return url
  }
}

export function readSlideMedia(url: string): { body: Uint8Array; mime: string } | null {
  const source = mediaSources.get(url)
  const opened = source?.opened.deref()
  const bytes = source?.bytes.deref()
  if (!source || !opened || !bytes) return null
  let mime = displayMime(source.mediaRef, bytes)
  let body = bytes
  if (mime === 'image/tiff') {
    const decoded = tiffToPng(bytes)
    if (!decoded) return null
    body = decoded.png
    mime = 'image/png'
  } else if (mime === 'image/svg+xml') {
    const text = Buffer.from(bytes).toString('utf8')
    body = Buffer.from(retintThemedSvg(text, opened, source.slidePath), 'utf8')
  } else if (mime === 'image/jpeg') {
    body = neutralizeJpegOrientation(bytes)
  }
  return { body, mime }
}

export function rebuildSlide(session: Session, slideIndex: number): RenderSlide | null {
  const slide = session.opened.deck.slides[slideIndex]
  if (!slide) return null
  return buildRenderSlide(slide, session.opened.deck.size, {
    fitWidthPx: session.fitWidthPx,
    media: makeMediaResolver(session.opened, slide.path),
    metrics: getFontMetrics(),
    slideNo: slideIndex + 1,
  })
}

export function rebuildSlideWithReparse(session: Session, slideIndex: number): RenderSlide | null {
  const fresh = materializeSlide(session.opened, slideIndex)
  if (!fresh) return null
  return buildRenderSlide(fresh, session.opened.deck.size, {
    fitWidthPx: session.fitWidthPx,
    media: makeMediaResolver(session.opened, fresh.path),
    metrics: getFontMetrics(),
    slideNo: slideIndex + 1,
  })
}
