import { grantInlineCompletion } from '../../../../packages/electron-utils/src/inline-completion-main'
import { recordedSlideTargets } from '../shared/rehearsal'
import { rejectLegacyChatWrite } from '@neuprose/electron-utils'

import { registerAgentWorkspaceIpc, fenceAgentWorkspaceAuthority, requireAgentWorkspaceFence, detachAgentWorkspaceView } from '../../../../packages/electron-utils/src/agent-workspace-main'
import { prepareNativeSaveIdentity, reserveNativeDocumentSave } from '../../../../packages/electron-utils/src/agent-native-save-main'
import { assertSlidesNativeIdentityCurrent, beginSlidesIdentityTransition, captureSlidesAgentFocus } from './agent-workspace'
import { captureSlidesSaveSnapshot } from './agent-save-snapshot'
import { recordSlidesNativeDiskBaseline, slidesDiskGuard, slidesFileDigest, slidesCommittedNeedsReopen } from './native-save-baseline'
import { getSlidesFocusStore } from './agent-focus'
import {
  clipboard,
  app,
  BrowserWindow,
  desktopCapturer,
  dialog,
  ipcMain,
  Menu,
  nativeImage,
  session as electronSession,
  shell,
  systemPreferences,
  webContents,
  WebContentsView,
} from 'electron'
import type { WebContents } from 'electron'
import { execFile } from 'node:child_process'
import { readFile, writeFile, rm, stat, mkdir, open } from 'node:fs/promises'
import { createHash, randomUUID } from 'node:crypto'
import { existsSync, mkdirSync, readFileSync } from 'node:fs'
import { basename, dirname, join, resolve } from 'node:path'
import { cleanupExpiredGeneratedPages } from './generated-page-temp'
import { buildExportImagePaths } from './export-images'
import { exportSlidesPdf } from './pdf-export'
import { printSlidesHtml } from './print-window'
import { loadPrintHtml } from '@neuprose/electron-utils/print-window'
import { printOutcome, printJobOptions } from '@neuprose/electron-utils/print-job'
import { printPdfViaCups, printToPdfOptionsFor } from '@neuprose/electron-utils/print-cups'
import { queryPrinterOptions, DRIVER_OPTION_NAMES } from '@neuprose/electron-utils/printer-options'
import {
  appMenuLabels,
  appMenuTemplate,
  configuredDefaultSaveDir,
  contextMenuLabels,
  fetchRemoteImage,
  installContextMenu,
  installNavigationGuard,
  isHeadlessMode,
  safeExternalUrl,
  saveAsSuggestion,
  showOpenDialogWithMemory,
  showSaveDialogWithMemory,
  helpMenuTemplate,
  toggleDevToolsItem,
  settingsMenuItem,
  installRendererProtocol,
  registerRendererScheme,
  rendererUrl,
  MAX_REMOTE_IMAGE_BYTES,
  readBodyCapped,
  recoveryCopyDiskNewer,
  configuredAuthorName,
  readLegacyImportSkip,
  writeLegacyImportSkip,
} from '@neuprose/electron-utils'
import { createMainProcessProxyDispatcher } from '@neuprose/electron-utils/main-proxy'
import {
  resolveGroupChildId,
  runTxn,
  type Op,
  type OpRecord,
  type TxnRequest,
  type TxnResult,
  mapScriptOps,
} from '@neuprose/pptx-ops'
import { matchesElementRef } from '@neuprose/pptx-engine/identity'
import { buildPagePptx, parsePageSpec, readSlideSourceExcerpts } from '@neuprose/pipelines/slides'
import { convertOdpToPptx } from '../../../../packages/odf2ooxml/src'
import { convertPptToPptx } from '../../../../packages/ppt2pptx/src'
import { sniffImageMime } from './media-mime'
import {
  newPasteCascade,
  pageKey,
  pasteShiftPx,
  recordPaste,
  type PasteCascade,
} from './paste-cascade'
import {
  ELEMENT_CLIPBOARD_FORMAT,
  canWriteElementClipboardImage,
  elementClipboardMarkerMatches,
  isElementClipboardToken,
  writeElementClipboardImage,
} from './element-clipboard'
import { getUiLang, normalizeLang, setUiLang } from '@neuprose/i18n'
import { ProjectStore } from '@neuprose/project-store'
import {
  copyElementData,
  findGroupChild,
  patchBodyPrAutofit,
  getElementLink,
  getSlideLinks,
  getRunLinks,
  readHeaderFooter,
  createBlankPptx,
  setSlideSize,
  copySlide,
  type SlideBundle,
  listSlideLayouts,
  editChartElement,
  getChartElementData,
  materializeSlide,
  listMasterParts,
  parseMasterPart,
  EMU_PER_PT,
  slideDurableId,
  getSlideComments,
  getSlideNotes,
  getSlideTransition,
  elementSpid,
  narrationSpids,
  getSlideAdvanceTime,
  getSlideAnimations,
  listEmbeddedFonts,
  openPptx,
  mergeSlideFromPptx,
  extractMergeSlideSource,
  type MergeSlideSource,
  promoteSlideBackground,
  autofitGeneratedTextBoxes,
  parseTheme,
  reparseDeck,
  savePptx,
  savePptxToFile,
  builtinLayoutInfos,
  ensureBuiltinLayout,
  shouldOfferBuiltinLayouts,
  BUILTIN_LAYOUT_PREFIX,
  getSections,
  normalizeSections,
  type SectionInfo,
  type ElementClipboardItem,
  type OpenedPptx,
  type Paragraph,
  type Slide,
  type TextElement,
} from '@neuprose/pptx-engine'
import {
  buildRenderSlide,
  layoutText,
  makeViewport,
  EMU_PER_PX_96,
  imageDpiFromBytes,
  type RenderSlide,
  type RenderTextLayout,
} from '@neuprose/pptx-render'

import { atomicWriteFile, atomicWriteVia } from '@neuprose/electron-utils/atomic-write'
import { DEFAULT_PICTURE_DPI, pictureFrame } from './picture-frame'
import { refineComplexWidths, shapedMetricsReady } from './shaped-metrics'
import { cfbKind, isCfbHeader } from './cfb-sniff'
import { unplayableAudioCodec } from './mp4-audio-sniff'
import { audioFrame, videoFrame, videoSize, type Point, type Size } from './video-size'
import { AUDIO_EXTS, VIDEO_EXTS } from '../shared/media-kinds'
import { baseName } from '../shared/base-name'
import { OPENABLE_DECK_EXTENSIONS, deckExtension } from '../shared/deck-open-formats'
import type {
  AddChartOp,
  AddCommentOp,
  AddElementOp,
  AddImageBytesOp,
  AddInkOp,
  ReplacePictureBytesOp,
  AddModel3dOp,
  SetModel3dViewOp,
  AddMediaBytesOp,
  AddMediaResult,
  AddBlankSlideOp,
  AddSlideOp,
  PasteSlideOp,
  PasteSlideResult,
  CopySlidesOp,
  DeleteSlidesOp,
  DuplicateSlidesOp,
  MoveSlidesOp,
  SetSlidesHiddenOp,
  RepasteSlideOp,
  AddSlideWithLayoutOp,
  AddSmartArtOp,
  AddTableOp,
  ApplyThemeOp,
  HeaderFooterOp,
  SetLinkOp,
  CopyElementsOp,
  DeleteCommentOp,
  DeleteElementOp,
  DeleteElementsOp,
  EditBackgroundOp,
  EditFillOp,
  GradientFillSpec,
  EditFillImageOp,
  EditStrokeOp,
  FlipElementOp,
  EditPictureSrcRectOp,
  GroupElementsOp,
  UngroupElementOp,
  BatchEditTransformOp,
  EditTextOp,
  EditTransformOp,
  EditTransformMultiOp,
  EditConnectorEndpointsOp,
  SetShapeGeometryOp,
  SetElementFontOp,
  SetElementParagraphFormatOp,
  FindReplaceOp,
  TableMergeIpcOp,
  SetSlideLayoutOp,
  SetSlideSizeOp,
  MasterEditTextOp,
  MasterEditTransformOp,
  MasterEditFillOp,
  MasterEditStrokeOp,
  MasterDeleteElementOp,
  MasterAddElementOp,
  MasterEnterResult,
  PrintSlidesOp,
  EditPictureOpacityOp,
  ExportImagesOp,
  ExportImagesResult,
  SavePictureOp,
  SavePictureResult,
  ExportPdfOp,
  ExportPdfResult,
  OpenResult,
  PasteElementsOp,
  DuplicateElementsOp,
  EditTableCellOp,
  EditTableStyleOp,
  EditChartOp,
  SetTableColWidthOp,
  SetTableRowHeightOp,
  SetTableCellAnchorOp,
  TableStructureIpcOp,
  ReorderElementOp,
  SaveRecordingOp,
  SetAdvanceTimesOp,
  ShowTiming,
  SetAnimationsOp,
  SetNotesOp,
  SetSlideHiddenOp,
  SetTransitionOp,
  AddSectionOp,
  RenameSectionOp,
  RemoveSectionOp,
  RemoveSectionSlidesOp,
  MoveSectionOp,
  MoveSlideOp,
  ApplyEditScriptOp,
  ApplyTxnOp,
  ApplyTxnResult,
  AnimationItem,
  ShapeKey,
  SetEffectsPatch,
} from '../shared/ipc'
import { DECK_LINK_PROTOCOLS } from '../shared/run-link'
import { planSlideDuplicates, planSlideMoves } from '../shared/slide-selection'
import { buildPrintDocumentHtml, printPageSizeIn } from '../shared/print-html'

import { tm } from './i18n-main'
import { tiffToPng } from './tiff-decode'
import {
  attachedIds,
  editorAttachedIds,
  beginHistoryBatch,
  buildAllRenderSlides,
  buildSlideUpdate,
  carryHistoryForReplacement,
  dialogParent,
  endHistoryBatch,
  getFontMetrics,
  hostWindowFor,
  resetFontMetrics,
  journalOps,
  makeMediaResolver,
  markMetaDirty,
  pushHistory,
  rebuildSlide,
  readSlideMedia,
  rebuildSlideWithReparse,
  registerAiSnapshot,
  restoreAiSnapshot,
  restoreSnapshot,
  settleStaleHistoryBatch,
  runtime,
  scheduleDeckBroadcast,
  scheduleHistoryNotify,
  setActiveSlidesWebContents,
  sessions,
  showChrome,
  takeSnapshot,
  windowRefs,
  type OpLogEntry,
  type Session,
} from './session-state'
import { registerAiIpc, registerSlidesOnlyAiIpc } from './ai-ipc'
import { registerAnnotatedCaptureIpc } from './annotated-capture-host'
import { listPrivateFontFaces, getPrivateFontData, registerEmbeddedFonts } from './fonts'
import { listMetafileFonts } from './metafile-fonts'
import {
  downloadFontFamily,
  initFontStore,
  installLocalFontFiles,
  listFontCatalog,
  missingCatalogFonts,
} from './font-store'

let slideClipboard: { bundles: SlideBundle[]; pngs?: string[] } | null = null

const lastSlidePaste = new Map<number, { afterIndex: number; undoLen: number; changed: number[] }>()

const GENERATED_PAGE_PREFIX = 'genpptx:'
const issuedGeneratedPages = new Set<string>()
import { registerPresenterIpc } from './presenter-show'
import { registerAttachmentIpc } from './attachments-ipc'

export {
  configureSlidesRuntime,
  setActiveSlidesWebContents,
  setSlidesShellWindow,
  setSlidesHostWindowHook,
  setSlidesShowBleed,
} from './session-state'

const gradientStops = (g: GradientFillSpec['gradient']): Array<{ pos: number; color: string }> =>
  g.stops?.length
    ? g.stops
    : [
        { pos: 0, color: g.from },
        { pos: 1, color: g.to },
      ]

const gradientPathKind = (
  g: GradientFillSpec['gradient'],
): 'circle' | 'rect' | 'shape' | undefined => g.path ?? (g.radial ? 'circle' : undefined)

const gradientFillTo = (
  g: GradientFillSpec['gradient'],
): { l: number; t: number; r: number; b: number } | undefined =>
  g.center ? { l: g.center.x, t: g.center.y, r: 1 - g.center.x, b: 1 - g.center.y } : undefined
export { registerAiIpc } from './ai-ipc'

let pendingOpenPath: string | null = null

const pendingByWc = new Map<number, string>()

const pendingOpenInFlight = new Map<number, Promise<OpenResult | null>>()

const freezeDialogOpen = new Set<number>()

async function handleRendererFreeze(wc: WebContents): Promise<void> {
  const ts = Date.now()
  try {
    const appMetrics = app.getAppMetrics()
    const diagnostics = {
      at: new Date().toISOString(),
      webContentsId: wc.id,
      sessionPath: sessions.get(wc.id)?.path ?? null,
      dirty: slidesIsDirty(wc.id),
      appMetrics,
      gpuFeatureStatus: app.getGPUFeatureStatus(),
    }
    await writeFile(
      join(app.getPath('userData'), `freeze-diagnostics-${ts}.json`),
      JSON.stringify(diagnostics, null, 2),
    )

    if (process.platform === 'darwin') {
      const gpuPid = appMetrics.find((m) => m.type === 'GPU')?.pid
      const targets: Array<[string, number | undefined]> = [
        ['renderer', wc.getOSProcessId()],
        ['gpu', gpuPid],
      ]
      for (const [label, pid] of targets) {
        if (!pid) continue
        const out = join(app.getPath('userData'), `freeze-stacks-${ts}-${label}-${pid}.txt`)

        execFile('/usr/bin/sample', [String(pid), '3', '-file', out], () => {})
      }
    }
  } catch {

  }
  if (freezeDialogOpen.has(wc.id)) return
  freezeDialogOpen.add(wc.id)
  try {
    const parent = hostWindowFor(wc)
    const options = {
      type: 'warning' as const,
      message: tm('freezeTitle'),
      detail: tm('freezeBody'),
      buttons: [tm('freezeWait'), tm('freezeReload')],
      defaultId: 0,
      cancelId: 0,
    }
    const { response } = parent
      ? await dialog.showMessageBox(parent, options)
      : await dialog.showMessageBox(options)
    if (response === 1 && !wc.isDestroyed()) {
      wc.forcefullyCrashRenderer()
      wc.reload()
    }
  } finally {
    freezeDialogOpen.delete(wc.id)
  }
}

function trackSlidesWebContents(wc: WebContents): void {
  windowRefs.activeWebContents = wc
  wc.on('unresponsive', () => void handleRendererFreeze(wc))

  wc.setWindowOpenHandler(({ url }) => {
    const target = safeExternalUrl(url)
    if (target) void shell.openExternal(target)
    return { action: 'deny' }
  })
  wc.once('destroyed', () => {

    const s = sessions.get(wc.id)
    if (s) getSlidesFocusStore(s, id => sessions.get(id)).releaseView(wc.id)
    if (s && !sessionDirty(s)) dropUntitledRecovery(wc.id)
    else untitledRecovery.delete(wc.id)
    sessions.delete(wc.id)
    pendingByWc.delete(wc.id)
    pendingOpenInFlight.delete(wc.id)
    lastSlidePaste.delete(wc.id)
    closeSaveWaiters.get(wc.id)?.(false)
    closeSaveWaiters.delete(wc.id)
    autoSavePrefByWc.delete(wc.id)
    if (windowRefs.activeWebContents === wc) windowRefs.activeWebContents = null
  })
}

let elementClipboard: {
  items: ElementClipboardItem[]
  cascade: PasteCascade
  token: string
  senderId: number
} | null = null

let slidesOpenedHook: ((wc: WebContents, path: string) => void) | null = null
export function setSlidesOpenedHook(fn: ((wc: WebContents, path: string) => void) | null): void {
  slidesOpenedHook = fn
}

const standaloneWindows = new Map<number, BrowserWindow>()

export function syncAttachedPaths(session: Session, path: string): void {
  for (const id of attachedIds(session)) {
    const wc = webContents.fromId(id)
    if (!wc || wc.isDestroyed()) continue
    const currentPath = session.path || path
    slidesOpenedHook?.(wc, currentPath)
    const finalPath = session.path || currentPath

    wc.send('slides:renamed', finalPath)
    const win = standaloneWindows.get(id)
    if (win && !win.isDestroyed()) win.setTitle(basename(finalPath))
  }
}

async function writeDeckFile(opened: OpenedPptx, filePath: string, beforeCommit?: () => Promise<void>, exclusive = false) {
  let digest = ''
  await atomicWriteVia(filePath, async (tmp) => {
    await savePptxToFile(opened, tmp)
    // Track our staged bytes, not an external version written after the rename.
    if (beforeCommit) digest = await slidesFileDigest(tmp)
  }, beforeCommit, { exclusive })
  return digest
}

async function prepareSlidesCopyIdentity(session: Session, target: string) {
  const normalized = (path: string) => process.platform === 'win32' ? resolve(path).toLowerCase() : resolve(path)
  if (!session.path || normalized(session.path) === normalized(target)) return undefined
  const transition = beginSlidesIdentityTransition(session)
  try {
    const results = await Promise.all(attachedIds(session).map(id => {
      const contents = webContents.fromId(id)
      return contents && !contents.isDestroyed() ? fenceAgentWorkspaceAuthority(contents) : Promise.resolve({ state: 'revoked' as const })
    }))
    if (results.some(result => result.state !== 'revoked')) throw new Error('FENCE_PENDING: presentation copy cannot change identity before every native writer is fenced')
    return transition
  } catch (error) { transition.release(); throw error }
}

export async function saveSessionDeckTo(session: Session, filePath: string, expectNew = false): Promise<void> {

  const release = reserveNativeDocumentSave(resolve(filePath), `slides-native:${randomUUID()}`)
  let transition: Awaited<ReturnType<typeof prepareSlidesCopyIdentity>>
  let published = false
  const sourcePath = session.path
  const owners = attachedIds(session)
  const assertCurrent = () => {
    if (session.path !== sourcePath || !owners.some(id => sessions.get(id) === session))
      throw new Error('HOST_EPOCH_STALE: presentation changed during native Save As')
  }
  try {
    assertCurrent()
    const verifyDisk = await slidesDiskGuard(session, filePath, expectNew, true)
    transition = await prepareSlidesCopyIdentity(session, filePath)
    await mkdir(dirname(filePath), { recursive: true })
    const snapshot = captureSlidesSaveSnapshot(session)
    const savedDigest = await writeDeckFile(snapshot.opened, filePath, async () => {
      await verifyDisk()
      assertCurrent()
    }, expectNew)
    published = true
    recordSlidesNativeDiskBaseline(session, filePath, savedDigest)
    session.path = filePath
    snapshot.finish()
    autosaveBackoff.delete(filePath)
    for (const id of attachedIds(session)) dropUntitledRecovery(id)
    await pushRecent(filePath)
    transition?.retire()
    syncAttachedPaths(session, filePath)
    delete session.nativeSaveNeedsReopen
    delete session.nativeSaveCommittedPath
  } catch (error) {
    if (published) throw new Error(slidesCommittedNeedsReopen(session, filePath, error), { cause: error })
    throw error
  } finally { transition?.release(); release() }
}

const RECENT_PATH = () => join(app.getPath('userData'), 'slides-recent.json')
const APP_SETTINGS_PATH = () => join(app.getPath('userData'), 'app-settings.json')

function commentAuthorName(): string {
  return configuredAuthorName(app)
}

async function readRecent(): Promise<string[]> {
  try {
    const raw = await readFile(RECENT_PATH(), 'utf8')
    return (JSON.parse(raw) as string[]).filter((p) => existsSync(p))
  } catch {
    return []
  }
}

export function readSlidesRecentFiles(): string[] {
  try {
    const parsed: unknown = JSON.parse(readFileSync(RECENT_PATH(), 'utf8'))
    return Array.isArray(parsed) ? parsed.filter((p): p is string => typeof p === 'string') : []
  } catch {
    return []
  }
}

async function pushRecent(path: string): Promise<void> {

  if (isHeadlessMode()) return
  const cur = await readRecent()
  const next = [path, ...cur.filter((p) => p !== path)].slice(0, 10)
  try {
    await writeFile(RECENT_PATH(), JSON.stringify(next), 'utf8')
  } catch {

  }
}

export async function replaceSlidesRecentFile(oldPath: string, newPath: string): Promise<void> {
  try {

    const raw = await readFile(RECENT_PATH(), 'utf8')
    const cur = JSON.parse(raw) as string[]
    await writeFile(
      RECENT_PATH(),
      JSON.stringify(cur.map((p) => (p === oldPath ? newPath : p))),
      'utf8',
    )
  } catch {

  }
}

export function slidesFileRenamed(wc: WebContents, oldPath: string, newPath: string): void {
  const session = sessions.get(wc.id)
  if (session && session.path === oldPath) session.path = newPath
  wc.send('slides:renamed', newPath)
}

const autosaveDir = () => join(app.getPath('userData'), 'slides-autosave')
const autosavePathFor = (filePath: string) =>
  join(autosaveDir(), `${createHash('sha1').update(filePath).digest('hex').slice(0, 16)}.pptx`)

function sessionDirty(session: Session): boolean {
  return (
    !!session.metaDirty ||
    session.opened.deck.slides.some(
      (s) => s.structureDirty || s.elements.some((el) => el.dirty || el.dirtyTransform),
    )
  )
}

const autosaveBackoff = new Map<string, number>()
const AUTOSAVE_BACKOFF_TICKS = 10
let autosaveRunning = false

const untitledRecovery = new Map<number, string>()

function dropUntitledRecovery(wcId: number): void {
  const draft = untitledRecovery.get(wcId)
  if (draft) void rm(draft, { force: true }).catch(() => {})
  untitledRecovery.delete(wcId)
}

setInterval(() => {
  if (autosaveRunning) return
  autosaveRunning = true
  void (async () => {
    const seen = new Set<Session>()
    for (const [wcId, session] of sessions.entries()) {
      if (seen.has(session)) continue
      seen.add(session)
      if (session.masterEdit || !sessionDirty(session)) continue
      let target: string
      if (session.path) {
        target = autosavePathFor(session.path)
      } else {
        let draft = untitledRecovery.get(wcId)
        if (!draft) {
          draft = join(getDraftsDir(), newDraftFilename())
          untitledRecovery.set(wcId, draft)
        }
        target = draft
      }
      const backoffKey = session.path ?? target
      const skip = autosaveBackoff.get(backoffKey) ?? 0
      if (skip > 0) {
        autosaveBackoff.set(backoffKey, skip - 1)
        continue
      }
      try {
        await mkdir(dirname(target), { recursive: true })
        await writeDeckFile(session.opened, target)
        autosaveBackoff.delete(backoffKey)
      } catch (error) {
        autosaveBackoff.set(backoffKey, AUTOSAVE_BACKOFF_TICKS)
        console.warn('[slides] autosave failed, retrying in ~5 min:', error)
      }
    }
  })().finally(() => {
    autosaveRunning = false
  })
}, 30_000)

const closeSaveWaiters = new Map<number, (ok: boolean) => void>()

const autoSavePrefByWc = new Map<number, boolean>()

ipcMain.on('slides:autosave-pref', (event, on: unknown) => {
  autoSavePrefByWc.set(event.sender.id, on === true)
})

ipcMain.on('slides:close-save-result', (event, ok: unknown) => {
  const waiter = closeSaveWaiters.get(event.sender.id)
  if (!waiter) return
  closeSaveWaiters.delete(event.sender.id)
  waiter(ok === true)
})

function requestRendererSave(contents: WebContents): Promise<boolean> {
  return new Promise<boolean>((resolve) => {
    const timer = setTimeout(() => {
      closeSaveWaiters.delete(contents.id)
      resolve(false)
    }, 120_000)
    closeSaveWaiters.set(contents.id, (ok) => {
      clearTimeout(timer)
      resolve(ok)
    })
    contents.send('slides:close-save-request')
  })
}

export function slidesIsDirty(webContentsId: number): boolean {
  const session = sessions.get(webContentsId)
  return !!session && sessionDirty(session)
}

export async function requestSlidesClose(
  contents: WebContents,
  parent?: BrowserWindow | null,
): Promise<boolean> {
  if (!contents.isDestroyed() && detachAgentWorkspaceView(contents)) return true
  if (!contents.isDestroyed()) await fenceAgentWorkspaceAuthority(contents)
  if (!slidesIsDirty(contents.id) || contents.isDestroyed()) return true

  const shared = sessions.get(contents.id)
  if (shared && editorAttachedIds(shared).length > 1) return true
  // Autosave on and a path exists: save silently and proceed without bothering the user; only a failed save falls through to the dialog
  if (autoSavePrefByWc.get(contents.id) && sessions.get(contents.id)?.path) {
    if (await requestRendererSave(contents)) return true
  }
  const options = {
    type: 'warning' as const,
    message: tm('closeUnsavedMsg'),
    detail: tm('closeUnsavedDetail'),
    buttons: [tm('menuSave'), tm('btnDontSave'), tm('btnCancel')],
    defaultId: 0,
    cancelId: 2,
    noLink: true,
  }
  const { response } =
    parent && !parent.isDestroyed()
      ? await dialog.showMessageBox(parent, options)
      : await dialog.showMessageBox(options)
  if (response === 2) return false
  if (response === 1) {

    const session = sessions.get(contents.id)
    if (session?.path) void rm(autosavePathFor(session.path), { force: true }).catch(() => {})
    dropUntitledRecovery(contents.id)
    return true
  }
  return requestRendererSave(contents)
}

export function discardSlidesRecovery(contents: WebContents): void {
  const session = sessions.get(contents.id)
  if (session?.path) void rm(autosavePathFor(session.path), { force: true }).catch(() => {})
  dropUntitledRecovery(contents.id)
}

async function maybeRecoverBytes(
  path: string,
  original: Uint8Array,
): Promise<{ bytes: Uint8Array; recovered: boolean }> {
  const asPath = autosavePathFor(path)
  let diskNewer: boolean
  try {
    const [asStat, origStat] = await Promise.all([stat(asPath), stat(path)])
    diskNewer = recoveryCopyDiskNewer(asStat.mtimeMs, origStat.mtimeMs)
  } catch {
    return { bytes: original, recovered: false }
  }
  const parent = dialogParent()
  const options = {
    type: 'question' as const,
    buttons: [tm('autosaveRestore'), tm('autosaveDiscard')],
    defaultId: 0,
    cancelId: 1,
    message: tm('autosaveFoundTitle'),
    detail: diskNewer
      ? `${tm('autosaveFoundBody')}\n\n${tm('autosaveDiskNewer')}`
      : tm('autosaveFoundBody'),
  }
  const r = parent
    ? await dialog.showMessageBox(parent, options)
    : await dialog.showMessageBox(options)
  if (r.response === 0) {
    const bytes = await readFile(asPath)
    return { bytes: new Uint8Array(bytes), recovered: true }
  }
  await rm(asPath, { force: true })
  return { bytes: original, recovered: false }
}

async function preparePresentationForOpen(filePath: string): Promise<string | null> {
  const extension = deckExtension(filePath)
  if (extension !== 'odp' && extension !== 'otp' && extension !== 'ppt') return filePath

  const legacyPpt = extension === 'ppt'
  const detailKey = legacyPpt ? 'pptImportDetail' : 'odpImportDetail'
  const failedTitleKey = legacyPpt ? 'pptImportFailedTitle' : 'odpImportFailedTitle'
  const failedBodyKey = legacyPpt ? 'pptImportFailedBody' : 'odpImportFailedBody'
  const skipFormat = legacyPpt ? 'ppt' : 'odp'
  const parent = dialogParent()
  if (!readLegacyImportSkip(APP_SETTINGS_PATH(), skipFormat)) {
    const options = {
      type: 'warning' as const,
      message: tm('odpImportMsg', { ext: extension }),
      detail: tm(detailKey),
      buttons: [tm('odpImportConvertBtn'), tm('btnCancel')],
      defaultId: 0,
      cancelId: 1,
      noLink: true,
      checkboxLabel: tm('importSkipConfirm'),
    }
    const { response, checkboxChecked } = parent
      ? await dialog.showMessageBox(parent, options)
      : await dialog.showMessageBox(options)
    if (response !== 0) return null
    if (checkboxChecked) {
      try {
        writeLegacyImportSkip(APP_SETTINGS_PATH(), skipFormat, true)
      } catch {

      }
    }
  }
  const r = await showSaveDialogWithMemory(
    dialog,
    parent,
    {
      defaultPath: join(
        dirname(filePath),
        basename(filePath).replace(/\.(odp|otp|ppt)$/i, '.pptx'),
      ),
      filters: [{ name: 'PowerPoint', extensions: ['pptx'] }],
    },
    getDraftsDir(),
  )
  if (r.canceled || !r.filePath) return null
  try {
    const source = new Uint8Array(await readFile(filePath))
    const out = legacyPpt
      ? (await convertPptToPptx(source)).bytes
      : (await convertOdpToPptx(source)).pptx

    await atomicWriteFile(r.filePath, Buffer.from(out))
  } catch {
    const errorOptions = {
      type: 'error' as const,
      message: tm(failedTitleKey),
      detail: tm(failedBodyKey),
    }
    if (parent) await dialog.showMessageBox(parent, errorOptions)
    else await dialog.showMessageBox(errorOptions)
    return null
  }
  return r.filePath
}

async function rejectLegacyPpt(path: string): Promise<boolean> {
  let head: Buffer
  try {
    const fh = await open(path, 'r')
    try {
      head = Buffer.alloc(8)
      await fh.read(head, 0, 8, 0)
    } finally {
      await fh.close()
    }
  } catch {
    return false
  }
  if (!isCfbHeader(head)) return false
  let kind: 'legacy' | 'encrypted' = 'legacy'
  try {
    kind = cfbKind(await readFile(path)) ?? 'legacy'
  } catch {

  }
  const parent = dialogParent()
  const options = {
    type: 'warning' as const,
    buttons: [tm('legacyPptOk')],
    message: tm(kind === 'encrypted' ? 'encryptedPptxTitle' : 'legacyPptTitle'),
    detail: tm(kind === 'encrypted' ? 'encryptedPptxBody' : 'legacyPptBody'),
  }
  if (parent) await dialog.showMessageBox(parent, options)
  else await dialog.showMessageBox(options)
  return true
}

function adoptEmbeddedFonts(opened: OpenedPptx): void {
  try {
    if (registerEmbeddedFonts(listEmbeddedFonts(opened.archive))) resetFontMetrics()
  } catch {

  }

  try {
    const metrics = getFontMetrics()
    for (const f of listMetafileFonts(opened.archive))
      metrics.displayFamily?.({
        fontFamily: f.family,
        fontSizePx: 100,
        bold: f.bold,
        italic: f.italic,
      })
  } catch {

  }
}

async function openAndBuild(
  wc: WebContents,
  path: string,
  fitWidthPx: number,
): Promise<OpenResult> {

  const wanted = resolve(path)
  for (const [id, existing] of sessions) {
    if (id === wc.id || !existing.path || resolve(existing.path) !== wanted) continue
    if (sessions.get(wc.id) !== existing && !detachAgentWorkspaceView(wc)) await requireAgentWorkspaceFence(wc)
    sessions.set(wc.id, existing)
    scheduleHistoryNotify(existing)
    await pushRecent(path)
    slidesOpenedHook?.(wc, path)
    return {
      path: existing.path,
      slides: buildAllRenderSlides(existing.opened, fitWidthPx),
      size: { cx: existing.opened.deck.size.cx, cy: existing.opened.deck.size.cy },
      defaultFont: deckDefaultFont(existing.opened),
    }
  }
  const raw = await readFile(path)

  const { bytes, recovered } = await maybeRecoverBytes(
    path,
    raw.length === 0 ? await createBlankPptx() : new Uint8Array(raw),
  )
  await shapedMetricsReady()
  const opened = await openPptx(bytes)
  adoptEmbeddedFonts(opened)
  if (!detachAgentWorkspaceView(wc)) await requireAgentWorkspaceFence(wc)
  const nativeSession: Session = {
    path,
    opened,
    fitWidthPx,
    undoStack: [],
    redoStack: [],
    ...(recovered ? { metaDirty: true } : {}),
  }
  recordSlidesNativeDiskBaseline(nativeSession, path, raw)
  sessions.set(wc.id, nativeSession)
  scheduleHistoryNotify(sessions.get(wc.id)!)
  await pushRecent(path)
  slidesOpenedHook?.(wc, path)
  let slides = buildAllRenderSlides(opened, fitWidthPx)

  if (await refineComplexWidths(wc)) slides = buildAllRenderSlides(opened, fitWidthPx)
  return {
    path,
    slides,
    size: { cx: opened.deck.size.cx, cy: opened.deck.size.cy },
    defaultFont: deckDefaultFont(opened),
  }
}

function getDraftsDir(): string {
  return configuredDefaultSaveDir(app)
}

export function allocateUntitledSlidesSavePath(): string {
  const directory = getDraftsDir()
  if (!existsSync(directory)) mkdirSync(directory, { recursive: true })
  return join(directory, `Neuprose-${randomUUID()}.pptx`)
}

function newDraftFilename(): string {
  const d = new Date()
  const pad = (n: number, w = 2) => String(n).padStart(w, '0')
  const date = `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}`
  const time = `${pad(d.getHours())}${pad(d.getMinutes())}${pad(d.getSeconds())}`
  return `${tm('untitledDraft')}-${date}-${time}.pptx`
}

function sanitizeDraftBaseName(raw: string | undefined): string | null {
  if (!raw) return null
  const cleaned = raw
    // eslint-disable-next-line no-control-regex -- stripping control chars is the point here
    .replace(/[\\/:*?"<>|\u0000-\u001f]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()

    .replace(/^\.+|\.+$/g, '')
    .trim()
  if (!cleaned) return null
  return cleaned.length > 40 ? cleaned.slice(0, 40).trim() : cleaned
}

function pickDraftPath(draftsDir: string, deckName?: string): string {
  const base = sanitizeDraftBaseName(deckName)
  if (base) {
    let candidate = join(draftsDir, `${base}.pptx`)
    for (let i = 2; existsSync(candidate) && i < 100; i++) {
      candidate = join(draftsDir, `${base}-${i}.pptx`)
    }
    if (!existsSync(candidate)) return candidate
  }
  return join(draftsDir, newDraftFilename())
}

async function saveDraftAfterGenerate(
  wc: WebContents,
  session: Session,
  bytes: Uint8Array,
  mode: 'replace' | 'append',
  deckName?: string,
): Promise<void> {
  try {
    const draftsDir = getDraftsDir()

    if (!existsSync(draftsDir)) mkdirSync(draftsDir, { recursive: true })

    let draftPath: string
    if (mode === 'append' && session.path && session.path.startsWith(draftsDir)) {
      draftPath = session.path
    } else {
      draftPath = pickDraftPath(draftsDir, deckName)
    }

    await writeFile(draftPath, Buffer.from(bytes))
    recordSlidesNativeDiskBaseline(session, draftPath, bytes)
    session.path = draftPath
    await pushRecent(draftPath)
    slidesOpenedHook?.(wc, draftPath)
  } catch (err) {
    console.warn(
      '[slides] Failed to persist AI-generated draft to disk; the in-memory session still works:',
      err,
    )
  }
}

function deckDefaultFont(opened: OpenedPptx): string | undefined {
  try {
    const slidePath = opened.archive.readPresentation().slidePaths[0]
    if (!slidePath) return undefined
    const themePath = opened.archive.resolveSlideChain(slidePath).themePath
    const xml = themePath ? opened.archive.readText(themePath) : undefined
    return xml ? parseTheme(xml).minorFont : undefined
  } catch {
    return undefined
  }
}

function findEl(slide: Slide, sourceId: string): TextElement | undefined {
  const el = slide.elements.find((e) => matchesElementRef(e, sourceId))
  if (el && (el.type === 'text' || el.type === 'shape')) return el as TextElement
  return undefined
}

function journaledTxn(
  session: Session,
  source: Exclude<OpLogEntry['source'], 'reset'>,
  req: TxnRequest,
): TxnResult {
  const r = runTxn(session.opened, req)
  if (r.applied) {
    journalOps(session, source, r.records ?? [])
    scheduleDeckBroadcast(session)
  }
  return r
}

export function applySessionTxn(session: Session, req: ApplyTxnOp): ApplyTxnResult | null {
  const ops = Array.isArray(req?.ops) ? (req.ops as Parameters<typeof runTxn>[1]['ops']) : []
  if (ops.length === 0 || ops.length > 50) {
    return {
      applied: false,
      failures: [
        { index: 0, error: 'ops must be a non-empty array (at most 50 per transaction).' },
      ],
    }
  }
  const isolation = req.isolation === 'per_op' ? ('per_op' as const) : ('atomic' as const)
  const compact = (fails?: Array<{ index: number; error: string }>) =>
    fails?.map((f) => ({ index: f.index, error: f.error }))
  if (req.dryRun) {
    const r = runTxn(session.opened, { ops, isolation, dryRun: true })
    return {
      applied: false,
      dryRun: true,
      plan: r.plan ?? [],
      ...(r.failures?.length ? { failures: compact(r.failures) } : {}),
    }
  }

  const plan = runTxn(session.opened, { ops, isolation, dryRun: true })
  const invalid = plan.failures?.length ?? 0
  if (isolation === 'atomic' ? invalid > 0 : invalid >= ops.length) {
    return { applied: false, failures: compact(plan.failures) }
  }
  pushHistory(session)
  const r = journaledTxn(session, 'batch', { ops, isolation })
  if (!r.applied) {
    session.undoStack.pop()
    return { applied: false, failures: compact(r.failures) }
  }

  markMetaDirty(session)

  const slideIdxOf = (rec: OpRecord): number => {
    if (rec.slideId)
      return session.opened.deck.slides.findIndex((s) => slideDurableId(s) === rec.slideId)
    return -1
  }
  const renderedByIdx = new Map<number, ReturnType<typeof rebuildSlide>>()
  for (const rec of r.records ?? []) {
    const o = rec.op
    const idx = slideIdxOf(rec)
    if (idx < 0) continue
    if (o.op === 'setTableStyle' || o.op === 'setChart') {
      rebuildSlideWithReparse(session, idx)
      renderedByIdx.delete(idx)
      continue
    }
    const id = o.target?.el
    if (!id || o.group) continue
    if (o.op !== 'setText' && o.op !== 'setFont' && o.op !== 'setParagraphFormat') continue
    if (o.op === 'setText' && (rec.after as { levelDirty?: boolean } | undefined)?.levelDirty)
      continue
    if (
      o.op === 'setParagraphFormat' &&
      (o.format as { indentDelta?: number } | undefined)?.indentDelta
    ) {
      materializeSlide(session.opened, idx)
      renderedByIdx.delete(idx)
      continue
    }
    let rendered = renderedByIdx.has(idx) ? renderedByIdx.get(idx)! : rebuildSlide(session, idx)
    rendered = applyAutofitResize(session, idx, id, rendered)
    rendered = syncAutofitScale(session, idx, id, rendered)
    renderedByIdx.set(idx, rendered)
  }
  return {
    applied: true,
    records: (r.records ?? []).map((rec) => ({
      op: rec.op.op,
      ...(rec.op.target
        ? { target: `${rec.op.target.slide}${rec.op.target.el ? `/${rec.op.target.el}` : ''}` }
        : {}),
      ...(rec.created ? { created: rec.created } : {}),
      ...(opNote(rec) ? { note: opNote(rec) } : {}),
    })),
    ...(r.failures?.length ? { failures: compact(r.failures) } : {}),
    slides: buildAllRenderSlides(session.opened, session.fitWidthPx),
  }
}

function applyAutofitResize(
  session: Session,
  slideIndex: number,
  sourceId: string,
  rendered: RenderSlide | null,
): RenderSlide | null {
  if (!rendered) return rendered
  const slide = session.opened.deck.slides[slideIndex]
  const el = slide ? findEl(slide, sourceId) : undefined
  if (!el?.text || el.text.autofit !== 'resize') return rendered
  const node = rendered.nodes.find((n) => n.sourceId === el.id)
  if (!node || (node.type !== 'shape' && node.type !== 'text') || !node.text) return rendered
  const text = node.text
  const needH = text.contentHeight + text.insets.t + text.insets.b
  const needW = !text.wrap && !text.vert ? nowrapContentWidth(text) : node.box.w
  if (Math.abs(needH - node.box.h) < 1 && Math.abs(needW - node.box.w) < 1) return rendered
  const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
  const scale = session.fitWidthPx / baseWidthPx
  const toEmu = (px: number) => Math.max(Math.round((px / scale) * EMU_PER_PX_96), 1)

  const align = text.lines[0]?.align
  const shiftX =
    align === 'right' ? node.box.w - needW : align === 'center' ? (node.box.w - needW) / 2 : 0
  el.transform = {
    ...el.transform,
    offset: {
      ...el.transform.offset,
      x: el.transform.offset.x + Math.round((shiftX / scale) * EMU_PER_PX_96),
      cx: toEmu(needW),
      cy: toEmu(needH),
    },
  }
  el.dirtyTransform = true
  return rebuildSlide(session, slideIndex)
}

function nowrapContentWidth(text: RenderTextLayout): number {
  let left = Infinity
  let right = -Infinity
  for (const line of text.lines)
    for (const run of line.runs) {
      left = Math.min(left, run.x)
      right = Math.max(right, run.x + run.widthPx)
    }
  const content = right > left ? right - left : 0
  return content + text.insets.l + text.insets.r
}

const opNote = (rec: { after?: unknown }) => (rec.after as { note?: string } | undefined)?.note

function syncAutofitScale(
  session: Session,
  slideIndex: number,
  sourceId: string,
  rendered: RenderSlide | null,
): RenderSlide | null {
  if (!rendered) return rendered
  const slide = session.opened.deck.slides[slideIndex]
  const el = slide ? findEl(slide, sourceId) : undefined
  if (!el?.text || el.text.autofit !== 'shrink') return rendered
  const node = rendered.nodes.find((n) => n.sourceId === el.id)
  if (!node || (node.type !== 'shape' && node.type !== 'text') || !node.text) return rendered

  const refit = layoutText({
    body: el.text,
    boxWidthPx: node.box.w,
    boxHeightPx: node.box.h,
    metrics: getFontMetrics(),
    vp: makeViewport(session.opened.deck.size, session.fitWidthPx),
    refitAutofit: true,
  })
  const effective = refit.fontScale
  const effectiveRed = refit.lnSpcReduction ?? 0
  if (
    Math.abs(effective - (el.text.fontScale ?? 1)) < 0.005 &&
    Math.abs(effectiveRed - (el.text.lnSpcReduction ?? 0)) < 0.005
  )
    return rendered
  el.text.fontScale = effective
  if (effectiveRed) el.text.lnSpcReduction = effectiveRed
  else delete el.text.lnSpcReduction
  el.anchor.originalXml = patchBodyPrAutofit(el.anchor.originalXml, effective, effectiveRed)
  slide!.structureDirty = true

  return rebuildSlide(session, slideIndex) ?? rendered
}

const CHART_COLOR_SCHEMES: Record<string, string[]> = {
  default: [],
  blue: ['#2E75B6', '#4472C4', '#5B9BD5', '#70AD47', '#ED7D31'],
  warm: ['#ED7D31', '#FFC000', '#FF0000', '#C55A11', '#833C00'],
  cool: ['#0070C0', '#00B0F0', '#00B0A0', '#7030A0', '#2E75B6'],
  mono: ['#404040', '#666666', '#888888', '#AAAAAA', '#CCCCCC'],
}

const FALLBACK_ACCENTS = ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47']

function mixHex(hex: string, target: number, ratio: number): string {
  const m = /^#?([0-9a-fA-F]{6})$/.exec(hex)
  if (!m) return hex
  const v = parseInt(m[1]!, 16)
  const ch = (x: number) => Math.round(x + (target - x) * ratio)
  const r = ch((v >> 16) & 255)
  const g = ch((v >> 8) & 255)
  const b = ch(v & 255)
  return `#${((r << 16) | (g << 8) | b).toString(16).padStart(6, '0').toUpperCase()}`
}

function deckAccents(opened: OpenedPptx): string[] {
  const slide = opened.deck.slides[0]
  if (!slide) return FALLBACK_ACCENTS
  try {
    const chain = opened.archive.resolveSlideChain(slide.path)
    const xml = chain.themePath ? opened.archive.readText(chain.themePath) : null
    const colors = xml ? parseTheme(xml).colors : undefined
    const acc = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6']
      .map((k) => colors?.[k])
      .filter((c): c is string => !!c)
    return acc.length >= 3 ? acc : FALLBACK_ACCENTS
  } catch {
    return FALLBACK_ACCENTS
  }
}

function chartColorSchemes(
  opened: OpenedPptx,
): Array<{ key: string; label: string; colors: string[] }> {
  const acc = deckAccents(opened)
  const rot = [...acc.slice(3), ...acc.slice(0, 3)]
  const mono = (c: string) => [
    mixHex(c, 0, 0.25),
    c,
    mixHex(c, 255, 0.25),
    mixHex(c, 255, 0.45),
    mixHex(c, 255, 0.65),
  ]
  return [
    { key: 'default', label: tm('schemeThemeDefault'), colors: [] },
    { key: 'colorful', label: tm('schemeColorful'), colors: acc },
    { key: 'colorful2', label: tm('schemeColorful2'), colors: rot },
    ...acc.map((c, i) => ({
      key: `mono-accent${i + 1}`,
      label: tm('schemeMono', { n: i + 1 }),
      colors: mono(c),
    })),
  ]
}

function openExportedPdf(path: string): void {

  if (isHeadlessMode()) return
  try {
    if (runtime.openGeneratedPath?.(path)) return
  } catch (err) {
    console.warn('[slides] Failed to open exported PDF:', err)
  }
  shell.showItemInFolder(path)
}

let ipcRegistered = false

export function registerSlidesIpc(): void {
  registerAgentWorkspaceIpc()
  registerAnnotatedCaptureIpc()
  if (ipcRegistered) return
  ipcRegistered = true

  ipcMain.on('slides:agent-focus-capture', (event, capture: unknown) => {
    try { captureSlidesAgentFocus(event.sender, event.senderFrame, capture) }
    catch {   }
  })

  void cleanupExpiredGeneratedPages(app.getPath('temp'))

  ipcMain.removeHandler('app:get-language')
  ipcMain.handle('app:get-language', () => getUiLang())

  void app.whenReady().then(() => {
    electronSession.defaultSession.protocol.handle('neuprose-slide-media', (request) => {
      const media = readSlideMedia(request.url)
      if (!media) return new Response(null, { status: 404 })
      return new Response(media.body as BodyInit, {
        headers: {
          'Content-Type': media.mime,
          'Content-Length': String(media.body.byteLength),
          'Access-Control-Allow-Origin': '*',
          'Cache-Control': 'no-store',
        },
      })
    })
    try {
      electronSession.defaultSession.setDisplayMediaRequestHandler(
        (_request, callback) => {
          desktopCapturer
            .getSources({ types: ['screen', 'window'] })
            .then((sources) => {
              if (sources[0]) callback({ video: sources[0] })
              else callback({})
            })
            .catch(() => callback({}))
        },
        { useSystemPicker: true },
      )
    } catch {

    }
  })

  ipcMain.handle('slides:private-font-faces', () => listPrivateFontFaces())
  ipcMain.handle('slides:private-font-data', (_e, id: string) => getPrivateFontData(id))

  initFontStore()

  const afterFontsChanged = (): void => {
    resetFontMetrics()
    const seen = new Set<Session>()
    for (const [wcId, session] of sessions) {
      if (seen.has(session)) continue
      seen.add(session)
      const payload = {
        slides: buildAllRenderSlides(session.opened, session.fitWidthPx),
        size: { cx: session.opened.deck.size.cx, cy: session.opened.deck.size.cy },
      }
      for (const id of attachedIds(session))
        webContents.fromId(id)?.send('slides:deck-changed', payload)
      void wcId
    }
    for (const wc of webContents.getAllWebContents()) wc.send('slides:fonts-changed')
  }
  ipcMain.handle('slides:font-catalog', () => listFontCatalog())
  ipcMain.handle('slides:font-download', async (_e, family: string) => {
    try {
      await downloadFontFamily(family)
      afterFontsChanged()
      return { ok: true }
    } catch (err) {
      return { ok: false, error: err instanceof Error ? err.message : String(err) }
    }
  })
  ipcMain.handle('slides:font-install-local', async () => {
    const r = await showOpenDialogWithMemory(dialog, dialogParent(), {
      properties: ['openFile', 'multiSelections'],
      filters: [{ name: 'Fonts', extensions: ['ttf', 'otf', 'ttc', 'otc'] }],
    })
    if (r.canceled || !r.filePaths.length) return { families: [] }
    const families = installLocalFontFiles(r.filePaths)
    if (families.length) afterFontsChanged()
    return { families }
  })
  ipcMain.handle('slides:font-missing', (e) => {
    const session = sessions.get(e.sender.id)
    return session ? missingCatalogFonts(session.opened) : []
  })

  const sessionTxn = (
    session: Session,
    req: TxnRequest,
    source: Exclude<OpLogEntry['source'], 'reset'> = 'edit',
  ): TxnResult | null => {
    const plan = runTxn(session.opened, { ...req, dryRun: true })
    const invalid = plan.failures?.length ?? 0
    if ((req.isolation ?? 'atomic') === 'atomic' ? invalid > 0 : invalid >= req.ops.length)
      return null
    pushHistory(session)
    const r = journaledTxn(session, source, req)
    if (!r.applied) {
      session.undoStack.pop()
      return null
    }
    return r
  }

  ipcMain.handle('slides:open', async (e, fitWidthPx: number) => {
    const parent = dialogParent()
    const options = {
      properties: ['openFile' as const],
      filters: [{ name: 'PowerPoint', extensions: [...OPENABLE_DECK_EXTENSIONS] }],
    }
    const r = await showOpenDialogWithMemory(dialog, parent, options)
    if (r.canceled || !r.filePaths[0]) return null
    const prepared = await preparePresentationForOpen(r.filePaths[0])
    if (!prepared) return null
    if (await rejectLegacyPpt(prepared)) return null
    return openAndBuild(e.sender, prepared, fitWidthPx)
  })

  ipcMain.handle('slides:open-path', async (e, path: string, fitWidthPx: number) => {
    if (!path || !existsSync(path)) return null
    const prepared = await preparePresentationForOpen(path)
    if (!prepared) return null
    if (await rejectLegacyPpt(prepared)) return null
    return openAndBuild(e.sender, prepared, fitWidthPx)
  })

  ipcMain.handle('slides:consume-pending-open', async (e, fitWidthPx: number) => {

    vibFlip.get(e.sender.id)?.('#00000000')

    const inFlight = pendingOpenInFlight.get(e.sender.id)
    if (inFlight) return inFlight
    const queued = pendingByWc.get(e.sender.id)
    if (queued && existsSync(queued)) {
      const task = (async () => {
        const dropQueued = () => {
          if (pendingByWc.get(e.sender.id) === queued) pendingByWc.delete(e.sender.id)
        }

        const prepared = await preparePresentationForOpen(queued)
        if (!prepared || (await rejectLegacyPpt(prepared))) {
          dropQueued()
          return null
        }

        const result = await openAndBuild(e.sender, prepared, fitWidthPx)
        dropQueued()
        return result
      })()
      pendingOpenInFlight.set(e.sender.id, task)
      try {
        return await task
      } finally {
        if (pendingOpenInFlight.get(e.sender.id) === task) pendingOpenInFlight.delete(e.sender.id)
      }
    }

    const session = sessions.get(e.sender.id)
    if (session) {
      session.fitWidthPx = fitWidthPx
      return {
        path: session.path,
        slides: buildAllRenderSlides(session.opened, fitWidthPx),
        size: { cx: session.opened.deck.size.cx, cy: session.opened.deck.size.cy },
        defaultFont: deckDefaultFont(session.opened),
      } satisfies OpenResult
    }
    return null
  })

  ipcMain.handle('slides:edit-text', (e, op: EditTextOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    pushHistory(session)
    const r = journaledTxn(session, 'edit', {
      ops: [
        {
          op: 'setText',
          target: { slide: op.slideIndex, el: op.sourceId },
          paragraphs: op.paragraphs,
          ...(op.groupId ? { group: op.groupId } : {}),
        },
      ],
    })
    if (!r.applied) {
      session.undoStack.pop()
      return null
    }
    const levelDirty = (r.records?.[0]?.after as { levelDirty?: boolean } | undefined)?.levelDirty
    if (op.groupId || levelDirty) return rebuildSlide(session, op.slideIndex)
    const rendered = applyAutofitResize(
      session,
      op.slideIndex,
      op.sourceId,
      rebuildSlide(session, op.slideIndex),
    )
    return syncAutofitScale(session, op.slideIndex, op.sourceId, rendered)
  })

  ipcMain.handle('slides:set-element-font', (e, op: SetElementFontOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const font = {
      fontFamily: op.fontFamily,
      fontSizePt: op.fontSizePt,
      fontSizeStep: op.fontSizeStep,
      strike: op.strike,
      bold: op.bold,
      italic: op.italic,
      underline: op.underline,
      color: op.color,
    }
    pushHistory(session)
    const r = journaledTxn(session, 'edit', {
      isolation: 'per_op',
      ops: op.sourceIds.map((id) => ({
        op: 'setFont',
        target: { slide: op.slideIndex, el: id },
        font,
        ...(op.groupId ? { group: op.groupId } : {}),
      })),
    })
    if (!r.applied) {
      session.undoStack.pop()
      return null
    }
    let rendered = rebuildSlide(session, op.slideIndex)
    for (const id of op.sourceIds) {
      rendered = applyAutofitResize(session, op.slideIndex, id, rendered)
      rendered = syncAutofitScale(session, op.slideIndex, id, rendered)
    }
    return rendered
  })

  ipcMain.handle('slides:set-element-paragraph-format', (e, op: SetElementParagraphFormatOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const format = {
      bullet: op.bullet,
      bulletChar: op.bulletChar,
      bulletFont: op.bulletFont,
      numType: op.numType,
      startAt: op.startAt,
      bulletImage: op.bulletImage,
      bulletHangEmu: op.bulletHangEmu,
      bulletSizePct: op.bulletSizePct,
      bulletColor: op.bulletColor,
      lineSpacingPct: op.lineSpacingPct,
      spaceBeforePt: op.spaceBeforePt,
      spaceAfterPt: op.spaceAfterPt,
      align: op.align,
      rtl: op.rtl,
      indentDelta: op.indentDelta,
    }
    pushHistory(session)
    const r = journaledTxn(session, 'edit', {
      isolation: 'per_op',
      ops: op.sourceIds.map((id) => ({
        op: 'setParagraphFormat',
        target: { slide: op.slideIndex, el: id },
        format,
        ...(op.groupId ? { group: op.groupId } : {}),
      })),
    })
    if (!r.applied) {
      session.undoStack.pop()
      return null
    }
    if (op.indentDelta) {

      materializeSlide(session.opened, op.slideIndex)
      return rebuildSlide(session, op.slideIndex)
    }
    let rendered = rebuildSlide(session, op.slideIndex)
    for (const id of op.sourceIds) {
      rendered = applyAutofitResize(session, op.slideIndex, id, rendered)
      rendered = syncAutofitScale(session, op.slideIndex, id, rendered)
    }
    return rendered
  })

  const transformPayload = (
    session: Session,
    slideIndex: number,
    fitWidthPx: number,
    item: Omit<EditTransformOp, 'slideIndex' | 'fitWidthPx' | 'preview'>,
  ) => {
    const slide = session.opened.deck.slides[slideIndex]
    if (!slide) return null
    const childId = item.groupId
      ? resolveGroupChildId(slide, item.groupId, item.sourceId)
      : item.sourceId
    const grpChild = item.groupId ? findGroupChild(slide, item.groupId, childId) : null
    if (item.groupId && !grpChild) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    let box: { x: number; y: number; cx: number; cy: number }
    if (grpChild) {
      const ch = grpChild.grp.childOffset
      const chX = ch?.x ?? grpChild.grp.transform.offset.x
      const chY = ch?.y ?? grpChild.grp.transform.offset.y
      const gExt = grpChild.grp.transform.offset
      const gsx = ch?.cx ? gExt.cx / ch.cx : 1
      const gsy = ch?.cy ? gExt.cy / ch.cy : 1
      box = {
        x: toEmu(item.xPx / gsx) + chX,
        y: toEmu(item.yPx / gsy) + chY,
        cx: toEmu(item.wPx / gsx),
        cy: toEmu(item.hPx / gsy),
      }
    } else {
      box = { x: toEmu(item.xPx), y: toEmu(item.yPx), cx: toEmu(item.wPx), cy: toEmu(item.hPx) }
    }
    return {
      op: 'setTransform' as const,
      target: { slide: slideIndex, el: item.sourceId },
      box,
      rotDeg: item.rotationDeg,

      ...(item.groupId ? { group: item.groupId } : { resizeTableGrid: true }),
    }
  }

  ipcMain.handle('slides:edit-transform', (e, op: EditTransformOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const payload = transformPayload(session, op.slideIndex, op.fitWidthPx, op)
    if (!payload) return null

    if (runTxn(session.opened, { dryRun: true, ops: [payload] }).failures?.length) return null

    let pushed = false
    if (op.preview) {
      if (!session.transformPreview) {
        session.previewRedo = session.redoStack
        pushHistory(session)
        pushed = true
        session.transformPreview = true
      }
    } else if (session.transformPreview) {
      session.transformPreview = false
      session.previewRedo = undefined
    } else {
      pushHistory(session)
      pushed = true
    }

    const r = op.preview
      ? runTxn(session.opened, { ops: [payload] })
      : journaledTxn(session, 'edit', { ops: [payload] })
    if (!r.applied) {

      if (pushed) {
        session.undoStack.pop()
        if (op.preview) {
          session.transformPreview = false
          if (session.previewRedo) session.redoStack = session.previewRedo
          session.previewRedo = undefined
        }
      }
      return null
    }
    return rebuildSlide(session, op.slideIndex)
  })

  ipcMain.handle('slides:cancel-transform-preview', (e, op: { slideIndex: number }) => {
    const session = sessions.get(e.sender.id)
    if (!session || !session.transformPreview) return null
    session.transformPreview = false
    const snap = session.undoStack.pop()
    if (snap) restoreSnapshot(session, snap)
    if (session.previewRedo) session.redoStack = session.previewRedo
    session.previewRedo = undefined
    scheduleHistoryNotify(session)
    scheduleDeckBroadcast(session)
    return rebuildSlide(session, op.slideIndex)
  })

  ipcMain.handle('slides:edit-transform-multi', (e, op: EditTransformMultiOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const ops: NonNullable<ReturnType<typeof transformPayload>>[] = []
    for (const item of op.items) {
      const payload = transformPayload(session, op.slideIndex, op.fitWidthPx, item)
      if (!payload) return null
      ops.push(payload)
    }
    if (!ops.length) return null
    const r = sessionTxn(session, { ops })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:edit-connector-endpoints', (e, op: EditConnectorEndpointsOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'setConnectorEndpoints',
          target: { slide: op.slideIndex, el: op.sourceId },
          p1: { x: toEmu(op.x1Px), y: toEmu(op.y1Px) },
          p2: { x: toEmu(op.x2Px), y: toEmu(op.y2Px) },
          start: op.start,
          end: op.end,
        },
      ],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:get-render-slides', (e) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    return session.opened.deck.slides.map((_, i) => rebuildSlide(session, i))
  })

  ipcMain.handle('slides:batch-edit-transform', (e, op: BatchEditTransformOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const r = sessionTxn(session, {
      ops: op.items.map((item) => ({
        op: 'setTransform',
        target: { slide: op.slideIndex, el: item.sourceId },
        box: { x: toEmu(item.xPx), y: toEmu(item.yPx), cx: toEmu(item.wPx), cy: toEmu(item.hPx) },
        rotDeg: item.rotationDeg,

      })),
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:apply-txn', (e, req: ApplyTxnOp): ApplyTxnResult | null => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    return applySessionTxn(session, req)
  })

  ipcMain.handle('slides:apply-edit-script', (e, op: ApplyEditScriptOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const ops = mapScriptOps(session.opened, op)
    if (ops.length === 0) return null
    const plan = runTxn(session.opened, { ops, dryRun: true })
    if (plan.failures?.length) return { error: plan.failures[0]!.error }
    pushHistory(session)
    const r = journaledTxn(session, 'script', { ops })
    if (!r.applied) {
      session.undoStack.pop()
      return { error: r.failures?.[0]?.error ?? 'the transaction could not be applied' }
    }
    let rendered = rebuildSlide(session, op.slideIndex)
    const notes: string[] = []
    for (const rec of r.records ?? []) {
      const o = rec.op
      const id = o.target?.el
      const note = opNote(rec)
      if (note) notes.push(`${id ?? o.op}: ${note}`)
      if (!id || o.group || !rendered) continue
      if (o.op === 'setText') {

        if ((rec.after as { levelDirty?: boolean } | undefined)?.levelDirty) continue
        rendered = applyAutofitResize(session, op.slideIndex, id, rendered)
        rendered = syncAutofitScale(session, op.slideIndex, id, rendered)
      } else if (o.op === 'setFont' || o.op === 'setParagraphFormat') {
        rendered = applyAutofitResize(session, op.slideIndex, id, rendered)
        rendered = syncAutofitScale(session, op.slideIndex, id, rendered)
      }
    }
    return rendered ? { slide: rendered, ...(notes.length ? { notes } : {}) } : null
  })

  ipcMain.handle(
    'slides:local-page-generate',
    async (
      _e,
      op: { specJson: string },
    ): Promise<{ ok: boolean; marker?: string; error?: string; imageFailures?: string[] }> => {
      const parsed = parsePageSpec(String(op?.specJson ?? ''))
      if (!parsed.ok) return { ok: false, error: parsed.error }
      try {
        const started = Date.now()
        const { bytes, imageFailures } = await buildPagePptx(parsed.spec, {
          fontMetrics: getFontMetrics(),
          fetchImage: async (url) => {
            const resp = await fetchRemoteImage(url)
            if (!resp || !resp.ok) return null
            const buf = await readBodyCapped(resp, MAX_REMOTE_IMAGE_BYTES)
            const mime = sniffImageMime(buf) ?? resp.headers.get('content-type') ?? ''
            const ext = /png/.test(mime)
              ? 'png'
              : /gif/.test(mime)
                ? 'gif'
                : /webp/.test(mime)
                  ? 'webp'
                  : /bmp/.test(mime)
                    ? 'bmp'
                    : 'jpg'
            return { bytes: buf, ext }
          },
          imageDims: (bytes) => {
            try {
              const s = nativeImage.createFromBuffer(Buffer.from(bytes)).getSize()
              return s.width > 0 && s.height > 0 ? s : null
            } catch {
              return null
            }
          },
        })
        console.log(
          `[local-slide] page generated: bytes=${bytes.length} imageFails=${imageFailures.length} ms=${Date.now() - started}`,
        )
        const dir = join(app.getPath('temp'), 'neuprose-local-pages')
        mkdirSync(dir, { recursive: true })
        const path = join(dir, `${randomUUID()}.pptx`)
        await writeFile(path, bytes)
        issuedGeneratedPages.add(path)
        return {
          ok: true,
          marker: GENERATED_PAGE_PREFIX + path,
          ...(imageFailures.length ? { imageFailures } : {}),
        }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    'slides:land-generated-pages',
    async (
      e,
      pageMarkers: string[],
      fitWidthPx: number,
      mode?: 'replace' | 'append' | 'replace_at' | 'insert_at',
      atIndex?: number,
      deckName?: string,
    ): Promise<
      | (OpenResult & {
          appendedFrom?: number
          replacedIndex?: number
          insertedIndex?: number
          fallbackReason?: string
          imageFailures?: { page: number; url: string }[]
        })
      | { error: string }
    > => {

      const readCloudPage = async (marker: string): Promise<{ bytes: Uint8Array }> => {
        if (!marker.startsWith(GENERATED_PAGE_PREFIX))
          throw new Error('expected a generated page marker')
        const path = marker.slice(GENERATED_PAGE_PREFIX.length)
        if (!issuedGeneratedPages.has(path)) throw new Error('unknown generated page marker')
        return { bytes: new Uint8Array(await readFile(path)) }
      }
      const assembleDeck = async (): Promise<{ bytes: Uint8Array }> => {
        const perPage = await Promise.all(pageMarkers.map(readCloudPage))
        const base = await openPptx(perPage[0]!.bytes)
        for (const one of perPage.slice(1)) await mergeSlideFromPptx(base, one.bytes)
        for (const s of base.deck.slides) {
          promoteSlideBackground(s, base.deck.size)
          autofitGeneratedTextBoxes(s)
        }
        return { bytes: await savePptx(base) }
      }

      try {

        if (mode === 'append') {
          const existing = sessions.get(e.sender.id)
          if (!existing) {
            return { error: tm('errNoDeckAppend') }
          }
          const opened = existing.opened
          const beforeCount = opened.deck.slides.length

          const sources: MergeSlideSource[] = []
          let lastErr: string | undefined
          for (const marker of pageMarkers) {
            try {
              const one = await readCloudPage(marker)
              const source = await extractMergeSlideSource(one.bytes)
              if (source) sources.push(source)
              else lastErr = tm('errMergeFailed')
            } catch (pageErr) {
              lastErr = pageErr instanceof Error ? pageErr.message : String(pageErr)
            }
          }
          let merged = 0
          if (sources.length > 0) {
            pushHistory(existing)
            const r = journaledTxn(existing, 'generate', {
              isolation: 'per_op',
              ops: sources.map((source) => ({ op: 'insertSlidePptx', source })),
            })
            merged = r.records?.length ?? 0
            if (merged === 0) existing.undoStack.pop()
            if (!lastErr) lastErr = r.failures?.[0]?.error
          }
          if (merged === 0) {
            return { error: tm('errAppendFailed', { reason: lastErr ?? tm('errUnknown') }) }
          }
          existing.fitWidthPx = fitWidthPx

          const bytes = await savePptx(opened)
          await saveDraftAfterGenerate(e.sender, existing, bytes, 'append', deckName)

          if (existing.path) {
            existing.opened = await openPptx(bytes)
            existing.metaDirty = false
          }
          return {
            path: existing.path,
            slides: buildAllRenderSlides(existing.opened, fitWidthPx),
            size: { cx: existing.opened.deck.size.cx, cy: existing.opened.deck.size.cy },
            defaultFont: deckDefaultFont(existing.opened),
            appendedFrom: beforeCount,
            ...(lastErr && merged < pageMarkers.length
              ? { fallbackReason: tm('errPartialAppend', { reason: lastErr }) }
              : {}),
          }
        }

        if (mode === 'replace_at') {
          const existing = sessions.get(e.sender.id)
          if (!existing) {
            return { error: tm('errNoDeckReplace') }
          }
          const opened = existing.opened
          const total = opened.deck.slides.length
          if (atIndex == null || !Number.isInteger(atIndex) || atIndex < 0 || atIndex >= total) {
            return { error: tm('errIndexRange', { max: total - 1 }) }
          }
          const marker = pageMarkers[0]
          if (!marker || pageMarkers.length !== 1) {
            return { error: tm('errReplaceNeedsOne') }
          }
          const one = await readCloudPage(marker)
          const source = await extractMergeSlideSource(one.bytes)
          if (!source) {
            return { error: tm('errMergeFailed') }
          }
          pushHistory(existing)
          const r = journaledTxn(existing, 'generate', {
            ops: [{ op: 'insertSlidePptx', source, at: atIndex, replace: true }],
          })
          if (!r.applied) {
            existing.undoStack.pop()
            return { error: r.failures?.[0]?.error ?? tm('errReplaceFailed') }
          }
          existing.fitWidthPx = fitWidthPx
          const bytes = await savePptx(opened)
          await saveDraftAfterGenerate(e.sender, existing, bytes, 'append', deckName)
          if (existing.path) {
            existing.opened = await openPptx(bytes)
            existing.metaDirty = false
          }
          return {
            path: existing.path,
            slides: buildAllRenderSlides(existing.opened, fitWidthPx),
            size: { cx: existing.opened.deck.size.cx, cy: existing.opened.deck.size.cy },
            defaultFont: deckDefaultFont(existing.opened),
            replacedIndex: atIndex,
          }
        }

        if (mode === 'insert_at') {
          const existing = sessions.get(e.sender.id)
          if (!existing) {
            return { error: tm('errNoDeckInsert') }
          }
          const opened = existing.opened
          const total = opened.deck.slides.length
          if (atIndex == null || !Number.isInteger(atIndex) || atIndex < 0 || atIndex > total) {
            return { error: tm('errIndexRange', { max: total }) }
          }
          const marker = pageMarkers[0]
          if (!marker || pageMarkers.length !== 1) {
            return { error: tm('errInsertNeedsOne') }
          }
          const one = await readCloudPage(marker)
          const source = await extractMergeSlideSource(one.bytes)
          if (!source) {
            return { error: tm('errMergeFailed') }
          }
          pushHistory(existing)
          const r = journaledTxn(existing, 'generate', {
            ops: [{ op: 'insertSlidePptx', source, at: atIndex }],
          })
          if (!r.applied) {
            existing.undoStack.pop()
            return { error: r.failures?.[0]?.error ?? tm('errInsertFailed') }
          }
          existing.fitWidthPx = fitWidthPx
          const bytes = await savePptx(opened)
          await saveDraftAfterGenerate(e.sender, existing, bytes, 'append', deckName)
          if (existing.path) {
            existing.opened = await openPptx(bytes)
            existing.metaDirty = false
          }
          return {
            path: existing.path,
            slides: buildAllRenderSlides(existing.opened, fitWidthPx),
            size: { cx: existing.opened.deck.size.cx, cy: existing.opened.deck.size.cy },
            defaultFont: deckDefaultFont(existing.opened),
            insertedIndex: atIndex,
          }
        }

        const { bytes } = await assembleDeck()
        const opened = await openPptx(bytes)
        const replaceSession: Session = {
          path: '',
          opened,
          fitWidthPx,
          undoStack: [],
          redoStack: [],
        }
        const old = sessions.get(e.sender.id)
        carryHistoryForReplacement(old, replaceSession)
        sessions.set(e.sender.id, replaceSession)

        if (old) for (const id of attachedIds(old)) sessions.set(id, replaceSession)

        await saveDraftAfterGenerate(e.sender, replaceSession, bytes, 'replace', deckName)
        scheduleDeckBroadcast(replaceSession)
        return {
          path: replaceSession.path,
          slides: buildAllRenderSlides(opened, fitWidthPx),
          size: { cx: opened.deck.size.cx, cy: opened.deck.size.cy },
          defaultFont: deckDefaultFont(opened),
        }
      } catch (err) {
        return { error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    'slides:new-blank',
    async (e, fitWidthPx: number, size?: unknown): Promise<OpenResult> => {
      const opened = await openPptx(await createBlankPptx())

      const side = (v: unknown): v is number =>
        typeof v === 'number' && Number.isInteger(v) && v >= 914400 && v <= 51206400
      const s = size as { cx?: unknown; cy?: unknown } | undefined
      if (s && side(s.cx) && side(s.cy)) setSlideSize(opened, s.cx, s.cy)
      if (!detachAgentWorkspaceView(e.sender)) await requireAgentWorkspaceFence(e.sender)
      sessions.set(e.sender.id, { path: '', opened, fitWidthPx, undoStack: [], redoStack: [] })
      scheduleHistoryNotify(sessions.get(e.sender.id)!)
      return {
        path: '',
        slides: buildAllRenderSlides(opened, fitWidthPx),
        size: { cx: opened.deck.size.cx, cy: opened.deck.size.cy },
        defaultFont: deckDefaultFont(opened),
      }
    },
  )

  ipcMain.handle('slides:add-element', (e, op: AddElementOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const paragraphs: Paragraph[] | undefined = op.paragraphs?.length
      ? (op.paragraphs as Paragraph[])
      : op.text
        ? op.text.split('\n').map((line) => ({ runs: [{ text: line }] }))
        : undefined
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'addElement',
          target: { slide: op.slideIndex },
          kind: op.kind,
          offset: { x: toEmu(op.xPx), y: toEmu(op.yPx), cx: toEmu(op.wPx), cy: toEmu(op.hPx) },
          ...(paragraphs ? { paragraphs } : {}),
          ...(op.fillColor ? { fill: op.fillColor } : {}),
          ...(op.stroke
            ? {
                stroke: {
                  color: op.stroke.color,
                  widthEmu: Math.round(op.stroke.widthPt * EMU_PER_PT),
                },
              }
            : {}),
          ...(op.bodyPr ? { bodyPr: op.bodyPr } : {}),
        },
      ],
    })
    if (!r) return null
    const rebuilt = rebuildSlide(session, op.slideIndex)
    return rebuilt ? { slide: rebuilt, sourceId: r.records![0]!.created![0]! } : null
  })

  ipcMain.handle('slides:delete-element', (e, op: DeleteElementOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    pushHistory(session)
    const r = journaledTxn(session, 'edit', {
      ops: [{ op: 'deleteElement', target: { slide: op.slideIndex, el: op.sourceId } }],
    })
    if (!r.applied) {
      session.undoStack.pop()
      return null
    }
    return rebuildSlide(session, op.slideIndex)
  })

  ipcMain.handle('slides:delete-elements', (e, op: DeleteElementsOp) => {
    const session = sessions.get(e.sender.id)
    if (!session || !op.sourceIds.length) return null
    const r = sessionTxn(session, {
      isolation: 'per_op',
      ops: op.sourceIds.map((id) => ({
        op: 'deleteElement' as const,
        target: { slide: op.slideIndex, el: id },
      })),
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:edit-stroke', (e, op: EditStrokeOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const patch = op.stroke
      ? {
          color: op.stroke.color,
          widthEmu: Math.round(op.stroke.widthPt * EMU_PER_PT),
          ...(op.stroke.dash ? { dash: op.stroke.dash } : {}),
          ...(op.stroke.cap ? { cap: op.stroke.cap } : {}),
          ...(op.stroke.join ? { join: op.stroke.join } : {}),
          ...(op.stroke.compound ? { compound: op.stroke.compound } : {}),
          ...(op.stroke.gradient
            ? {
                gradient: {
                  stops: op.stroke.gradient.stops,
                  angle: Math.round(op.stroke.gradient.angleDeg * 60000),
                },
              }
            : {}),
        }
      : null
    pushHistory(session)
    const r = journaledTxn(session, 'edit', {
      ops: [
        {
          op: 'setStroke',
          target: { slide: op.slideIndex, el: op.sourceId },
          stroke: patch,
          ...(op.groupId ? { group: op.groupId } : {}),
        },
      ],
    })
    if (!r.applied) {
      session.undoStack.pop()
      return null
    }
    return rebuildSlide(session, op.slideIndex)
  })

  ipcMain.handle('slides:flip-elements', (e, op: FlipElementOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'flipElements',
          target: { slide: op.slideIndex },
          els: op.sourceIds,
          axis: op.axis,
          ...(op.groupId ? { group: op.groupId } : {}),
        },
      ],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:edit-picture-src-rect', (e, op: EditPictureSrcRectOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    let box: { x: number; y: number; cx: number; cy: number } | undefined
    if (op.boxPx && op.fitWidthPx) {
      const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
      const scale = op.fitWidthPx / baseWidthPx
      const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
      box = {
        x: toEmu(op.boxPx.x),
        y: toEmu(op.boxPx.y),
        cx: toEmu(op.boxPx.w),
        cy: toEmu(op.boxPx.h),
      }
    }
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'setPictureSrcRect',
          target: { slide: op.slideIndex, el: op.sourceId },
          srcRect: op.srcRect,
          ...(box ? { box } : {}),
        },
      ],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:group-elements', (e, op: GroupElementsOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [{ op: 'groupElements', target: { slide: op.slideIndex }, els: op.sourceIds }],
    })
    if (!r) return null
    const renderSlide = rebuildSlide(session, op.slideIndex)
    return renderSlide ? { slide: renderSlide, groupId: r.records![0]!.created![0]! } : null
  })

  ipcMain.handle('slides:ungroup-element', (e, op: UngroupElementOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [{ op: 'ungroupElement', target: { slide: op.slideIndex, el: op.sourceId } }],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:edit-background', async (e, op: EditBackgroundOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slides = session.opened.deck.slides
    const before = slides.map((s) => s.path)
    const targets = op.slideIndex === -1 ? slides : [slides[op.slideIndex]].filter(Boolean)
    if (targets.length === 0) return null

    if (op.kind === 'image') {
      let source: { bytes: Uint8Array; ext: string } | { mediaPath: string }
      if (op.pick !== false) {
        const r = await showOpenDialogWithMemory(dialog, dialogParent(), {
          title: tm('dlgInsertImage'),
          properties: ['openFile' as const],
          filters: [
            {
              name: tm('filterImages'),
              extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp', 'tif', 'tiff'],
            },
          ],
        })
        if (r.canceled || !r.filePaths[0]) return null
        const bytes = await readFile(r.filePaths[0])
        source = {
          bytes: new Uint8Array(bytes),
          ext: r.filePaths[0].split('.').pop()!.toLowerCase(),
        }
      } else {

        const src = slides[op.sourceSlideIndex ?? op.slideIndex]
        if (src?.background?.type !== 'image') return null
        source = { mediaPath: src.background.mediaRef }
      }
      pushHistory(session)

      let landed: string | null = null
      for (const [i, s] of slides.entries()) {
        if (!targets.includes(s)) continue
        const r = journaledTxn(session, 'edit', {
          ops: [
            {
              op: 'setBackground',
              target: { slide: i },
              kind: 'image',
              source: landed ? { mediaPath: landed } : source,
              tile: op.mode === 'tile',
            },
          ],
        })
        if (r.applied) {
          const used = (r.records![0]!.after as { mediaPath?: string } | undefined)?.mediaPath
          if (used) landed = used
        }
      }
      if (!landed) {
        session.undoStack.pop()
        return null
      }
    } else {
      const common: Record<string, unknown> =
        op.kind === 'solid'
          ? { kind: 'solid', color: op.color }
          : op.kind === 'gradient'
            ? {
                kind: 'gradient',
                from: op.from,
                to: op.to,
                ...(op.angleDeg !== undefined ? { angleDeg: op.angleDeg } : {}),
                ...(op.radial ? { radial: true } : {}),
              }
            : op.kind === 'reset'
              ? { kind: 'reset' }
              : { kind: 'graphics', hidden: op.hidden }
      pushHistory(session)
      const r = journaledTxn(session, 'edit', {
        ops: slides
          .map((s, i) => ({ s, i }))
          .filter(({ s }) => targets.includes(s))
          .map(({ i }) => ({ op: 'setBackground', target: { slide: i }, ...common })),
      })
      if (!r.applied) {
        session.undoStack.pop()
        return null
      }
    }
    session.fitWidthPx = op.fitWidthPx
    return buildSlideUpdate(
      session,
      before,
      targets.map((s) => slides.indexOf(s)),
    )
  })

  ipcMain.handle('slides:edit-image-fill', async (e, op: EditFillImageOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slide = session.opened.deck.slides[op.slideIndex]
    if (!slide || op.targets.length === 0) return null
    let bytes: Uint8Array
    let ext: string
    if (op.source) {

      bytes = new Uint8Array(Buffer.from(op.source.base64, 'base64'))
      ext = op.source.ext.toLowerCase()
    } else {
      const r = await showOpenDialogWithMemory(dialog, dialogParent(), {
        title: tm('dlgInsertImage'),
        properties: ['openFile' as const],
        filters: [
          {
            name: tm('filterImages'),
            extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp', 'tif', 'tiff'],
          },
        ],
      })
      if (r.canceled || !r.filePaths[0]) return null
      bytes = new Uint8Array(await readFile(r.filePaths[0]))
      ext = r.filePaths[0].split('.').pop()!.toLowerCase()
    }
    pushHistory(session)

    let landed: string | null = null
    let applied = 0
    for (const target of op.targets) {
      const r = journaledTxn(session, 'edit', {
        ops: [
          {
            op: 'setImageFill',
            target: { slide: op.slideIndex, el: target.sourceId },
            source: landed ? { mediaPath: landed } : { bytes, ext },
            tile: op.mode === 'tile',
            ...(target.groupId ? { group: target.groupId } : {}),
          },
        ],
      })
      if (r.applied) {
        applied += 1
        const used = (r.records![0]!.after as { mediaPath?: string } | undefined)?.mediaPath
        if (used) landed = used
      }
    }
    if (!applied) {
      session.undoStack.pop()
      return null
    }
    return rebuildSlide(session, op.slideIndex)
  })

  ipcMain.handle('slides:pick-picture-file', async () => {
    const r = await showOpenDialogWithMemory(dialog, dialogParent(), {
      title: tm('dlgReplacePicture'),
      properties: ['openFile' as const],
      filters: [
        {
          name: tm('filterImages'),
          extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp', 'tif', 'tiff'],
        },
      ],
    })
    if (r.canceled || !r.filePaths[0]) return null
    const filePath = r.filePaths[0]
    return {
      base64: (await readFile(filePath)).toString('base64'),
      ext: filePath.split('.').pop()!.toLowerCase(),
    }
  })
  ipcMain.handle('slides:insert-image', async (e, slideIndex: number, fitWidthPx: number) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slide = session.opened.deck.slides[slideIndex]
    if (!slide) return null
    const parent = dialogParent()
    const options = {
      title: tm('dlgInsertImage'),
      properties: ['openFile' as const],
      filters: [
        {
          name: tm('filterImages'),
          extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp', 'tif', 'tiff'],
        },
      ],
    }
    const r = await showOpenDialogWithMemory(dialog, parent, options)
    if (r.canceled || !r.filePaths[0]) return null
    const filePath = r.filePaths[0]
    const bytes = await readFile(filePath)
    const ext = filePath.split('.').pop()!.toLowerCase()

    const deckSize = session.opened.deck.size
    let natural: { width: number; height: number } | null = null
    if (ext === 'tif' || ext === 'tiff') {
      const decoded = tiffToPng(new Uint8Array(bytes))
      if (decoded) natural = { width: decoded.width, height: decoded.height }
    } else {
      const img = nativeImage.createFromPath(filePath)
      if (!img.isEmpty()) natural = img.getSize()
    }
    const offset = pictureFrame(
      { width: deckSize.cx, height: deckSize.cy },
      natural,
      imageDpiFromBytes(new Uint8Array(bytes)),
      DEFAULT_PICTURE_DPI,
    )

    const txn = sessionTxn(session, {
      ops: [
        {
          op: 'addPicture',
          target: { slide: slideIndex },
          bytes: new Uint8Array(bytes),
          ext,
          offset,
        },
      ],
    })
    if (!txn) return { error: 'unsupported' as const, ext }
    session.fitWidthPx = fitWidthPx
    const rebuilt = rebuildSlide(session, slideIndex)
    return rebuilt ? { slide: rebuilt, sourceId: txn.records![0]!.created![0]! } : null
  })

  ipcMain.handle('slides:edit-fill', (e, op: EditFillOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const fill =
      typeof op.fill === 'string'
        ? op.fill
        : {
            stops: gradientStops(op.fill.gradient),
            ...((pk) =>
              pk
                ? {
                    path: pk,
                    ...((ft) => (ft ? { fillTo: ft } : {}))(gradientFillTo(op.fill.gradient)),
                  }
                : { angle: Math.round((op.fill.gradient.angleDeg ?? 0) * 60000) })(
              gradientPathKind(op.fill.gradient),
            ),
          }
    pushHistory(session)
    const r = journaledTxn(session, 'edit', {
      ops: [
        {
          op: 'setFill',
          target: { slide: op.slideIndex, el: op.sourceId },
          fill,
          ...(op.groupId ? { group: op.groupId } : {}),
        },
      ],
    })
    if (!r.applied) {
      session.undoStack.pop()
      return null
    }
    return rebuildSlide(session, op.slideIndex)
  })

  ipcMain.handle('slides:add-slide', (e, op: AddSlideOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'duplicateSlide',
          target: { slide: op.sourceIndex },
          ...(op.clearText ? { clearText: true } : {}),
        },
      ],
    })
    if (!r) return null
    session.fitWidthPx = op.fitWidthPx
    markMetaDirty(session)
    return {
      ...buildSlideUpdate(session, before),
      index: op.sourceIndex + 1,
    }
  })

  ipcMain.handle('slides:copy-slides', (e, op: CopySlidesOp) => {
    const session = sessions.get(e.sender.id)
    if (!session || !op.slideIndexes.length) return false
    const bundles: SlideBundle[] = []
    for (const i of op.slideIndexes) {
      const bundle = copySlide(session.opened, i)
      if (!bundle) return false
      bundles.push(bundle)
    }
    const pngs = op.pngs?.length === bundles.length ? op.pngs : undefined
    slideClipboard = { bundles, ...(pngs ? { pngs } : {}) }

    clipboard.writeBuffer('io.neuprose.slides.slide', Buffer.from('1'))
    return true
  })

  ipcMain.handle('slides:has-slide-clipboard', () => slideClipboard !== null)

  const performSlidePaste = (
    session: Session,
    op: PasteSlideOp,
    before = session.opened.deck.slides.map((s) => s.path),
    restored: number[] = [],
  ): PasteSlideResult | null => {
    if (!slideClipboard) return null
    const picture = op.mode === 'picture'
    const { bundles, pngs } = slideClipboard
    if (picture && !pngs) return null
    const r = journaledTxn(session, 'edit', {
      ops: bundles.map((bundle, j) => ({
        op: 'pasteSlide',
        afterIndex: picture ? op.afterIndex : op.afterIndex + j,
        mode: op.mode,
        ...(picture ? { png: pngs![j] } : { bundle }),
      })),
    })
    if (!r.applied) return null
    const rec = r.records![0]!
    session.fitWidthPx = op.fitWidthPx

    markMetaDirty(session)
    const created = r.records!.flatMap((x) => x.created ?? [])
    const index = (rec.after as { index: number }).index
    return {
      ...buildSlideUpdate(session, before, [
        ...restored,
        ...Array.from({ length: picture ? 1 : bundles.length }, (_, j) => index + j),
      ]),
      index,
      count: picture ? 0 : bundles.length,
      ...(created.length ? { sourceIds: created } : {}),
    }
  }

  ipcMain.handle('slides:paste-slide', (e, op: PasteSlideOp) => {
    const session = sessions.get(e.sender.id)
    if (!session || !slideClipboard) return null
    pushHistory(session)
    const r = performSlidePaste(session, op)
    if (!r) {
      session.undoStack.pop()
      return null
    }
    lastSlidePaste.set(e.sender.id, {
      afterIndex: op.afterIndex,
      undoLen: session.undoStack.length,
      changed: op.mode === 'picture' ? [r.index] : [],
    })
    return r
  })

  ipcMain.handle('slides:repaste-slide', (e, op: RepasteSlideOp) => {
    const session = sessions.get(e.sender.id)
    const rec = lastSlidePaste.get(e.sender.id)
    if (!session || !slideClipboard || !rec) return null
    if (session.undoStack.length !== rec.undoLen) return null
    const snap = session.undoStack.pop()
    if (!snap) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    restoreSnapshot(session, snap)
    pushHistory(session)
    const r = performSlidePaste(
      session,
      {
        afterIndex: rec.afterIndex,
        fitWidthPx: op.fitWidthPx,
        mode: op.mode,
      },
      before,
      rec.changed,
    )
    if (!r) {
      session.undoStack.pop()
      return null
    }
    rec.undoLen = session.undoStack.length
    rec.changed = op.mode === 'picture' ? [r.index] : []
    return r
  })

  ipcMain.handle('slides:add-blank-slide', (e, op: AddBlankSlideOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    const r = sessionTxn(session, {
      ops: [
        { op: 'addBlankSlide', target: { slide: op.sourceIndex } },

        ...(op.before
          ? [{ op: 'moveSlide', target: { slide: op.sourceIndex }, to: op.sourceIndex + 1 }]
          : []),
      ],
    })
    if (!r) return null
    session.fitWidthPx = op.fitWidthPx

    markMetaDirty(session)
    return {
      ...buildSlideUpdate(session, before),
      index: op.before ? op.sourceIndex : op.sourceIndex + 1,
    }
  })

  const resolveLayoutPath = (session: Session, layoutPath?: string): string | undefined => {
    if (!layoutPath?.startsWith(BUILTIN_LAYOUT_PREFIX)) return layoutPath
    return (
      ensureBuiltinLayout(
        session.opened.archive,
        session.opened.deck.size,
        layoutPath.slice(BUILTIN_LAYOUT_PREFIX.length),
      ) ?? undefined
    )
  }

  ipcMain.handle('slides:add-slide-with-layout', (e, op: AddSlideWithLayoutOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const before = session.opened.deck.slides.map((s) => s.path)

    pushHistory(session)
    const layoutPath = resolveLayoutPath(session, op.layoutPath)
    const r = layoutPath
      ? journaledTxn(session, 'edit', {
          ops: [{ op: 'addSlideWithLayout', target: { slide: op.sourceIndex }, layoutPath }],
        })
      : null
    if (!r?.applied) {
      session.undoStack.pop()
      return null
    }
    session.fitWidthPx = op.fitWidthPx
    markMetaDirty(session)
    return {
      ...buildSlideUpdate(session, before),
      index: op.sourceIndex + 1,
    }
  })

  ipcMain.handle('slides:get-layouts', (e) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const layouts = listSlideLayouts(session.opened.archive)

    if (shouldOfferBuiltinLayouts(layouts)) {
      layouts.push(
        ...builtinLayoutInfos(session.opened.deck.size, new Set(layouts.map((l) => l.name))),
      )
    }
    return { layouts, size: { ...session.opened.deck.size } }
  })

  const buildMasterRenderSlide = (session: Session): RenderSlide | null => {
    const me = session.masterEdit
    if (!me) return null
    return buildRenderSlide(me.slide, session.opened.deck.size, {
      fitWidthPx: session.fitWidthPx,
      media: makeMediaResolver(session.opened),
      metrics: getFontMetrics(),
    })
  }

  const masterTxn = (session: Session, me: { partPath: string; slide: Slide }, op: Op) =>
    sessionTxn(session, { ops: [op], parts: new Map([[me.partPath, me.slide]]) })

  const masterEditDone = (session: Session): RenderSlide | null => {
    markMetaDirty(session)
    return buildMasterRenderSlide(session)
  }

  ipcMain.handle('slides:master-enter', (e, fitWidthPx: number): MasterEnterResult | null => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    session.fitWidthPx = fitWidthPx
    const items: MasterEnterResult['items'] = []
    for (const p of listMasterParts(session.opened.archive)) {
      const slide = parseMasterPart(session.opened.archive, p.partPath)
      if (!slide) continue
      const rendered = buildRenderSlide(slide, session.opened.deck.size, {
        fitWidthPx,
        media: makeMediaResolver(session.opened),
        metrics: getFontMetrics(),
      })
      items.push({ partPath: p.partPath, kind: p.kind, name: p.name, slide: rendered })
      if (!session.masterEdit) session.masterEdit = { partPath: p.partPath, slide }
    }
    return items.length ? { items } : null
  })

  ipcMain.handle('slides:master-open', (e, partPath: string) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slide = parseMasterPart(session.opened.archive, partPath)
    if (!slide) return null
    session.masterEdit = { partPath, slide }
    return buildMasterRenderSlide(session)
  })

  ipcMain.handle('slides:master-close', (e) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    session.masterEdit = null

    return buildAllRenderSlides(session.opened, session.fitWidthPx)
  })

  ipcMain.handle('slides:master-edit-text', (e, op: MasterEditTextOp) => {
    const session = sessions.get(e.sender.id)
    const me = session?.masterEdit
    if (!session || !me) return null
    const r = masterTxn(session, me, {
      op: 'setText',
      target: { part: me.partPath, el: op.sourceId },
      paragraphs: op.paragraphs,
    })
    if (!r) return null
    return masterEditDone(session)
  })

  ipcMain.handle('slides:master-edit-transform', (e, op: MasterEditTransformOp) => {
    const session = sessions.get(e.sender.id)
    const me = session?.masterEdit
    if (!session || !me) return null
    const el = me.slide.elements.find((x) => x.id === op.sourceId)
    if (!el) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    if (op.preview) {

      if (!session.transformPreview) {
        pushHistory(session)
        session.transformPreview = true
      }
      el.transform = {
        ...el.transform,
        offset: { x: toEmu(op.xPx), y: toEmu(op.yPx), cx: toEmu(op.wPx), cy: toEmu(op.hPx) },
        rot: Math.round(op.rotationDeg * 60000),
      }
      return buildMasterRenderSlide(session)
    }
    const payload = {
      op: 'setTransform',
      target: { part: me.partPath, el: op.sourceId },
      box: { x: toEmu(op.xPx), y: toEmu(op.yPx), cx: toEmu(op.wPx), cy: toEmu(op.hPx) },
      rotDeg: op.rotationDeg,
    }
    const seed = new Map([[me.partPath, me.slide]])
    let r: TxnResult | null
    if (session.transformPreview) {

      session.transformPreview = false
      const applied = journaledTxn(session, 'edit', { ops: [payload], parts: seed })
      r = applied.applied ? applied : null
    } else {
      r = sessionTxn(session, { ops: [payload], parts: seed })
    }
    if (!r) return null
    return masterEditDone(session)
  })

  ipcMain.handle('slides:master-edit-fill', (e, op: MasterEditFillOp) => {
    const session = sessions.get(e.sender.id)
    const me = session?.masterEdit
    if (!session || !me) return null
    const fill =
      typeof op.fill === 'string'
        ? op.fill
        : {
            stops: gradientStops(op.fill.gradient),
            ...((pk) =>
              pk
                ? {
                    path: pk,
                    ...((ft) => (ft ? { fillTo: ft } : {}))(gradientFillTo(op.fill.gradient)),
                  }
                : { angle: Math.round((op.fill.gradient.angleDeg ?? 0) * 60000) })(
              gradientPathKind(op.fill.gradient),
            ),
          }
    const r = masterTxn(session, me, {
      op: 'setFill',
      target: { part: me.partPath, el: op.sourceId },
      fill,
    })
    if (!r) return null
    return masterEditDone(session)
  })

  ipcMain.handle('slides:master-edit-stroke', (e, op: MasterEditStrokeOp) => {
    const session = sessions.get(e.sender.id)
    const me = session?.masterEdit
    if (!session || !me) return null
    const r = masterTxn(session, me, {
      op: 'setStroke',
      target: { part: me.partPath, el: op.sourceId },
      stroke: op.stroke
        ? { color: op.stroke.color, widthEmu: Math.round(op.stroke.widthPt * EMU_PER_PT) }
        : null,
    })
    if (!r) return null
    return masterEditDone(session)
  })

  ipcMain.handle('slides:master-delete-element', (e, op: MasterDeleteElementOp) => {
    const session = sessions.get(e.sender.id)
    const me = session?.masterEdit
    if (!session || !me) return null
    const r = masterTxn(session, me, {
      op: 'deleteElement',
      target: { part: me.partPath, el: op.sourceId },
    })
    if (!r) return null
    return masterEditDone(session)
  })

  ipcMain.handle('slides:master-add-element', (e, op: MasterAddElementOp) => {
    const session = sessions.get(e.sender.id)
    const me = session?.masterEdit
    if (!session || !me) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const r = masterTxn(session, me, {
      op: 'addElement',
      target: { part: me.partPath },
      kind: op.kind,
      offset: { x: toEmu(op.xPx), y: toEmu(op.yPx), cx: toEmu(op.wPx), cy: toEmu(op.hPx) },
      ...(op.paragraphs?.length ? { paragraphs: op.paragraphs as Paragraph[] } : {}),
      ...(op.fillColor ? { fill: op.fillColor } : {}),
      ...(op.stroke
        ? {
            stroke: {
              color: op.stroke.color,
              widthEmu: Math.round(op.stroke.widthPt * EMU_PER_PT),
            },
          }
        : {}),
      ...(op.bodyPr ? { bodyPr: op.bodyPr } : {}),
    })
    const sourceId = r?.records?.[0]?.created?.[0]
    if (!r || !sourceId) return null
    return { slide: masterEditDone(session), sourceId }
  })

  ipcMain.handle('slides:edit-picture-opacity', (e, op: EditPictureOpacityOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'setPictureOpacity',
          target: { slide: op.slideIndex, el: op.sourceId },
          opacity: op.opacity,
        },
      ],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:set-slide-size', (e, op: SetSlideSizeOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, { ops: [{ op: 'setSlideSize', cx: op.cx, cy: op.cy }] })
    if (!r) return null
    markMetaDirty(session)
    return buildAllRenderSlides(session.opened, session.fitWidthPx)
  })

  ipcMain.handle('slides:get-slide-size', (e) => {
    const session = sessions.get(e.sender.id)
    return session ? { ...session.opened.deck.size } : null
  })

  ipcMain.handle('slides:set-slide-layout', (e, op: SetSlideLayoutOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    pushHistory(session)
    const layoutPath = resolveLayoutPath(session, op.layoutPath)

    const r =
      op.layoutPath && !layoutPath
        ? null
        : journaledTxn(session, 'edit', {
            ops: [
              {
                op: 'setSlideLayout',
                target: { slide: op.slideIndex },
                ...(layoutPath ? { layoutPath } : {}),
              },
            ],
          })
    if (!r?.applied) {
      session.undoStack.pop()
      return null
    }
    return rebuildSlide(session, op.slideIndex)
  })

  ipcMain.handle('slides:find-replace', (e, op: FindReplaceOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'findReplace',
          find: op.find,
          replace: op.replace,
          matchCase: op.matchCase,
          firstOnly: op.firstOnly,
          slideIndex: op.slideIndex,
          elementId: op.elementId,
        },
      ],
    })
    if (!r) return { count: 0, update: null }
    const { count, changedSlides } = r.records![0]!.after as {
      count: number
      changedSlides: number[]
    }
    return { count, update: buildSlideUpdate(session, before, changedSlides) }
  })

  ipcMain.handle('slides:delete-slide', (e, slideIndex: number) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    const r = sessionTxn(session, { ops: [{ op: 'deleteSlide', target: { slide: slideIndex } }] })
    if (!r) return null
    markMetaDirty(session)
    return buildSlideUpdate(session, before)
  })

  ipcMain.handle('slides:delete-slides', (e, op: DeleteSlidesOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    const indexes = [...new Set(op.slideIndexes)].sort((a, b) => b - a)
    if (!indexes.length || indexes.length >= session.opened.deck.slides.length) return null
    const r = sessionTxn(session, {
      ops: indexes.map((i) => ({ op: 'deleteSlide' as const, target: { slide: i } })),
    })
    if (!r) return null
    markMetaDirty(session)
    return buildSlideUpdate(session, before)
  })

  ipcMain.handle('slides:duplicate-slides', (e, op: DuplicateSlidesOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const steps = planSlideDuplicates(op.slideIndexes)
    if (!steps.length) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    const r = sessionTxn(session, {
      ops: steps.map((st) =>
        'duplicate' in st
          ? { op: 'duplicateSlide' as const, target: { slide: st.duplicate } }
          : { op: 'moveSlide' as const, target: { slide: st.from }, to: st.to },
      ),
    })
    if (!r) return null
    session.fitWidthPx = op.fitWidthPx

    markMetaDirty(session)
    return {
      ...buildSlideUpdate(session, before),
      index: Math.max(...op.slideIndexes) + 1,
    }
  })

  ipcMain.handle('slides:set-slides-hidden', (e, op: SetSlidesHiddenOp) => {
    const session = sessions.get(e.sender.id)
    if (!session || !op.slideIndexes.length) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    const r = sessionTxn(session, {
      ops: op.slideIndexes.map((i) => ({
        op: 'setHidden' as const,
        target: { slide: i },
        hidden: op.hidden,
      })),
    })
    return r ? buildSlideUpdate(session, before, op.slideIndexes) : null
  })

  ipcMain.handle('slides:edit-table-cell', (e, op: EditTableCellOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'setTableCell',
          target: { slide: op.slideIndex, el: op.sourceId },
          row: op.row,
          col: op.col,
          paragraphs: op.paragraphs,
        },
      ],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:table-merge', (e, op: TableMergeIpcOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'tableMerge',
          target: { slide: op.slideIndex, el: op.sourceId },
          kind: op.kind,
          row: op.row,
          col: op.col,
        },
      ],
    })
    if (!r) return null
    const rebuilt = rebuildSlide(session, op.slideIndex)
    return rebuilt
      ? { slide: rebuilt, sourceId: (r.records![0]!.after as { elementId: string }).elementId }
      : null
  })

  ipcMain.handle('slides:table-structure', (e, op: TableStructureIpcOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'tableStructure',
          target: { slide: op.slideIndex, el: op.sourceId },
          kind: op.kind,
          index: op.index,
          ...(op.before ? { before: true } : {}),
        },
      ],
    })
    if (!r) return null
    const rebuilt = rebuildSlide(session, op.slideIndex)
    return rebuilt
      ? { slide: rebuilt, sourceId: (r.records![0]!.after as { elementId: string }).elementId }
      : null
  })

  ipcMain.handle('slides:set-table-row-height', (e, op: SetTableRowHeightOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'setTableRowHeight',
          target: { slide: op.slideIndex, el: op.sourceId },
          row: op.row,
          hEmu: (op.hPx / scale) * EMU_PER_PX_96,
        },
      ],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:set-table-cell-anchor', (e, op: SetTableCellAnchorOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'setTableCellAnchor',
          target: { slide: op.slideIndex, el: op.sourceId },
          row: op.row,
          col: op.col,
          anchor: op.anchor,
        },
      ],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:set-table-col-width', (e, op: SetTableColWidthOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'setTableColWidth',
          target: { slide: op.slideIndex, el: op.sourceId },
          col: op.col,
          wEmu: (op.wPx / scale) * EMU_PER_PX_96,
        },
      ],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:edit-table-style', (e, op: EditTableStyleOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slide = session.opened.deck.slides[op.slideIndex]
    if (!slide) return null

    const elIdx = slide.elements.findIndex((el) => matchesElementRef(el, op.sourceId))
    pushHistory(session)
    const { slideIndex, sourceId, ...style } = op
    const r = journaledTxn(session, 'edit', {
      ops: [{ op: 'setTableStyle', target: { slide: slideIndex, el: sourceId }, ...style }],
    })
    if (!r.applied) {
      session.undoStack.pop()
      return null
    }

    const rebuilt = rebuildSlideWithReparse(session, op.slideIndex)
    if (!rebuilt) return null
    const newId = session.opened.deck.slides[op.slideIndex]?.elements[elIdx]?.id ?? null
    return { slide: rebuilt, sourceId: newId }
  })

  ipcMain.handle('slides:edit-chart', async (e, op: EditChartOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slide = session.opened.deck.slides[op.slideIndex]
    if (!slide) return null

    const elIdx = slide.elements.findIndex((el) => matchesElementRef(el, op.sourceId))

    const chartEl = slide.elements[elIdx] as { type?: string; descr?: string } | undefined
    if (chartEl?.type === 'chart' && chartEl.descr !== 'aislides-chart') {
      const parent = dialogParent()
      const options = {
        type: 'warning' as const,
        buttons: [tm('chartSimplifyOk'), tm('btnCancel')],
        defaultId: 0,
        cancelId: 1,
        message: tm('chartSimplifyTitle'),
        detail: tm('chartSimplifyBody'),
      }
      const r = parent
        ? await dialog.showMessageBox(parent, options)
        : await dialog.showMessageBox(options)
      if (r.response !== 0) return null
    }
    const patch: Parameters<typeof editChartElement>[3] = {
      ...(op.kind ? { kind: op.kind === 'barH' ? 'bar' : op.kind } : {}),
      ...(op.kind === 'barH' ? { barDir: 'bar' as const } : {}),
      ...(op.categories ? { categories: op.categories } : {}),
      ...(op.series ? { series: op.series } : {}),
      ...(op.title !== undefined ? { title: op.title } : {}),
      ...(op.colorScheme
        ? {
            colorScheme:
              chartColorSchemes(session.opened).find((s) => s.key === op.colorScheme)?.colors ??
              CHART_COLOR_SCHEMES[op.colorScheme],
          }
        : {}),
      ...(op.legendPos ? { legendPos: op.legendPos } : {}),
      ...(op.dataLabels !== undefined ? { dataLabels: op.dataLabels } : {}),
      ...(op.gridlines !== undefined ? { gridlines: op.gridlines } : {}),
      ...(op.catAxisTitle !== undefined ? { catAxisTitle: op.catAxisTitle } : {}),
      ...(op.valAxisTitle !== undefined ? { valAxisTitle: op.valAxisTitle } : {}),
      ...(op.gapWidthPct !== undefined ? { gapWidthPct: op.gapWidthPct } : {}),
      ...(op.switchRowCol ? { switchRowCol: true } : {}),
      ...(op.pointColors ? { pointColors: op.pointColors } : {}),
    }
    const r = sessionTxn(session, {
      ops: [{ op: 'setChart', target: { slide: op.slideIndex, el: op.sourceId }, patch }],
    })
    if (!r) return null

    const rebuilt = rebuildSlideWithReparse(session, op.slideIndex)
    if (!rebuilt) return null
    const newId = session.opened.deck.slides[op.slideIndex]?.elements[elIdx]?.id ?? null
    return { slide: rebuilt, sourceId: newId }
  })

  ipcMain.handle('slides:chart-color-schemes', (e) => {
    const session = sessions.get(e.sender.id)
    return session ? chartColorSchemes(session.opened) : null
  })

  ipcMain.handle('slides:get-chart-data', (e, slideIndex: number, sourceId: string) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slide = session.opened.deck.slides[slideIndex]
    if (!slide) return null
    return getChartElementData(slide, sourceId)
  })

  ipcMain.handle('slides:reorder-element', (e, op: ReorderElementOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [
        { op: 'reorderElement', target: { slide: op.slideIndex, el: op.sourceId }, dir: op.dir },
      ],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle(
    'slides:change-shape',
    (e, op: { slideIndex: number; sourceId: string; prst: string; groupId?: string }) => {
      const session = sessions.get(e.sender.id)
      if (!session) return null
      const r = sessionTxn(session, {
        ops: [
          {
            op: 'setShapeGeometry',
            target: { slide: op.slideIndex, el: op.sourceId },
            prst: op.prst,
            ...(op.groupId ? { group: op.groupId } : {}),
          },
        ],
      })
      return r ? rebuildSlide(session, op.slideIndex) : null
    },
  )

  ipcMain.handle(
    'slides:set-shape-adjust',
    (
      e,
      op: {
        slideIndex: number
        sourceId: string
        adjust: Record<string, number>
        groupId?: string
        preview?: boolean
      },
    ) => {
      const session = sessions.get(e.sender.id)
      if (!session) return null
      const payload = {
        op: 'setShapeAdjust',
        target: { slide: op.slideIndex, el: op.sourceId },
        adjust: op.adjust,
        ...(op.groupId ? { group: op.groupId } : {}),
      }

      if (runTxn(session.opened, { dryRun: true, ops: [payload] }).failures?.length) return null

      let pushed = false
      if (op.preview) {
        if (!session.transformPreview) {
          pushHistory(session)
          session.transformPreview = true
          pushed = true
        }
      } else if (session.transformPreview) {
        session.transformPreview = false
      } else {
        pushHistory(session)
        pushed = true
      }
      const r = journaledTxn(session, 'edit', { ops: [payload] })
      if (!r.applied) {
        if (pushed) {
          session.undoStack.pop()
          if (op.preview) session.transformPreview = false
        }
        return null
      }
      return rebuildSlide(session, op.slideIndex)
    },
  )

  ipcMain.handle('slides:set-shape-geometry', (e, op: SetShapeGeometryOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const scale = op.fitWidthPx / (session.opened.deck.size.cx / EMU_PER_PX_96)
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const payload = {
      op: 'setShapeCustomGeometry',
      target: { slide: op.slideIndex, el: op.sourceId },
      path: {
        w: toEmu(op.pathPx.w),
        h: toEmu(op.pathPx.h),
        cmds: op.pathPx.cmds.map((c) => ({ op: c.op, pts: c.pts.map(toEmu) })),
      },
      ...(op.groupId ? { group: op.groupId } : {}),
    }
    if (runTxn(session.opened, { dryRun: true, ops: [payload] }).failures?.length) return null
    let pushed = false
    if (op.preview) {
      if (!session.transformPreview) {
        pushHistory(session)
        session.transformPreview = true
        pushed = true
      }
    } else if (session.transformPreview) {
      session.transformPreview = false
    } else {
      pushHistory(session)
      pushed = true
    }
    const r = journaledTxn(session, 'edit', { ops: [payload] })
    if (!r.applied) {
      if (pushed) {
        session.undoStack.pop()
        if (op.preview) session.transformPreview = false
      }
      return null
    }
    return rebuildSlide(session, op.slideIndex)
  })

  ipcMain.handle(
    'slides:set-text-anchor',
    (e, op: { slideIndex: number; sourceId: string; anchor: 'top' | 'middle' | 'bottom' }) => {
      const session = sessions.get(e.sender.id)
      if (!session) return null
      const r = sessionTxn(session, {
        ops: [
          {
            op: 'setTextAnchor',
            target: { slide: op.slideIndex, el: op.sourceId },
            anchor: op.anchor,
          },
        ],
      })
      return r ? rebuildSlide(session, op.slideIndex) : null
    },
  )

  ipcMain.handle(
    'slides:set-text-body-props',
    (
      e,
      op: {
        slideIndex: number
        sourceId: string
        props: {
          vert?: 'horz' | 'eaVert' | 'vert' | 'vert270' | 'wordArtVert'
          autofit?: 'none' | 'shrink' | 'resize'
          insets?: Partial<{ l: number; t: number; r: number; b: number }>
          wrap?: boolean
        }
      },
    ) => {
      const session = sessions.get(e.sender.id)
      if (!session) return null
      const r = sessionTxn(session, {
        ops: [
          {
            op: 'setTextBodyProps',
            target: { slide: op.slideIndex, el: op.sourceId },
            props: op.props,
          },
        ],
      })
      if (!r) return null

      const rendered = applyAutofitResize(
        session,
        op.slideIndex,
        op.sourceId,
        rebuildSlide(session, op.slideIndex),
      )
      return syncAutofitScale(session, op.slideIndex, op.sourceId, rendered)
    },
  )

  ipcMain.handle(
    'slides:set-effects',
    (e, op: { slideIndex: number; sourceId: string; effects: SetEffectsPatch }) => {
      const session = sessions.get(e.sender.id)
      if (!session) return null
      const r = sessionTxn(session, {
        ops: [
          {
            op: 'setEffects',
            target: { slide: op.slideIndex, el: op.sourceId },
            effects: op.effects,
          },
        ],
      })
      return r ? rebuildSlide(session, op.slideIndex) : null
    },
  )

  const clipboardMarker = (format: string) => {
    try {
      return clipboard.readBuffer(format).length > 0
    } catch {
      return false
    }
  }

  ipcMain.handle('slides:clipboard-external', () => {
    if (slideClipboard && clipboardMarker('io.neuprose.slides.slide')) return { kind: 'slide' }
    if (elementClipboard && elementClipboardMarkerMatches(elementClipboard.token))
      return { kind: 'internal' }
    const img = clipboard.readImage()
    if (!img.isEmpty()) return { kind: 'image', base64: img.toPNG().toString('base64'), ext: 'png' }
    const text = clipboard.readText()
    if (text.trim()) return { kind: 'text', text }
    return { kind: 'none' }
  })

  ipcMain.handle('slides:clipboard-probe', () => {
    if (slideClipboard && clipboardMarker('io.neuprose.slides.slide')) return true
    if (elementClipboard && elementClipboardMarkerMatches(elementClipboard.token)) return true
    if (clipboard.availableFormats().some((f) => f.startsWith('image/'))) return true
    return clipboard.readText().trim().length > 0
  })

  ipcMain.handle('slides:copy-elements', (e, op: CopyElementsOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return 0
    const slide = session.opened.deck.slides[op.slideIndex]
    if (!slide) return 0
    const items = op.sourceIds
      .map((id) => slide.elements.find((el) => el.id === id))
      .filter((el): el is NonNullable<typeof el> => !!el)
      .map((el) => copyElementData(session.opened, slide, el))
    if (items.length) {
      const token = isElementClipboardToken(op.clipboardToken) ? op.clipboardToken : randomUUID()
      elementClipboard = {
        items,
        cascade: newPasteCascade(op.cut ? null : pageKey(e.sender.id, op.slideIndex)),
        token,
        senderId: e.sender.id,
      }

      clipboard.writeBuffer(ELEMENT_CLIPBOARD_FORMAT, Buffer.from(token))
    }
    return items.length
  })

  ipcMain.handle('slides:copy-elements-image', (e, clipboardToken: string, pngBase64: string) => {
    if (!canWriteElementClipboardImage(elementClipboard, e.sender.id, clipboardToken)) return false
    return writeElementClipboardImage(clipboardToken, pngBase64)
  })

  ipcMain.handle('slides:paste-elements', (e, op: PasteElementsOp) => {
    const session = sessions.get(e.sender.id)
    const clip = elementClipboard
    if (!session || !clip?.items.length) return null
    if (!session.opened.deck.slides[op.slideIndex]) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx

    const target = pageKey(e.sender.id, op.slideIndex)
    const shiftPx = pasteShiftPx(clip.cascade, target)
    const shift = Math.round((shiftPx / scale) * EMU_PER_PX_96)
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'pasteElements',
          target: { slide: op.slideIndex },
          items: clip.items,
          dx: shift,
          dy: shift,
        },
      ],
    })
    if (!r) return null
    recordPaste(clip.cascade, target)
    session.fitWidthPx = op.fitWidthPx
    const rebuilt = rebuildSlide(session, op.slideIndex)
    return rebuilt ? { slide: rebuilt, sourceIds: r.records![0]!.created! } : null
  })

  ipcMain.handle('slides:duplicate-elements', (e, op: DuplicateElementsOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slide = session.opened.deck.slides[op.slideIndex]
    if (!slide) return null
    const items = op.sourceIds
      .map((id) => slide.elements.find((el) => el.id === id))
      .filter((el): el is NonNullable<typeof el> => !!el)
      .map((el) => copyElementData(session.opened, slide, el))
    if (!items.length) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'pasteElements',
          target: { slide: op.slideIndex },
          items,
          dx: toEmu(op.dxPx),
          dy: toEmu(op.dyPx),
        },
      ],
    })
    if (!r) return null
    session.fitWidthPx = op.fitWidthPx
    const rebuilt = rebuildSlide(session, op.slideIndex)
    return rebuilt ? { slide: rebuilt, sourceIds: r.records![0]!.created! } : null
  })

  ipcMain.handle('slides:add-table', (e, op: AddTableOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    if (!session.opened.deck.slides[op.slideIndex]) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const rowH = op.rowHeightEmu && op.rowHeightEmu > 0 ? Math.round(op.rowHeightEmu) : null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'addTable',
          target: { slide: op.slideIndex },
          rows: op.rows,
          cols: op.cols,
          offset: {
            x: toEmu(op.xPx),
            y: toEmu(op.yPx),
            cx: toEmu(op.wPx),
            cy: rowH ? rowH * op.rows : toEmu(op.hPx),
          },
          ...(rowH ? { rowHeightsEmu: Array.from({ length: op.rows }, () => rowH) } : {}),
        },
      ],
    })
    if (!r) return null
    session.fitWidthPx = op.fitWidthPx
    const rebuilt = rebuildSlide(session, op.slideIndex)
    return rebuilt ? { slide: rebuilt, sourceId: r.records![0]!.created![0]! } : null
  })

  ipcMain.handle('slides:add-ink', (e, op: AddInkOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slide = session.opened.deck.slides[op.slideIndex]
    if (!slide) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'addPicture',
          target: { slide: op.slideIndex },
          bytes: new Uint8Array(Buffer.from(op.base64, 'base64')),
          ext: 'png',
          offset: {
            x: toEmu(op.xPx),
            y: toEmu(op.yPx),
            cx: Math.max(1, toEmu(op.wPx)),
            cy: Math.max(1, toEmu(op.hPx)),
          },
          name: `aislides-ink ${Date.now().toString(36)}`,
          descr: op.payload,
        },
      ],
    })
    if (!r) return null
    session.fitWidthPx = op.fitWidthPx
    const rebuilt = rebuildSlide(session, op.slideIndex)
    return rebuilt ? { slide: rebuilt, sourceId: r.records![0]!.created![0]! } : null
  })

  ipcMain.handle('slides:add-chart', (e, op: AddChartOp) => {
    const session = sessions.get(e.sender.id)
    if (!session || !session.opened.deck.slides[op.slideIndex]) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'addChart',
          target: { slide: op.slideIndex },
          kind: op.kind === 'barH' ? 'bar' : op.kind,
          ...(op.kind === 'barH' ? { barDir: 'bar' as const } : {}),
          ...(op.title ? { title: op.title } : {}),
          categories: op.categories,
          series: op.series,
          offset: { x: toEmu(op.xPx), y: toEmu(op.yPx), cx: toEmu(op.wPx), cy: toEmu(op.hPx) },
        },
      ],
    })
    if (!r) return null
    session.fitWidthPx = op.fitWidthPx
    const rebuilt = rebuildSlide(session, op.slideIndex)
    return rebuilt ? { slide: rebuilt, sourceId: r.records![0]!.created![0]! } : null
  })

  ipcMain.handle('slides:add-smartart', (e, op: AddSmartArtOp) => {
    const session = sessions.get(e.sender.id)
    if (!session || !session.opened.deck.slides[op.slideIndex]) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'addSmartArt',
          target: { slide: op.slideIndex },
          layout: op.layout,
          items: op.items,
          offset: { x: toEmu(op.xPx), y: toEmu(op.yPx), cx: toEmu(op.wPx), cy: toEmu(op.hPx) },
        },
      ],
    })
    if (!r) return null
    session.fitWidthPx = op.fitWidthPx
    const rebuilt = rebuildSlide(session, op.slideIndex)
    return rebuilt ? { slide: rebuilt, sourceId: r.records![0]!.created![0]! } : null
  })

  ipcMain.handle('slides:add-image-bytes', (e, op: AddImageBytesOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slide = session.opened.deck.slides[op.slideIndex]
    if (!slide) return null
    const deckSize = session.opened.deck.size
    const baseWidthPx = deckSize.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const bytes = new Uint8Array(Buffer.from(op.base64, 'base64'))
    let offset: { x: number; y: number; cx: number; cy: number }
    if ('naturalPx' in op) {
      offset = pictureFrame(
        { width: deckSize.cx, height: deckSize.cy },
        op.naturalPx,
        imageDpiFromBytes(bytes),
        DEFAULT_PICTURE_DPI,
        {
          center: op.centerPx ? { x: toEmu(op.centerPx.x), y: toEmu(op.centerPx.y) } : undefined,
          minEmu: toEmu(24),
        },
      )
    } else {
      offset = {
        x: toEmu(op.xPx),
        y: toEmu(op.yPx),
        cx: Math.max(1, toEmu(op.wPx)),
        cy: Math.max(1, toEmu(op.hPx)),
      }
    }
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'addPicture',
          target: { slide: op.slideIndex },
          bytes,
          ext: op.ext,
          offset,
          ...(op.name ? { name: op.name } : {}),
        },
      ],
    })
    if (!r) return { error: 'unsupported' as const, ext: op.ext }
    session.fitWidthPx = op.fitWidthPx
    const rebuilt = rebuildSlide(session, op.slideIndex)
    return rebuilt ? { slide: rebuilt, sourceId: r.records![0]!.created![0]! } : null
  })

  ipcMain.handle('slides:replace-picture-bytes', (e, op: ReplacePictureBytesOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slide = session.opened.deck.slides[op.slideIndex]
    if (!slide) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'replacePicture',
          target: { slide: op.slideIndex, el: op.sourceId },
          bytes: new Uint8Array(Buffer.from(op.base64, 'base64')),
          ext: op.ext,
          ...(op.keepSrcRect ? { keepSrcRect: true } : {}),
        },
      ],
    })
    if (!r) return { error: 'unsupported' as const, ext: op.ext }
    return rebuildSlide(session, op.slideIndex)
  })

  const mediaPlaybackWarning = (kind: 'video' | 'audio', ext: string, bytes: Uint8Array) => {
    if (kind !== 'video') return null
    if (ext === 'avi') return tm('mediaAviBody')
    if (ext === 'mp4' || ext === 'm4v' || ext === 'mov') {
      const codec = unplayableAudioCodec(bytes)
      if (codec) return tm('mediaNoAudioBody', { codec })
    }
    return null
  }

  const videoPoster = async (filePath: string) => {
    try {
      const thumb = await nativeImage.createThumbnailFromPath(filePath, { width: 960, height: 540 })
      if (!thumb.isEmpty()) return { bytes: new Uint8Array(thumb.toPNG()), ext: 'png' }
    } catch {

    }
    return undefined
  }

  const embedMedia = async (
    session: Session,
    slideIndex: number,
    kind: 'video' | 'audio',
    bytes: Uint8Array,
    ext: string,
    name: string | undefined,
    opts: { filePath?: string; natural?: Size | null; center?: Point; fitWidthPx: number },
  ): Promise<AddMediaResult | null> => {
    const poster = kind === 'video' && opts.filePath ? await videoPoster(opts.filePath) : undefined
    const deckSize = session.opened.deck.size
    const slideSize = { width: deckSize.cx, height: deckSize.cy }
    const offset =
      kind === 'video'
        ? videoFrame(slideSize, opts.natural ?? videoSize(bytes, ext), opts.center)
        : audioFrame(slideSize, opts.center)
    const txn = sessionTxn(session, {
      ops: [
        {
          op: 'addMedia',
          target: { slide: slideIndex },
          kind,
          bytes,
          ext,
          ...(poster ? { poster } : {}),
          offset,
          ...(name ? { name } : {}),
        },
      ],
    })
    if (!txn) return null
    session.fitWidthPx = opts.fitWidthPx
    const rebuilt = rebuildSlide(session, slideIndex)
    if (!rebuilt) return null
    const warning = mediaPlaybackWarning(kind, ext, bytes)
    return {
      slide: rebuilt,
      sourceId: txn.records![0]!.created![0]!,
      ...(warning ? { warning } : {}),
    }
  }

  ipcMain.handle(
    'slides:insert-media',
    async (e, slideIndex: number, kind: 'video' | 'audio', fitWidthPx: number) => {
      const session = sessions.get(e.sender.id)
      if (!session || !session.opened.deck.slides[slideIndex]) return null
      const parent = dialogParent()
      const filters =
        kind === 'video'
          ? [{ name: tm('filterVideo'), extensions: [...VIDEO_EXTS] }]
          : [{ name: tm('filterAudio'), extensions: [...AUDIO_EXTS] }]
      const options = {
        title: kind === 'video' ? tm('dlgInsertVideo') : tm('dlgInsertAudio'),
        properties: ['openFile' as const],
        filters,
      }
      const r = await showOpenDialogWithMemory(dialog, parent, options)
      if (r.canceled || !r.filePaths[0]) return null
      const filePath = r.filePaths[0]
      const bytes = new Uint8Array(await readFile(filePath))
      const ext = filePath.split('.').pop()!.toLowerCase()
      const fileName = baseName(filePath)

      const detail = mediaPlaybackWarning(kind, ext, bytes)
      if (detail) {
        const warn = {
          type: 'warning' as const,
          buttons: [tm('legacyPptOk')],
          message: tm('mediaUnsupportedTitle'),
          detail,
        }
        if (parent) await dialog.showMessageBox(parent, warn)
        else await dialog.showMessageBox(warn)
      }

      const result = await embedMedia(session, slideIndex, kind, bytes, ext, fileName, {
        filePath,
        fitWidthPx,
      })
      return result ? { slide: result.slide, sourceId: result.sourceId } : null
    },
  )

  const AV_MIME: Record<string, string> = {
    mp4: 'video/mp4',
    m4v: 'video/mp4',

    mov: 'video/mp4',
    webm: 'video/webm',
    avi: 'video/x-msvideo',
    mp3: 'audio/mpeg',
    wav: 'audio/wav',
    m4a: 'audio/mp4',
    aac: 'audio/aac',
    ogg: 'audio/ogg',
  }
  ipcMain.handle('slides:media-data', (e, slideIndex: number, sourceId: string) => {
    const session = sessions.get(e.sender.id)
    const slide = session?.opened.deck.slides[slideIndex]
    if (!session || !slide) return null
    const el = slide.elements.find((x) => x.id === sourceId)
    if (!el || el.type !== 'picture') return null
    const media = (
      el as { media?: { kind: 'video' | 'audio'; target?: string; external?: boolean } }
    ).media
    if (!media?.target) return null
    if (media.external) return { kind: media.kind, dataUrl: media.target }
    const bytes = session.opened.archive.readBytes(media.target)
    if (!bytes) return null
    const ext = media.target.split('.').pop()?.toLowerCase() ?? ''
    const mime = AV_MIME[ext] ?? (media.kind === 'video' ? 'video/mp4' : 'audio/mpeg')
    return {
      kind: media.kind,
      dataUrl: `data:${mime};base64,${Buffer.from(bytes).toString('base64')}`,
    }
  })

  ipcMain.handle('slides:add-media-bytes', async (e, op: AddMediaBytesOp) => {
    const session = sessions.get(e.sender.id)
    if (!session || !session.opened.deck.slides[op.slideIndex]) return null
    let bytes: Uint8Array
    try {
      bytes =
        'path' in op
          ? new Uint8Array(await readFile(op.path))
          : new Uint8Array(Buffer.from(op.base64, 'base64'))
    } catch {
      return null
    }
    const deckSize = session.opened.deck.size
    const scale = op.fitWidthPx / (deckSize.cx / EMU_PER_PX_96)
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    return embedMedia(session, op.slideIndex, op.kind, bytes, op.ext, op.name, {
      filePath: 'path' in op ? op.path : undefined,
      natural: op.natural,
      center: op.centerPx ? { x: toEmu(op.centerPx.x), y: toEmu(op.centerPx.y) } : undefined,
      fitWidthPx: op.fitWidthPx,
    })
  })

  ipcMain.handle('slides:pick-model3d', async () => {
    const r = await showOpenDialogWithMemory(dialog, dialogParent(), {
      title: tm('dlgInsert3d'),
      properties: ['openFile' as const],
      filters: [{ name: tm('filter3d'), extensions: ['glb'] }],
    })
    if (r.canceled || !r.filePaths[0]) return null
    const bytes = await readFile(r.filePaths[0])
    return { name: baseName(r.filePaths[0]), bytes: new Uint8Array(bytes) }
  })

  ipcMain.handle('slides:add-model3d', (e, op: AddModel3dOp) => {
    const session = sessions.get(e.sender.id)
    if (!session || !session.opened.deck.slides[op.slideIndex]) return null
    const deckSize = session.opened.deck.size
    const cy = Math.round(deckSize.cy * 0.5)
    const cx = Math.round(cy * op.aspect)
    const txn = sessionTxn(session, {
      ops: [
        {
          op: 'addModel3d',
          target: { slide: op.slideIndex },
          bytes: op.bytes,
          ext: 'glb',
          ...(op.posterBase64
            ? {
                poster: {
                  bytes: new Uint8Array(Buffer.from(op.posterBase64, 'base64')),
                  ext: 'png',
                },
              }
            : {}),
          offset: {
            x: Math.round((deckSize.cx - cx) / 2),
            y: Math.round((deckSize.cy - cy) / 2),
            cx,
            cy,
          },
          name: op.name,
        },
      ],
    })
    if (!txn) return null
    session.fitWidthPx = op.fitWidthPx
    const rebuilt = rebuildSlide(session, op.slideIndex)
    return rebuilt ? { slide: rebuilt, sourceId: txn.records![0]!.created![0]! } : null
  })

  ipcMain.handle('slides:model3d-data', (e, slideIndex: number, sourceId: string) => {
    const session = sessions.get(e.sender.id)
    const el = session?.opened.deck.slides[slideIndex]?.elements.find((x) => x.id === sourceId)
    const target = el?.type === 'picture' ? el.model3d?.target : undefined
    const bytes = target ? session!.opened.archive.readBytes(target) : undefined
    return bytes ? new Uint8Array(bytes) : null
  })

  ipcMain.handle('slides:set-model3d-view', (e, op: SetModel3dViewOp) => {
    const session = sessions.get(e.sender.id)
    if (!session?.opened.deck.slides[op.slideIndex]) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'setModel3dView',
          target: { slide: op.slideIndex, el: op.sourceId },
          ...op.rot,
          ...(op.posterBase64 ? { poster: op.posterBase64, posterExt: 'png' } : {}),
        },
      ],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:set-link', (e, op: SetLinkOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null

    if (
      op.target?.kind === 'url' &&
      safeExternalUrl(op.target.url, { allowedProtocols: DECK_LINK_PROTOCOLS }) === null
    ) {
      return null
    }
    const r = sessionTxn(session, {
      ops: [{ op: 'setLink', target: { slide: op.slideIndex, el: op.sourceId }, link: op.target }],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:get-link', (e, slideIndex: number, sourceId: string) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    return getElementLink(session.opened, slideIndex, sourceId)
  })

  ipcMain.handle('slides:get-slide-links', (e, slideIndex: number) => {
    const session = sessions.get(e.sender.id)
    if (!session) return []
    return getSlideLinks(session.opened, slideIndex).map(({ elementId, target }) => ({
      sourceId: elementId,
      target,
    }))
  })

  ipcMain.handle('slides:get-run-links', (e, slideIndex: number) => {
    const session = sessions.get(e.sender.id)
    if (!session) return []
    return getRunLinks(session.opened, slideIndex).map(({ elementId, ...rest }) => ({
      sourceId: elementId,
      ...rest,
    }))
  })

  ipcMain.handle('slides:apply-header-footer', (e, op: HeaderFooterOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'applyHeaderFooter',
          settings: {
            footer: op.footer ?? null,
            slideNum: !!op.slideNum,
            date: op.date ?? null,
            ...(op.dateAuto ? { dateAuto: true } : {}),
          },
        },
      ],
    })
    if (!r) return null
    session.fitWidthPx = op.fitWidthPx
    return buildAllRenderSlides(session.opened, op.fitWidthPx)
  })

  ipcMain.handle('slides:get-header-footer', (e, slideIndex: number) => {
    const session = sessions.get(e.sender.id)
    const slide = session?.opened.deck.slides[slideIndex]
    return slide ? readHeaderFooter(slide) : { footer: null, slideNum: false, date: null }
  })

  ipcMain.handle('slides:apply-theme', (e, op: ApplyThemeOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const payload = {
      op: 'applyTheme',
      name: op.name,
      colors: op.colors,
      ...(op.majorFont ? { majorFont: op.majorFont } : {}),
      ...(op.minorFont ? { minorFont: op.minorFont } : {}),
    }

    const plan = runTxn(session.opened, { ops: [payload], dryRun: true })
    if (plan.failures?.length) return { error: plan.failures[0]!.error }
    pushHistory(session)
    const r = journaledTxn(session, 'edit', { ops: [payload] })
    if (!r.applied) {
      session.undoStack.pop()
      return { error: r.failures?.[0]?.error ?? 'applyTheme failed' }
    }
    const after = r.records![0]!.after as { patched: number; remapped: number }
    if (after.patched === 0 && after.remapped === 0) {

      session.undoStack.pop()
      return null
    }

    session.opened = reparseDeck(session.opened)

    markMetaDirty(session)
    session.fitWidthPx = op.fitWidthPx
    return buildAllRenderSlides(session.opened, op.fitWidthPx)
  })

  ipcMain.handle('slides:set-transition', (e, op: SetTransitionOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return false
    const slides = session.opened.deck.slides
    const idxs =
      op.slideIndex === -1 ? slides.map((_, i) => i) : slides[op.slideIndex] ? [op.slideIndex] : []
    if (idxs.length === 0) return false
    const r = sessionTxn(session, {
      ops: idxs.map((i) => ({ op: 'setTransition', target: { slide: i }, kind: op.kind })),
    })
    return r !== null
  })

  ipcMain.handle('slides:get-transition', (e, slideIndex: number) => {
    const session = sessions.get(e.sender.id)
    const slide = session?.opened.deck.slides[slideIndex]
    return slide ? getSlideTransition(slide) : 'none'
  })

  ipcMain.handle('slides:get-show-timing', (e, slideIndex: number): ShowTiming => {
    const slide = sessions.get(e.sender.id)?.opened.deck.slides[slideIndex]
    if (!slide) return { advanceMs: null, narrationIds: [] }
    const narration = new Set(narrationSpids(slide))
    return {
      advanceMs: getSlideAdvanceTime(slide),
      narrationIds: slide.elements
        .filter((el) => narration.has(elementSpid(el) ?? -1))
        .map((el) => el.id),
    }
  })

  ipcMain.handle('slides:set-advance-times', (e, op: SetAdvanceTimesOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return false
    const slides = session.opened.deck.slides
    const targets = op.source ? recordedSlideTargets(op.source, session.path || null, slides, op.times)
      : op.times.filter((t) => slides[t.slideIndex])
    if (!targets?.length) return false
    const r = sessionTxn(session, {
      ops: targets.map((t) => ({
        op: 'setAdvanceTime',
        target: { slide: t.slideIndex },
        ms: t.ms,
      })),
    })
    return r !== null
  })

  ipcMain.handle('slides:save-recording', (e, op: SaveRecordingOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slides = session.opened.deck.slides
    const recorded = op.source ? recordedSlideTargets(op.source, session.path || null, slides, op.slides)
      : op.slides.filter((s) => slides[s.slideIndex])
    if (!recorded?.length) return null
    const r = sessionTxn(session, {
      ops: recorded.flatMap((s) => [
        {
          op: 'addNarration',
          target: { slide: s.slideIndex },
          bytes: s.wavBase64,
          ext: 'wav',
          durationMs: s.durationMs,
        },
        { op: 'setAdvanceTime', target: { slide: s.slideIndex }, ms: s.advanceMs },
      ]),
    })
    return r ? slides.map((_, i) => rebuildSlide(session, i)) : null
  })

  ipcMain.handle('slides:clear-narration', (e, slideIndexes: number[]) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slides = session.opened.deck.slides
    const targets = slideIndexes.filter((i) => slides[i] && narrationSpids(slides[i]).length > 0)
    if (targets.length === 0) return null
    const r = sessionTxn(session, {
      ops: targets.map((i) => ({ op: 'clearNarration', target: { slide: i } })),
    })
    return r ? slides.map((_, i) => rebuildSlide(session, i)) : null
  })

  ipcMain.handle('slides:microphone-access', async () => {
    if (process.platform !== 'darwin') return true
    if (systemPreferences.getMediaAccessStatus('microphone') === 'granted') return true
    return systemPreferences.askForMediaAccess('microphone')
  })

  ipcMain.handle('slides:get-animations', (e, slideIndex: number): AnimationItem[] => {
    const session = sessions.get(e.sender.id)
    const slide = session?.opened.deck.slides[slideIndex]
    if (!slide) return []
    const bySpid = new Map<number, (typeof slide.elements)[number]>()
    for (const el of slide.elements) {
      const spid = elementSpid(el)
      if (spid != null && !bySpid.has(spid)) bySpid.set(spid, el)
    }
    const typeLabel: Record<string, string> = {
      text: tm('labelTextBox'),
      shape: tm('labelShape'),
      picture: tm('labelPicture'),
      group: tm('labelGroup'),
      table: tm('labelTable'),
      chart: tm('labelChart'),
      passthrough: tm('labelObject'),
    }
    const out: AnimationItem[] = []
    for (const a of getSlideAnimations(slide)) {
      const el = bySpid.get(a.spid)
      if (!el) continue
      out.push({
        sourceId: el.id,
        targetName: el.name || typeLabel[el.type] || tm('labelObject'),
        effect: a.effect,
        trigger: a.trigger,
        durationMs: a.durationMs,
        delayMs: a.delayMs,

        ...(a.direction != null ? { direction: a.direction } : {}),
        ...(a.motionPath != null ? { motionPath: a.motionPath } : {}),
        ...(a.paragraph != null ? { paragraph: a.paragraph } : {}),
        ...(a.presetXml != null ? { presetXml: a.presetXml } : {}),
        ...(a.preset != null ? { preset: a.preset } : {}),
      })
    }
    return out
  })

  ipcMain.handle('slides:get-shape-keys', (e, slideIndex: number): ShapeKey[] => {
    const session = sessions.get(e.sender.id)
    const slide = session?.opened.deck.slides[slideIndex]
    if (!slide) return []
    return slide.elements.map((el) => ({
      sourceId: el.id,
      spid: elementSpid(el),
      name: el.name ?? '',
    }))
  })

  ipcMain.handle('slides:set-animations', (e, op: SetAnimationsOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return false
    const r = sessionTxn(session, {
      ops: [{ op: 'setAnimations', target: { slide: op.slideIndex }, items: op.items }],
    })
    return r !== null
  })

  ipcMain.handle('slides:set-hidden', (e, op: SetSlideHiddenOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [{ op: 'setHidden', target: { slide: op.slideIndex }, hidden: op.hidden }],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:get-sections', (e) => {
    const session = sessions.get(e.sender.id)
    return session ? getSections(session.opened) : []
  })

  const sectionShim = (e: Electron.IpcMainInvokeEvent, op: Record<string, unknown>) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, { ops: [op as Parameters<typeof runTxn>[1]['ops'][0]] })
    if (!r) return null
    markMetaDirty(session)
    return r.records![0]!.after
  }

  ipcMain.handle('slides:set-sections', (e, sections: SectionInfo[]) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    if (!sectionShim(e, { op: 'setSections', sections })) return null
    return getSections(session.opened)
  })

  ipcMain.handle('slides:add-section', (e, op: AddSectionOp) =>
    sectionShim(e, { op: 'addSection', atSlideIndex: op.atSlideIndex, name: op.name }),
  )

  ipcMain.handle('slides:rename-section', (e, op: RenameSectionOp) =>
    sectionShim(e, { op: 'renameSection', id: op.id, name: op.name }),
  )

  ipcMain.handle('slides:remove-section', (e, op: RemoveSectionOp) =>
    sectionShim(e, { op: 'removeSection', id: op.id }),
  )

  ipcMain.handle('slides:remove-section-slides', (e, op: RemoveSectionSlidesOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    const total = session.opened.deck.slides.length
    const { lead, sections } = normalizeSections(getSections(session.opened), total)
    const indices = op.id == null ? lead : sections.find((s) => s.id === op.id)?.slideIndices
    if (!indices || indices.length >= total) return null
    const ops: Parameters<typeof runTxn>[1]['ops'] = [...indices]
      .reverse()
      .map((i) => ({ op: 'deleteSlide', target: { slide: i } }))
    if (op.id != null) ops.push({ op: 'removeSection', id: op.id })
    if (!ops.length) return null
    const r = sessionTxn(session, { ops })
    if (!r) return null
    markMetaDirty(session)
    return {
      ...buildSlideUpdate(session, before),
      sections: getSections(session.opened),
    }
  })

  ipcMain.handle('slides:move-slide', (e, op: MoveSlideOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    const r = sessionTxn(session, {
      ops: [{ op: 'moveSlide', target: { slide: op.fromIndex }, to: op.toIndex }],
    })
    if (!r) return null
    markMetaDirty(session)
    return {
      ...buildSlideUpdate(session, before),
      sections: getSections(session.opened),
    }
  })

  ipcMain.handle('slides:move-slides', (e, op: MoveSlidesOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    const steps = planSlideMoves(session.opened.deck.slides.length, op.slideIndexes, op.insertAt)
    if (!steps.length) return null
    const r = sessionTxn(session, {
      ops: steps.map((st) => ({ op: 'moveSlide' as const, target: { slide: st.from }, to: st.to })),
    })
    if (!r) return null
    markMetaDirty(session)
    return {
      ...buildSlideUpdate(session, before),
      sections: getSections(session.opened),
    }
  })

  ipcMain.handle('slides:move-section', (e, op: MoveSectionOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    const sections = sectionShim(e, { op: 'moveSection', id: op.id, dir: op.dir })
    if (!sections) return null
    return {
      ...buildSlideUpdate(session, before),
      sections,
    }
  })

  ipcMain.handle('slides:open-evidence', async (e, part: string, index: number, expected: unknown) => {
    const session = sessions.get(e.sender.id)
    if (!session?.path || e.senderFrame !== e.sender.mainFrame || typeof part !== 'string' || !Number.isSafeInteger(index) || index < 0)
      return 'unavailable'
    if (!runtime.openEvidence) return 'unbound'
    const slide = session.opened.deck.slides.find(s => s.path === part)
    const evidence = slide && readSlideSourceExcerpts(slide.bodySuffix)[index]?.research
    const shown = expected as Partial<NonNullable<typeof evidence>> | null
    if (!evidence || !shown || evidence.sourcePath !== shown.sourcePath || evidence.sha256 !== shown.sha256 ||
        evidence.anchor !== shown.anchor || evidence.label !== shown.label) return 'position-unavailable'
    return runtime.openEvidence(session.path, evidence, e.sender)
  })

  ipcMain.handle('slides:get-source-excerpts', (e, partPath: string) => {
    const slide = sessions.get(e.sender.id)?.opened.deck.slides.find(s => s.path === partPath)
    return slide ? readSlideSourceExcerpts(slide.bodySuffix) : []
  })

  ipcMain.handle('slides:get-research-demo-guide', (e) => {
    const session = sessions.get(e.sender.id)
    if (!session?.path || e.senderFrame !== e.sender.mainFrame) return null
    const pages = runtime.researchDemoGuide?.(session.path)
    if (!pages || !session.opened.deck.slides[pages.evidenceSlide] || !session.opened.deck.slides[pages.editSlide]) return null
    return pages
  })

  ipcMain.handle('slides:get-notes', (e, slideIndex: number) => {
    const session = sessions.get(e.sender.id)
    const slide = session?.opened.deck.slides[slideIndex]
    return session && slide ? getSlideNotes(session.opened.archive, slide.path) : ''
  })

  ipcMain.handle('slides:set-notes', (e, op: SetNotesOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return false
    const r = sessionTxn(session, {
      ops: [{ op: 'setNotes', target: { slide: op.slideIndex }, text: op.text }],
    })
    if (r) markMetaDirty(session)
    return r !== null
  })

  ipcMain.handle('slides:get-comments', (e, slideIndex: number) => {
    const session = sessions.get(e.sender.id)
    const slide = session?.opened.deck.slides[slideIndex]
    return session && slide ? getSlideComments(session.opened.archive, slide.path) : []
  })

  ipcMain.handle('slides:add-comment', (e, op: AddCommentOp) => {
    const session = sessions.get(e.sender.id)
    const slide = session?.opened.deck.slides[op.slideIndex]
    if (!session || !slide) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'addComment',
          target: { slide: op.slideIndex },
          author: commentAuthorName(),
          text: op.text,
        },
      ],
    })
    if (!r) return null
    markMetaDirty(session)
    return getSlideComments(session.opened.archive, slide.path)
  })

  ipcMain.handle('slides:delete-comment', (e, op: DeleteCommentOp) => {
    const session = sessions.get(e.sender.id)
    const slide = session?.opened.deck.slides[op.slideIndex]
    if (!session || !slide) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'deleteComment',
          target: { slide: op.slideIndex },
          authorId: op.authorId,
          idx: op.idx,
        },
      ],
    })
    if (!r) return null
    markMetaDirty(session)
    return getSlideComments(session.opened.archive, slide.path)
  })

  ipcMain.handle('slides:native-clipboard', (e, op: 'cut' | 'copy' | 'paste') => {
    if (op === 'cut') e.sender.cut()
    else if (op === 'copy') e.sender.copy()
    else e.sender.paste()
  })

  ipcMain.handle('slides:history-batch-begin', (e) => {
    const session = sessions.get(e.sender.id)
    if (!session) return false
    beginHistoryBatch(session)
    return true
  })

  ipcMain.handle('slides:history-batch-end', (e) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const before = endHistoryBatch(session)
    return before ? registerAiSnapshot(session, before) : null
  })

  ipcMain.handle('slides:ai-snapshot-restore', (e, id: number) => {
    const session = sessions.get(e.sender.id)
    if (!session || session.masterEdit || session.historyBatch) return null
    if (!restoreAiSnapshot(session, id)) return null
    scheduleDeckBroadcast(session)
    return buildAllRenderSlides(session.opened, session.fitWidthPx)
  })

  ipcMain.handle('slides:undo', (e) => {
    const session = sessions.get(e.sender.id)

    if (!session || session.masterEdit) return null
    settleStaleHistoryBatch(session)
    if (session.undoStack.length === 0) return null
    session.redoStack.push(takeSnapshot(session))
    restoreSnapshot(session, session.undoStack.pop()!)
    scheduleHistoryNotify(session)
    scheduleDeckBroadcast(session)
    return buildAllRenderSlides(session.opened, session.fitWidthPx)
  })

  ipcMain.handle('slides:redo', (e) => {
    const session = sessions.get(e.sender.id)
    if (!session || session.masterEdit) return null
    settleStaleHistoryBatch(session)
    if (session.redoStack.length === 0) return null
    session.undoStack.push(takeSnapshot(session))
    restoreSnapshot(session, session.redoStack.pop()!)
    scheduleHistoryNotify(session)
    scheduleDeckBroadcast(session)
    return buildAllRenderSlides(session.opened, session.fitWidthPx)
  })

  ipcMain.handle('slides:is-dirty', (e) => {
    const session = sessions.get(e.sender.id)
    if (!session) return false
    return (
      !!session.metaDirty ||
      session.opened.deck.slides.some(
        (s) => s.structureDirty || s.elements.some((el) => el.dirty || el.dirtyTransform),
      )
    )
  })

  ipcMain.handle('slides:save', async (e) => {
    const session = sessions.get(e.sender.id)
    if (!session) return { ok: false, error: 'no file open' }
    const firstSave = !session.path
    const senderFrame = e.senderFrame
    let publishedPath: string | undefined
    let release: (() => void) | undefined
    try {
      const assertSession = () => {
        if (e.sender.isDestroyed() || senderFrame !== e.sender.mainFrame)
          throw new Error('CAPABILITY_DENIED: native save requires the original live main frame')
        if (sessions.get(e.sender.id) !== session)
          throw new Error('HOST_EPOCH_STALE: presentation changed during native save')
        if (!editorAttachedIds(session).includes(e.sender.id))
          throw new Error('CAPABILITY_DENIED: native save requires an attached editor')
        assertSlidesNativeIdentityCurrent(session)
      }
      assertSession()
      const openedPath = session.path
      let targetPath = openedPath

      if (firstSave) {
        const draftsDir = getDraftsDir()
        if (!existsSync(draftsDir)) mkdirSync(draftsDir, { recursive: true })
        targetPath = pickDraftPath(draftsDir, tm('untitledDeck'))
      }
      let expectedPath = openedPath
      const assertCurrent = () => {
        assertSession()
        if (session.path !== expectedPath)
          throw new Error('SAVE_CONFLICT: presentation location changed during native save')
      }
      release = reserveNativeDocumentSave(resolve(targetPath), `slides-gui:${e.sender.id}:${randomUUID()}`)
      assertCurrent()
      const verifyDisk = await slidesDiskGuard(session, targetPath, firstSave)
      assertCurrent()
      const snapshot = captureSlidesSaveSnapshot(session)
      const commitIdentity = await prepareNativeSaveIdentity(e.sender, targetPath)
      assertCurrent()
      const savedDigest = await writeDeckFile(snapshot.opened, targetPath, async () => { await verifyDisk(); assertCurrent() }, firstSave)
      publishedPath = targetPath
      recordSlidesNativeDiskBaseline(session, targetPath, savedDigest)
      commitIdentity()
      assertCurrent()
      if (firstSave) {
        session.path = targetPath
        expectedPath = targetPath
      }
      autosaveBackoff.delete(targetPath)
      void rm(autosavePathFor(targetPath), { force: true }).catch(() => {})
      dropUntitledRecovery(e.sender.id)

      const { stillDirty } = snapshot.finish()
      if (firstSave) {
        await pushRecent(targetPath)
        assertCurrent()
        slidesOpenedHook?.(e.sender, targetPath)
      }
      return {
        ok: true,
        path: targetPath,
        slides: buildAllRenderSlides(session.opened, session.fitWidthPx),
        stillDirty,
      }
    } catch (err) {
      return { ok: false, error: publishedPath ? slidesCommittedNeedsReopen(session, publishedPath, err) : String(err) }
    } finally { release?.() }
  })

  ipcMain.handle('slides:save-as', async (e, defaultName: string) => {
    const session = sessions.get(e.sender.id)
    if (!session) return { ok: false, error: 'no file open' }
    const parent = dialogParent()
    const options = {
      defaultPath: saveAsSuggestion(session.path, defaultName),
      filters: [{ name: 'PowerPoint', extensions: ['pptx'] }],
    }
    const sourceFrame = e.sender.mainFrame
    const sourcePath = session.path
    const r = await showSaveDialogWithMemory(dialog, parent, options, getDraftsDir())
    if (r.canceled || !r.filePath) return { ok: false }
    let publishedPath: string | undefined
    let release: (() => void) | undefined
    let transition: Awaited<ReturnType<typeof prepareSlidesCopyIdentity>>
    try {
      const assertCurrent = () => {
        if (e.sender.isDestroyed() || e.sender.mainFrame !== sourceFrame || e.senderFrame !== sourceFrame ||
            sessions.get(e.sender.id) !== session || session.path !== sourcePath ||
            !editorAttachedIds(session).includes(e.sender.id))
          throw new Error('HOST_EPOCH_STALE: presentation changed during native Save As')
      }
      assertCurrent()
      release = reserveNativeDocumentSave(resolve(r.filePath), `slides-save-as:${e.sender.id}:${randomUUID()}`)
      const verifyDisk = await slidesDiskGuard(session, r.filePath, false, true)
      transition = await prepareSlidesCopyIdentity(session, r.filePath)
      const snapshot = captureSlidesSaveSnapshot(session)
      const savedDigest = await writeDeckFile(snapshot.opened, r.filePath, async () => {
        await verifyDisk()
        assertCurrent()
      })
      publishedPath = r.filePath
      recordSlidesNativeDiskBaseline(session, r.filePath, savedDigest)
      if (sessions.get(e.sender.id) !== session) throw new Error('HOST_EPOCH_STALE: presentation changed during native Save As')
      session.path = r.filePath
      const { stillDirty } = snapshot.finish()
      autosaveBackoff.delete(r.filePath)
      dropUntitledRecovery(e.sender.id)
      await pushRecent(r.filePath)
      transition?.retire()
      syncAttachedPaths(session, r.filePath)
      delete session.nativeSaveNeedsReopen
      delete session.nativeSaveCommittedPath
      return {
        ok: true,
        path: r.filePath,
        slides: buildAllRenderSlides(session.opened, session.fitWidthPx),
        stillDirty,
      }
    } catch (err) {
      return { ok: false, error: publishedPath ? slidesCommittedNeedsReopen(session, publishedPath, err) : String(err) }
    } finally { transition?.release(); release?.() }
  })

  ipcMain.handle('slides:pick-export-dir', async () => {
    const parent = dialogParent()
    const options = {
      title: tm('dlgPickExportDir'),
      buttonLabel: tm('btnExport'),
      properties: ['openDirectory' as const, 'createDirectory' as const],
    }
    const r = await showOpenDialogWithMemory(dialog, parent, options)
    return r.canceled || !r.filePaths[0] ? null : r.filePaths[0]
  })

  ipcMain.handle(
    'slides:export-images',
    async (_e, op: ExportImagesOp): Promise<ExportImagesResult> => {
      try {
        const ext = op.format === 'jpg' ? 'jpg' : 'png'
        const paths = buildExportImagePaths(op.dir, op.baseName, op.pngsBase64.length, ext)
        for (let i = 0; i < paths.length; i++) {
          await writeFile(paths[i], Buffer.from(op.pngsBase64[i], 'base64'))
        }
        return { ok: true, paths }
      } catch (err) {
        return { ok: false, error: String(err) }
      }
    },
  )

  ipcMain.handle('slides:pick-export-pdf-path', async (_e, defaultName: string) => {
    const parent = dialogParent()
    const options = {
      title: tm('dlgExportPdf'),
      defaultPath: defaultName,
      filters: [{ name: 'PDF', extensions: ['pdf'] }],
    }
    const r = await showSaveDialogWithMemory(dialog, parent, options, getDraftsDir())
    return r.canceled || !r.filePath ? null : r.filePath
  })

  ipcMain.handle(
    'slides:save-picture',
    async (_e, op: SavePictureOp): Promise<SavePictureResult> => {
      const options = {
        title: tm('dlgSavePicture'),
        defaultPath: `${op.defaultName}.png`,
        filters: [{ name: 'PNG', extensions: ['png'] }],
      }
      const r = await showSaveDialogWithMemory(dialog, dialogParent(), options, getDraftsDir())
      if (r.canceled || !r.filePath) return { ok: false }
      try {
        await writeFile(r.filePath, Buffer.from(op.pngBase64, 'base64'))
        return { ok: true, path: r.filePath }
      } catch (err) {
        return { ok: false, error: String(err) }
      }
    },
  )

  ipcMain.handle('slides:export-pdf', async (_e, op: ExportPdfOp): Promise<ExportPdfResult> => {

    const senderId = _e.sender.id
    const isHeadlessWindow =
      headlessExportWebContents.has(senderId) ||
      headlessPageDestinations.has(senderId) ||
      headlessExportWaiters.has(senderId) ||
      headlessExportTargets.has(senderId)
    const observePages = headlessPageObservers.get(senderId)
    if (observePages && _e.senderFrame === _e.sender.mainFrame && op.filePath === headlessPageDestinations.get(senderId)) {
      if (!Array.isArray(op.pages) || op.pages.length > 200 || !Number.isFinite(op.widthPx) || !Number.isFinite(op.heightPx) || op.widthPx <= 0 || op.heightPx <= 0) return { ok: false, error: 'Invalid headless page payload' }
      await observePages(structuredClone({ pages: op.pages, widthPx: op.widthPx, heightPx: op.heightPx, ...(op.fontCss ? { fontCss: op.fontCss } : {}), ...(op.formulaRendering ? { formulaRendering: op.formulaRendering } : {}) }))
    }
    return exportSlidesPdf({
      ...op,

      createWindow: () =>
        new BrowserWindow({
          show: false,
          webPreferences: { sandbox: true, backgroundThrottling: false },
        }),

      ...(isHeadlessWindow ? {} : { openExportedPdf }),
    })
  })

  ipcMain.handle('slides:printer-options', async (_e, queue: unknown) => {
    if (typeof queue !== 'string' || !/^[A-Za-z0-9_.+-]{1,128}$/.test(queue)) return []
    const groups = await queryPrinterOptions(queue)
    return groups.filter((g) => DRIVER_OPTION_NAMES.includes(g.name))
  })

  ipcMain.handle('slides:printers', async (e) => {
    const printers = await e.sender.getPrintersAsync()
    return printers.map((p) => ({ name: p.name, displayName: p.displayName || p.name }))
  })

  ipcMain.handle(
    'slides:print',
    async (e, op: PrintSlidesOp): Promise<{ ok: boolean; error?: string }> => {

      const html = buildPrintDocumentHtml({
        srcs: op.pngsBase64.map((b64) => `data:image/png;base64,${b64}`),
        ratio: op.widthPx / op.heightPx,
        layout: op.layout ?? 'full',
        ...(op.notes ? { notes: op.notes } : {}),
        ...(op.orientation ? { orientation: op.orientation } : {}),
        ...(op.order ? { order: op.order } : {}),
        ...(op.frame ? { frame: true } : {}),
      })
      const owner = hostWindowFor(e.sender) ?? dialogParent()
      const buildWindow = (visibleDialog: boolean) =>
        new BrowserWindow({
          show: false,
          ...(owner && !owner.isDestroyed() ? { parent: owner } : {}),

          ...(process.platform === 'win32' && visibleDialog
            ? {
                width: 900,
                height: 700,
                autoHideMenuBar: true,
                closable: false,
                skipTaskbar: true,
              }
            : {}),
          webPreferences: { sandbox: true },
        })
      const opts = printJobOptions(op.job)
      if (opts.silent) {
        const win = buildWindow(false)
        let tempDir: string | null = null
        try {
          tempDir = (await loadPrintHtml(win, html, 'slides.html', 'neuprose-slides-print-'))
            .tempDir
          if (process.platform === 'darwin') {

            const size = printPageSizeIn(
              op.layout ?? 'full',
              op.orientation,
              op.widthPx / op.heightPx,
            )
            const printed = await win.webContents.printToPDF(
              printToPdfOptionsFor({
                marginsIn: { top: 0, bottom: 0, left: 0, right: 0 },
                widthIn: size.width,
                heightIn: size.height,
              }),
            )
            return printPdfViaCups(printed, opts)
          }
          const result = await new Promise<{ success: boolean; failureReason: string }>(
            (resolve) => {
              win.webContents.print({ ...opts, printBackground: true }, (success, failureReason) =>
                resolve({ success, failureReason }),
              )
            },
          )
          return printOutcome(result.success, result.failureReason, true)
        } catch (err) {
          return { ok: false, error: err instanceof Error ? err.message : String(err) }
        } finally {
          if (tempDir) await rm(tempDir, { recursive: true, force: true })
          if (!win.isDestroyed()) win.destroy()
        }
      }
      const win = buildWindow(true)
      return printSlidesHtml(html, win)
    },
  )

  ipcMain.handle('slides:recent', () => readRecent())

  ipcMain.handle('slides:consume-headless-export', (e): { outPath: string; rasterPages: boolean } | null => {
    const target = headlessExportTargets.get(e.sender.id) ?? null
    headlessExportTargets.delete(e.sender.id)
    return target
  })

  ipcMain.on('slides:headless-export-done', (e, result: unknown) => {
    const settle = headlessExportWaiters.get(e.sender.id)
    if (!settle) return
    headlessExportWaiters.delete(e.sender.id)
    const state = result as { ok?: unknown; error?: unknown } | null
    settle({
      ok: state?.ok === true,
      ...(typeof state?.error === 'string' ? { error: state.error } : {}),
    })
  })

  let showFsRelease: ReturnType<typeof setTimeout> | null = null
  ipcMain.handle('slides:show-fullscreen', (e, on: boolean) => {

    const win = hostWindowFor(e.sender)
    if (!win || win.isDestroyed()) return
    const wc = e.sender
    if (showFsRelease) {
      clearTimeout(showFsRelease)
      showFsRelease = null
    }
    if (on) {
      showChrome.setBleed?.(wc, true)
      if (process.platform === 'darwin' && !win.isFullScreen()) {
        win.setFullScreenable(false)
        if (!win.isSimpleFullScreen()) win.setSimpleFullScreen(true)
      }

      wc.focus()
      setTimeout(() => {
        if (!wc.isDestroyed()) wc.focus()
      }, 50)
    } else {
      showFsRelease = setTimeout(() => {
        showFsRelease = null
        if (!wc.isDestroyed()) showChrome.setBleed?.(wc, false)
        if (win.isDestroyed()) return
        if (process.platform === 'darwin') {
          if (win.isSimpleFullScreen()) win.setSimpleFullScreen(false)
          win.setFullScreenable(true)
        }
      }, 150)
    }
  })

  registerAttachmentIpc()

  registerPresenterIpc()

  registerSlidesOnlyAiIpc()
}

let slidesProjectStore: ProjectStore | null = null
let slidesProjectIpcRegistered = false

function getSlidesProjectStore(): ProjectStore {
  if (!slidesProjectStore) slidesProjectStore = new ProjectStore(app.getPath('userData'))
  return slidesProjectStore
}

export function registerProjectIpc(): void {
  if (slidesProjectIpcRegistered) return
  slidesProjectIpcRegistered = true

  ipcMain.handle(
    'project:resolveChat',
    (_event, args: { filePath: string | null; tempChatId?: string }) => {
      const store = getSlidesProjectStore()
      store.ensureDefaultProject()
      if (!args.filePath) {
        return { projectId: 'default', chatId: args.tempChatId ?? `unsaved-${Date.now()}` }
      }
      return store.resolveChatForFile(args.filePath)
    },
  )

  ipcMain.handle('project:appendChat', rejectLegacyChatWrite)

  ipcMain.handle(
    'project:loadChat',
    (_event, args: { projectId: string; chatId: string; limit?: number }) => {
      return getSlidesProjectStore().loadChat(args.projectId, args.chatId, args.limit ?? 200)
    },
  )

  ipcMain.handle(
    'project:rebindChat',
    (
      _event,
      args: { projectId: string; tempChatId: string; newChatId?: string; newFilePath?: string },
    ) => {
      const store = getSlidesProjectStore()
      if (args.newFilePath) {
        return store.rebindChatToFile(args.projectId, args.tempChatId, args.newFilePath)
      }
      if (args.newChatId) store.rebindChat(args.projectId, args.tempChatId, args.newChatId)
      return { projectId: args.projectId, chatId: args.newChatId ?? args.tempChatId }
    },
  )
}

const headlessExportTargets = new Map<number, { outPath: string; rasterPages: boolean }>()
const headlessPageDestinations = new Map<number, string>()
const headlessPageObservers = new Map<number, (pages: Pick<ExportPdfOp, 'pages' | 'widthPx' | 'heightPx' | 'fontCss' | 'formulaRendering'>) => void | Promise<void>>()

const headlessExportWebContents = new Set<number>()

const headlessExportWaiters = new Map<number, (result: HeadlessSlidesReport) => void>()

interface HeadlessSlidesReport {
  ok: boolean
  error?: string
}

export async function exportSlidesPdfHeadless(
  input: string,
  outPath: string,
  timeoutMs = 300_000,
  onPages?: (pages: Pick<ExportPdfOp, 'pages' | 'widthPx' | 'heightPx' | 'fontCss' | 'formulaRendering'>) => void | Promise<void>,
  signal?: AbortSignal,
): Promise<void> {
  if (signal?.aborted) throw new Error('slides export cancelled')
  registerSlidesIpc()
  const win = new BrowserWindow({
    show: false,
    width: 1280,
    height: 840,
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      backgroundThrottling: false,
    },
  })
  const wcId = win.webContents.id
  trackSlidesWebContents(win.webContents)
  pendingByWc.set(wcId, input)

  headlessExportWebContents.add(wcId)
  headlessExportTargets.set(wcId, { outPath, rasterPages: !!onPages })
  headlessPageDestinations.set(wcId, outPath)
  if (onPages) headlessPageObservers.set(wcId, onPages)
  let timer: ReturnType<typeof setTimeout> | undefined
  let onAbort: (() => void) | undefined
  try {
    const report = await new Promise<HeadlessSlidesReport>((resolve) => {
      headlessExportWaiters.set(wcId, resolve)
      onAbort = () => resolve({ ok: false, error: 'slides export cancelled' })
      signal?.addEventListener('abort', onAbort, { once: true })
      if (signal?.aborted) { onAbort(); return }
      win.webContents.on('render-process-gone', (_event, details) =>
        resolve({ ok: false, error: `slides renderer stopped (${details.reason})` }),
      )
      timer = setTimeout(
        () => resolve({ ok: false, error: `slides export timed out after ${timeoutMs}ms` }),
        timeoutMs,
      )
      void win.webContents.loadURL(rendererUrl(runtime.rendererDevUrl, 'slides'))
    })
    if (!report.ok) throw new Error(report.error ?? 'slides export failed')
  } finally {
    if (timer) clearTimeout(timer)
    if (onAbort) signal?.removeEventListener('abort', onAbort)
    headlessExportWaiters.delete(wcId)
    headlessExportTargets.delete(wcId)
    headlessPageDestinations.delete(wcId)
    headlessPageObservers.delete(wcId)
    headlessExportWebContents.delete(wcId)
    pendingByWc.delete(wcId)
    if (!win.isDestroyed()) win.destroy()
  }
}

export function createSlidesWindow(openPath?: string | null): BrowserWindow {
  const win = new BrowserWindow({
    width: 1280,
    height: 840,
    title: 'Neuprose Slides',
    ...(process.platform === 'darwin'
      ? { titleBarStyle: 'hiddenInset' as const }
      : {
          titleBarStyle: 'hidden' as const,
          titleBarOverlay: { color: '#ffffff', symbolColor: '#444444', height: 40 },
        }),
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })
  trackSlidesWebContents(win.webContents)
  standaloneWindows.set(win.webContents.id, win)
  const standaloneWcId = win.webContents.id
  win.on('closed', () => standaloneWindows.delete(standaloneWcId))

  win.on('focus', () => {
    setActiveSlidesWebContents(win.webContents)
    installSlidesMenu()
  })

  win.on('page-title-updated', (event) => event.preventDefault())

  win.on('close', (event) => {
    if (!slidesIsDirty(win.webContents.id)) return
    event.preventDefault()
    void requestSlidesClose(win.webContents, win).then((proceed) => {

      if (proceed && !win.isDestroyed()) win.destroy()
    })
  })

  if (openPath) {
    win.setTitle(basename(openPath))
    pendingByWc.set(win.webContents.id, openPath)
  }
  const url = rendererUrl(runtime.rendererDevUrl, 'slides')
  grantInlineCompletion(win.webContents, 'prompt', url)
  void win.loadURL(url)
  return win
}

const vibFlip = new Map<number, (color: string) => void>()

function armVibrancy(view: WebContentsView): void {
  if (process.platform !== 'darwin') return
  const setColor = (c: string) => view.setBackgroundColor(c)
  setColor('#ffffff')

  const wcId = view.webContents.id
  vibFlip.set(wcId, setColor)
  view.webContents.on('did-start-loading', () => setColor('#ffffff'))
  view.webContents.once('destroyed', () => vibFlip.delete(wcId))
}

export function createSlidesView(openPath?: string | null): WebContentsView {
  const view = new WebContentsView({
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })
  registerSlidesIpc()
  trackSlidesWebContents(view.webContents)
  armVibrancy(view)

  if (openPath && existsSync(openPath)) pendingByWc.set(view.webContents.id, openPath)

  const url = rendererUrl(runtime.rendererDevUrl, 'slides', { mode: 'tab' })
  grantInlineCompletion(view.webContents, 'prompt', url)
  void view.webContents.loadURL(url)
  return view
}

let extraFileMenuItems: Electron.MenuItemConstructorOptions[] = []
export function setSlidesExtraFileMenuItems(items: Electron.MenuItemConstructorOptions[]): void {
  extraFileMenuItems = items
}

let closeActiveTabHook: (() => void) | null = null
export function setSlidesCloseTabHook(fn: (() => void) | null): void {
  closeActiveTabHook = fn
}

export function buildSlidesMenu(): Menu {
  const send = (cmd: string) =>
    (windowRefs.activeWebContents ?? BrowserWindow.getFocusedWindow()?.webContents)?.send(
      'slides:menu',
      cmd,
    )
  const isMac = process.platform === 'darwin'
  const labels = appMenuLabels(getUiLang())
  const appMenu = appMenuTemplate(process.platform, labels, {
    appLabel: app.name,
    extra: [settingsMenuItem(labels)],
  })
  const template: Electron.MenuItemConstructorOptions[] = [
    ...(appMenu ? [appMenu] : []),
    {
      label: tm('menuFile'),
      submenu: [
        { label: tm('menuOpen'), accelerator: 'CmdOrCtrl+O', click: () => send('open') },
        {

          label: tm('menuOpenNewWindow'),
          click: () => {
            const wc = windowRefs.activeWebContents ?? BrowserWindow.getFocusedWindow()?.webContents
            const path = wc ? sessions.get(wc.id)?.path : undefined
            if (path) createSlidesWindow(path)
          },
        },
        ...(extraFileMenuItems.length > 0
          ? [{ type: 'separator' as const }, ...extraFileMenuItems]
          : []),
        { type: 'separator' },
        { label: tm('menuSave'), accelerator: 'CmdOrCtrl+S', click: () => send('save') },
        { label: tm('menuSaveAs'), accelerator: 'CmdOrCtrl+Shift+S', click: () => send('save-as') },

        { label: labels.nameWithAi, click: () => send('name-with-ai') },
        { type: 'separator' },

        { label: tm('menuExportPdf'), click: () => send('export-pdf') },
        { label: tm('menuExportImages'), click: () => send('export-images') },
        { label: tm('menuExportImagesJpg'), click: () => send('export-images-jpg') },
        { label: tm('menuPrint'), accelerator: 'CmdOrCtrl+P', click: () => send('print') },
        { type: 'separator' },
        closeActiveTabHook
          ? {
              label: isMac ? tm('menuClose') : tm('menuQuit'),
              accelerator: isMac ? 'CmdOrCtrl+W' : 'CmdOrCtrl+Q',
              click: () => closeActiveTabHook?.(),
            }
          : isMac
            ? { role: 'close' as const, label: tm('menuClose') }
            : { role: 'quit' as const, label: tm('menuQuit') },
        { type: 'separator' },
        settingsMenuItem(labels),
      ],
    },
    {
      label: tm('menuEdit'),
      submenu: [

        { label: tm('menuUndo'), accelerator: 'CmdOrCtrl+Z', click: () => send('undo') },
        { label: tm('menuRedo'), accelerator: 'Shift+CmdOrCtrl+Z', click: () => send('redo') },
        { type: 'separator' },

        { label: tm('menuCut'), accelerator: 'CmdOrCtrl+X', click: () => send('cut') },
        { label: tm('menuCopy'), accelerator: 'CmdOrCtrl+C', click: () => send('copy') },
        { label: tm('menuPaste'), accelerator: 'CmdOrCtrl+V', click: () => send('paste') },
        { role: 'selectAll', label: labels.selectAll },
      ],
    },
    {
      label: tm('menuView'),
      submenu: [
        { label: tm('menuZoomIn'), accelerator: 'CmdOrCtrl+=', click: () => send('zoom-in') },
        { label: tm('menuZoomOut'), accelerator: 'CmdOrCtrl+-', click: () => send('zoom-out') },
        {
          label: tm('menuActualSize'),
          accelerator: 'CmdOrCtrl+0',
          click: () => send('zoom-reset'),
        },
        { type: 'separator' },
        toggleDevToolsItem(labels),
      ],
    },
    helpMenuTemplate(labels),
  ]
  return Menu.buildFromTemplate(template)
}

export function installSlidesMenu(): void {
  Menu.setApplicationMenu(buildSlidesMenu())
}

async function applyMainProcessProxy(): Promise<void> {
  const setDispatcher = async (proxyUrl: string) => {
    try {
      const { setGlobalDispatcher } = await import('undici')

      setGlobalDispatcher(await createMainProcessProxyDispatcher(proxyUrl))

      console.log('[proxy] main-process fetch via', proxyUrl.replace(/\/\/[^@/]*@/, '//***@'))
    } catch (e) {
      console.warn('[proxy] failed to set proxy dispatcher:', e)
    }
  }
  const envProxy =
    process.env.HTTPS_PROXY ||
    process.env.https_proxy ||
    process.env.HTTP_PROXY ||
    process.env.http_proxy ||
    process.env.ALL_PROXY ||
    process.env.all_proxy
  if (envProxy) {
    await setDispatcher(envProxy)
    return
  }

  try {
    await app.whenReady()

    const resolved = await electronSession.defaultSession.resolveProxy('https://api.openai.com/')

    const m = /PROXY\s+([^;]+)/i.exec(resolved || '')
    if (m) {
      await setDispatcher(`http://${m[1].trim()}`)
    } else {
      console.log('[proxy] system proxy = DIRECT, no dispatcher set')
    }
  } catch (e) {
    console.warn('[proxy] resolveProxy failed:', e)
  }
}

export function startSlidesStandalone(): void {
  registerRendererScheme()
  installNavigationGuard(app)
  installContextMenu(app, () => contextMenuLabels(getUiLang()))

  if (!app.isPackaged && process.env.SLIDES_CDP_PORT) {
    app.commandLine.appendSwitch('remote-debugging-port', process.env.SLIDES_CDP_PORT)
    app.commandLine.appendSwitch('remote-allow-origins', '*')
  }

  if (!app.isPackaged && process.env.NEUPROSE_USER_DATA) {
    app.setPath('userData', process.env.NEUPROSE_USER_DATA)
  }

  void applyMainProcessProxy()
  if (!app.requestSingleInstanceLock()) {
    app.quit()
    return
  }

  app.on('open-file', (event, path) => {
    event.preventDefault()
    if (app.isReady()) {
      const win = BrowserWindow.getAllWindows()[0]
      if (win) {
        openAndBuild(win.webContents, path, 1280).then((r) =>
          win.webContents.send('slides:opened', r),
        )
        win.focus()
      } else createSlidesWindow(path)
    } else pendingOpenPath = path
  })

  const argPath = process.argv.find((a) => a.toLowerCase().endsWith('.pptx'))
  if (argPath && existsSync(argPath)) pendingOpenPath = argPath

  app.whenReady().then(async () => {
    installRendererProtocol({ slides: join(__dirname, '../renderer') })
    setUiLang(normalizeLang(process.env.NEUPROSE_LANG ?? app.getLocale()))
    registerSlidesIpc()
    registerAiIpc()
    registerProjectIpc()
    Menu.setApplicationMenu(buildSlidesMenu())
    const initialOpenPath = pendingOpenPath
    pendingOpenPath = null
    const win = createSlidesWindow(initialOpenPath)
    app.on('activate', () => {
      if (BrowserWindow.getAllWindows().length === 0) createSlidesWindow()
    })

    if (!app.isPackaged && process.env.SLIDES_SMOKE_SHOT) {
      win.webContents.once('did-finish-load', async () => {
        await new Promise((r) => setTimeout(r, 1800))
        try {
          const info = await win.webContents.executeJavaScript(
            `({ thumbs: document.querySelectorAll('.thumb').length,` +
              ` canvases: document.querySelectorAll('canvas').length,` +
              ` empty: !!document.querySelector('.empty') })`,
          )

          console.log('SMOKE_INFO=' + JSON.stringify(info))
          const png = await win.webContents.capturePage()
          const { writeFileSync } = await import('node:fs')
          writeFileSync(process.env.SLIDES_SMOKE_SHOT!, png.toPNG())

          console.log('SMOKE_SHOT_OK')
        } catch (e) {
          console.error('SMOKE_ERR', e)
        }
        app.quit()
      })
    }
  })

  app.on('window-all-closed', () => {
    if (process.platform !== 'darwin') app.quit()
  })
}
