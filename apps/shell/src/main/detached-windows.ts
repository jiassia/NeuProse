import { basename } from 'node:path'
import { BrowserWindow, screen } from 'electron'
import type { Rectangle, WebContents, WebContentsView } from 'electron'

import {
  docsQueryDirty,
  requestDocsClose,
  setActiveDocsResolver,
  teardownDocsRenderer,
} from '../../../docs/src/main/docs-main'
import {
  requestSheetsClose,
  setActiveSheetsWebContents,
  sheetsPendingEditCount,
} from '../../../sheets/src/main/sheets-main'
import {
  requestSlidesClose,
  setActiveSlidesWebContents,
  slidesIsDirty,
} from '../../../slides/src/main/slides-main'
import { pdfIsDirty, requestPdfClose } from '../../../pdf/src/main/pdf-main'
import { markdownIsDirty, requestMarkdownClose } from '../../../markdown/src/main/markdown-main'
import { latexIsDirty, requestLatexClose } from '../../../latex/src/main/latex-main'
import { canonicalPath } from './tab-manager'
import type { DetachedTab } from './tab-manager'
import { shellQuitTracker } from './window-close-guard'
import type { OpenDocumentTab, TabKind } from '../shared/tabs-api'
import {
  DOCK_BAND_SLACK,
  DOCK_DWELL_MS,
  dockBand,
  isSettledRect,
  pointInRect,
} from '../shared/tab-drag-geometry'

interface DetachedRecord {
  window: BrowserWindow
  view: WebContentsView
  kind: TabKind
  filePath?: string
  sourcePreview?: boolean

  closeWithoutPrompt: () => void

  released: boolean

  hovering: boolean

  dockTimer: ReturnType<typeof setTimeout> | null
}

const detached = new Map<number, DetachedRecord>()

const ID_PREFIX = 'detached:'

let onChanged: () => void = () => {}

export function setDetachedChangedListener(listener: () => void): void {
  onChanged = listener
}

export interface DockHost {

  band: () => Rectangle | null

  preview: (x: number | null) => void

  dock: (tab: DetachedTab) => void
}
let dockHost: DockHost | null = null
export function setDockHost(host: DockHost | null): void {
  dockHost = host
}

let torn: { rec: DetachedRecord; grabDx: number; grabDy: number } | null = null

function recordById(id: string): DetachedRecord | undefined {
  if (!id.startsWith(ID_PREFIX)) return undefined
  const rec = detached.get(Number(id.slice(ID_PREFIX.length)))
  return rec && !rec.window.isDestroyed() ? rec : undefined
}

function bringToFront(win: BrowserWindow): void {
  if (win.isMinimized()) win.restore()
  win.show()
  win.focus()
}

const DEFAULT_SIZE: Record<string, { width: number; height: number }> = {
  docs: { width: 1360, height: 900 },
  sheets: { width: 1440, height: 900 },
  slides: { width: 1440, height: 900 },
  pdf: { width: 1200, height: 900 },
  markdown: { width: 1200, height: 850 },
  latex: { width: 1200, height: 850 },
}

const TEAR_GRAB = { dx: 120, dy: 14 }

export function isDetachedEditorWindow(win: BrowserWindow): boolean {
  for (const rec of detached.values()) if (rec.window === win) return true
  return false
}

export function focusDetachedByPath(path: string): boolean {
  const wanted = canonicalPath(path)
  for (const rec of detached.values()) {
    if (rec.filePath && canonicalPath(rec.filePath) === wanted && !rec.window.isDestroyed()) {
      bringToFront(rec.window)
      return true
    }
  }
  return false
}

export function findDetachedTabByPath(
  path: string,
): { id: string; kind: TabKind; webContents: WebContents } | undefined {
  const wanted = canonicalPath(path)
  for (const [wcId, rec] of detached) {
    if (rec.filePath && canonicalPath(rec.filePath) === wanted && !rec.window.isDestroyed()) {
      return { id: ID_PREFIX + wcId, kind: rec.kind, webContents: rec.view.webContents }
    }
  }
  return undefined
}

export function detachedFileForWebContents(wcId: number): string | undefined {
  return detached.get(wcId)?.filePath
}

export function describeDetachedWebContents(wcId: number): { kind: TabKind; title: string; filePath?: string } | undefined {
  const rec = detached.get(wcId)
  if (!rec || rec.window.isDestroyed()) return undefined
  return { kind: rec.kind, title: rec.window.getTitle(), ...(rec.filePath ? { filePath: rec.filePath } : {}) }
}

export function detachedWindowForWebContents(wcId: number): BrowserWindow | undefined {
  const rec = detached.get(wcId)
  return rec && !rec.window.isDestroyed() ? rec.window : undefined
}

export function focusedDetachedKind(): TabKind | undefined {
  return focusedDetachedTab()?.kind
}

export function focusedDetachedTab():
  | {
      id: string
      kind: TabKind
      webContents: WebContents
      filePath?: string
      window: BrowserWindow
    }
  | undefined {
  for (const [wcId, rec] of detached) {
    if (!rec.window.isDestroyed() && rec.window.isFocused()) {
      return {
        id: ID_PREFIX + wcId,
        kind: rec.kind,
        webContents: rec.view.webContents,
        ...(rec.filePath ? { filePath: rec.filePath } : {}),
        window: rec.window,
      }
    }
  }
  return undefined
}

export function isDetachedTabId(id: string): boolean {
  return recordById(id) !== undefined
}

export function activateDetached(id: string): boolean {
  const rec = recordById(id)
  if (!rec) return false
  bringToFront(rec.window)
  return true
}

export function detachedWebContentsFor(id: string): WebContents | undefined {
  return recordById(id)?.view.webContents
}

export function closeDetachedWithoutPrompt(id: string): boolean {
  const rec = recordById(id)
  if (!rec) return false
  rec.closeWithoutPrompt()
  return true
}

async function detachedIsDirty(rec: DetachedRecord): Promise<boolean> {
  const wc = rec.view.webContents
  if (wc.isDestroyed()) return false
  switch (rec.kind) {
    case 'sheets':
      return sheetsPendingEditCount(wc.id) > 0
    case 'docs':
      return docsQueryDirty(wc)
    case 'slides':
      return slidesIsDirty(wc.id)
    case 'pdf':
      return pdfIsDirty(wc.id)
    case 'markdown':
      return markdownIsDirty(wc.id)
    case 'latex':
      return latexIsDirty(wc.id)
    default:
      return false
  }
}

async function confirmDetachedClose(rec: DetachedRecord): Promise<boolean> {
  if (rec.kind === 'latex') return requestLatexClose(rec.view.webContents, rec.window)
  if (!(await detachedIsDirty(rec))) return true
  const wc = rec.view.webContents
  const win = rec.window
  switch (rec.kind) {
    case 'sheets':
      return requestSheetsClose(wc, win)
    case 'docs':
      return requestDocsClose(wc, win)
    case 'slides':
      return requestSlidesClose(wc, win)
    case 'pdf':
      return requestPdfClose(wc, win)
    case 'markdown':
      return requestMarkdownClose(wc, win)
    default:
      return true
  }
}

export async function detachedOpenDocuments(): Promise<OpenDocumentTab[]> {
  const out: OpenDocumentTab[] = []
  for (const [wcId, rec] of detached) {
    if (rec.window.isDestroyed()) continue
    const dirty = await detachedIsDirty(rec)

    if (rec.window.isDestroyed()) continue
    out.push({
      id: ID_PREFIX + wcId,
      kind: rec.kind as OpenDocumentTab['kind'],
      title: rec.window.getTitle(),
      ...(rec.filePath ? { filePath: rec.filePath } : {}),
      active: rec.window.isFocused(),
      dirty,
    })
  }
  return out
}

export function detachedSetFileFor(webContentsId: number, filePath: string): void {
  const rec = detached.get(webContentsId)
  if (!rec) return
  if (canonicalPath(rec.filePath) !== canonicalPath(filePath)) rec.sourcePreview = undefined
  rec.filePath = filePath
  if (!rec.window.isDestroyed()) rec.window.setTitle(basename(filePath))
  onChanged()
}

export function detachedSetWorkspaceFor(webContentsId: number, title: string): void {
  const rec = detached.get(webContentsId)
  if (!rec || rec.kind !== 'latex') return
  rec.filePath = undefined
  if (!rec.window.isDestroyed()) rec.window.setTitle(title)
  onChanged()
}

export function detachedSetTitleFor(webContentsId: number, title: string): void {
  const rec = detached.get(webContentsId)
  if (!rec || rec.filePath || rec.window.isDestroyed()) return
  rec.window.setTitle(title)
}

export function detachedRenameFile(
  oldPath: string,
  newPath: string,
): { kind: TabKind; webContents: WebContents } | undefined {
  const wanted = canonicalPath(oldPath)
  for (const rec of detached.values()) {
    if (rec.filePath && canonicalPath(rec.filePath) === wanted) {
      rec.filePath = newPath
      if (!rec.window.isDestroyed()) rec.window.setTitle(basename(newPath))
      onChanged()
      return { kind: rec.kind, webContents: rec.view.webContents }
    }
  }
  return undefined
}

export function detachedFilePaths(): string[] {
  const paths: string[] = []
  for (const rec of detached.values())
    if (rec.filePath && !rec.window.isDestroyed()) paths.push(rec.filePath)
  return paths
}

function clearDockTimer(rec: DetachedRecord): void {
  if (rec.dockTimer) clearTimeout(rec.dockTimer)
  rec.dockTimer = null
}

function clearDockHover(rec: DetachedRecord): void {
  clearDockTimer(rec)
  if (!rec.hovering) return
  rec.hovering = false
  dockHost?.preview(null)
}

function releaseDetached(rec: DetachedRecord): DetachedTab {
  const { window: win, view, kind, filePath } = rec
  clearDockHover(rec)
  rec.released = true
  if (torn?.rec === rec) torn = null
  const title = win.isDestroyed() ? (filePath ? basename(filePath) : '') : win.getTitle()
  detached.delete(view.webContents.id)
  if (!win.isDestroyed()) {
    win.contentView.removeChildView(view)
    win.destroy()
  }
  onChanged()
  return { view, kind, title, filePath, sourcePreview: rec.sourcePreview }
}

function dockDetachedWindow(rec: DetachedRecord): void {
  const host = dockHost
  if (!host || rec.released || rec.window.isDestroyed()) return
  host.dock(releaseDetached(rec))
}

function trackDockHover(rec: DetachedRecord): void {
  if (rec.released || !dockHost) return
  const band = dockHost.band()
  const cursor = screen.getCursorScreenPoint()
  if (!band || !pointInRect(cursor.x, cursor.y, band)) {
    clearDockHover(rec)
    return
  }
  rec.hovering = true
  dockHost.preview(cursor.x - band.x)
  clearDockTimer(rec)
  rec.dockTimer = setTimeout(() => {
    rec.dockTimer = null
    const nowBand = dockHost?.band()
    const now = screen.getCursorScreenPoint()
    if (nowBand && pointInRect(now.x, now.y, nowBand)) dockDetachedWindow(rec)
    else clearDockHover(rec)
  }, DOCK_DWELL_MS)
}

export function dockBandFor(shellWindow: BrowserWindow | null, scale = 1): Rectangle | null {
  if (!shellWindow || shellWindow.isDestroyed() || !shellWindow.isVisible()) return null
  if (shellWindow.isMinimized()) return null
  return dockBand(shellWindow.getContentBounds(), DOCK_BAND_SLACK, scale)
}

function tearOffOrigin(at: { x: number; y: number }, size: { width: number; height: number }) {
  const area = screen.getDisplayNearestPoint(at).workArea
  const x = Math.min(Math.max(at.x - TEAR_GRAB.dx, area.x), area.x + area.width - size.width)
  const y = Math.min(Math.max(at.y - TEAR_GRAB.dy, area.y), area.y + area.height - size.height)
  return { x: toInt(x), y: toInt(y) }
}

function toInt(v: number): number {
  return Math.round(v) || 0
}

export function createDetachedEditorWindow(options: {
  view: WebContentsView
  kind: TabKind
  title: string
  filePath?: string
  sourcePreview?: boolean
  applyMenuFor: (kind: TabKind) => void

  tearOffAt?: { x: number; y: number }
}): BrowserWindow {
  const { view, kind, title, filePath, sourcePreview, applyMenuFor, tearOffAt } = options
  const size = DEFAULT_SIZE[kind] ?? { width: 1360, height: 900 }
  const origin = tearOffAt ? tearOffOrigin(tearOffAt, size) : {}
  const win = new BrowserWindow({
    ...size,
    ...origin,
    minWidth: 720,
    minHeight: 550,
    title,
    show: !tearOffAt,

    autoHideMenuBar: true,
  })
  const wcId = view.webContents.id
  let closeConfirmed = false

  const tearDown = () => {
    if (win.isDestroyed() || rec.released) return
    closeConfirmed = true
    clearDockHover(rec)
    if (torn?.rec === rec) torn = null
    win.contentView.removeChildView(view)
    detached.delete(wcId)
    if (kind === 'docs') teardownDocsRenderer(view.webContents)
    else view.webContents.close()
    win.destroy()
  }
  const rec: DetachedRecord = {
    window: win,
    view,
    kind,
    filePath,
    sourcePreview,
    closeWithoutPrompt: tearDown,
    released: false,
    hovering: false,
    dockTimer: null,
  }
  detached.set(wcId, rec)
  onChanged()

  win.contentView.addChildView(view)
  const layout = () => {
    if (win.isDestroyed()) return
    const bounds = win.getContentBounds()

    if (!isSettledRect(bounds)) return
    view.setBounds({ x: 0, y: 0, width: bounds.width, height: bounds.height })
  }

  win.on('resize', () => {
    layout()
    setImmediate(() => layout())
  })

  win.on('restore', () => {
    layout()
    setImmediate(() => layout())
  })
  layout()
  view.setVisible(true)
  if (tearOffAt) {
    const pos = win.getPosition()
    torn = { rec, grabDx: tearOffAt.x - pos[0], grabDy: tearOffAt.y - pos[1] }
    win.showInactive()
  } else {
    view.webContents.focus()
  }

  win.on('page-title-updated', (event) => event.preventDefault())

  win.on('focus', () => {
    if (kind === 'docs')
      setActiveDocsResolver(() => (view.webContents.isDestroyed() ? null : view.webContents))
    if (kind === 'sheets') setActiveSheetsWebContents(view.webContents)
    if (kind === 'slides') setActiveSlidesWebContents(view.webContents)
    applyMenuFor(kind)
  })

  win.on('move', () => {
    if (torn?.rec === rec) return
    trackDockHover(rec)
  })

  if (process.platform === 'win32') {
    win.on('moved', () => {
      if (torn?.rec === rec || !rec.hovering) return
      trackDockHover(rec)
      if (rec.hovering) dockDetachedWindow(rec)
    })
  }

  shellQuitTracker()(win, async () => closeConfirmed || rec.released || await confirmDetachedClose(rec), tearDown)
  win.on('closed', () => {
    clearDockHover(rec)
    if (torn?.rec === rec) torn = null
    detached.delete(wcId)
    onChanged()
  })
  return win
}

export function dragTornWindow(x: number, y: number): void {
  if (!torn || torn.rec.window.isDestroyed()) return
  torn.rec.window.setPosition(toInt(x - torn.grabDx), toInt(y - torn.grabDy))
}

export function endTornDrag(): void {
  const rec = torn?.rec
  torn = null
  if (!rec || rec.window.isDestroyed()) return
  rec.window.focus()
  rec.view.webContents.focus()
}

export function takeTornTab(): DetachedTab | null {
  const rec = torn?.rec
  torn = null
  if (!rec || rec.released || rec.window.isDestroyed()) return null
  return releaseDetached(rec)
}

export function isTearingOff(): boolean {
  return torn !== null && !torn.rec.window.isDestroyed()
}
