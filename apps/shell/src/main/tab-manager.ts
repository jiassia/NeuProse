import { confirmTabRecovery, refreshCleanView } from './tab-recovery'
import { installHomeWeather } from './home-weather'
import { basename, resolve } from 'node:path'
import { realpathSync } from 'node:fs'
import { app, BrowserWindow, WebContentsView } from 'electron'
import type { Rectangle, WebContents } from 'electron'

import {
  createDocsView,
  docsQueryDirty,
  markDocsNewBlank,
  queueDocsAiContent,
  requestDocsClose,
  setActiveDocsResolver,
  teardownDocsRenderer,
} from '../../../docs/src/main/docs-main'
import type { AiDocContent } from '../../../docs/src/shared/ipc'
import { createLatexView, latexIsDirty, requestLatexClose } from '../../../latex/src/main/latex-main'
import {
  createMarkdownView,
  markdownIsDirty,
  requestMarkdownClose,
} from '../../../markdown/src/main/markdown-main'
import {
  createPdfView,
  clearPdfDirty,
  pdfIsDirty,
  requestPdfClose,
} from '../../../pdf/src/main/pdf-main'
import {
  createSheetsView,
  nudgeQueuedWorkbook,
  queueWorkbookForView,
  requestSheetsClose,
  setActiveSheetsWebContents,
  setSheetsNewBlank,
  sheetsPendingEditCount,
} from '../../../sheets/src/main/sheets-main'
import {
  createSlidesView,
  requestSlidesClose,
  setActiveSlidesWebContents,
  slidesIsDirty,
} from '../../../slides/src/main/slides-main'
import type {
  DocumentTabKind,
  OpenDocumentTab,
  TabFailure,
  TabKind,
  TabSummary,
} from '../shared/tabs-api'
import { isSettledRect, tabStripHeight } from '../shared/tab-drag-geometry'
import {
  DEFAULT_IDLE_MS,
  defaultMaxLiveTabs,
  MEMORY_BUDGET_SHARE,
  pickTabsToSleep,
  SLEEP_SWEEP_INTERVAL_MS,
  type SleepPolicy,
} from './tab-hibernation'

export interface TabFailureEvent {
  kind: TabKind
  title: string
  failure: TabFailure
  url: string
  detail?: Record<string, string | number>
}

export interface DetachedTab {
  view: WebContentsView
  kind: TabKind
  title: string
  filePath?: string
  sourcePreview?: boolean
}

interface TabRecord {
  id: string
  kind: TabKind

  view: WebContentsView | null
  title: string
  filePath?: string

  lastActiveAt: number

  pinned?: boolean

  dormant?: boolean
  sourcePreview?: boolean

  /** Set while the tab's renderer has crashed, failed to load, or is stuck before its first DOM. */
  failure?: TabFailure
}

const HOME_ID = 'home'

/** How long a tab may sit between navigation start and `dom-ready` before it counts as stalled. */
export const TAB_LOAD_STALL_MS = 15_000

/** Chromium's ERR_ABORTED: a navigation replaced by another one, not a real failure. */
const ERR_ABORTED = -3

/** Prefix an editor renderer logs (console.error) when its React root crashed. */
export const RENDERER_CRASH_MARKER = '[neuprose-renderer-crash]'

export class TabManager {
  private readonly tabs: TabRecord[] = [
    { id: HOME_ID, kind: 'home', view: null, title: 'Neuprose', lastActiveAt: Date.now() },
  ]
  private activeId: string = HOME_ID
  private nextId = 1

  private htmlFullScreenId: string | null = null

  private readonly bleedWcIds = new Set<number>()

  private readonly closingIds = new Set<string>()
  private closedListener: ((tab: { kind: TabKind; filePath: string }) => void) | null = null

  private readonly fullScreenTracked = new WeakSet<WebContentsView>()

  private readonly healthTracked = new WeakSet<WebContentsView>()
  private failureListener: ((event: TabFailureEvent) => void) | null = null

  private spareSheetsView: WebContentsView | null = null
  private spareSheetsTimer: ReturnType<typeof setTimeout> | null = null

  constructor(
    private readonly shellWindow: BrowserWindow,
    private readonly onChanged: () => void,
    private readonly applyMenuFor: (kind: TabKind) => void,

    private readonly untitledTitleFor?: (kind: TabKind) => string,

    private readonly uiScale: () => number = () => 1,
  ) {
    installHomeWeather(shellWindow.webContents, () => this.activeId === HOME_ID)

    shellWindow.on('resize', () => {
      this.layout()
      setImmediate(() => this.layout())
    })

    shellWindow.on('restore', () => {
      this.reconcileAfterWindowRestore()
      setImmediate(() => this.reconcileAfterWindowRestore())
    })
  }

  private scheduleSpareSheetsView(delayMs: number): void {
    if (process.env.NEUPROSE_NO_SPARE_VIEW || this.spareSheetsTimer || this.spareSheetsView) return
    if (this.tabs.find((t) => t.id === this.activeId)?.kind !== 'sheets') return
    this.spareSheetsTimer = setTimeout(() => {
      this.spareSheetsTimer = null
      if (this.spareSheetsView || this.shellWindow.isDestroyed()) return
      const active = this.tabs.find((t) => t.id === this.activeId)
      if (active?.kind !== 'sheets') return
      const view = createSheetsView({ includeAiHandlers: false })

      setActiveSheetsWebContents(active.view?.webContents ?? null)
      this.shellWindow.contentView.addChildView(view)
      view.setVisible(false)

      const bounds = this.contentBounds()
      if (isSettledRect(bounds)) view.setBounds(bounds)
      view.webContents.once('render-process-gone', () => {
        if (this.spareSheetsView !== view) return
        this.spareSheetsView = null
        view.webContents.close()
      })
      this.spareSheetsView = view
    }, delayMs)
  }

  private takeSpareSheetsView(): WebContentsView | null {
    const view = this.spareSheetsView
    this.spareSheetsView = null
    return view && !view.webContents.isDestroyed() ? view : null
  }

  private discardSpareSheetsView(): void {
    if (this.spareSheetsTimer) clearTimeout(this.spareSheetsTimer)
    this.spareSheetsTimer = null
    const spare = this.spareSheetsView
    this.spareSheetsView = null
    if (!spare) return
    this.shellWindow.contentView.removeChildView(spare)
    spare.webContents.close()
  }

  private untitled(kind: TabKind, fallback: string): string {
    return this.untitledTitleFor?.(kind) ?? fallback
  }

  private contentBounds(): Rectangle {
    const { width, height } = this.shellWindow.getContentBounds()
    if (this.htmlFullScreenId !== null && this.htmlFullScreenId === this.activeId) {
      return { x: 0, y: 0, width, height }
    }
    const active = this.tabs.find((t) => t.id === this.activeId)
    if (active?.view && this.bleedWcIds.has(active.view.webContents.id)) {
      return { x: 0, y: 0, width, height }
    }

    const strip = tabStripHeight(this.uiScale())
    return { x: 0, y: strip, width, height: Math.max(0, height - strip) }
  }

  setContentBleed(wc: WebContents, on: boolean): void {
    if (on) this.bleedWcIds.add(wc.id)
    else this.bleedWcIds.delete(wc.id)
    this.layout()
  }

  setFailureListener(listener: ((event: TabFailureEvent) => void) | null): void {
    this.failureListener = listener
  }

  /**
   * A tab view whose renderer crashed, failed its main-frame load, or never reached `dom-ready`
   * paints nothing, so the user would only see the shell's empty content area. Track those
   * states, hide the broken view and let the shell renderer show a reload/close panel instead.
   */
  private trackViewHealth(view: WebContentsView): void {
    if (this.healthTracked.has(view)) return
    this.healthTracked.add(view)
    const wc = view.webContents
    let stallTimer: ReturnType<typeof setTimeout> | null = null
    // A failure stays until a fresh main-frame navigation reaches dom-ready, so Chromium's
    // own error-page commit cannot clear it.
    let navigatedSinceFailure = true
    const clearStall = () => {
      if (stallTimer) clearTimeout(stallTimer)
      stallTimer = null
    }
    const fail = (failure: TabFailure, detail?: Record<string, string | number>) => {
      clearStall()
      if (this.markFailure(view, failure, detail)) navigatedSinceFailure = false
    }
    wc.on('did-start-navigation', (details) => {
      if (!details.isMainFrame || details.isSameDocument) return
      navigatedSinceFailure = true
      clearStall()
      stallTimer = setTimeout(() => {
        stallTimer = null
        if (!this.tabs.find((t) => t.view === view)?.failure) fail('stalled')
      }, TAB_LOAD_STALL_MS)
      stallTimer.unref?.()
    })
    // The editors' root error boundaries print this marker when React tore the whole tree down,
    // which leaves a live renderer with an empty page.
    wc.on('console-message', (event) => {
      const details = event as unknown as Partial<Electron.WebContentsConsoleMessageEventParams>
      if (details.level !== 'error' || !details.message?.startsWith(RENDERER_CRASH_MARKER)) return
      fail('crashed', {
        reason: 'react-root-error',
        message: details.message.slice(RENDERER_CRASH_MARKER.length, 600).trim(),
      })
    })
    wc.on('dom-ready', () => {
      clearStall()
      const failure = this.tabs.find((t) => t.view === view)?.failure
      if (failure === 'stalled' || (failure && navigatedSinceFailure)) this.clearFailure(view)
    })
    wc.on(
      'did-fail-load',
      (
        _event: unknown,
        errorCode: number,
        errorDescription: string,
        validatedURL: string,
        isMainFrame: boolean,
      ) => {
        if (!isMainFrame || errorCode === ERR_ABORTED) return
        fail('load-failed', { errorCode, errorDescription, url: validatedURL })
      },
    )
    wc.on('render-process-gone', (_event: unknown, details: Electron.RenderProcessGoneDetails) => {
      fail('crashed', { reason: details.reason, exitCode: details.exitCode })
    })
    wc.once('destroyed', clearStall)
  }

  private markFailure(
    view: WebContentsView,
    failure: TabFailure,
    detail?: Record<string, string | number>,
  ): boolean {
    const tab = this.tabs.find((t) => t.view === view)
    if (!tab || tab.failure === failure) return false
    // A crash or a hard load failure is more specific than "still loading".
    if (failure === 'stalled' && tab.failure) return false
    tab.failure = failure
    view.setVisible(false)
    let url = ''
    try {
      url = view.webContents.isDestroyed() ? '' : view.webContents.getURL()
    } catch {
      /* destroyed between the check and the call */
    }
    this.failureListener?.({ kind: tab.kind, title: tab.title, failure, url, detail })
    this.onChanged()
    return true
  }

  private clearFailure(view: WebContentsView): void {
    const tab = this.tabs.find((t) => t.view === view)
    if (!tab?.failure) return
    tab.failure = undefined
    if (tab.id === this.activeId) {
      view.setVisible(true)
      this.layout()
    }
    this.onChanged()
  }

  private trackView(view: WebContentsView): void {
    this.trackHtmlFullScreen(view)
    this.trackViewHealth(view)
  }

  private trackHtmlFullScreen(view: WebContentsView): void {
    if (this.fullScreenTracked.has(view)) return
    this.fullScreenTracked.add(view)

    const currentId = () => this.tabs.find((t) => t.view === view)?.id
    view.webContents.on('enter-html-full-screen', () => {
      const id = currentId()
      if (id === undefined) return
      this.htmlFullScreenId = id
      this.layout()
    })
    view.webContents.on('leave-html-full-screen', () => {
      const id = currentId()
      if (id !== undefined && this.htmlFullScreenId === id) this.htmlFullScreenId = null
      this.layout()
    })
  }

  layout(): void {

    if (this.shellWindow.isDestroyed()) return
    const bounds = this.contentBounds()

    if (!isSettledRect(bounds)) return
    const active = this.tabs.find((t) => t.id === this.activeId)
    if (active?.view) active.view.setBounds(bounds)
  }

  reconcileAfterWindowRestore(): void {
    if (this.shellWindow.isDestroyed() || this.shellWindow.isMinimized()) return
    this.layout()
  }

  openFilePaths(): string[] {
    return this.tabs.flatMap((t) => (t.filePath ? [t.filePath] : []))
  }

  list(): TabSummary[] {
    return this.tabs.map((t) => ({
      id: t.id,
      kind: t.kind,
      title: t.title,
      closable: t.id !== HOME_ID,
      active: t.id === this.activeId,
      ...(t.filePath ? { filePath: t.filePath } : {}),
      ...(t.dormant ? { dormant: true } : {}),
      ...(t.kind === 'latex' && t.view && latexIsDirty(t.view.webContents.id) ? { dirty: true } : {}),
      ...(t.pinned ? { pinned: true } : {}),
      ...(t.failure && t.view ? { failure: t.failure } : {}),
    }))
  }

  async openDocuments(): Promise<OpenDocumentTab[]> {
    const tabs = this.tabs.filter((tab) => tab.kind !== 'home' && (tab.view || tab.dormant))
    return Promise.all(
      tabs.map(async (tab) => ({
        id: tab.id,
        kind: tab.kind as DocumentTabKind,
        title: tab.title,
        ...(tab.filePath ? { filePath: tab.filePath } : {}),
        active: tab.id === this.activeId,
        dirty: await this.tabIsDirty(tab),
      })),
    )
  }

  private async tabIsDirty(tab: TabRecord): Promise<boolean> {
    const wc = tab.view?.webContents
    // A crashed or never-loaded renderer holds no edits and cannot answer a dirty query.
    if (!wc || wc.isDestroyed() || tab.failure) return false
    switch (tab.kind) {
      case 'sheets':
        return sheetsPendingEditCount(wc.id) > 0
      case 'pdf':
        return pdfIsDirty(wc.id)
      case 'markdown':
        return markdownIsDirty(wc.id)
      case 'latex':
        return latexIsDirty(wc.id)
      case 'slides':
        return slidesIsDirty(wc.id)
      case 'docs':
        return docsQueryDirty(wc)
      default:
        return false
    }
  }

  openHomeTab(): void {
    this.activateTab(HOME_ID)
  }

  openDocsTab(
    openPath?: string,
    options?: { newBlank?: boolean; aiContent?: AiDocContent; sourcePreview?: boolean },
  ): string {
    const view = options?.sourcePreview ? createDocsView(openPath, true) : createDocsView(openPath)
    const id = `t${this.nextId++}`
    if (options?.newBlank) markDocsNewBlank(view.webContents.id)
    if (options?.aiContent) queueDocsAiContent(view.webContents.id, options.aiContent)
    this.shellWindow.contentView.addChildView(view)
    view.setVisible(false)
    this.trackView(view)
    this.tabs.push({
      id,
      lastActiveAt: Date.now(),
      kind: 'docs',
      view,
      title: openPath ? basename(openPath) : this.untitled('docs', 'Neuprose Docs'),
      filePath: openPath,
      sourcePreview: options?.sourcePreview,
    })
    this.activateTab(id)
    return id
  }

  openSheetsTab(openPath?: string, options?: { newBlank?: boolean }): string {
    if (options?.newBlank) setSheetsNewBlank()
    const spare = this.takeSpareSheetsView()
    const view =
      spare ?? createSheetsView({ includeAiHandlers: false, openingWorkbook: Boolean(openPath) })

    if (openPath) {
      queueWorkbookForView(view.webContents, openPath)
      if (spare) nudgeQueuedWorkbook(view.webContents)
    }
    const id = `t${this.nextId++}`
    if (!spare) {
      this.shellWindow.contentView.addChildView(view)
      view.setVisible(false)
    }
    this.trackView(view)
    this.tabs.push({
      id,
      lastActiveAt: Date.now(),
      kind: 'sheets',
      view,
      title: openPath ? basename(openPath) : this.untitled('sheets', 'AI Sheets'),
      filePath: openPath,
    })
    this.activateTab(id)
    return id
  }

  openSlidesTab(openPath?: string): string {
    const view = createSlidesView(openPath)
    const id = `t${this.nextId++}`
    this.shellWindow.contentView.addChildView(view)
    view.setVisible(false)
    this.trackView(view)
    this.tabs.push({
      id,
      lastActiveAt: Date.now(),
      kind: 'slides',
      view,
      title: openPath ? basename(openPath) : this.untitled('slides', 'AI Slides'),
      filePath: openPath,
    })
    this.activateTab(id)
    return id
  }

  openPdfTab(openPath: string): string {
    const view = createPdfView(openPath)
    const id = `t${this.nextId++}`
    this.shellWindow.contentView.addChildView(view)
    view.setVisible(false)
    this.trackView(view)
    this.tabs.push({
      id,
      kind: 'pdf',
      view,
      title: basename(openPath),
      filePath: openPath,
      lastActiveAt: Date.now(),
    })
    this.activateTab(id)
    return id
  }

  reloadTab(id: string): void {
    const tab = this.tabs.find((t) => t.id === id)
    const wc = tab?.view?.webContents
    if (!wc || wc.isDestroyed()) return
    if (tab.kind === 'pdf') {
      refreshCleanView(() => pdfIsDirty(wc.id), () => clearPdfDirty(wc.id), () => wc.reload())
      return
    }
    wc.reload()
  }

  /** An unhealthy renderer cannot reliably attest that its in-memory buffer is clean. */
  async requestFailedReload(id: string, confirm: (title: string) => Promise<boolean>): Promise<boolean> {
    const tab = this.tabs.find(t => t.id === id)
    const failed = tab?.failure, original = tab?.view
    if (!tab || !failed || !original) return false
    return confirmTabRecovery(
      () => confirm(tab.title),
      () => this.tabs.includes(tab) && tab.view === original && tab.failure === failed,
      () => this.reloadFailedTab(id),
    )
  }

  /** Reload a tab whose renderer crashed, failed to load, or stalled (the shell's recovery panel). */
  reloadFailedTab(id: string): boolean {
    const tab = this.tabs.find((t) => t.id === id)
    if (!tab?.failure || !tab.view) return false
    // A file-backed editor may already have consumed its one-shot "open this path" request, so a
    // plain reload could come back as a blank document under the file's tab title. Rebuild it.
    const fresh = tab.filePath ? createViewFor(tab.kind, tab.filePath, tab.sourcePreview) : null
    if (fresh) {
      const broken = tab.view
      this.shellWindow.contentView.addChildView(fresh)
      fresh.setVisible(false)
      this.trackView(fresh)
      tab.view = fresh
      tab.failure = undefined
      broken.setVisible(false)
      this.shellWindow.contentView.removeChildView(broken)
      destroyView(tab.kind, broken)
      if (this.activeId === id) this.activateTab(id)
      else this.onChanged()
      return true
    }
    if (tab.view.webContents.isDestroyed()) return false
    tab.view.webContents.reload()
    return true
  }

  openMarkdownTab(openPath?: string): string {
    const view = createMarkdownView(openPath)
    const id = `t${this.nextId++}`
    this.shellWindow.contentView.addChildView(view)
    view.setVisible(false)
    this.trackView(view)
    this.tabs.push({
      id,
      lastActiveAt: Date.now(),
      kind: 'markdown',
      view,
      title: openPath ? basename(openPath) : this.untitled('markdown', 'AI Markdown'),
      filePath: openPath,
    })
    this.activateTab(id)
    return id
  }

  openLatexTab(openPath?: string, preferredDirectory?: string): string {
    const view = createLatexView(openPath, preferredDirectory)
    const id = `t${this.nextId++}`
    this.shellWindow.contentView.addChildView(view)
    view.setVisible(false)
    this.trackView(view)
    this.tabs.push({
      id,
      lastActiveAt: Date.now(),
      kind: 'latex',
      view,
      title: openPath ? basename(openPath) : this.untitled('latex', 'LaTeX'),
      filePath: openPath,
    })
    this.activateTab(id)
    return id
  }

  activateTab(id: string): void {
    const target = this.tabs.find((t) => t.id === id)
    if (!target) return
    if (target.dormant) this.reviveTab(target)
    const now = Date.now()
    const previous = this.tabs.find((t) => t.id === this.activeId)
    if (previous) previous.lastActiveAt = now
    target.lastActiveAt = now
    for (const t of this.tabs) t.view?.setVisible(t.id === id && !t.failure)
    const bounds = this.contentBounds()

    if (target.view && isSettledRect(bounds)) target.view.setBounds(bounds)
    this.activeId = id
    if (target.kind === 'sheets') this.scheduleSpareSheetsView(3000)
    else this.discardSpareSheetsView()
    this.refreshActiveTargets()
    this.focusActiveView()
    this.onChanged()
  }

  focusActiveView(): void {
    if (this.shellWindow.isDestroyed() || !this.shellWindow.isFocused()) return
    const target = this.tabs.find((t) => t.id === this.activeId)
    if (!target) return
    if (target.view) target.view.webContents.focus()
    else this.shellWindow.webContents.focus()
  }

  refreshActiveTargets(): void {
    const target = this.tabs.find((t) => t.id === this.activeId)
    if (!target) return
    setActiveDocsResolver(target.kind === 'docs' ? () => target.view!.webContents : () => null)
    if (target.kind === 'sheets' && target.view) setActiveSheetsWebContents(target.view.webContents)
    if (target.kind === 'slides' && target.view) setActiveSlidesWebContents(target.view.webContents)
    this.applyMenuFor(target.kind)
  }

  reorderTab(id: string, toIndex: number): void {
    if (id === HOME_ID) return
    const fromIndex = this.tabs.findIndex((t) => t.id === id)
    if (fromIndex < 0) return
    const clamped = Math.min(Math.max(Math.trunc(toIndex), 1), this.tabs.length - 1)
    if (clamped === fromIndex) return
    const [moved] = this.tabs.splice(fromIndex, 1)
    this.tabs.splice(clamped, 0, moved)
    this.onChanged()
  }

  describeWebContents(
    webContentsId: number,
  ): { kind: TabKind; title: string; filePath?: string } | null {
    const tab = this.tabs.find((t) => t.view?.webContents.id === webContentsId)
    if (!tab) return null
    return { kind: tab.kind, title: tab.title, ...(tab.filePath ? { filePath: tab.filePath } : {}) }
  }

  tabIdForWebContents(webContentsId: number): string | undefined {
    return this.tabs.find((t) => t.view?.webContents.id === webContentsId)?.id
  }

  notifyLatexDirtyFor(webContentsId: number): void {
    if (this.tabs.some((t) => t.kind === 'latex' && t.view?.webContents.id === webContentsId))
      this.onChanged()
  }

  setTabFileFor(webContentsId: number, filePath: string): void {
    const tab = this.tabs.find((t) => t.view?.webContents.id === webContentsId)
    if (!tab) return
    if (canonicalPath(tab.filePath) !== canonicalPath(filePath)) tab.sourcePreview = undefined
    tab.filePath = filePath
    tab.title = basename(filePath)
    this.onChanged()
  }

  setTabWorkspaceFor(webContentsId: number, title: string): void {
    const tab = this.tabs.find((t) => t.view?.webContents.id === webContentsId)
    if (!tab || tab.kind !== 'latex') return
    tab.filePath = undefined
    tab.title = title
    this.onChanged()
  }

  setTabTitleFor(webContentsId: number, title: string): void {
    const tab = this.tabs.find((t) => t.view?.webContents.id === webContentsId)
    if (!tab || tab.filePath || tab.title === title) return
    tab.title = title
    this.onChanged()
  }

  renameTabFile(
    oldPath: string,
    newPath: string,
  ): Array<{ kind: TabKind; webContents: WebContents }> {
    const affected: Array<{ kind: TabKind; webContents: WebContents }> = []
    const wanted = canonicalPath(oldPath)
    let renamed = 0
    for (const tab of this.tabs) {
      if (!tab.filePath || canonicalPath(tab.filePath) !== wanted) continue
      tab.filePath = newPath
      tab.title = basename(newPath)
      renamed++
      if (tab.view) affected.push({ kind: tab.kind, webContents: tab.view.webContents })
    }
    if (renamed > 0) this.onChanged()
    return affected
  }

  dirtySheetsTabs(): Array<{ id: string; webContents: WebContents }> {
    return this.tabs
      .filter(
        (t) => t.kind === 'sheets' && t.view && sheetsPendingEditCount(t.view.webContents.id) > 0,
      )
      .map((t) => ({ id: t.id, webContents: t.view!.webContents }))
  }

  dirtyPdfTabs(): Array<{ id: string; webContents: WebContents }> {
    return this.tabs
      .filter((t) => t.kind === 'pdf' && t.view && pdfIsDirty(t.view.webContents.id))
      .map((t) => ({ id: t.id, webContents: t.view!.webContents }))
  }

  dirtyMarkdownTabs(): Array<{ id: string; webContents: WebContents }> {
    return this.tabs
      .filter((t) => t.kind === 'markdown' && t.view && markdownIsDirty(t.view.webContents.id))
      .map((t) => ({ id: t.id, webContents: t.view!.webContents }))
  }

  latexTabs(): Array<{ id: string; webContents: WebContents }> {
    return this.tabs
      .filter((t) => t.kind === 'latex' && t.view)
      .map((t) => ({ id: t.id, webContents: t.view!.webContents }))
  }

  dirtySlidesTabs(): Array<{ id: string; webContents: WebContents }> {
    return this.tabs
      .filter((t) => t.kind === 'slides' && t.view && slidesIsDirty(t.view.webContents.id))
      .map((t) => ({ id: t.id, webContents: t.view!.webContents }))
  }

  docsTabs(): Array<{ id: string; webContents: WebContents }> {
    return this.tabs
      .filter((t) => t.kind === 'docs' && t.view)
      .map((t) => ({ id: t.id, webContents: t.view!.webContents }))
  }

  slidesTabs(): Array<{ id: string; webContents: WebContents }> {
    return this.tabs
      .filter((t) => t.kind === 'slides' && t.view)
      .map((t) => ({ id: t.id, webContents: t.view!.webContents }))
  }

  sheetsTabs(): Array<{ id: string; webContents: WebContents }> {
    return this.tabs
      .filter((t) => t.kind === 'sheets' && t.view)
      .map((t) => ({ id: t.id, webContents: t.view!.webContents }))
  }

  closeActiveTab(): void {
    void this.closeTab(this.activeId)
  }

  async closeTab(id: string): Promise<void> {
    if (id === HOME_ID) return
    const tab = this.tabs.find((t) => t.id === id)
    if (!tab || this.closingIds.has(id)) return
    if (tab.failure) {
      // Nothing to save, and a dead renderer would only stall the unsaved-changes query.
      this.removeTab(id)
      return
    }
    let closeGuard =
      tab.view &&
      (tab.kind === 'sheets' && sheetsPendingEditCount(tab.view.webContents.id) > 0
        ? requestSheetsClose
        : tab.kind === 'pdf' && pdfIsDirty(tab.view.webContents.id)
          ? requestPdfClose
          : tab.kind === 'markdown' && markdownIsDirty(tab.view.webContents.id)
            ? requestMarkdownClose
            : tab.kind === 'latex'
              ? requestLatexClose
              : tab.kind === 'slides' && slidesIsDirty(tab.view.webContents.id)
              ? requestSlidesClose
              : null)

    if (!closeGuard && tab.kind === 'docs' && tab.view) {
      this.closingIds.add(id)
      try {
        if (await docsQueryDirty(tab.view.webContents)) closeGuard = requestDocsClose
      } finally {
        this.closingIds.delete(id)
      }
    }
    if (closeGuard && tab.view) {

      if (this.activeId !== id) this.activateTab(id)
      this.closingIds.add(id)
      try {
        if (!(await closeGuard(tab.view.webContents, this.shellWindow))) return
      } finally {
        this.closingIds.delete(id)
      }
    }
    this.removeTab(id)
  }

  closeTabWithoutPrompt(id: string): boolean {
    if (id === HOME_ID) return false
    const tab = this.tabs.find((t) => t.id === id)
    if (!tab || this.closingIds.has(id)) return false
    this.removeTab(id)
    return true
  }

  private removeTab(id: string): void {
    const idx = this.tabs.findIndex((t) => t.id === id)
    if (idx < 0) return
    if (this.htmlFullScreenId === id) this.htmlFullScreenId = null
    const [removed] = this.tabs.splice(idx, 1)
    if (removed.filePath)
      this.closedListener?.({ kind: removed.kind, filePath: removed.filePath })
    if (this.activeId === id) {
      const fallback = this.tabs[idx - 1] ?? this.tabs[0]
      this.activateTab(fallback.id)
    } else {
      this.onChanged()
    }
    if (removed.view) {
      removed.view.setVisible(false)
      this.shellWindow.contentView.removeChildView(removed.view)
      destroyView(removed.kind, removed.view)
    }
  }

  private isLive(tab: TabRecord): boolean {
    return !!tab.view
  }

  setPinned(id: string, pinned: boolean): void {
    const tab = this.tabs.find((t) => t.id === id)
    if (!tab || tab.kind === 'home') return
    tab.pinned = pinned
    this.onChanged()
  }

  async sleepTab(id: string): Promise<boolean> {
    const tab = this.tabs.find((t) => t.id === id)
    if (!tab?.view || !this.canSleep(tab)) return false
    if (await this.tabIsDirty(tab)) return false

    if (!tab.view || !this.canSleep(tab)) return false
    const view = tab.view
    tab.view = null
    tab.dormant = true
    view.setVisible(false)
    this.shellWindow.contentView.removeChildView(view)
    destroyView(tab.kind, view)
    this.onChanged()
    return true
  }

  private canSleep(tab: TabRecord): boolean {
    return (
      tab.id !== this.activeId &&
      !tab.pinned &&
      !!tab.filePath &&
      tab.kind !== 'home' &&
      tab.kind !== 'latex' &&
      !this.closingIds.has(tab.id) &&
      this.htmlFullScreenId !== tab.id
    )
  }

  private reviveTab(tab: TabRecord): void {
    const view = createViewFor(tab.kind, tab.filePath, tab.sourcePreview)
    if (!view) return
    this.shellWindow.contentView.addChildView(view)
    view.setVisible(false)
    this.trackView(view)
    tab.view = view
    tab.dormant = false
    tab.lastActiveAt = Date.now()
  }

  private ensureLive(tab: TabRecord | undefined): TabRecord | undefined {
    if (tab?.dormant) {
      this.reviveTab(tab)
      this.onChanged()
    }
    return tab
  }

  async sleepIdleTabs(
    policy: SleepPolicy,
    now = Date.now(),
    overBudget = false,
  ): Promise<string[]> {
    const live = this.tabs.filter((t) => this.isLive(t))
    const candidates: { id: string; lastActiveAt: number }[] = []

    for (const t of live) {
      if (this.canSleep(t) && !(await this.tabIsDirty(t)))
        candidates.push({ id: t.id, lastActiveAt: t.lastActiveAt })
    }
    const slept: string[] = []
    for (const id of pickTabsToSleep(candidates, live.length, policy, now, overBudget)) {
      if (await this.sleepTab(id)) slept.push(id)
    }
    return slept
  }

  startSleepSweeper(enabled: () => boolean): () => void {
    const policy: SleepPolicy = {
      maxLiveTabs:
        envNumber('NEUPROSE_TAB_SLEEP_MAX_LIVE') ??
        defaultMaxLiveTabs(process.getSystemMemoryInfo().total * 1024),
      idleMs: envNumber('NEUPROSE_TAB_SLEEP_IDLE_MS') ?? DEFAULT_IDLE_MS,
    }
    let running = false
    const timer = setInterval(
      () => {
        if (!enabled() || running || this.shellWindow.isDestroyed()) return
        running = true
        void this.sleepIdleTabs(policy, Date.now(), appOverMemoryBudget()).finally(() => {
          running = false
        })
      },
      envNumber('NEUPROSE_TAB_SLEEP_SWEEP_MS') ?? SLEEP_SWEEP_INTERVAL_MS,
    )
    timer.unref?.()
    return () => clearInterval(timer)
  }

  setClosedListener(listener: ((tab: { kind: TabKind; filePath: string }) => void) | null): void {
    this.closedListener = listener
  }

  detachTab(id: string): DetachedTab | null {
    if (id === HOME_ID) return null
    const idx = this.tabs.findIndex((t) => t.id === id)
    const tab = idx >= 0 ? this.tabs[idx] : undefined
    if (!tab?.view || this.closingIds.has(id)) return null
    this.tabs.splice(idx, 1)
    if (this.htmlFullScreenId === id) this.htmlFullScreenId = null
    const view = tab.view
    view.setVisible(false)
    this.shellWindow.contentView.removeChildView(view)
    if (this.activeId === id) {
      const fallback = this.tabs[idx - 1] ?? this.tabs[0]
      this.activateTab(fallback.id)
    } else {
      this.onChanged()
    }
    return { view, kind: tab.kind, title: tab.title, filePath: tab.filePath, sourcePreview: tab.sourcePreview }
  }

  canDetachTab(id: string): boolean {
    const tab = this.tabs.find((t) => t.id === id)
    return !!tab?.view && !this.closingIds.has(id)
  }

  attachTab(record: DetachedTab, index?: number): string {
    const id = `t${this.nextId++}`
    const { view } = record
    this.shellWindow.contentView.addChildView(view)
    view.setVisible(false)
    this.trackView(view)
    const slot =
      index === undefined || !Number.isFinite(index)
        ? this.tabs.length
        : Math.min(Math.max(Math.trunc(index), 1), this.tabs.length)
    this.tabs.splice(slot, 0, {
      id,
      kind: record.kind,
      view,
      title: record.title,
      filePath: record.filePath,
      sourcePreview: record.sourcePreview,
      lastActiveAt: Date.now(),
    })
    this.activateTab(id)
    return id
  }

  findTabByPath(
    path?: string,
  ): { id: string; kind: TabKind; webContents: WebContents } | undefined {
    const wanted = canonicalPath(path)
    const tab = this.ensureLive(
      this.tabs.find(
        (t) =>
          (t.view || t.dormant) && t.filePath && canonicalPath(t.filePath) === wanted,
      ),
    )
    return tab?.view ? { id: tab.id, kind: tab.kind, webContents: tab.view.webContents } : undefined
  }

  webContentsForTab(id: string): WebContents | undefined {
    return this.ensureLive(this.tabs.find((t) => t.id === id))?.view?.webContents
  }

  private findTabOfKindByPath(kind: TabKind, path?: string): string | undefined {
    const wanted = canonicalPath(path)
    return this.tabs.find(
      (t) =>
        t.kind === kind &&
        (t.view || t.dormant) &&
        t.filePath &&
        canonicalPath(t.filePath) === wanted,
    )?.id
  }

  findDocsTabByPath(path?: string): string | undefined {
    return this.findTabOfKindByPath('docs', path)
  }

  findSheetsTab(): string | undefined {
    return this.tabs.find((t) => t.kind === 'sheets')?.id
  }

  findSheetsTabByPath(path?: string): string | undefined {
    return this.findTabOfKindByPath('sheets', path)
  }

  findSlidesTabByPath(path?: string): string | undefined {
    return this.findTabOfKindByPath('slides', path)
  }

  findPdfTabByPath(path?: string): string | undefined {
    return this.findTabOfKindByPath('pdf', path)
  }

  findMarkdownTabByPath(path?: string): string | undefined {
    return this.findTabOfKindByPath('markdown', path)
  }

  findLatexTabByPath(path?: string): string | undefined {
    return this.findTabOfKindByPath('latex', path)
  }

  activeLatexTab(): { id: string; webContents: WebContents; filePath?: string } | undefined {
    const tab = this.tabs.find((t) => t.id === this.activeId)
    return tab?.kind === 'latex' && tab.view
      ? { id: tab.id, webContents: tab.view.webContents, filePath: tab.filePath }
      : undefined
  }

  activeMarkdownTab(): { id: string; webContents: WebContents; filePath?: string } | undefined {
    const tab = this.tabs.find((t) => t.id === this.activeId)
    return tab?.kind === 'markdown' && tab.view
      ? { id: tab.id, webContents: tab.view.webContents, filePath: tab.filePath }
      : undefined
  }

  activePdfTab(): { id: string; webContents: WebContents; filePath?: string } | undefined {
    const tab = this.tabs.find((t) => t.id === this.activeId)
    return tab?.kind === 'pdf' && tab.view
      ? { id: tab.id, webContents: tab.view.webContents, filePath: tab.filePath }
      : undefined
  }
}

function createViewFor(kind: TabKind, filePath: string | undefined, sourcePreview?: boolean): WebContentsView | null {
  if (!filePath) return null
  switch (kind) {
    case 'docs':
      return sourcePreview ? createDocsView(filePath, true) : createDocsView(filePath)
    case 'sheets': {
      const view = createSheetsView({ includeAiHandlers: false, openingWorkbook: true })
      queueWorkbookForView(view.webContents, filePath)
      return view
    }
    case 'slides':
      return createSlidesView(filePath)
    case 'pdf':
      return createPdfView(filePath)
    case 'markdown':
      return createMarkdownView(filePath)
    case 'latex':
      return createLatexView(filePath)
    default:
      return null
  }
}

function destroyView(kind: TabKind, view: WebContentsView): void {
  if (view.webContents.isDestroyed()) return
  if (kind === 'docs') teardownDocsRenderer(view.webContents)
  view.webContents.close()
}

function envNumber(name: string): number | undefined {
  const value = Number(process.env[name])
  return Number.isFinite(value) && value > 0 ? value : undefined
}

function appOverMemoryBudget(): boolean {
  try {
    const usedKB = app.getAppMetrics().reduce((sum, m) => sum + m.memory.workingSetSize, 0)
    return usedKB > process.getSystemMemoryInfo().total * MEMORY_BUDGET_SHARE
  } catch {
    return false
  }
}

export function canonicalPath(path: string | undefined): string | undefined {
  if (path === undefined) return undefined
  let normalized = resolve(path)
  try { normalized = realpathSync.native(normalized) } catch { /* 改名后旧路径可能已不存在。 */ }
  return process.platform === 'win32' ? normalized.toLowerCase() : normalized
}
