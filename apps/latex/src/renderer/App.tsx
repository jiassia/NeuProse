import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState, type CSSProperties } from 'react'
import { PanelLeftOpen, GripVertical, ArrowLeftRight } from 'lucide-react'
import { htmlDir, htmlLang, type Lang } from '@neuprose/i18n'
import { EditorSelection, Transaction, type EditorState, type Text } from '@codemirror/state'
import { isolateHistory, redoDepth, undoDepth } from '@codemirror/commands'
import { aiPanelInitiallyOpen, rememberAiPanelOpen, V2Icon, type FindFocusRequest } from '@neuprose/ui'
import type { LatexCompileResult, LatexCompilerStatus, LatexDiagnostic, LatexFileContent, LatexReadOnlyReason, LatexWorkspace } from '../shared/ipc'
import { createLatexFindTarget, detectActiveLatexFormats, parseBibTex, type LatexCompletionData, type LatexFormatAction } from './language'
import { SourceContextMenu, type SourceMenuAnchor } from './components/SourceContextMenu'
import { environmentRepair } from './language/environment-repair'
import { syncSelectionLines } from './language/sync-selection'
import { FloatingFormatBar } from './components/FloatingFormatBar'
import { formatFailureLabel, formatLabel } from './format-strings'
import { createSourceState, scaffoldInteractionActive, scaffoldTransaction, sameSourceBuffer, SourceEditor, type SourceEditEvent, type SourceEditorHandle } from './SourceEditor'
import { language } from './strings'
import { workbenchStrings, type LxStrings } from './workbench-strings'
import { LatexAgentDock, latexSelectionLabel, type LatexAgentDraft, type LatexAgentSelection } from './LatexAgentDock'
import { capturePdfPages, pdfMetadata } from './ai/page-render'
import { AgentWorkspaceAuthorityError, type AgentCompileState, type AgentVisualCaptureRequest } from '@neuprose/electron-utils/agent-workspace-wire'
import { createLatexLiveAuthority } from './ai/workspace-authority'
import { registerAgentWorkspaceAuthority } from '@neuprose/electron-utils/agent-workspace-live'
import type { AgentWorkspaceApi } from '@neuprose/electron-utils/agent-workspace-wire'
import { LatexPreview, type LatexPreviewSyncPosition } from './LatexPreview'
import { BottomDrawer } from './components/BottomDrawer'
import { EditorPane } from './components/EditorPane'
import { LatexRibbon, type InsertAction } from './components/LatexRibbon'
import { LeftSidebar, type FileAction, type SidebarPanel } from './components/LeftSidebar'
import { PanelResizer } from './components/PanelResizer'
import { SplitResizer } from './SplitResizer'
import { BibEntryModal, FigureWizardModal, FileActionModal, SymbolPickerPopover, TableWizardModal, TemplateGalleryModal } from './components/dialogs'
import { useLatexWorkspace, isDirty, type Doc } from './state/useLatexWorkspace'
import { AutoCompileQueue, unfinishedLatex, type RunningCompile } from './state/auto-compile'
import { useLatexBuild, type DiagnosticSource } from './state/useLatexBuild'
import { useLatexIndex, indexDocRevision } from './state/useLatexIndex'
import { buildLatexAiSnapshot } from './language/ai-completion-context'
import type { LatexAiAdapter, LatexAiStatus } from './language/ai-completion'
import type { LatexSourceFile } from './language/project-index'
import { RenameDialog } from './rename/RenameDialog'
import { prepareRenameSnapshot, type RenameFile, type RenameOccurrence, type RenameSnapshot } from './rename/rename'

type FileDialog = { action: FileAction; path?: string; fileId?: string; text?: string; makeRoot?: boolean }
type SourceJump = {
  fileId: string
  from: number
  to?: number
  doc: Text
  request: number
  flash?: boolean
  isCurrent?: () => boolean
}
type SyncSourceJump = {
  flash?: boolean
  offset: (doc: Doc) => Promise<number | { from: number; to: number } | null>
  isCurrent: () => boolean
}
type Modal =
  | { kind: 'close'; fileId: string }
  | { kind: 'switch' }
  | { kind: 'import' }
  | { kind: 'reload' | 'overwrite'; fileId: string }
  | null

const SCAFFOLD_DELAY_MS = 750
type ScaffoldInput = { fileId: string; doc: Doc; text: Text; generation: number; project: number; open: number; initiallyEmpty: boolean; at: number }
const COMPACT_WORKSPACE_WIDTH = 1100
type Notice = { key: keyof LxStrings; detail?: string } | null

function readSize(key: string, initial: number, min: number, max: number) {
  const local = localStorage.getItem(key)
  const value = local === null ? initial : Number(local)
  return Number.isFinite(value) ? Math.round(Math.max(min, Math.min(max, value))) : initial
}

const syncRevisions = new WeakMap<Text, Promise<string>>()

async function hashSource(text: string): Promise<string> {
  const bytes = new TextEncoder().encode(text)
  const digest = new Uint8Array(await crypto.subtle.digest('SHA-256', bytes))
  return [...digest].map((byte) => byte.toString(16).padStart(2, '0')).join('')
}

function syncSourceRevision(doc: Text | string): Promise<string> {
  if (typeof doc === 'string') return hashSource(doc)
  const cached = syncRevisions.get(doc)
  if (cached) return cached
  const revision = hashSource(doc.toString()).catch(error => {
    syncRevisions.delete(doc)
    throw error
  })
  syncRevisions.set(doc, revision)
  return revision
}

function sourceOffset(doc: Text, lineNumber: number, column: number): number {
  const line = doc.line(Math.max(1, Math.min(lineNumber, doc.lines)))
  return Math.max(line.from, Math.min(line.to, line.from + column - 1))
}

function errorText(error: unknown): string {
  return error instanceof Error ? error.message : String(error)
}
export default function App({ initialLanguage }: { initialLanguage: Lang }) {
  const [lang, setLang] = useState(initialLanguage)
  const s = workbenchStrings(lang)
  const { workspace, workspaceRef, tabs, tabsRef, activeId, activeRef, docsRef, entries, projectSerial,
    contentSerial, openSerial, saveSerial, savingRef, redraw, setWorkspaceNow, setTabsNow, setActiveNow, publish } = useLatexWorkspace()
  const { index, indexRef, indexRevisions, indexPaths, indexPartial, indexInputPartial, scheduleIndex, cacheDoc, scanProject, resetIndex, invalidateIndex } = useLatexIndex({ workspaceRef, docsRef, projectSerial, entries })
  const { compilerStatus, setCompilerStatus, compilerStatusRef, compilerWaiters, compilerSetup, setCompilerSetup, compilerSetupRef,
    autoCompile, setAutoCompile, compiling, setCompiling, compileSnapshotRef, compileResult, setCompileResult,
    previewDocument, setPreviewDocument, previewDocumentRef, displayedBuildId, displayedBuild, setDisplayedBuild,
    pdfSyncTarget, setPdfSyncTarget, syncRequest, previewOutdated, setPreviewOutdated, lastCompileKey,
    compileRef, clearBuild } = useLatexBuild()
  const [fileDialog, setFileDialog] = useState<FileDialog | null>(null)
  const [insertDialog, setInsertDialog] = useState<InsertAction | null>(null)
  const [findRequest, setFindRequest] = useState<FindFocusRequest | null>(null)
  const findNonce = useRef(0)
  const [drawerOpen, setDrawerOpen] = useState(false)
  const [drawerTab, setDrawerTab] = useState<'problems' | 'log'>('problems')
  const [sidebarSize, setSidebarSize] = useState(() => readSize('latex.sidebarWidth', 236, 170, 390))
  const [drawerSize, setDrawerSize] = useState(() => readSize('latex.drawerHeight', 188, 84, 420))
  const [splitSize, setSplitSize] = useState(() => readSize('latex.sourceRatio', 50, 15, 85))
  const [pdfFirst, setPdfFirst] = useState(() => localStorage.getItem('latex.paneOrder') === 'pdf-first')
  const [swapping, setSwapping] = useState(false)
  const [dropTarget, setDropTarget] = useState<'source' | 'pdf' | null>(null)
  const paneDrag = useRef<{ id: number; x: number; y: number } | null>(null)
  useEffect(() => { localStorage.setItem('latex.paneOrder', pdfFirst ? 'pdf-first' : 'source-first') }, [pdfFirst])
  const [lineWrapping, setLineWrapping] = useState(() => localStorage.getItem('latex.wrap') !== '0')
  const [mathHover, setMathHover] = useState(() => localStorage.getItem('latex.mathHover') !== '0')
  const [fontSize, setFontSize] = useState(() => readSize('latex.fontSize', 14, 12, 20))
  const [composing, setComposing] = useState(false)
  const composingRef = useRef(false)
  const projectOperation = useRef(false)
  const [agentDraft, setAgentDraft] = useState<LatexAgentDraft | null>(null)
  const [quote, setQuote] = useState<(LatexAgentSelection & { version: string }) | null>(null)
  const [sourceMenu, setSourceMenu] = useState<SourceMenuAnchor | null>(null)
  const [renameRequest, setRenameRequest] = useState<{ fileId: string; offset: number; doc: Text } | null>(null)
  const renameRequestRef = useRef(renameRequest); renameRequestRef.current = renameRequest
  const renameSession = useRef<{ snapshot: RenameSnapshot; project: LatexWorkspace; projectSerial: number; contentSerial: number; saveSerial: number; rootId: string; applying: boolean } | null>(null)
  const autoSyncTimer = useRef<ReturnType<typeof setTimeout> | undefined>(undefined)
  const runningBuild = useRef<RunningCompile | null>(null)
  const autoQueue = useRef(new AutoCompileQueue())
  const autoEnabled = useRef(autoCompile); autoEnabled.current = autoCompile
  const scaffolding = useRef(false)
  const agentDraftNonce = useRef(0)
  const insertBinding = useRef<{ project: number; fileId: string | null } | null>(null)
  const [workspaceHeight, setWorkspaceHeight] = useState(() => window.innerHeight)
  const surfaceRef = useRef<HTMLDivElement>(null)
  const documentRef = useRef<HTMLDivElement>(null)
  const [windowWidth, setWindowWidth] = useState(() => window.innerWidth)
  const [modal, setModal] = useState<Modal>(null)
  const modalRef = useRef<Modal>(null)
  modalRef.current = modal
  const [notice, setNotice] = useState<Notice>(null)
  const [formatNotice, setFormatNotice] = useState<{ text: string } | null>(null)
  useEffect(() => {
    if (!formatNotice) return
    const timer = window.setTimeout(() => setFormatNotice(null), 4000)
    return () => window.clearTimeout(timer)
  }, [formatNotice])
  const [loading, setLoading] = useState(true)
  const [opening, setOpening] = useState(false)
  const [busy, setBusy] = useState(false)
  const [showCompilerPrompt, setShowCompilerPrompt] = useState(false)
  const promptedForCompiler = useRef(false)
  const compilerSetupButton = useRef<HTMLButtonElement>(null)
  const [chosenRoot, setChosenRoot] = useState('')
  const [documentView, setDocumentView] = useState<'split' | 'source' | 'pdf'>('split')
  const [sidebarPanel, setSidebarPanel] = useState<SidebarPanel | null>('files')
  const lastSidebarPanel = useRef<SidebarPanel>('files')
  useEffect(() => { if (sidebarPanel) lastSidebarPanel.current = sidebarPanel }, [sidebarPanel])
  const [resizingPanel, setResizingPanel] = useState(false)
  const [compactWorkspace, setCompactWorkspace] = useState(
    () => window.innerWidth <= COMPACT_WORKSPACE_WIDTH,
  )
  const [documentWidth, setDocumentWidth] = useState(() => window.innerWidth)
  const [agentOpen, setAgentOpen] = useState(() => aiPanelInitiallyOpen('latex.showAi'))
  const refreshSerial = useRef(0)
  const checkingExternal = useRef(false)
  const switching = useRef(false)
  const editorRef = useRef<SourceEditorHandle>(null)
  const [formatBarFocus, setFormatBarFocus] = useState(0)
  const findTarget = useMemo(() => createLatexFindTarget(() => editorRef.current?.getView() ?? null), [activeId])
  const completionData = useRef<LatexCompletionData>({})
  const [completionStatus, setCompletionStatus] = useState<LatexAiStatus>({ enabled: false, ready: false, configKey: '' })
  const completionStatusRef = useRef(completionStatus)
  const [pausedCompletions, setPausedCompletions] = useState<Set<string>>(() => new Set())
  const pausedCompletionsRef = useRef(pausedCompletions)
  pausedCompletionsRef.current = pausedCompletions
  const latestIndex = useRef(index); latestIndex.current = index
  const latestIndexPartial = useRef(indexPartial || indexInputPartial); latestIndexPartial.current = indexPartial || indexInputPartial
  const completionAdapter = useRef<(id: string) => LatexAiAdapter>(() => ({
    status: () => ({ enabled: false, ready: false, configKey: '' }), dependencyKey: () => '',
    snapshot: () => null, request: async () => ({ ok: false, error: 'unavailable' }), cancel: () => {}, paused: () => false,
  }))
  useEffect(() => {
    let serial = 0, disposed = false
    const refresh = () => {
      const request = ++serial
      const unavailable = { enabled: false, ready: false, configKey: '' }
      completionStatusRef.current = unavailable
      setCompletionStatus(unavailable)
      if (typeof window.latexApi.getCompletionStatus !== 'function') return
      void window.latexApi.getCompletionStatus().then(status => {
        if (disposed || request !== serial) return
        completionStatusRef.current = status
        setCompletionStatus(status)
      }).catch(() => {})
    }
    refresh()
    const unsubscribe = window.latexApi.onAiSettingsChanged?.(refresh)
    return () => { disposed = true; serial++; unsubscribe?.() }
  }, [])
  const pendingJump = useRef<SourceJump | null>(null)
  const onEditRef = useRef<(id: string, state: EditorState, changed: boolean, event: SourceEditEvent, initiallyEmpty: boolean) => void>(() => {})
  const scaffoldInput = useRef<ScaffoldInput | null>(null)
  const scaffoldTimer = useRef<ReturnType<typeof setTimeout> | undefined>(undefined)
  const applyScaffoldRef = useRef<(id: string, mode: 'manual' | 'auto' | 'idle') => boolean>(() => false)
  // 记住用户撤销的骨架；即使再输入正文，也不自动重做用户刚撤销的决定。
  const scaffoldHistory = useRef(new WeakMap<Doc, { generation: number; before: Text; suppressed: boolean }>())
  const scheduleScaffold = (input: ScaffoldInput) => {
    clearTimeout(scaffoldTimer.current)
    input.at = Date.now()
    scaffoldInput.current = input
    if (input.initiallyEmpty && !composingRef.current) scaffoldTimer.current = setTimeout(() => {
      if (scaffoldInput.current === input) applyScaffoldRef.current(input.fileId, 'idle')
    }, SCAFFOLD_DELAY_MS)
  }
  useEffect(() => () => { clearTimeout(scaffoldTimer.current); scaffoldInput.current = null }, [])
  const saveAllRef = useRef<() => Promise<boolean>>(async () => false)
  const saveActiveRef = useRef<() => Promise<boolean>>(async () => false)
  const checkExternalRef = useRef<() => Promise<void>>(async () => {})

  useEffect(() => { rememberAiPanelOpen('latex.showAi', agentOpen) }, [agentOpen])
  useEffect(() => {
    const onResize = () => {
      const compact = window.innerWidth <= COMPACT_WORKSPACE_WIDTH
      setWindowWidth(window.innerWidth)
      setCompactWorkspace(compact)
      if (compact && agentOpen) setSidebarPanel(null)
    }
    onResize()
    window.addEventListener('resize', onResize)
    return () => window.removeEventListener('resize', onResize)
  }, [agentOpen])
  useEffect(() => {
    const doc = documentRef.current
    const surface = surfaceRef.current
    if (!doc || !surface) return
    const measure = () => {
      setDocumentWidth(doc.clientWidth)
      setWorkspaceHeight(surface.clientHeight)
    }
    measure()
    const observer = typeof ResizeObserver === 'undefined' ? null : new ResizeObserver(measure)
    observer?.observe(doc)
    observer?.observe(surface)
    window.addEventListener('resize', measure)
    return () => { observer?.disconnect(); window.removeEventListener('resize', measure) }
  }, [])
  useEffect(() => { localStorage.setItem('latex.sidebarWidth', String(sidebarSize)) }, [sidebarSize])
  useEffect(() => { localStorage.setItem('latex.drawerHeight', String(drawerSize)) }, [drawerSize])
  useEffect(() => { localStorage.setItem('latex.sourceRatio', String(splitSize)) }, [splitSize])
  useEffect(() => { localStorage.setItem('latex.wrap', lineWrapping ? '1' : '0') }, [lineWrapping])
  useEffect(() => { localStorage.setItem('latex.mathHover', mathHover ? '1' : '0') }, [mathHover])
  useEffect(() => { localStorage.setItem('latex.fontSize', String(fontSize)) }, [fontSize])
  const showSource = () => setDocumentView((view) => view === 'pdf' ? (compactDocumentRef.current ? 'source' : 'split') : view)
  useEffect(() => {
    const surface = window as unknown as Record<string, unknown>
    surface.__neuproseControl = (request: { cmd: string; target?: { kind: string; line?: number; sourceName?: string; sourceSha256?: string } }) => {
      if (request.cmd !== 'goto' || request.target?.kind !== 'line')
        return { status: 'error', error: { reason: 'unsupported', message: 'Expected a source line.' } }
      const { line, sourceName, sourceSha256 } = request.target
      const workspace = workspaceRef.current
      const file = workspace?.files.find(item => item.id === activeRef.current)
      const buffer = file && docsRef.current.get(file.id)
      if (!buffer?.state || switching.current || projectOperation.current) return { status: 'not_ready' }
      if (sourceSha256 && (workspace?.mode !== 'file' || file?.name !== sourceName || buffer.revision !== sourceSha256 ||
          buffer.dirty || buffer.conflict || buffer.diskError))
        return { status: 'error', error: { reason: 'source_changed', message: 'The opened source has a different revision.' } }
      if (typeof line !== 'number' || !Number.isSafeInteger(line) || line < 1 || line > buffer.state.doc.lines)
        return { status: 'error', error: { reason: 'out_of_range', message: 'Source line is not available.' } }
      const editor = editorRef.current
      const view = editor?.getView()
      if (!editor || !view || !sameSourceBuffer(view.state, buffer.state)) { showSource(); return { status: 'not_ready' } }
      const { from, to } = buffer.state.doc.line(line)
      editor.goTo(from, to)
      return { status: 'ok', result: { line } }
    }
    return () => { delete surface.__neuproseControl }
  })
  const requestFind = (field: 'find' | 'replace') => {
    if (!activeRef.current || !docsRef.current.get(activeRef.current)?.state) return
    showSource()
    setFindRequest({ field, nonce: ++findNonce.current })
  }
  const findRef = useRef(requestFind)
  findRef.current = requestFind
  const makeState = (id: string, text: string, readOnly: boolean) => {
    const initiallyEmpty = text.length === 0
    return createSourceState(text,
      (state, docChanged, event) => onEditRef.current(id, state, docChanged, event, initiallyEmpty), readOnly, {
        onComposition: (active) => {
          if (id !== activeRef.current) return
          autoQueue.current.composition(active)
          composingRef.current = active
          setComposing(active)
          clearTimeout(scaffoldTimer.current)
          const input = scaffoldInput.current
          if (!active && input?.fileId === id) scheduleScaffold(input)
        },
        getCompletionData: () => ({ ...completionData.current, currentPath: workspaceRef.current?.files.find(file => file.id === id)?.relativePath ?? '' }),
        aiCompletion: completionAdapter.current(id),
      })
  }
  onEditRef.current = (id, state, docChanged, event, initiallyEmpty) => {
    const doc = docsRef.current.get(id)
    if (!doc?.state || !sameSourceBuffer(doc.state, state)) return
    doc.state = state
    if (!docChanged) {
      redraw()
      return
    }
    if (scaffoldInput.current?.fileId === id) {
      clearTimeout(scaffoldTimer.current)
      scaffoldInput.current = null
    }
    const previous = scaffoldHistory.current.get(doc)
    if (event === 'undo' && previous?.generation === doc.generation && state.doc.eq(previous.before)) previous.suppressed = true
    const suppressed = previous?.generation === doc.generation && previous.suppressed
    if (event === 'typing' && id === activeRef.current && id === rootIdRef.current && !suppressed) {
      scheduleScaffold({ fileId: id, doc, text: state.doc, generation: doc.generation,
        project: projectSerial.current, open: openSerial.current, initiallyEmpty, at: 0 })
    }
    contentSerial.current++
    if (autoEnabled.current && !scaffolding.current) autoQueue.current.edit(() => {
      const latest = docsRef.current.get(id)?.state
      return !!latest && unfinishedLatex(latest.doc.toString(), state.selection.main.head)
    })
    if (previewDocument) { setPreviewOutdated(true); setPdfSyncTarget(null) }
    doc.dirty = doc.savedDoc !== null && !state.doc.eq(doc.savedDoc)
    publish()
    scheduleIndex()
  }

  const activeDoc = activeId ? docsRef.current.get(activeId) : undefined
  const activeFile = activeId ? (entries.get(activeId) ?? activeDoc?.file) : undefined
  completionData.current = { index, citations: index.bibliography, paths: workspace?.files ?? [] }
  const rootFiles = useMemo(
    () =>
      (workspace?.files ?? []).filter(
        (file) => file.kind === 'text' && /\.(?:tex|ltx)$/i.test(file.relativePath),
      ),
    [workspace],
  )
  const rootCandidates = [
    ...new Set(index.rootCandidates.map((candidate) => candidate.fileId)),
  ].filter((id) => rootFiles.some((file) => file.id === id))
  const rootId = rootFiles.some((file) => file.id === chosenRoot)
    ? chosenRoot
    : rootCandidates.length === 1
      ? rootCandidates[0]!
      : rootFiles.length === 1
        ? rootFiles[0]!.id
        : ''
  const rootIdRef = useRef(rootId)
  rootIdRef.current = rootId
  const completionPauseKey = (id: string) => `${workspaceRef.current?.projectId ?? ''}\u0000${id}`
  const completionDependencyKey = (id: string) => JSON.stringify([
    projectSerial.current, workspaceRef.current?.projectId, rootIdRef.current,
    (workspaceRef.current?.files ?? []).map(file => [file.id, file.relativePath, file.kind]),
    [...docsRef.current].filter(([other]) => other !== id).map(([other, doc]) => [other, doc.generation, indexDocRevision(doc)]),
    [...indexRef.current].filter(([other]) => other !== id && !docsRef.current.has(other)).map(([other, file]) => [other, file.revision, file.relativePath]),
  ])
  completionAdapter.current = (id) => ({
    status: () => {
      const doc = docsRef.current.get(id)
      const path = (workspaceRef.current?.files.find(file => file.id === id) ?? doc?.file)?.relativePath ?? ''
      const usable = activeRef.current === id && !!doc?.state && !doc.readOnlyReason && !doc.conflict && !doc.diskError &&
        !switching.current && !projectOperation.current && /\.(?:tex|ltx|sty|cls)$/i.test(path)
      return usable ? completionStatusRef.current : { enabled: false, ready: false, configKey: '' }
    },
    dependencyKey: () => completionDependencyKey(id),
    snapshot: (state, manual, allowStaleFallback) => {
      const files = new Map<string, LatexSourceFile>(indexRef.current)
      const workspaceFiles = new Map((workspaceRef.current?.files ?? []).map(file => [file.id, file]))
      for (const [fileId, cached] of files) {
        const current = workspaceFiles.get(fileId)
        if (!current) files.delete(fileId)
        else if (current.relativePath !== cached.relativePath) files.set(fileId, { ...cached, relativePath: current.relativePath })
      }
      for (const [fileId, doc] of docsRef.current) {
        const file = workspaceFiles.get(fileId) ?? doc.file
        if (file && doc.state && /\.(?:tex|ltx|sty|cls|bib)$/i.test(file.relativePath)) files.set(fileId, {
          fileId, relativePath: file.relativePath, revision: indexDocRevision(doc), text: doc.state.doc.toString(),
        })
      }
      const pathStale = [...indexPaths.current].some(([fileId, path]) => files.get(fileId)?.relativePath !== path)
      return buildLatexAiSnapshot({ state, fileId: id, rootId: rootIdRef.current, files: [...files.values()],
        index: latestIndex.current, indexRevisions: pathStale ? new Map() : indexRevisions.current,
        partial: latestIndexPartial.current, manual, allowStaleFallback })
    },
    request: request => window.latexApi.requestCompletion(request),
    cancel: requestId => { void window.latexApi.cancelCompletion(requestId).catch(() => {}) },
    subscribeProgress: handler => window.latexApi.onCompletionProgress?.(handler) ?? (() => {}),
    paused: () => pausedCompletionsRef.current.has(completionPauseKey(id)),
  })
  applyScaffoldRef.current = (id, mode) => {
    const doc = docsRef.current.get(id)
    if (!doc?.state || id !== rootIdRef.current || !rootFiles.some(file => file.id === id) || doc.readOnlyReason ||
        doc.conflict || doc.diskError || savingRef.current.has(id) || switching.current || projectOperation.current ||
        composingRef.current || modalRef.current || fileDialog || insertDialog || busy || showCompilerPrompt) return false
    const automatic = mode !== 'manual'
    if (automatic) {
      const input = scaffoldInput.current
      if (!input || input.doc !== doc || input.text !== doc.state.doc || input.generation !== doc.generation ||
          input.project !== projectSerial.current || input.open !== openSerial.current || id !== activeRef.current ||
          Date.now() - input.at < SCAFFOLD_DELAY_MS) return false
      if (mode === 'idle' && (!input.initiallyEmpty || rootFiles.length !== 1)) return false
    }
    const view = editorRef.current?.getView()
    const visible = view && sameSourceBuffer(view.state, doc.state)
    // 选项卡切换还未提交时，不在旧视图上分派事务，也不越过视图修改其缓冲区。
    if ((id === activeRef.current) !== !!visible || (visible && (view.state.doc !== doc.state.doc || scaffoldInteractionActive(view)))) return false
    const state = visible ? view.state : doc.state
    const tr = scaffoldTransaction(state, automatic ? 'idle' : 'compile', automatic ? state.selection.main.head : undefined)
    if (!tr) return false
    scaffolding.current = true
    try {
      if (visible) view.dispatch(tr)
      else onEditRef.current(id, tr.state, true, 'other', false)
    } finally { scaffolding.current = false }
    scaffoldHistory.current.set(doc, { generation: doc.generation, before: state.doc, suppressed: false })
    setFormatNotice({ text: s.scaffoldAdded })
    return true
  }
  const rootDoc = docsRef.current.get(rootId)
  const rootHasContent = rootDoc?.state
    ? rootDoc.state.doc.length > 0
    : (entries.get(rootId)?.sizeBytes ?? 0) > 0
  const compileKey =
    rootId && compilerStatus?.available
      ? JSON.stringify([
          projectSerial.current,
          rootId,
          contentSerial.current,
          compilerStatus.generation,
        ])
      : ''
  const compileBlocked =
    savingRef.current.size > 0 ||
    [...docsRef.current.values()].some((doc) => doc.conflict || doc.diskError)
  const compactDocument = windowWidth <= 720 || documentWidth < 560
  const compactDocumentRef = useRef(compactDocument)
  compactDocumentRef.current = compactDocument
  const quoteVersion = JSON.stringify([workspace?.projectId, activeId, activeDoc?.generation, activeDoc?.revision, projectSerial.current, openSerial.current, contentSerial.current, saveSerial.current])
  useLayoutEffect(() => { setQuote(null); setSourceMenu(null) }, [quoteVersion])

  const scheduleSourceJump = useCallback((jump: SourceJump) => {
    requestAnimationFrame(() => {
      if (
        jump.request === openSerial.current &&
        jump.fileId === activeRef.current &&
        jump.doc === docsRef.current.get(jump.fileId)?.state?.doc &&
        (!jump.isCurrent || jump.isCurrent())
      ) {
        editorRef.current?.goTo(jump.from, jump.to)
        if (jump.flash) editorRef.current?.flashLine(jump.from)
      }
    })
  }, [])
  const bufferFromDisk = (id: string, content: LatexFileContent): Doc => {
    const state = content.text === null ? null : makeState(id, content.text, content.readOnlyReason !== null)
    return { fileId: id, file: workspaceRef.current?.files.find(f => f.id === id) ?? null, state, savedText: content.text, savedDoc: state?.doc ?? null,
      dirty: false, revision: content.revision, readOnlyReason: content.readOnlyReason, lineEnding: content.lineEnding, hasBom: content.hasBom, generation: 0, conflict: null, diskError: false }
  }
  const ensureAgentBuffer = async (id: string) => {
    if (docsRef.current.has(id)) return
    const serial = projectSerial.current, project = workspaceRef.current, file = project?.files.find(f => f.id === id && f.kind === 'text')
    if (!project || !file || switching.current || projectOperation.current) throw new AgentWorkspaceAuthorityError('CAPABILITY_DENIED', '项目文件不可用。')
    const content = await window.latexApi.readFile(id)
    if (serial !== projectSerial.current || workspaceRef.current !== project || switching.current || projectOperation.current || content.fileId !== id) throw new AgentWorkspaceAuthorityError('REVISION_CONFLICT', '后台读取时项目或文件身份已改变。')
    if (docsRef.current.has(id)) return
    if (content.text === null || content.readOnlyReason) throw new AgentWorkspaceAuthorityError('CAPABILITY_DENIED', '后台源文件不可编辑。')
    // 此处仅建立干净缓存；标签、源码和脏状态只能在同步提交时改变。
    docsRef.current.set(id, bufferFromDisk(id, content))
  }
  const openFile = async (id: string, jump?: number | SyncSourceJump): Promise<void> => {
    const requested = ++openSerial.current
    const project = projectSerial.current
    try {
      let doc = docsRef.current.get(id)
      let content: LatexFileContent | undefined
      if (!doc) {
        setOpening(true)
        content = await window.latexApi.readFile(id)
        if (project !== projectSerial.current || requested !== openSerial.current) return
        doc = docsRef.current.get(id) ?? bufferFromDisk(id, content)
        if (docsRef.current.has(id)) content = undefined
      }
      const target = typeof jump === 'object' ? await jump.offset(doc) : jump
      const isCurrent = typeof jump === 'object' ? jump.isCurrent : undefined
      if (
        target === null ||
        project !== projectSerial.current ||
        requested !== openSerial.current ||
        (isCurrent && !isCurrent())
      )
        return
      if (content) {
        const concurrent = docsRef.current.get(id)
        if (concurrent && concurrent !== doc) { if (jump !== undefined) return; doc = concurrent }
        docsRef.current.set(id, doc)
        cacheDoc(doc, concurrent ? undefined : content)
        scheduleIndex()
      }
      if (!tabsRef.current.includes(id)) setTabsNow([...tabsRef.current, id])
      if (isCurrent) {
        setDocumentView((view) =>
          compactDocumentRef.current ? 'source' : view === 'pdf' ? 'split' : view,
        )
      }
      pendingJump.current = null
      if (target !== undefined && doc.state) {
        const from = typeof target === 'number' ? target : target.from
        const location = {
          fileId: id,
          from,
          ...(typeof target === 'object' ? { to: target.to } : {}),
          doc: doc.state.doc,
          request: requested,
          flash: typeof jump === 'object' && !!jump.flash,
          ...(isCurrent ? { isCurrent } : {}),
        }
        if (activeRef.current === id) scheduleSourceJump(location)
        else pendingJump.current = location
      }
      setActiveNow(id)
      if (content) publish()
    } catch (error) {
      if (project === projectSerial.current)
        setNotice({ key: 'fileError', detail: errorText(error) })
    } finally {
      if (requested === openSerial.current) setOpening(false)
    }
  }
  const readRenameFiles = async (ids: string[]) => {
    const result = new Map<string, LatexFileContent | Error>()
    let cursor = 0
    await Promise.all(Array.from({ length: Math.min(4, ids.length) }, async () => {
      while (cursor < ids.length) {
        const id = ids[cursor++]!
        try { result.set(id, await window.latexApi.readFile(id)) }
        catch (error) { result.set(id, error instanceof Error ? error : new Error(String(error))) }
      }
    }))
    return result
  }
  const loadRename = async (): Promise<RenameSnapshot> => {
    const request = renameRequest, project = workspaceRef.current, root = rootIdRef.current
    if (!request || renameRequestRef.current !== request || !project || switching.current || projectOperation.current || savingRef.current.size || composingRef.current)
      throw new Error('Project unavailable')
    if (docsRef.current.get(request.fileId)?.state?.doc !== request.doc) throw new Error('Source changed')
    const serial = projectSerial.current, content = contentSerial.current, saved = saveSerial.current
    const candidates = project.files.filter(file => file.kind === 'text' && /\.(?:tex|ltx|sty|cls|bib)$/i.test(file.relativePath))
    if (candidates.length > 1024) throw new Error('Project exceeds the indexing limit')
    const buffers = new Map(candidates.map(file => {
      const doc = docsRef.current.get(file.id)
      return [file.id, doc ? { doc, text: doc.state?.doc, revision: doc.revision, generation: doc.generation,
        dirty: doc.dirty, readOnly: !!doc.readOnlyReason, conflict: !!doc.conflict || doc.diskError } : null] as const
    }))
    const disk = await readRenameFiles(candidates.map(file => file.id))
    if (project !== workspaceRef.current || serial !== projectSerial.current || content !== contentSerial.current ||
      saved !== saveSerial.current || root !== rootIdRef.current || switching.current || projectOperation.current || savingRef.current.size)
      throw new Error('Project changed')
    const files: RenameFile[] = candidates.map(file => {
      const buffer = buffers.get(file.id), current = docsRef.current.get(file.id), diskFile = disk.get(file.id)
      let problem: string | undefined
      if (diskFile instanceof Error || !diskFile || diskFile.fileId !== file.id || diskFile.text === null) problem = 'unreadable'
      if (buffer && (current !== buffer.doc || current.state?.doc !== buffer.text || current.generation !== buffer.generation)) problem = 'buffer changed'
      if (!buffer && current) problem = 'buffer opened while loading'
      if (buffer?.conflict || (buffer && diskFile && !(diskFile instanceof Error) && buffer.revision !== diskFile.revision)) problem = 'external conflict'
      const diskContent = diskFile && !(diskFile instanceof Error) ? diskFile : undefined
      return { fileId: file.id, relativePath: file.relativePath, revision: buffer?.revision ?? diskContent?.revision ?? '',
        diskRevision: diskContent?.revision ?? '', text: buffer?.text?.toString() ?? diskContent?.text ?? '',
        dirty: !!buffer?.dirty, readOnly: !!buffer?.readOnly || !!diskContent?.readOnlyReason,
        ...(problem ? { problem } : {}), ...(buffer?.text ? { bufferVersion: buffer.text, generation: buffer.generation } : {}) }
    })
    const snapshot = await prepareRenameSnapshot(files, root)
    if (project !== workspaceRef.current || serial !== projectSerial.current || content !== contentSerial.current ||
      saved !== saveSerial.current || root !== rootIdRef.current || renameRequestRef.current !== request || docsRef.current.get(request.fileId)?.state?.doc !== request.doc ||
      switching.current || projectOperation.current || savingRef.current.size) throw new Error('Project changed')
    renameSession.current = { snapshot, project, projectSerial: serial, contentSerial: content, saveSerial: saved, rootId: root, applying: false }
    return snapshot
  }
  const applyRenameFile = async (snapshot: RenameSnapshot, fileId: string, hits: RenameOccurrence[]) => {
    const session = renameSession.current
    if (!session || session.snapshot !== snapshot || session.applying) throw new Error('Preview expired')
    session.applying = true
    try {
      const currentSession = () => session === renameSession.current && session.project === workspaceRef.current &&
        session.projectSerial === projectSerial.current && session.contentSerial === contentSerial.current &&
        session.saveSerial === saveSerial.current && session.rootId === rootIdRef.current && !switching.current &&
        !projectOperation.current && !savingRef.current.size && !composingRef.current
      if (!currentSession()) throw new Error('Project changed')
      const scoped = snapshot.files.filter(file => snapshot.scope.has(file.fileId))
      const disk = await readRenameFiles(scoped.map(file => file.fileId))
      if (!currentSession()) throw new Error('Project changed')
      for (const file of scoped) {
        const content = disk.get(file.fileId), doc = docsRef.current.get(file.fileId)
        if (!content || content instanceof Error || content.fileId !== file.fileId || content.revision !== file.diskRevision || content.text === null)
          throw new Error(file.relativePath)
        if (file.bufferVersion) {
          if (!doc?.state || doc.state.doc !== file.bufferVersion || doc.generation !== file.generation || doc.conflict || doc.diskError || doc.revision !== file.diskRevision)
            throw new Error(file.relativePath)
        } else if (doc && (!doc.state || doc.dirty || doc.state.doc.toString() !== file.text || doc.conflict || doc.diskError || doc.revision !== file.diskRevision)) {
          throw new Error(file.relativePath)
        }
      }
      const file = scoped.find(item => item.fileId === fileId), content = disk.get(fileId)
      if (!file || file.readOnly || !content || content instanceof Error || content.readOnlyReason || !hits.length) throw new Error('File is not editable')
      const sorted = [...hits].sort((a, b) => a.from - b.from)
      if (sorted.some((hit, i) => hit.fileId !== fileId || hit.from < (sorted[i - 1]?.to ?? 0) || hit.to > file.text.length ||
        file.text.slice(hit.from, hit.to) !== hit.expected || hit.insert !== sorted[0].insert)) throw new Error('Preview no longer matches')
      let doc = docsRef.current.get(fileId)
      if (!doc) {
        doc = bufferFromDisk(fileId, content)
        docsRef.current.set(fileId, doc)
        cacheDoc(doc, content)
      }
      if (!doc.state || doc.readOnlyReason || doc.conflict || doc.diskError || doc.state.doc.toString() !== file.text)
        throw new Error('File is not editable')
      const changes = sorted.map(hit => ({ from: hit.from, to: hit.to, insert: hit.insert }))
      const view = activeRef.current === fileId ? editorRef.current?.getView() : null
      if (activeRef.current === fileId && (!view || view.state.doc !== doc.state.doc || !sameSourceBuffer(view.state, doc.state)))
        throw new Error('Editor is not ready')
      if (view && view.state.doc === doc.state.doc && sameSourceBuffer(view.state, doc.state)) {
        if (view.composing || view.compositionStarted || view.state.readOnly) throw new Error('Editor is not ready')
        view.dispatch({ changes, annotations: [isolateHistory.of('full'), Transaction.userEvent.of('input.rename')] })
      } else {
        const transaction = doc.state.update({ changes, annotations: [isolateHistory.of('full'), Transaction.userEvent.of('input.rename')] })
        onEditRef.current(fileId, transaction.state, true, 'other', false)
      }
      if (!tabsRef.current.includes(fileId)) setTabsNow([...tabsRef.current, fileId])
      file.text = doc.state!.doc.toString()
      file.bufferVersion = doc.state!.doc
      file.generation = doc.generation
      file.dirty = doc.dirty
      session.contentSerial = contentSerial.current
    } finally { session.applying = false }
  }
  const applyWorkspace = (next: LatexWorkspace) => {
    clearTimeout(scaffoldTimer.current)
    scaffoldInput.current = null
    setFormatNotice(null)
    autoQueue.current.reset()
    clearBuild()
    setChosenRoot('')
    projectSerial.current++
    resetIndex()
    openSerial.current++
    docsRef.current.clear()
    setFindRequest(null)
    setFileDialog(null)
    setInsertDialog(null)
    renameRequestRef.current = null
    setRenameRequest(null)
    renameSession.current = null
    setAgentDraft(null)
    composingRef.current = false
    setComposing(false)
    setWorkspaceNow(next)
    setTabsNow([])
    setActiveNow(null)
    setNotice(null)
    window.latexApi.setDirty(false)
    scanProject(next)
    if (next.activeFileId) void openFile(next.activeFileId)
  }
  const replaceFromDisk = (doc: Doc, content: LatexFileContent) => {
    contentSerial.current++
    if (previewDocument) setPreviewOutdated(true)
    doc.state =
      content.text === null
        ? null
        : makeState(doc.fileId, content.text, content.readOnlyReason !== null)
    doc.savedText = content.text
    doc.savedDoc = doc.state?.doc ?? null
    doc.dirty = false
    doc.revision = content.revision
    doc.readOnlyReason = content.readOnlyReason
    doc.lineEnding = content.lineEnding
    doc.hasBom = content.hasBom
    doc.conflict = null
    doc.diskError = false
    doc.generation++
    cacheDoc(doc, content)
    scheduleIndex()
    publish()
  }
  const checkExternal = async () => {
    if (checkingExternal.current || switching.current || projectOperation.current) return
    checkingExternal.current = true
    const serial = projectSerial.current
    try {
      for (const [id, doc] of docsRef.current) {
        if (savingRef.current.has(id)) continue
        const revision = doc.revision
        try {
          const disk = await window.latexApi.readFile(id)
          if (serial !== projectSerial.current) return
          if (
            docsRef.current.get(id) !== doc ||
            doc.revision !== revision ||
            savingRef.current.has(id)
          )
            continue
          if (disk.revision === revision) {
            if (doc.conflict || doc.diskError) {
              doc.conflict = null
              doc.diskError = false
              publish()
            }
            continue
          }
          doc.diskError = false
          if (isDirty(doc)) {
            doc.conflict = disk
            publish()
          } else replaceFromDisk(doc, disk)
        } catch (error) {
          if (
            serial === projectSerial.current &&
            docsRef.current.get(id) === doc &&
            doc.revision === revision &&
            !savingRef.current.has(id)
          ) {
            if (isDirty(doc)) {
              doc.diskError = true
              publish()
            }
            setNotice({ key: 'externalError', detail: errorText(error) })
          }
        }
      }
    } finally {
      checkingExternal.current = false
    }
  }
  checkExternalRef.current = checkExternal

  const saveDoc = (id: string, overwriteRevision?: string): Promise<boolean> => {
    const inFlight = savingRef.current.get(id)
    if (inFlight) return inFlight
    if (projectOperation.current || switching.current) return Promise.resolve(false)
    const doc = docsRef.current.get(id)
    if (!doc?.state || doc.readOnlyReason) return Promise.resolve(false)
    if ((doc.conflict || doc.diskError) && !overwriteRevision) {
      setActiveNow(id)
      return Promise.resolve(false)
    }
    const snapshot = doc.state.doc
    const text = snapshot.toString()
    const serial = projectSerial.current
    const task = (async () => {
      try {
        const result = await window.latexApi.saveFile({
          fileId: id,
          expectedRevision: overwriteRevision ?? doc.revision,
          text,
        })
        if (serial !== projectSerial.current || docsRef.current.get(id) !== doc) return false
        if (!result.ok) {
          if (result.reason === 'conflict') {
            try {
              doc.conflict = await window.latexApi.readFile(id)
              doc.diskError = false
            } catch {
              doc.diskError = true
              setNotice({ key: 'externalError' })
            }
            setActiveNow(id)
            publish()
          } else if (result.reason === 'read-only') setNotice({ key: 'saveFailed' })
          return false
        }
        doc.savedText = text
        doc.savedDoc = snapshot
        saveSerial.current++
        doc.dirty = !!doc.state && !doc.state.doc.eq(snapshot)
        doc.revision = result.revision
        doc.conflict = null
        doc.diskError = false
        doc.file = result.workspace.files.find((file) => file.id === id) ?? doc.file
        setWorkspaceNow(result.workspace)
        cacheDoc(doc)
        scheduleIndex()
        publish()
        return !isDirty(doc)
      } catch (error) {
        setNotice({ key: 'saveError', detail: errorText(error) })
        return false
      }
    })()
    savingRef.current.set(id, task)
    redraw()
    void task.finally(() => {
      savingRef.current.delete(id)
      redraw()
    })
    return task
  }
  const saveAll = async () => {
    for (const [id, doc] of docsRef.current) if (isDirty(doc) && !(await saveDoc(id))) return false
    return ![...docsRef.current.values()].some(isDirty)
  }
  saveAllRef.current = saveAll
  saveActiveRef.current = () =>
    activeRef.current ? saveDoc(activeRef.current) : Promise.resolve(false)

  const removeTab = (id: string) => {
    syncRequest.current++
    if (activeRef.current === id) { autoQueue.current.reset(); composingRef.current = false; setComposing(false) }
    const doc = docsRef.current.get(id)
    if (doc && isDirty(doc)) {
      contentSerial.current++
      if (previewDocument) setPreviewOutdated(true)
    }
    if (doc) cacheDoc(doc, doc.conflict ?? undefined)
    docsRef.current.delete(id)
    const old = tabsRef.current
    const position = old.indexOf(id)
    const remaining = old.filter((tab) => tab !== id)
    setTabsNow(remaining)
    if (activeRef.current === id)
      setActiveNow(remaining[Math.min(position, remaining.length - 1)] ?? null)
    publish()
    scheduleIndex()
  }
  const closeTab = (id: string) => {
    const doc = docsRef.current.get(id)
    if (doc && isDirty(doc)) setModal({ kind: 'close', fileId: id })
    else removeTab(id)
  }
  const switchFolder = async (discard: boolean, zip = false) => {
    if (switching.current || projectOperation.current) return
    switching.current = true
    setBusy(true)
    try {
      if (zip) {
        const result = await window.latexApi.importZip(discard)
        if (result.ok && result.workspace) applyWorkspace(result.workspace)
        else if (!result.ok && result.reason !== 'cancelled') setNotice({ key: 'operationError', detail: result.message ?? result.reason })
        publish()
      } else {
        const next = await window.latexApi.openDirectory(discard)
        if (next) applyWorkspace(next)
        else publish()
      }
    } catch (error) {
      setNotice({ key: 'workspaceError', detail: errorText(error) })
      publish()
    } finally {
      switching.current = false
      setBusy(false)
    }
  }
  const requestFolder = (zip = false) => {
    if (switching.current || projectOperation.current || savingRef.current.size) return
    if ([...docsRef.current.values()].some(isDirty)) setModal({ kind: zip ? 'import' : 'switch' })
    else void switchFolder(false, zip)
  }
  const refresh = async () => {
    if (switching.current || projectOperation.current) return
    const serial = projectSerial.current
    const refresh = ++refreshSerial.current
    try {
      const next = await window.latexApi.listFiles()
      if (
        serial !== projectSerial.current ||
        refresh !== refreshSerial.current ||
        switching.current
      )
        return
      setWorkspaceNow(next)
      contentSerial.current++
      if (previewDocument) setPreviewOutdated(true)
      scanProject(next)
      void checkExternalRef.current()
    } catch (error) {
      setNotice({ key: 'refreshError', detail: errorText(error) })
    }
  }
  const saveCopy = async (id: string) => {
    const doc = docsRef.current.get(id)
    if (!doc?.state) return
    try {
      const result = await window.latexApi.saveCopy({
        fileId: id,
        expectedRevision: doc.revision,
        text: doc.state.doc.toString(),
      })
      if (result === 'saved') setNotice({ key: 'copySaved' })
      if (result === 'conflict') setNotice({ key: 'copyExists' })
    } catch (error) {
      setNotice({ key: 'copyError', detail: errorText(error) })
    }
  }

  const setupCompiler = async () => {
    if (compilerSetupRef.current || compileSnapshotRef.current.compiling || projectOperation.current || switching.current) return
    compilerSetupRef.current = true
    setCompilerSetup(true)
    try {
      const status = await window.latexApi.setupCompiler()
      setCompilerStatus(status)
      if (status.state === 'failed') setNotice({ key: 'compilerError', detail: status.message })
    } catch (error) {
      setNotice({ key: 'compilerError', detail: errorText(error) })
    } finally {
      compilerSetupRef.current = false
      setCompilerSetup(false)
    }
  }
  const performCompile = async (mode: 'manual' | 'auto', agentRequested: boolean): Promise<void> => {
    if (
      compileSnapshotRef.current.compiling ||
      compilerSetupRef.current ||
      switching.current ||
      projectOperation.current ||
      composingRef.current ||
      !workspaceRef.current
    )
      return
    const rootFileId = rootIdRef.current
    if (!rootFileId) {
      setNotice({ key: 'selectMainFile' })
      return
    }
    if (!compilerStatusRef.current?.available) {
      setNotice({ key: 'compilerUnavailable' })
      return
    }
    for (const [fileId, doc] of docsRef.current) {
      if (doc.conflict || doc.diskError || savingRef.current.has(fileId)) {
        if (mode === 'manual' && !agentRequested) {
          setActiveNow(fileId)
          setNotice({ key: 'compileConflict' })
        }
        return
      }
    }
    if (mode === 'auto') {
      if (!autoEnabled.current || modalRef.current || fileDialog || insertDialog || busy || loading || showCompilerPrompt || !tabsRef.current.length) return
      const root = docsRef.current.get(rootFileId)?.state?.doc.toString() ?? indexRef.current.get(rootFileId)?.text
      if (root !== undefined && !root.trim()) return
      if (root === undefined) {
        // 主文件尚未打开且不在索引内，只在启动前读取；等待期间不能跨文件或覆盖手动任务。
        const version = contentSerial.current, project = projectSerial.current, serial = compileSnapshotRef.current.compileSerial, queue = autoQueue.current.ticket
        try {
          const disk = await window.latexApi.readFile(rootFileId)
          if (!disk.text?.trim() || version !== contentSerial.current || project !== projectSerial.current || serial !== compileSnapshotRef.current.compileSerial ||
              rootFileId !== rootIdRef.current || queue !== autoQueue.current.ticket || compileSnapshotRef.current.compiling || !autoEnabled.current || !autoCanStart.current) return
        } catch { return }
      }
    }
    // 先同步更新真实缓冲区和编辑序号，再为诊断及编译共同取快照。
    if (!agentRequested) applyScaffoldRef.current(rootFileId, mode)
    const buffers: { fileId: string; revision: string; text: string }[] = []
    for (const [fileId, doc] of docsRef.current) {
      if (!doc.state || doc.readOnlyReason) continue
      buffers.push({ fileId, revision: doc.revision, text: doc.state.doc.toString() })
    }
    const fileVersions = new Map<string, DiagnosticSource>()
    for (const [id, file] of indexRef.current) fileVersions.set(id, { revision: file.revision })
    for (const [id, doc] of docsRef.current) {
      if (doc.state) fileVersions.set(id, { doc: doc.state.doc })
    }
    const project = projectSerial.current
    const contentVersion = contentSerial.current
    const toolchainGeneration = compilerStatusRef.current.generation
    lastCompileKey.current = JSON.stringify([
      project,
      rootFileId,
      contentVersion,
      toolchainGeneration,
    ])
    autoQueue.current.consume(lastCompileKey.current)
    // Always capture compiler inputs in the main process. The renderer cannot see
    // same-size replacements and newly added, unopened project dependencies.
    const serial = ++compileSnapshotRef.current.compileSerial
    const job = { serial, mode, key: lastCompileKey.current, cancelled: false }
    runningBuild.current = job
    setCompiling(true)
    compileSnapshotRef.current.diagnosticSources = null
    setCompileResult(null)
    try {
      const retained = displayedBuildId.current ?? previewDocumentRef.current?.buildId
      const result = await window.latexApi.compile({
        rootFileId,
        buffers,
        ...(retained ? { retainBuildId: retained } : {}),
      })
      if (serial !== compileSnapshotRef.current.compileSerial || project !== projectSerial.current || job.cancelled) return
      if (
        result.status === 'unavailable' &&
        toolchainGeneration === compilerStatusRef.current?.generation
      )
        setCompilerStatus({ available: false, state: 'failed', message: result.message })
      const changed =
        contentVersion !== contentSerial.current ||
        rootIdRef.current !== rootFileId ||
        toolchainGeneration !== compilerStatusRef.current?.generation
      if (!changed) compileSnapshotRef.current.diagnosticSources = { version: contentVersion, rootId: rootFileId, files: fileVersions }
      if (changed && (result.status === 'success' || result.status === 'failed')) {
        setCompileResult({ buildId: result.buildId, status: 'stale', diagnostics: [] })
        setPreviewOutdated(true)
      } else if (result.status === 'success' && result.pdf?.length) {
        setCompileResult(result)
        const nextPreview = { buildId: result.buildId, bytes: result.pdf, hasSynctex: !!result.hasSynctex }
        previewDocumentRef.current = nextPreview
        setPreviewDocument(nextPreview)
        setPreviewOutdated(false)
        if (mode === 'manual' && !agentRequested)
          setDocumentView((view) =>
            compactDocumentRef.current ? 'pdf' : view === 'source' ? 'split' : view,
          )
      } else if (result.status === 'success') {
        setCompileResult({
          buildId: result.buildId,
          status: 'failed',
          diagnostics: result.diagnostics,
        })
      } else {
        setCompileResult(result)
      }
      if (!changed && (result.status === 'failed' || result.status === 'timed_out' || result.diagnostics.some((item) => item.severity === 'error'))) {
        setDrawerTab(result.diagnostics.length ? 'problems' : 'log')
        setDrawerOpen(true)
      }
    } catch (error) {
      if (!job.cancelled && serial === compileSnapshotRef.current.compileSerial && project === projectSerial.current)
        { setCompileResult({ buildId: '', status: 'failed', message: errorText(error), diagnostics: [] }); setNotice({ key: 'compileError', detail: errorText(error) }) }
    } finally {
      if (serial === compileSnapshotRef.current.compileSerial && project === projectSerial.current) {
        runningBuild.current = null
        setCompiling(false)
      }
    }
  }
  const compile = (mode: 'manual' | 'auto' = 'manual', agentRequested = false): Promise<void> => {
    const snapshot = compileSnapshotRef.current
    if (snapshot.compiling && snapshot.currentJob) return snapshot.currentJob
    const job = performCompile(mode, agentRequested)
    snapshot.currentJob = job
    void job.finally(() => { if (snapshot.currentJob === job) snapshot.currentJob = null }).catch(() => {})
    return job
  }
  compileRef.current = compile
  const cancelCompile = () => {
    if (compileKey) { lastCompileKey.current = compileKey; autoQueue.current.consume(compileKey) }
    void window.latexApi
      .cancelCompile()
      .catch((error) => setNotice({ key: 'compileError', detail: errorText(error) }))
  }
  const exportPdf = (buildId: string) => {
    void window.latexApi
      .exportPdf(buildId)
      .then((result) => {
        if (result === 'unavailable') setNotice({ key: 'pdfExportUnavailable' })
      })
      .catch((error) => setNotice({ key: 'pdfExportError', detail: errorText(error) }))
  }
  const diagnosticsAreCurrent = () => {
    const snapshot = compileSnapshotRef.current.diagnosticSources
    return !!snapshot && snapshot.version === contentSerial.current && snapshot.rootId === rootIdRef.current
  }
  const matchesDiagnostics = (doc: Doc, version?: DiagnosticSource) => !!version && !!doc.state &&
    ('doc' in version ? doc.state.doc === version.doc : !doc.dirty && doc.revision === version.revision && !doc.conflict && !doc.diskError)
  const canLocateDiagnostic = (diagnostic: LatexDiagnostic) => {
    if (!diagnosticsAreCurrent() || !diagnostic.fileId || !diagnostic.line) return false
    const version = compileSnapshotRef.current.diagnosticSources?.files.get(diagnostic.fileId)
    const doc = docsRef.current.get(diagnostic.fileId)
    return !!version && (doc ? matchesDiagnostics(doc, version) && diagnostic.line <= doc.state!.doc.lines : 'revision' in version)
  }
  const repairFor = (diagnostic: LatexDiagnostic) => {
    const id = diagnostic.fileId
    if (!id || !diagnostic.line || id !== activeId || !canLocateDiagnostic(diagnostic)) return
    const doc = docsRef.current.get(id), state = doc?.state
    if (!state || doc.readOnlyReason || doc.conflict || doc.diskError) return
    const repair = environmentRepair(state.doc, diagnostic.message, diagnostic.line)
    if (!repair) return
    const source = compileSnapshotRef.current.diagnosticSources
    return { preview: repair.preview, apply: () => {
      const latest = docsRef.current.get(id)
      if (activeRef.current !== id || latest?.state?.doc !== state.doc || latest.readOnlyReason ||
          latest.conflict || latest.diskError || source !== compileSnapshotRef.current.diagnosticSources ||
          !canLocateDiagnostic(diagnostic) || !editorRef.current?.applyAtomicChanges(latest.state, [repair]))
        setNotice({ key: 'staleDiagnostics' })
    } }
  }
  const jumpToDiagnostic = (diagnostic: LatexDiagnostic) => {
    const id = diagnostic.fileId
    const line = diagnostic.line
    if (!id || !line || !canLocateDiagnostic(diagnostic)) return
    const snapshot = compileSnapshotRef.current.diagnosticSources
    const version = snapshot?.files.get(id)
    void openFile(id, {
      isCurrent: () => compileSnapshotRef.current.diagnosticSources === snapshot && diagnosticsAreCurrent(),
      offset: async (doc) => {
        const text = doc.state?.doc
        if (!text || !matchesDiagnostics(doc, version) || line > text.lines) {
          setNotice({ key: 'staleDiagnostics' })
          return null
        }
        return sourceOffset(text, line, diagnostic.column ?? 1)
      },
    })
  }
  useEffect(() => {
    const doc = activeDoc
    const state = doc?.state
    if (!doc || !state) return
    const current = diagnosticsAreCurrent() && matchesDiagnostics(doc, compileSnapshotRef.current.diagnosticSources?.files.get(doc.fileId))
    const diagnostics = current ? compileResult?.diagnostics.filter((item) => item.fileId === doc.fileId && item.line) ?? [] : []
    editorRef.current?.setDiagnostics(state, diagnostics)
  }, [activeId, activeDoc?.state?.doc, activeDoc?.generation, compileResult, compileKey, rootId])

  const syncJob = (buildId: string) => {
    const request = ++syncRequest.current
    const project = projectSerial.current
    const version = contentSerial.current
    setPdfSyncTarget(null)
    setNotice((previous) => (previous?.key.startsWith('sync') ? null : previous))
    return () =>
      request === syncRequest.current &&
      project === projectSerial.current && version === contentSerial.current &&
      displayedBuildId.current === buildId
  }
  const syncFailure = (status: 'stale' | 'not-found' | 'unavailable') => {
    setNotice({
      key:
        status === 'stale'
          ? 'syncStale'
          : status === 'not-found'
            ? 'syncNoMatch'
            : 'syncUnavailable',
    })
  }
  const syncAllowed = useRef(false)
  const syncForward = async (automatic = false) => {
    clearTimeout(autoSyncTimer.current)
    const silentFailure = (reason: 'stale' | 'not-found' | 'unavailable') => { if (!automatic) syncFailure(reason) }
    if (composingRef.current || (automatic && !syncAllowed.current)) return
    if (previewOutdated) { silentFailure('stale'); return }
    const buildId = displayedBuildId.current
    const fileId = activeRef.current
    const doc = fileId ? docsRef.current.get(fileId) : undefined
    if (!buildId || !fileId || !doc?.state) return
    const preview = previewDocumentRef.current
    if (preview?.buildId !== buildId || !preview.hasSynctex) { silentFailure('unavailable'); return }
    const state = doc.state
    const version = contentSerial.current
    const isCurrent = syncJob(buildId)
    const current = () => isCurrent() && !composingRef.current && version === contentSerial.current &&
      activeRef.current === fileId && docsRef.current.get(fileId) === doc && doc.state?.doc === state.doc &&
      doc.state.selection.eq(state.selection) && previewDocumentRef.current === preview &&
      (!automatic || (syncAllowed.current && editorRef.current?.getView()?.hasFocus))
    try {
      const revision = await syncSourceRevision(state.doc)
      if (!current()) return
      const points: LatexPreviewSyncPosition[] = []
      for (const point of syncSelectionLines(state)) {
        const result = await window.latexApi.synctexForward({ buildId, fileId, ...point, revision })
        if (!current()) return
        if (result.status === 'not-found') continue
        if (result.status !== 'ok') { silentFailure(result.status); return }
        if ((!points.length || points[0]!.page === result.page) && !points.some(p => p.x === result.x && p.y === result.y)) {
          points.push({ buildId, page: result.page, x: result.x, y: result.y, box: result.box })
        }
      }
      if (!points.length) { silentFailure('not-found'); return }
      if (!automatic) setDocumentView(view => compactDocumentRef.current ? 'pdf' : view === 'source' ? 'split' : view)
      setPdfSyncTarget({ ...points[0]!, companions: points.slice(1) })
    } catch {
      if (current()) silentFailure('unavailable')
    }
  }
  const queueAutoSync = () => {
    clearTimeout(autoSyncTimer.current)
    if (!syncAllowed.current || composingRef.current) return
    const view = editorRef.current?.getView()
    if (!view?.hasFocus) return
    const { doc, selection } = view.state
    const preview = previewDocumentRef.current, buildId = displayedBuildId.current, version = contentSerial.current, project = projectSerial.current
    const request = ++syncRequest.current
    autoSyncTimer.current = setTimeout(() => {
      if (request === syncRequest.current && preview === previewDocumentRef.current && buildId === displayedBuildId.current &&
          version === contentSerial.current && project === projectSerial.current && view === editorRef.current?.getView() && view.hasFocus &&
          view.state.doc === doc && view.state.selection.eq(selection)) void syncForward(true)
    }, 150)
  }
  useEffect(() => () => clearTimeout(autoSyncTimer.current), [])
  const syncInverse = async (position: LatexPreviewSyncPosition) => {
    clearTimeout(autoSyncTimer.current)
    if (composingRef.current) return
    if (previewOutdated) { syncFailure('stale'); return }
    const preview = previewDocumentRef.current
    if (displayedBuildId.current !== position.buildId || preview?.buildId !== position.buildId) return
    if (preview.hasSynctex === false) { syncFailure('unavailable'); return }
    const isCurrent = syncJob(position.buildId)
    const requestedNavigation = openSerial.current
    try {
      const result = await window.latexApi.synctexInverse(position)
      if (!isCurrent() || requestedNavigation !== openSerial.current) return
      if (result.status !== 'ok') {
        syncFailure(result.status)
        return
      }
      await openFile(result.fileId, {
        isCurrent,
        flash: true,
        offset: async (doc) => {
          const navigation = openSerial.current
          const text = doc.state?.doc
          const revision = text ? await syncSourceRevision(text) : null
          if (!isCurrent() || navigation !== openSerial.current) return null
          if (!text || doc.state?.doc !== text || revision !== result.revision) {
            syncFailure('stale')
            return null
          }
          if (result.line < 1 || result.line > text.lines) {
            syncFailure('not-found')
            return null
          }
          const from = sourceOffset(text, result.line, result.column)
          const end = result.endColumn
          if (Number.isInteger(result.column) && result.column >= 1 && end !== undefined &&
              Number.isInteger(end) && end > result.column && end <= text.line(result.line).length + 1) {
            return { from, to: sourceOffset(text, result.line, end) }
          }
          return from
        },
      })
    } catch {
      if (isCurrent()) syncFailure('unavailable')
    }
  }

  const invalidatePending = () => {
    autoQueue.current.reset()
    projectSerial.current++
    invalidateIndex()
    compileSnapshotRef.current.compileSerial++
    if (compileSnapshotRef.current.compiling) void window.latexApi.cancelCompile().catch(() => {})
  }
  const refreshCompiler = useRef<() => void>(() => {})
  useEffect(() => {
    let alive = true, discovering = false
    const unsubscribe = window.latexApi.onCompilerStatusChanged((status) => {
      if (alive) setCompilerStatus(status)
    })
    const discover = async () => {
      if (discovering || compilerSetupRef.current) return
      discovering = true
      try {
        const status = await window.latexApi.discoverCompiler()
        if (!alive || compilerSetupRef.current) return
        setCompilerStatus(status)
        if (status.state === 'ready-to-prepare') {
          const prepared = await window.latexApi.prepareCompiler()
          if (alive && !compilerSetupRef.current) setCompilerStatus(prepared)
        }
      } catch (error) {
        if (alive && !compilerSetupRef.current)
          setCompilerStatus({ available: false, state: 'failed', message: errorText(error) })
      } finally {
        discovering = false
      }
    }
    refreshCompiler.current = discover
    void discover()
    return () => {
      alive = false
      unsubscribe()
      for (const wake of compilerWaiters.current) wake()
      compilerWaiters.current.clear()
    }
  }, [])
  useEffect(() => {
    if (compilerStatus && compilerStatus.state !== 'not-found') {
      setShowCompilerPrompt(false)
      return
    }
    if (
      loading ||
      modal ||
      compilerSetup ||
      compilerStatus?.state !== 'not-found' ||
      promptedForCompiler.current
    )
      return
    promptedForCompiler.current = true
    setShowCompilerPrompt(true)
  }, [loading, modal, compilerSetup, compilerStatus?.state])
  const autoCanStart = useRef(false)
  const autoBlocked = !rootHasContent || !tabs.length || loading || busy || compiling || !!modal || showCompilerPrompt || compilerSetup || !!fileDialog || !!insertDialog || !!renameRequest || composing || compileBlocked
  autoCanStart.current = !autoBlocked
  useEffect(() => {
    const queue = autoQueue.current
    if (queue.supersede(runningBuild.current, compileSnapshotRef.current.compileSerial, compileKey, autoCompile)) void window.latexApi.cancelCompile().catch(() => {})
    if (!autoCompile) { queue.reset(); return }
    queue.schedule(compileKey, autoBlocked || lastCompileKey.current === compileKey,
      () => { if (autoEnabled.current && autoCanStart.current && lastCompileKey.current !== compileKey) void compileRef.current('auto') },
      () => unfinishedLatex(docsRef.current.get(rootIdRef.current)?.state?.doc.toString() ?? indexRef.current.get(rootIdRef.current)?.text ?? ''))
    return () => queue.pause()
  }, [autoCompile, compileKey, autoBlocked])
  useEffect(() => {
    let alive = true
    void window.latexApi
      .getWorkspace()
      .then((next) => {
        if (alive) applyWorkspace(next)
      })
      .catch((error) => {
        if (alive) setNotice({ key: 'workspaceError', detail: errorText(error) })
      })
      .finally(() => {
        if (alive) setLoading(false)
      })
    const offLanguage = window.latexApi.onLanguageChanged((raw) => {
      const next = language(raw)
      document.documentElement.lang = htmlLang(next)
      document.documentElement.dir = htmlDir(next)
      setLang(next)
    })
    const offDirtyQuery = window.latexApi.onDirtyQuery(() =>
      [...docsRef.current.values()].some(isDirty),
    )
    const offClose = window.latexApi.onCloseSaveRequest(() => {
      void saveAllRef.current().then((ok) => window.latexApi.sendCloseSaveResult(ok))
    })
    const offSave = window.latexApi.onSaveRequest(() => {
      void saveActiveRef.current()
    })
    const onFocus = () => {
      void checkExternalRef.current()
    }
    const onKey = (event: KeyboardEvent) => {
      if (!(event.ctrlKey || event.metaKey) || event.altKey || event.isComposing) return
      const key = event.key.toLowerCase()
      const target = event.target instanceof Element ? event.target : null
      if (!event.shiftKey && (key === 'f' || key === 'h') && !modalRef.current && target?.closest('.main-pane') && !target.closest('.conflict')) {
        event.preventDefault()
        findRef.current(key === 'f' ? 'find' : 'replace')
        return
      }
      if (key === 's') {
        event.preventDefault()
        if (event.shiftKey) void saveAllRef.current()
        else void saveActiveRef.current()
      }
    }
    window.addEventListener('focus', onFocus)
    window.addEventListener('keydown', onKey, true)
    return () => {
      alive = false
      invalidatePending()
      offLanguage()
      offDirtyQuery()
      offClose()
      offSave()
      window.removeEventListener('focus', onFocus)
      window.removeEventListener('keydown', onKey, true)
    }
    // 启动监听器通过引用调用当前操作。
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])
  useEffect(() => {
    const jump = pendingJump.current
    if (!jump || jump.fileId !== activeId) return
    pendingJump.current = null
    scheduleSourceJump(jump)
  }, [activeId, activeDoc?.generation, scheduleSourceJump])

  const dirty = [...docsRef.current.values()].some(isDirty)
  const hasWorkspaceAction = !busy && !loading && !savingRef.current.size
  const canManage = hasWorkspaceAction && workspace?.mode === 'directory' && !compiling && !compilerSetup
  const canEdit = !!activeDoc?.state && !activeDoc.readOnlyReason && !busy
  const latexSource = canEdit && !!activeFile && /\.(?:tex|ltx|sty|cls)$/i.test(activeFile.relativePath)
  const setMainFile = (id: string) => {
    if (compileSnapshotRef.current.compiling || busy) return
    if (id !== rootId && previewDocument) setPreviewOutdated(true)
    setChosenRoot(id)
  }
  const reconcileProject = (next: LatexWorkspace) => {
    const known = new Map(next.files.map((file) => [file.id, file]))
    for (const [id, doc] of docsRef.current) {
      const file = known.get(id)
      if (file) doc.file = file
      else if (!isDirty(doc)) docsRef.current.delete(id)
    }
    const remaining = tabsRef.current.filter((id) => docsRef.current.has(id))
    setTabsNow(remaining)
    if (activeRef.current && !remaining.includes(activeRef.current)) setActiveNow(remaining.at(-1) ?? null)
    syncRequest.current++
    openSerial.current++
    setOpening(false)
    setWorkspaceNow(next)
    contentSerial.current++
    autoQueue.current.reset()
    clearBuild()
    resetIndex()
    scanProject(next)
    publish()
  }
  const runProjectOperation = async <T,>(callback: () => Promise<T>, allowDirty = true): Promise<T | undefined> => {
    if (switching.current || projectOperation.current || savingRef.current.size || compileSnapshotRef.current.compiling || compilerSetupRef.current) return
    if (!allowDirty && [...docsRef.current.values()].some(isDirty)) {
      setNotice({ key: 'dirtyMutation' })
      return
    }
    projectOperation.current = true
    setBusy(true)
    try { return await callback() }
    catch (error) { setNotice({ key: 'operationError', detail: errorText(error) }); return undefined }
    finally { projectOperation.current = false; setBusy(false) }
  }
  const submitFileDialog = async (path: string) => {
    const current = fileDialog
    if (!current || workspaceRef.current?.mode !== 'directory') return
    const succeeded = await runProjectOperation(async () => {
      const api = window.latexApi
      let created: string | undefined
      let result
      if (current.action === 'create') {
        const file = await api.createFile(path, current.text)
        result = file
        if (file.ok) created = file.fileId
      } else if (current.action === 'directory') result = await api.createDirectory(path)
      else if (current.action === 'rename' && current.fileId) result = await api.renameFile(current.fileId, path)
      else if (current.action === 'delete' && current.fileId) result = await api.deleteFile(current.fileId)
      else return false
      if (!result.ok) {
        setNotice({ key: result.reason === 'exists' ? 'copyExists' : 'operationError', detail: result.message ?? result.reason })
        return false
      }
      reconcileProject(result.workspace)
      if (created) {
        if (current.makeRoot && /\.(?:tex|ltx)$/i.test(path)) setChosenRoot(created)
        await openFile(created)
        showSource()
      }
      return true
    }, current.action !== 'delete')
    if (succeeded === true) setFileDialog(null)
    else throw new Error(s.operationError)
  }
  const importAsset = async (folder?: string): Promise<string | null> => {
    const path = await runProjectOperation(async () => {
      const result = await window.latexApi.importAsset(folder)
      if (result.ok) {
        reconcileProject(result.workspace)
        return result.relativePath
      }
      if (result.reason !== 'cancelled') setNotice({ key: 'operationError', detail: result.message ?? result.reason })
      return null
    })
    return typeof path === 'string' ? path : null
  }
  const exportZip = async () => {
    if (switching.current || projectOperation.current || savingRef.current.size) return
    if (!(await saveAll())) return
    await runProjectOperation(async () => {
      const result = await window.latexApi.exportZip()
      if (result.ok) setNotice({ key: 'zipExported' })
      else if (result.reason !== 'cancelled') setNotice({ key: 'operationError', detail: result.message ?? result.reason })
    }, false)
  }
  const beginInsert = (action: InsertAction) => {
    insertBinding.current = { project: projectSerial.current, fileId: activeRef.current }
    setInsertDialog(action)
  }
  const bindingMatches = () => insertBinding.current?.project === projectSerial.current && insertBinding.current.fileId === activeRef.current
  const insertSnippet = (snippet: string) => {
    if (!bindingMatches() || !canEdit) return
    if (editorRef.current?.insertText(snippet)) {
      setInsertDialog(null)
      showSource()
    }
  }
  const insertBibliography = (snippet: string) => {
    if (!bindingMatches()) return
    const [entry] = parseBibTex(snippet)
    if (!entry) return
    const duplicate = index.bibliography.some((item) => item.key === entry.key) || [...docsRef.current.values()].some((doc) =>
      doc.state && doc.state.doc.length <= 500_000 && /\.bib$/i.test(doc.file?.relativePath ?? '') && parseBibTex(doc.state.doc.toString()).some((item) => item.key === entry.key))
    if (duplicate) { setNotice({ key: 'bibAlreadyExists' }); return }
    if (canEdit && /\.bib$/i.test(activeFile?.relativePath ?? '')) {
      const view = editorRef.current?.getView()
      if (!view || view.state.readOnly) return
      const end = view.state.doc.length
      view.dispatch({ changes: { from: end, insert: `${end ? '\n\n' : ''}${snippet}\n` }, userEvent: 'input' })
      setInsertDialog(null)
      showSource()
    } else if (canManage) {
      setInsertDialog(null)
      setFileDialog({ action: 'create', path: 'references.bib', text: `${snippet}\n` })
    } else setNotice({ key: 'bibliographyTarget' })
  }
  const askAgent = (diagnostic?: LatexDiagnostic) => {
    const diagnostics = diagnostic ? [diagnostic] : (compileResult?.diagnostics.filter((item) => item.severity === 'error') ?? []).slice(0, 12)
    if (!diagnostics.length && compileResult?.status !== 'failed' && compileResult?.status !== 'timed_out') return
    setQuote(null)
    if (compactWorkspace) setSidebarPanel(null)
    setAgentOpen(true)
    setAgentDraft({ nonce: ++agentDraftNonce.current, autoRun: true, status: compileResult?.status, diagnostics: diagnostics.map((item) => ({
      severity: item.severity, filePath: workspaceRef.current?.files.find(f => f.id === item.fileId)?.relativePath, message: item.message.slice(0, 500), ...(item.line ? { line: item.line } : {}), ...(item.column ? { column: item.column } : {}),
    })) })
  }
  const reasonText = (reason: LatexReadOnlyReason): string => {
    if (reason === 'resource') return s.resource
    if (reason === 'unsupported-encoding') return s.encoding
    if (reason === 'mixed-line-endings') return s.mixed
    return s.tooLarge
  }
  const pathOf = (id: string) =>
    entries.get(id)?.relativePath ?? docsRef.current.get(id)?.file?.relativePath ?? id
  const modalMessage =
    modal?.kind === 'close'
      ? s.closeChanges
      : (modal?.kind === 'switch' || modal?.kind === 'import')
        ? s.switchChanges
        : modal?.kind === 'reload'
          ? s.reloadConfirm
          : s.overwriteConfirm
  const modalTitle =
    modal?.kind === 'close'
      ? s.closeTitle
      : (modal?.kind === 'switch' || modal?.kind === 'import')
        ? s.switchTitle
        : modal?.kind === 'reload'
          ? s.reload
          : s.overwrite
  const toggleSidebar = (panel: SidebarPanel) => {
    const opening = sidebarPanel !== panel
    if (opening && compactWorkspace) setAgentOpen(false)
    setSidebarPanel(opening ? panel : null)
  }
  const toggleAgent = () => {
    if (!agentOpen && compactWorkspace) setSidebarPanel(null)
    setAgentOpen((value) => !value)
  }
  const effectiveView = compactDocument && documentView === 'split' ? 'source' : documentView
  const compileLabels: Record<LatexCompileResult['status'], string> = {
    success: s.compileSuccess,
    failed: s.compileFailed,
    cancelled: s.compileCancelled,
    superseded: s.compileSuperseded,
    timed_out: s.compileTimeout,
    stale: s.compileStale,
    unavailable: s.compilerUnavailable,
    capacity: s.compileCapacity,
  }
  const compilerLabels: Record<LatexCompilerStatus['state'], string> = {
    'not-found': s.compilerUnavailable,
    'ready-to-prepare': s.compilerPreparing,
    preparing: s.compilerPreparing,
    ready: s.compilerReady,
    failed: s.compilerError,
    unsupported: s.compilerUnsupported,
  }
  const compileStatusText = compiling
    ? s.compiling
    : compilerSetup
      ? s.compilerPreparing
      : compilerStatus?.state === 'ready' && compileResult
        ? compileLabels[compileResult.status]
        : compilerStatus
          ? compilerLabels[compilerStatus.state]
          : s.compilerChecking
  const compileStatusDetail =
    compilerStatus?.state === 'ready' ? compileResult?.message : compilerStatus?.message

  const dismissCompilerPrompt = () => {
    setShowCompilerPrompt(false)
    requestAnimationFrame(() => compilerSetupButton.current?.focus())
  }

  const sourceState = activeDoc?.state
  const cursorOffset = sourceState?.selection.main.head
  const canFormat = latexSource && !composing && effectiveView !== 'pdf'
  const activeFormats = useMemo(() => {
    const range = sourceState?.selection.main
    return canFormat && sourceState && range ? detectActiveLatexFormats(sourceState.doc, range.from, range.to) : new Set<LatexFormatAction>()
  }, [canFormat, sourceState])
  const onFormat = (action: LatexFormatAction) => { if (canFormat) editorRef.current?.applyFormat(action) }
  const hasMapping = !!displayedBuild && previewDocument?.buildId === displayedBuild && previewDocument.hasSynctex !== false
  const syncReady = hasMapping && !previewOutdated
  const syncState = previewOutdated ? s.syncStale : syncReady ? formatLabel(lang, 'syncReady') : !displayedBuild ? s.syncBuildFirst : s.syncUnavailable
  const syncTip = syncReady ? formatLabel(lang, 'syncSourceHint') : syncState
  const insertQuote = () => {
    const view = editorRef.current?.getView()
    const range = view?.state.selection.main
    if (!view || !range || range.empty || composingRef.current) return
    const focusToken = authority.current?.captureFocus(true)
    if (!focusToken) return
    setQuote({ version: quoteVersion, key: focusToken, focusToken, text: view.state.sliceDoc(range.from, range.to) })
    openSelectionAgent()
  }
  const openSelectionAgent = () => {
    if (compactWorkspace) setSidebarPanel(null)
    setAgentOpen(true)
    setAgentDraft({ nonce: ++agentDraftNonce.current, diagnostics: [], selectionQuestion: true })
  }
  const cursorLine = sourceState && cursorOffset !== undefined ? sourceState.doc.lineAt(cursorOffset) : undefined
  const cursor = cursorLine && cursorOffset !== undefined ? `${s.line} ${cursorLine.number}, ${s.column} ${cursorOffset - cursorLine.from + 1}` : undefined
  const disabled = !!modal || showCompilerPrompt || !!fileDialog || (!!insertDialog && insertDialog !== 'symbols') || !!renameRequest || busy
  syncAllowed.current = syncReady && !disabled && !composing && effectiveView === 'split' && !sourceMenu
  const authority = useRef<ReturnType<typeof createLatexLiveAuthority> | null>(null)
  const authoritySnapshot = () => {
    const state = compileSnapshotRef.current, result = state.compileResult
    const diagnosticsCurrent = diagnosticsAreCurrent(), pendingAutoCompile = autoEnabled.current && autoQueue.current.pending
    const build = previewDocumentRef.current
    const stalePreview = !!build && (state.previewOutdated || !diagnosticsCurrent || result?.status !== 'success' || result.buildId !== build.buildId)
    const compileState: AgentCompileState = state.compiling ? 'compiling' : pendingAutoCompile ? 'pending-debounce' :
      !result ? 'idle' : result.status === 'success' && diagnosticsCurrent ? 'ready' : result.status === 'stale' ? 'idle' : result.status === 'success' ? 'idle' : 'failed'
    return { result, build, diagnosticsCurrent, pendingAutoCompile, compileState, stalePreview, serial: state.compileSerial }
  }
  const readVisual = async <T,>(inspect: (build: NonNullable<typeof previewDocument>) => Promise<T>, empty: T) => {
    const start = authoritySnapshot(), project = projectSerial.current, version = contentSerial.current
    const read = start.build ? await inspect(start.build) : empty
    const end = authoritySnapshot()
    if (project !== projectSerial.current || version !== contentSerial.current || start.build !== end.build || start.serial !== end.serial || start.stalePreview !== end.stalePreview)
      throw new AgentWorkspaceAuthorityError('REVISION_CONFLICT', '读取 PDF 时项目、源码或构建已改变。')
    return { ...read, documentKind: 'latex' as const, buildId: start.build?.buildId, compileState: end.compileState, stalePreview: end.stalePreview }
  }
  const compileAndWait = async ({ waitOnly = false, timeoutMs = 90000 }: { waitOnly?: boolean; timeoutMs?: number } = {}) => {
    if (!Number.isSafeInteger(timeoutMs) || timeoutMs <= 0 || timeoutMs > 300000) throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', '编译等待时间应为 1–300000 毫秒。')
    const project = projectSerial.current, state = compileSnapshotRef.current
    const version = contentSerial.current, root = rootIdRef.current
    let timer: ReturnType<typeof setTimeout> | undefined
    let wake: (() => void) | undefined
    let expired = false
    const report = async () => {
      let job = state.currentJob
      if (!job && !waitOnly && !compilerStatusRef.current?.available) {
        const phase = compilerStatusRef.current?.state
        if (phase !== 'unsupported' && !compilerSetupRef.current) {
          // Subscribe before rechecking a missing installation. Preparation finishes via IPC.
          await new Promise<void>((resolve) => {
            wake = resolve
            compilerWaiters.current.add(resolve)
            if (phase === 'not-found' || phase === 'failed') refreshCompiler.current()
          })
          if (expired) return
          if (project !== projectSerial.current) throw new AgentWorkspaceAuthorityError('HOST_EPOCH_STALE', '等待编译器期间项目已切换。')
          if (version !== contentSerial.current || root !== rootIdRef.current)
            throw new AgentWorkspaceAuthorityError('REVISION_CONFLICT', '等待编译器期间源码或主文件已改变。')
        }
        const status = compilerStatusRef.current
        if (!status?.available) return {
          status: 'unavailable', compilerState: status?.state, diagnostics: [], diagnosticsCurrent: false,
          message: status?.message || (status?.state === 'not-found' ? s.compilerPromptDescription : status ? compilerLabels[status.state] : s.compilerChecking),
          stalePreview: !!previewDocumentRef.current, compileState: 'failed',
        }
        job = state.currentJob
      }
      if (!job && !waitOnly) {
        if (!rootIdRef.current) throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', s.selectMainFile)
        if (authorityDepsRef.current.writeBlocked() || switching.current || projectOperation.current || savingRef.current.size || compilerSetupRef.current)
          throw new AgentWorkspaceAuthorityError('HOST_UNAVAILABLE', '请先结束当前编辑、保存或项目操作。')
        const serial = state.compileSerial
        job = compile('manual', true)
        if (state.compileSerial === serial) throw new AgentWorkspaceAuthorityError('REVISION_CONFLICT', s.compileConflict)
      }
      if (job) await job
      if (project !== projectSerial.current) throw new AgentWorkspaceAuthorityError('HOST_EPOCH_STALE', '编译等待期间项目已切换。')
      const current = authoritySnapshot(), result = current.result
      const visual = await readVisual(pdfMetadata, { pageCount: 0, pages: [] })
      return { status: result?.status ?? current.compileState, message: result?.message, diagnostics: result?.diagnostics.slice(0, 100) ?? [], diagnosticsCurrent: current.diagnosticsCurrent,
        buildId: result?.buildId, previewBuildId: visual.buildId, pageCount: visual.pageCount, stalePreview: visual.stalePreview, compileState: visual.compileState }
    }
    try { return await Promise.race([report(), new Promise<never>((_, reject) => { timer = setTimeout(() => reject(new AgentWorkspaceAuthorityError('TIMEOUT', '等待编译结果超时；未取消正在运行的编译。')), timeoutMs) })]) }
    finally {
      expired = true
      clearTimeout(timer)
      if (wake) compilerWaiters.current.delete(wake)
    }
  }
  const authorityDeps = {
    workspace: () => workspaceRef.current,
    activeFileId: () => activeRef.current,
    version: () => JSON.stringify([projectSerial.current, openSerial.current, contentSerial.current, saveSerial.current]),
    switching: () => switching.current || projectOperation.current,
    writeBlocked: () => !!modalRef.current || disabled || composingRef.current,
    ensureBuffer: ensureAgentBuffer,
    dirtyIds: () => [...docsRef.current].filter(([, doc]) => doc.dirty).map(([id]) => id),
    openTabs: () => tabsRef.current,
    rootCandidates: () => rootCandidates.length ? rootCandidates : rootFiles.map(f => f.id),
    applyTo: (id: string, state: EditorState, changes: readonly { from: number; to: number; insert: string }[], selection?: { anchor: number; head: number }) => {
      const doc = docsRef.current.get(id)
      if (!doc || doc.state !== state || doc.readOnlyReason || doc.conflict || doc.diskError || savingRef.current.has(id)) return false
      const view = editorRef.current?.getView()
      if (activeRef.current === id && view && sameSourceBuffer(view.state, state)) return editorRef.current!.applyAtomicChanges(state, changes, selection)
      const transaction = state.update({ changes, ...(selection ? { selection: EditorSelection.range(selection.anchor, selection.head) } : {}), annotations: [isolateHistory.of('full'), Transaction.userEvent.of('input.agent')] })
      onEditRef.current(id, transaction.state, transaction.docChanged, 'other', false)
      if (!tabsRef.current.includes(id)) setTabsNow([...tabsRef.current, id])
      if (!activeRef.current) { setActiveNow(id); showSource() }
      return doc.state === transaction.state
    },
    buffer: (id: string) => {
      const doc = docsRef.current.get(id)
      if (!doc?.state) return undefined
      return {
        state: doc.state, diskRevision: doc.revision, generation: doc.generation, dirty: doc.dirty, savedText: doc.savedDoc?.toString() ?? doc.savedText,
        writable: !doc.readOnlyReason && !doc.conflict && !doc.diskError && !savingRef.current.has(id),
      }
    },
    rootFileId: () => rootIdRef.current,
    canSetRoot: () => !compileSnapshotRef.current.compiling && !compilerSetupRef.current && !busy && !savingRef.current.size,
    setRoot: (id: string) => { if (id !== rootIdRef.current) { if (previewDocumentRef.current) setPreviewOutdated(true); rootIdRef.current = id; setChosenRoot(id) } },
    compiler: () => compilerStatusRef.current,
    diagnostics: () => ({ result: compileSnapshotRef.current.compileResult, stale: !diagnosticsAreCurrent(), compiling: compileSnapshotRef.current.compiling }),
    syncForward: async (fileId: string, line: number, column: number) => {
      const start = authoritySnapshot(), doc = docsRef.current.get(fileId)?.state?.doc
      if (!start.build?.hasSynctex || !doc) return { status: 'unavailable' }
      if (start.stalePreview) return { status: 'stale' }
      if (line > doc.lines || column > doc.line(line).length + 1) return { status: 'not-found' }
      const revision = await syncSourceRevision(doc)
      if (start.build !== previewDocumentRef.current || doc !== docsRef.current.get(fileId)?.state?.doc || authoritySnapshot().stalePreview) return { status: 'stale' }
      const result = await window.latexApi.synctexForward({ buildId: start.build.buildId, fileId, line, column, revision })
      return start.build === previewDocumentRef.current && !authoritySnapshot().stalePreview ? result : { status: 'stale' }
    },
    syncInverse: async (page: number, x: number, y: number) => {
      const start = authoritySnapshot(), project = workspaceRef.current
      if (!start.build?.hasSynctex || !project) return { status: 'unavailable' }
      if (start.stalePreview) return { status: 'stale' }
      const result = await window.latexApi.synctexInverse({ buildId: start.build.buildId, page, x, y })
      if (start.build !== previewDocumentRef.current || project !== workspaceRef.current || authoritySnapshot().stalePreview) return { status: 'stale' }
      if (result.status !== 'ok') return result
      const file = project.files.find(f => f.id === result.fileId && f.kind === 'text' && /\.(?:tex|ltx|bib|cls|sty|bst|def|cfg|dtx|ins)$/i.test(f.relativePath))
      if (!file) return { status: 'not-found' }
      const doc = docsRef.current.get(file.id)?.state?.doc, disk = doc ? undefined : await window.latexApi.readFile(file.id)
      const text = doc ?? disk?.text
      if (text == null || disk?.readOnlyReason || result.revision !== await syncSourceRevision(text) || start.build !== previewDocumentRef.current || project !== workspaceRef.current || authoritySnapshot().stalePreview) return { status: 'stale' }
      return { status: 'ok', filePath: file.relativePath, line: result.line, column: result.column }
    },
    compileAndWait,
    visualStatus: () => readVisual(pdfMetadata, { pageCount: 0, pages: [] }),
    capturePages: (input: AgentVisualCaptureRequest) => {
      if (!previewDocumentRef.current) throw new AgentWorkspaceAuthorityError('HOST_UNAVAILABLE', '当前没有可读取的 PDF 构建。')
      return readVisual(build => capturePdfPages(build, input.pages, input.dpi), { pageCount: 0, pages: [] })
    },
    index: () => ({ complete: index.complete, sections: index.sections.map(({ fileId, title, level, from }) => ({ fileId, title, level, from })), labels: index.labels.map((item) => item.name), bibKeys: index.bibliography.map((item) => item.key) }),
    readFile: (id: string) => window.latexApi.readFile(id),
    apply: (state: EditorState, edits: readonly { from: number; to: number; insert: string }[], range?: { anchor: number; head: number }) =>
      editorRef.current?.applyAtomicChanges(state, edits, range) ?? false,
    quoteLabel: () => latexSelectionLabel(lang),
  }
  const authorityDepsRef = useRef(authorityDeps)
  authorityDepsRef.current = authorityDeps
  const agentProjectId = workspace?.projectId
  useLayoutEffect(() => {
    const workspaceBridge = (window as Window & { agentWorkspace?: AgentWorkspaceApi }).agentWorkspace
    if (!agentProjectId || !workspaceBridge) return
    const live = createLatexLiveAuthority({
      workspace: () => {
        const project = authorityDepsRef.current.workspace()
        return project?.projectId === agentProjectId ? project : null
      },
      activeFileId: () => authorityDepsRef.current.activeFileId(),
      version: () => authorityDepsRef.current.version(),
      switching: () => authorityDepsRef.current.switching(),
      writeBlocked: () => authorityDepsRef.current.writeBlocked(),
      buffer: (id) => authorityDepsRef.current.buffer(id),
      openTabs: () => authorityDepsRef.current.openTabs(), rootCandidates: () => authorityDepsRef.current.rootCandidates(),
      ensureBuffer: id => authorityDepsRef.current.ensureBuffer(id), dirtyIds: () => authorityDepsRef.current.dirtyIds(),
      applyTo: (id, state, edits, range) => authorityDepsRef.current.applyTo(id, state, edits, range),
      rootFileId: () => authorityDepsRef.current.rootFileId(),
      canSetRoot: () => authorityDepsRef.current.canSetRoot(),
      setRoot: id => authorityDepsRef.current.setRoot(id),
      compiler: () => authorityDepsRef.current.compiler(),
      diagnostics: () => authorityDepsRef.current.diagnostics(),
      syncForward: (id, line, column) => authorityDepsRef.current.syncForward(id, line, column),
      syncInverse: (page, x, y) => authorityDepsRef.current.syncInverse(page, x, y),
      compileAndWait: input => authorityDepsRef.current.compileAndWait(input),
      visualStatus: () => authorityDepsRef.current.visualStatus(),
      capturePages: input => authorityDepsRef.current.capturePages(input),
      index: () => authorityDepsRef.current.index(),
      readFile: (id) => authorityDepsRef.current.readFile(id),
      apply: (state, edits, range) => authorityDepsRef.current.apply(state, edits, range),
      quoteLabel: () => authorityDepsRef.current.quoteLabel(),
    })
    authority.current = live
    // 逻辑切换只撤下旧监听，不通知主进程终止可能已更新的绑定。
    // 窗口销毁、崩溃或导航仍由主进程收口。
    const off = registerAgentWorkspaceAuthority(workspaceBridge, live.handler)
    return () => {
      authority.current = null
      live.dispose()
      off()
    }
  }, [agentProjectId])
  const captureAgentFocus = useCallback(() => authority.current?.captureFocus(), [])
  const sidebarMax = Math.max(170, Math.min(390, Math.floor(windowWidth * 0.31)))
  const drawerMax = Math.max(84, Math.min(420, Math.floor(workspaceHeight * 0.45)))
  const persistAutoCompile = () => { localStorage.setItem('latex.autoCompile', autoCompile ? '0' : '1'); setAutoCompile(!autoCompile) }
  const swapPanes = () => {
    setPdfFirst(previous => !previous)
    setSplitSize(previous => 100 - previous)
    setSwapping(true)
  }
  const paneHandle = (pane: 'source' | 'pdf') => {
    if (effectiveView !== 'split') return null
    const other = pane === 'pdf' ? 'source' : 'pdf'
    const overOther = (x: number, y: number) => {
      const box = document.getElementById(`latex-${other}-pane`)?.getBoundingClientRect()
      return !!box && x >= box.left && x <= box.right && y >= box.top && y <= box.bottom
    }
    return <button type="button" className="icon-button latex-pane-drag-handle" data-testid={`latex-drag-${pane}`} title={s.dragToReorder} aria-label={s.dragToReorder}
      onKeyDown={event => { if (event.key === 'Enter' || event.key === ' ') { event.preventDefault(); swapPanes() } }}
      onPointerDown={event => {
        if (event.button !== 0 || !event.isPrimary) return
        event.currentTarget.setPointerCapture(event.pointerId)
        paneDrag.current = { id: event.pointerId, x: event.clientX, y: event.clientY }
      }} onPointerMove={event => {
        const start = paneDrag.current
        if (start?.id === event.pointerId) setDropTarget(Math.hypot(event.clientX-start.x, event.clientY-start.y) > 10 && overOther(event.clientX, event.clientY) ? other : null)
      }} onPointerUp={event => {
        const start = paneDrag.current
        if (start?.id !== event.pointerId) return
        const swap = Math.hypot(event.clientX-start.x, event.clientY-start.y) > 10 && overOther(event.clientX, event.clientY)
        paneDrag.current = null; setDropTarget(null)
        if (swap) swapPanes()
      }} onLostPointerCapture={() => { paneDrag.current = null; setDropTarget(null) }}><GripVertical size={14} aria-hidden="true" /></button>
  }
  const expandSidebar = !sidebarPanel && <button type="button" className="icon-button" data-testid="latex-sidebar-expand" title={s.expandSidebar} aria-label={s.expandSidebar} aria-controls="latex-project-sidebar" aria-expanded="false" onClick={() => toggleSidebar(lastSidebarPanel.current)}><PanelLeftOpen size={16} aria-hidden="true" /></button>
  const renderConflict = activeDoc && (activeDoc.conflict || activeDoc.diskError) ? (
    <div className="conflict" role="alert">
      <V2Icon name="warning" size={17} /><span>{activeDoc.diskError ? s.externalUnreadable : s.externalChange}</span>
      <div>
        {activeDoc.conflict && <button onClick={() => setModal({ kind: 'reload', fileId: activeDoc.fileId })}>{s.reload}</button>}
        <button onClick={() => void saveCopy(activeDoc.fileId)}>{s.saveCopy}</button>
        {activeDoc.conflict && <button onClick={() => setModal({ kind: 'overwrite', fileId: activeDoc.fileId })}>{s.overwrite}</button>}
      </div>
    </div>
  ) : undefined

  return (
    <div className="latex-app">
      <LatexRibbon s={s} lang={lang} inert={disabled} canFormat={canFormat} activeFormats={activeFormats} onFormat={onFormat}
        dirty={!!activeDoc?.dirty} syncTip={syncTip}
        canSave={canEdit && !savingRef.current.has(activeId ?? '')} canEdit={canEdit} canInsert={latexSource}
        canUndo={canEdit && !!sourceState && undoDepth(sourceState) > 0} canRedo={canEdit && !!sourceState && redoDepth(sourceState) > 0}
        canCompile={hasWorkspaceAction && !composing && !compiling && !compilerSetup && !!rootId && !!compilerStatus?.available}
        compiling={compiling} canSync={!!displayedBuild && !!sourceState && effectiveView !== 'pdf'}
        canManage={canManage} canExport={hasWorkspaceAction && !!workspace && !compiling && workspace.mode !== 'untitled'} canOpen={hasWorkspaceAction}
        canSetup={!compilerSetup && !compiling && compilerStatus?.state !== 'preparing' && compilerStatus?.state !== 'unsupported'}
        setupRef={compilerSetupButton} setupTitle={compilerStatus?.message} autoCompile={autoCompile} autoCompileDisabled={compilerStatus?.state === 'unsupported'}
        roots={rootFiles} rootId={rootId} onRoot={setMainFile} view={effectiveView} splitDisabled={compactDocument}
        sidebarPanel={sidebarPanel} agentOpen={agentOpen} drawerOpen={drawerOpen} wrap={lineWrapping} math={mathHover} fontSize={fontSize}
        onFontSize={setFontSize} onView={setDocumentView} onSidebar={toggleSidebar} onInsert={beginInsert}
        onSave={() => void saveActiveRef.current()} onSaveAll={() => void saveAll()} onUndo={() => editorRef.current?.undo()} onRedo={() => editorRef.current?.redo()}
        onOpen={() => requestFolder()} onImportZip={() => requestFolder(true)} onExportZip={() => void exportZip()}
        onFind={() => requestFind('find')} onReplace={() => requestFind('replace')} onComment={() => editorRef.current?.toggleComment()}
        onCompile={() => void compile()} onCancel={cancelCompile} onSync={() => void syncForward()} onSetup={() => void setupCompiler()}
        onAutoCompile={persistAutoCompile} onAgent={toggleAgent} onDrawer={() => setDrawerOpen((value) => !value)}
        onWrap={() => setLineWrapping((value) => !value)} onMath={() => setMathHover((value) => !value)} />
      {notice && <div className="notice" role="status"><span>{s[notice.key]}{notice.detail ? `: ${notice.detail}` : ''}</span>
        <button aria-label={s.closeFile} onClick={() => setNotice(null)}><V2Icon name="close" size={15} /></button></div>}
      <div className={`latex-workbench${resizingPanel ? ' is-resizing' : ''}`} ref={surfaceRef} inert={disabled}>
        <div className="workspace app-main">
          <div className={`latex-sidebar-dock${sidebarPanel ? '' : ' is-collapsed'}`} inert={!sidebarPanel} style={{ '--latex-sidebar-w': `${Math.min(sidebarSize, sidebarMax)}px` } as CSSProperties}>
            <LeftSidebar key={workspace?.projectId} s={s} panel={sidebarPanel ?? lastSidebarPanel.current} workspace={workspace} index={index}
              partial={indexPartial || indexInputPartial || !index.complete} activeId={activeId} rootId={rootId}
              canManage={canManage} canDelete={canManage && !dirty} canCite={latexSource} disabled={!hasWorkspaceAction || compiling}
              width={Math.min(sidebarSize, sidebarMax)} isDirty={(id) => docsRef.current.get(id)?.dirty ?? false} pathOf={pathOf}
              onPanel={setSidebarPanel} onClose={() => setSidebarPanel(null)} onOpen={(id, from, revision) => {
                if (from !== undefined && revision !== undefined) {
                  void openFile(id, { isCurrent: () => true, offset: async (doc) => indexDocRevision(doc) === revision ? from : null })
                } else { showSource(); void openFile(id, from) }
              }} onRefresh={() => void refresh()} onRoot={setMainFile}
              onAction={(action, path, fileId) => setFileDialog({ action, path, fileId })} onImport={(path) => void importAsset(path)}
              onCite={(key) => { if (editorRef.current?.insertText(`\\cite{${key}}`)) showSource() }} />
          </div>
          {sidebarPanel && <PanelResizer axis="horizontal" label={s.resizeSidebar} size={Math.min(sidebarSize, sidebarMax)} min={170} max={sidebarMax} controls="latex-project-sidebar" onResize={setSidebarSize} onDragStateChange={setResizingPanel} />}
          <div className={`latex-document-area is-${effectiveView}${swapping ? ' is-swapping' : ''}`} onAnimationEnd={event => { if (event.animationName === 'latex-pane-settle') setSwapping(false) }} ref={documentRef} style={{ '--latex-source-ratio': `${splitSize}%` } as CSSProperties}>
            {(() => {
              const source = <EditorPane key="source" s={s} dropTarget={dropTarget === 'source'} paneClass={pdfFirst ? 'latex-split-second' : 'latex-split-first'} headerControls={<>{effectiveView !== 'pdf' && expandSidebar}{paneHandle('source')}</>} hidden={effectiveView === 'pdf'} activeId={activeId} tabs={tabs.map((id) => {
              const doc = docsRef.current.get(id)
              return { id, name: (entries.get(id) ?? doc?.file)?.name || s.unnamedFile, path: pathOf(id), dirty: !!doc?.dirty, saving: savingRef.current.has(id) }
            })} onOpen={(id) => void openFile(id)} onClose={closeTab} finding={findRequest}
              onCloseFind={() => { setFindRequest(null); editorRef.current?.getView()?.focus() }} findTarget={sourceState ? findTarget : null}
              syncStatus={syncState} syncReady={syncReady}
              conflict={renderConflict} readOnly={activeDoc?.readOnlyReason && sourceState ? reasonText(activeDoc.readOnlyReason) : undefined}
              status={activeDoc ? { path: pathOf(activeDoc.fileId), state: savingRef.current.has(activeDoc.fileId) ? s.saving : activeDoc.dirty ? s.unsaved : s.saved,
                readOnly: !!activeDoc.readOnlyReason, encoding: sourceState ? `UTF-8${activeDoc.hasBom ? ` · ${s.bom}` : ''}` : undefined,
                endings: sourceState ? `${s.lineEnding}: ${activeDoc.lineEnding.toUpperCase()}` : undefined, cursor,
                errors: diagnosticsAreCurrent() ? compileResult?.diagnostics.filter((item) => item.fileId === activeId && item.severity === 'error').length ?? 0 : 0,
              } : undefined}>
              {loading || (opening && !activeDoc) ? <div className="empty-state"><p>{loading ? s.loading : s.opening}</p></div>
                : activeDoc && sourceState ? <div className="latex-editor-host"
                  onMouseDownCapture={event => { if (event.button === 2 && (event.target as Element).closest('.cm-content')) event.preventDefault() }}
                  onContextMenuCapture={event => {
                    if (disabled || composingRef.current || !(event.target as Element).closest('.cm-content')) return
                    const view = editorRef.current?.getView(); if (!view) return
                    event.preventDefault(); event.stopPropagation()
                    const pos = view.posAtCoords({ x: event.clientX, y: event.clientY }), range = view.state.selection.main
                    if (pos !== null && (range.empty || pos < range.from || pos > range.to)) view.dispatch({ selection: { anchor: pos } })
                    setSourceMenu({ x: event.clientX, y: event.clientY, state: view.state })
                  }}
                  onBlur={(event) => { if (!event.currentTarget.contains(event.relatedTarget)) { if (composingRef.current) autoQueue.current.composition(false); composingRef.current = false; setComposing(false) } }}>
                  <SourceEditor ref={editorRef} fileId={activeDoc.fileId} state={sourceState} generation={activeDoc.generation}
                    fontSize={fontSize} mathHover={mathHover} lineWrapping={lineWrapping} formatEnabled={canFormat && !disabled}
                    completionAvailable={completionStatus.enabled && completionStatus.ready && latexSource && !disabled}
                    completionPaused={pausedCompletions.has(completionPauseKey(activeDoc.fileId))}
                    completionScopeKey={JSON.stringify([completionStatus.configKey, completionStatus.enabled, completionStatus.ready, activeDoc.readOnlyReason, activeDoc.conflict, activeDoc.diskError, disabled, completionDependencyKey(activeDoc.fileId)])}
                    completionLanguage={lang}
                    onToggleCompletion={() => setPausedCompletions(previous => {
                      const next = new Set(previous), key = completionPauseKey(activeDoc.fileId)
                      if (next.has(key)) next.delete(key); else next.add(key)
                      pausedCompletionsRef.current = next
                      return next
                    })}
                    documentRoot={activeDoc.fileId === rootId}
                    onFormatFailure={(reason) => setFormatNotice({ text: formatFailureLabel(lang, reason) })}
                     onAutoSync={queueAutoSync}
                    onSync={() => { if (disabled || composing) return false; if (displayedBuild) void syncForward(); else syncFailure('unavailable'); return true }}
                    onFormatBar={() => { if (!canFormat || disabled || sourceState.selection.main.empty) return false; setFormatBarFocus((n) => n + 1); return true }} />
                  {canFormat && !disabled && !sourceState.selection.main.empty && <FloatingFormatBar key={activeDoc.fileId} editor={editorRef} lang={lang}
                    selection={sourceState.selection} active={activeFormats} focusRequest={formatBarFocus} onFormat={onFormat} onAsk={openSelectionAgent} onSync={syncReady ? () => void syncForward() : undefined} />}
                  {sourceMenu && !disabled && <SourceContextMenu anchor={sourceMenu} editor={editorRef} lang={lang} undoLabel={s.undo} redoLabel={s.redo}
                    editable={canEdit} syncReady={syncReady} close={() => setSourceMenu(null)} onQuote={insertQuote} onSync={() => void syncForward()}
                     onRename={() => { const request = { fileId: activeDoc.fileId, offset: sourceMenu.state.selection.main.head, doc: sourceMenu.state.doc }; renameRequestRef.current = request; setRenameRequest(request) }}
                    onError={error => setNotice({ key: 'operationError', detail: errorText(error) })} />}
                   {formatNotice && <div className="latex-format-notice">
                     <span role="status">{formatNotice.text}</span>
                     <button type="button" aria-label={s.closeFile} onClick={() => setFormatNotice(null)}><V2Icon name="close" size={14} /></button>
                   </div>}
                </div> : activeDoc ? <div className="empty-state"><V2Icon name="file" size={34} /><p>{reasonText(activeDoc.readOnlyReason)}</p></div>
                : <div className="empty-state"><div className="empty-mark">T<span>E</span>X</div><strong>{s.noFile}</strong>
                  <button onClick={() => requestFolder()}><V2Icon name="folder-plus" size={16} />{s.openProject}</button>
                  {workspace?.mode === 'directory' && <button onClick={() => beginInsert('template')}><V2Icon name="file-code" size={16} />{s.template}</button>}
                </div>}
            </EditorPane>
              const separator = effectiveView === 'split' && <SplitResizer key="separator" lang={lang} value={splitSize} onChange={setSplitSize} min={15} max={85} hint={s.resetSplit} onDragStateChange={setResizingPanel} controls="latex-source-pane latex-pdf-pane" />
              const pdf = <div key="pdf" data-pane-drop-target={dropTarget === 'pdf' || undefined} className={`latex-pdf-pane ${pdfFirst ? 'latex-split-first' : 'latex-split-second'}`} id="latex-pdf-pane" hidden={effectiveView === 'source'}>
              <LatexPreview headerControls={<>{effectiveView === 'pdf' && expandSidebar}{paneHandle('pdf')}</>} layoutAction={effectiveView === 'split' && <button type="button" className="icon-button" data-testid="latex-swap-panes" title={s.swapPanes} aria-label={s.swapPanes} onClick={swapPanes}><ArrowLeftRight size={15} aria-hidden="true" /></button>} document={previewDocument} compiling={compiling} lang={lang} onExport={exportPdf} syncTarget={pdfSyncTarget}
                syncStatus={syncReady ? formatLabel(lang, 'syncPdfHint') : syncState} syncReady={syncReady}
                onSyncInverse={displayedBuild ? (position) => void syncInverse(position) : undefined}
                onDisplayed={(buildId) => { displayedBuildId.current = buildId; setDisplayedBuild(buildId) }} />
            </div>
              return pdfFirst ? [pdf, separator, source] : [source, separator, pdf]
            })()}
          </div>
          <LatexAgentDock key={agentProjectId} open={agentOpen} onClose={() => setAgentOpen(false)} lang={lang}
            selection={quote?.version === quoteVersion ? quote : null} onDismissSelection={() => setQuote(null)}
            draft={agentDraft} captureFocus={captureAgentFocus} onUndo={() => editorRef.current?.undo()} />
        </div>
        {drawerOpen && <PanelResizer axis="vertical" inverse label={s.resizeDrawer} size={Math.min(drawerSize, drawerMax)} min={84} max={drawerMax}
          controls="latex-drawer-content" onDragStateChange={setResizingPanel} onResize={setDrawerSize} />}
        <BottomDrawer s={s} open={drawerOpen} tab={drawerTab} onTab={(tab) => { setDrawerTab(tab); setDrawerOpen(true) }}
          onToggle={() => setDrawerOpen((value) => !value)} result={compileResult} status={compileStatusText} detail={compileStatusDetail}
          stalePreview={!!previewDocument && previewOutdated} staleDiagnostics={!!compileResult?.diagnostics.length && !diagnosticsAreCurrent()}
          canLocate={canLocateDiagnostic} repairFor={repairFor} onJump={jumpToDiagnostic} onAskAgent={askAgent} pathOf={pathOf} height={Math.min(drawerSize, drawerMax)} />
      </div>
      {fileDialog && <FileActionModal lang={lang} action={fileDialog.action} path={fileDialog.path} onClose={() => setFileDialog(null)} onSubmit={submitFileDialog} />}
      {renameRequest && <RenameDialog lang={lang} fileId={renameRequest.fileId} offset={renameRequest.offset} load={loadRename}
        apply={applyRenameFile} close={() => {
          renameSession.current = null; renameRequestRef.current = null; setRenameRequest(null)
          requestAnimationFrame(() => editorRef.current?.focus())
        }} />}
      {insertDialog === 'template' && <TemplateGalleryModal lang={lang} onClose={() => setInsertDialog(null)} onSelect={(template) => {
        setInsertDialog(null); setFileDialog({ action: 'create', path: 'main.tex', text: template.content, makeRoot: true })
      }} />}
      {insertDialog === 'symbols' && <div className="latex-symbol-anchor"><SymbolPickerPopover lang={lang} onClose={() => setInsertDialog(null)} onInsert={insertSnippet} /></div>}
      {insertDialog === 'table' && <TableWizardModal lang={lang} onClose={() => setInsertDialog(null)} onInsert={insertSnippet} />}
      {insertDialog === 'figure' && <FigureWizardModal lang={lang} onClose={() => setInsertDialog(null)} onInsert={insertSnippet}
        paths={workspace?.files.filter((file) => /\.(?:pdf|png|jpe?g|eps)$/i.test(file.relativePath)).map((file) => file.relativePath)} onImport={canManage ? () => importAsset() : undefined} />}
      {insertDialog === 'bib' && <BibEntryModal lang={lang} onClose={() => setInsertDialog(null)} onInsert={insertBibliography} />}
      {showCompilerPrompt && (
        <div className="dialog-scrim">
          <section
            className="dialog"
            role="dialog"
            aria-modal="true"
            aria-labelledby="latex-compiler-prompt-title"
            aria-describedby="latex-compiler-prompt-description"
            onKeyDown={(event) => {
              if (event.key === 'Escape') dismissCompilerPrompt()
            }}
          >
            <h2 id="latex-compiler-prompt-title">{s.compilerPromptTitle}</h2>
            <p id="latex-compiler-prompt-description">{s.compilerPromptDescription}</p>
            <div className="dialog-actions">
              <button onClick={dismissCompilerPrompt}>{s.later}</button>
              <button
                autoFocus
                className="primary-button"
                onClick={() => {
                  setShowCompilerPrompt(false)
                  void setupCompiler()
                }}
              >
                {s.compilerSetup}
              </button>
            </div>
          </section>
        </div>
      )}
      {modal && (
        <div
          className="dialog-scrim"
          onMouseDown={(event) => {
            if (event.target === event.currentTarget && !busy) setModal(null)
          }}
        >
          <section
            className="dialog"
            role="dialog"
            aria-modal="true"
            aria-labelledby="dialog-title"
            onKeyDown={(event) => {
              if (event.key === 'Escape' && !busy) setModal(null)
            }}
          >
            <h2 id="dialog-title">{modalTitle}</h2>
            <p>{modalMessage}</p>
            <div className="dialog-actions">
              <button autoFocus onClick={() => setModal(null)} disabled={busy}>
                {s.cancel}
              </button>
              {modal.kind === 'close' || modal.kind === 'switch' || modal.kind === 'import' ? (
                <>
                  <button
                    className="danger-button"
                    disabled={busy}
                    onClick={() => {
                      const current = modal
                      setModal(null)
                      if (current.kind === 'close') removeTab(current.fileId)
                      else void switchFolder(true, current.kind === 'import')
                    }}
                  >
                    {s.discard}
                  </button>
                  <button
                    className="primary-button"
                    disabled={busy}
                    onClick={() => {
                      const current = modal
                      setBusy(true)
                      void (current.kind === 'close' ? saveDoc(current.fileId) : saveAll())
                        .then(async (ok) => {
                          if (!ok) {
                            setModal(null)
                            return
                          }
                          setModal(null)
                          if (current.kind === 'close') removeTab(current.fileId)
                          else await switchFolder(false, current.kind === 'import')
                        })
                        .finally(() => setBusy(false))
                    }}
                  >
                    {modal.kind === 'close' ? s.save : s.saveAll}
                  </button>
                </>
              ) : (
                <button
                  className="primary-button"
                  disabled={busy}
                  onClick={() => {
                    const current = modal
                    const doc = docsRef.current.get(current.fileId)
                    if (!doc) {
                      setModal(null)
                      return
                    }
                    setBusy(true)
                    const action =
                      current.kind === 'reload'
                        ? window.latexApi.readFile(current.fileId).then((content) => {
                            if (docsRef.current.get(current.fileId) === doc)
                              replaceFromDisk(doc, content)
                          })
                        : saveDoc(current.fileId, doc.conflict?.revision).then(() => {})
                    void action
                      .catch((error) =>
                        setNotice({
                          key: current.kind === 'reload' ? 'fileError' : 'saveError',
                          detail: errorText(error),
                        }),
                      )
                      .finally(() => {
                        setBusy(false)
                        setModal(null)
                      })
                  }}
                >
                  {s.proceed}
                </button>
              )}
            </div>
          </section>
        </div>
      )}
    </div>
  )
}
