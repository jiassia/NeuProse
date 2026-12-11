import { execSync, spawn } from 'node:child_process'
import {
  constants,
  existsSync,
  lstatSync,
  mkdirSync,
  readFileSync,
  realpathSync,
  renameSync,
  rmSync,
  statSync,
  writeFileSync,
} from 'node:fs'
import { createHash, randomUUID } from 'node:crypto'
import { basename, dirname, extname, isAbsolute, join, relative, resolve, sep } from 'node:path'
import { appendFile, copyFile, mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { rendererUrl } from '@neuprose/electron-utils/renderer-scheme'
import { drainElectronAiSettingsWrites } from '@neuprose/electron-utils/ai-settings-main'
import {
  BrowserWindow,
  Menu,
  app,
  clipboard,
  dialog,
  ipcMain,
  nativeImage,
  nativeTheme,
  net,
  safeStorage,
  screen,
  session,
  shell,
  webContents,
} from 'electron'
import type { MenuItemConstructorOptions, NativeImage, WebContents } from 'electron'
import { homeDelivery } from './home-delivery'
import { createAccessPolicy } from './agent-access-policy'
import { homeFormatCopy } from './home-format-copy'
import { installZhihuWriting } from './zhihu-writing-ipc'
import { installHomeContinuity } from './home-continuity'
import { createHomeMarkdownOrganizer } from './home-markdown-organizer'
import { atomicWriteFile, createNewFile, publishExportCopy, type ShellPublication } from './atomic-write'
import { planExportTarget, publishNewBlank } from './export-target'
import { registerAiNamingIpc } from './ai-naming-service'
import { tabStripOverlay } from './title-bar-overlay'
import {
  focusSettingsOverlay,
  isSettingsOverlay,
  raiseSettingsOverlay,
  registerSettingsOverlayIpc,
  showSettingsOverlay,
} from './settings-overlay'
import { shellWindowBackground } from './window-background'
import {
  applyUiScaleTo,
  applyUiScaleToAll,
  changeUiScale,
  onUiScaleChanged,
  readUiScale,
} from './ui-scale'
import menuDocxIcon1x from './assets/menu-docx.png?asset'
import menuDocxIcon2x from './assets/menu-docx@2x.png?asset'
import menuXlsxIcon1x from './assets/menu-xlsx.png?asset'
import menuXlsxIcon2x from './assets/menu-xlsx@2x.png?asset'
import menuPptxIcon1x from './assets/menu-pptx.png?asset'
import menuPptxIcon2x from './assets/menu-pptx@2x.png?asset'
import menuPdfIcon1x from './assets/menu-pdf.png?asset'
import menuPdfIcon2x from './assets/menu-pdf@2x.png?asset'
import menuMdIcon1x from './assets/menu-md.png?asset'
import menuMdIcon2x from './assets/menu-md@2x.png?asset'
import menuHomeIcon1x from './assets/menu-home.png?asset'
import menuHomeIcon2x from './assets/menu-home@2x.png?asset'
import { createI18n, isLang, normalizeLang, setUiLang, type Lang } from '@neuprose/i18n'
import {
  DEFAULT_SAVE_DIR_KEY,
  DROP_OPEN_CHANNEL,
  appMenuLabels,
  appMenuTemplate,
  contextMenuLabels,
  editMenuTemplate,
  installContextMenu,
  installNavigationGuard,
  safeExternalUrl,
  isUsableSaveDir,
  HEADLESS_EXIT,
  formatHeadlessEnvelope,
  headlessExitCode,
  parseHeadlessExportArgv,
  setHeadlessMode,
  type HeadlessArgvParse,
  showOpenDialogWithMemory,
  showSaveDialogWithMemory,
  windowMenuTemplate,
  aboutMenuItem,
  setSettingsInvoker,
  settingsMenuItem,
  installRendererProtocol,
  registerRendererScheme,
  AUTHOR_NAME_KEY,
  readAuthorNameSetting,
  sanitizeAuthorName,
  systemAuthorName,
  readLegacyImportPrompt,
  writeLegacyImportPrompt,
} from '@neuprose/electron-utils'
import { createMainProcessProxyDispatcher } from '@neuprose/electron-utils/main-proxy'
import {
  readAppSettings,
  readCommandModeSetting,
  writeAppSetting,
  writeAppSettings,
  writeAppSettingThen,
  writeCommandModeSetting,
} from './app-settings'
import { OPEN_DOCUMENTS_FILE, clearOpenDocuments, publishOpenDocuments } from './open-documents'
import {
  LAST_SESSION_DOCUMENTS_KEY,
  RESTORE_LAST_SESSION_KEY,
  createSessionCheckpoint,
  launchPathsWithLastSession,
  restoreLastSessionEnabled,
} from './last-session'
import { startControlServer, type ControlServer } from './control-server'
import { controlHandler } from './control-handlers'
import { installCliLinkBestEffort } from './cli-link'
import { createDefaultAppService, execFileRunner } from './default-app'
import { registerIntegrationsIpc } from './integrations-ipc'
import { registerUserSkillsIpc } from './user-cli'
import { handleDroppedFiles } from './dropped-files'
import { partitionDropPayload } from '@neuprose/electron-utils/drop-open'
import { collectLaunchPaths } from './launch-paths'
import { installDocumentAgentRuntime } from './document-agent-runtime'
import { installDeepSeekAccount } from './deepseek-account'
import { installAgentExtensionIpc } from './agent-extension-service'
import { createAgentPresentationService } from './agent-presentation-service'
import { verifyBoundPresentationCompletion } from './agent-presentation-completion'
import { createAgentMcpCredentials } from './agent-mcp-credentials'
import { installZhihuKnowledgeIpc } from './zhihu-knowledge-ipc'
import { createZhihuKnowledgeService } from './zhihu-knowledge-service'
import { createZhihuAccount, resolveZhihuOAuthConfig, zhihuAccountBases } from './zhihu-account'
import { installZhihuAccountIpc } from './zhihu-account-ipc'
import { createAppUpdater, fetchGitHubRelease, installAppUpdaterIpc, type CancellationTokenLike, type UpdaterLike } from './app-updater'
import { zhihuKnowledgeTools } from './zhihu-knowledge-tools'
import { createAgentWorkflowService } from './agent-workflow-service'
import { readAgentSourceSnapshot } from './agent-source-snapshot'
import { createHomeAgentWorkspace, HOME_KNOWLEDGE_WORKSPACE_KEY } from './home-agent-workspace'
import {
  agentWorkspaceBinding,
  bindAgentWorkspace,
  callAgentWorkspace,
  registerAgentWorkspaceLifecycleFence,
} from '../../../../packages/electron-utils/src/agent-workspace-main'
import { RuntimeError, type RuntimeToolContext } from '../../../../packages/agent-runtime/src/index'
import { sessions as agentSlidesSessions } from '../../../slides/src/main/session-state'
import {
  readSlidesAgentAttention,
  slidesAuthorityRevision,
  prepareSlidesAgentSave,
} from '../../../slides/src/main/agent-workspace'
import { getSlideNotes as agentGetSlideNotes } from '@neuprose/pptx-engine'
import type { AgentDocumentKind } from '../../../../packages/agent-runtime/src/ui-contracts'

import {
  buildDocsMenu,
  configureDocsRuntime,
  docsFileRenamed,
  readRecentFiles,
  readStarredFiles,
  readStarredGroupMap,
  readStarredGroups,
  recordRecentFile,
  removeRecentFiles,
  removeStarredFiles,
  replaceRecentFile,
  registerAiIpc,
  registerProjectIpc,
  setStarredGroup,
  toggleStarredFile,
  registerDocsIpc,
  exportDocsHeadless,
  setDocsExtraFileMenuItems,
  setDocsMenuGate,
  setDocsShellHooks,
  createAiDocument,
  projectFilePaths,
  projectFileRenamed,
  setDocsHostWindowHook,
  setDocsShellWindow,
  setDocsFileSavedHook,
  setDocsSaveAsCopyHook,
  setDocsFileOpenedHook,
  docsFilePath,
  setSessionPathResolver,
  defaultSaveDir,
  uniquePathIn,
  authorizeMcpDocWrite,
  prepareDocsAgentSave,
} from '../../../docs/src/main/docs-main'
import { blankXlsxBuffer } from '@neuprose/xlsx-gateway/gateway/csv-import-xlsx'
import { blankPdfBuffer } from '../../../pdf/src/main/blank-pdf'
import {
  configureMcpRuntime,
  startMcpFromSettings,
  stopMcpSync,
  type McpSettings,
} from './mcp/app-mcp'
import { createCliRunner } from './mcp/cli-runner'
import { DEFAULT_MCP_PORT } from './mcp/mcp-server'
import { createDocsControl, installDocsBridge } from './mcp/docs-bridge'
import { createSlidesControl } from './mcp/slides-bridge'
import { createSheetsControl, installSheetsBridge } from './mcp/sheets-bridge'
import { createOpenDocumentsControl, createOpenTargetResolver } from './mcp/open-documents-bridge'
import {
  configureSheetsRuntime,
  exportSheetsPdfHeadless,
  hasActiveQueuedWorkbook,
  installSheetsMenu,
  markSheetsShuttingDown,
  resolveSheetsSessionPath,
  markSheetsUnsavedNew,
  markSheetsUntitledPath,
  pendingUnsavedNewRecoveries,
  unmarkSheetsUnsavedNew,
  sheetsSuggestedPathTaken,
  authorizeMcpSheetWrite,
  sendSheetsMenuAction,
  sheetsFileRenamed,
  setSheetsActivateTabHook,
  setSheetsCloseTabHook,
  setSheetsExtraFileMenuItems,
  setSheetsHostWindowHook,
  setSheetsShellWindow,
  setSheetsWorkbookOpenedHook,
  sheetsFilePath,
  startSheetsCaptureServer,
  stopSheetsSidecar,
  prepareSheetsAgentSave,
} from '../../../sheets/src/main/sheets-main'
import { setDelimitedImportLimit } from '../../../sheets/src/main/csv-import-limit'
import {
  configureSlidesRuntime,
  discardSlidesRecovery,
  exportSlidesPdfHeadless,
  installSlidesMenu,
  readSlidesRecentFiles,
  replaceSlidesRecentFile,
  setSlidesCloseTabHook,
  setSlidesExtraFileMenuItems,
  setSlidesOpenedHook,
  setSlidesHostWindowHook,
  setSlidesShellWindow,
  setSlidesShowBleed,
  slidesFileRenamed,
} from '../../../slides/src/main/slides-main'
import {
  configurePdfRuntime,
  flushPdfSave,
  markPdfUntitledPath,
  pdfFileRenamed,
  pdfIsDirty,
  requestPdfSaveAs,
  sendPdfPrintRequest,
  setPdfRenamedHook,
  setPdfRedactionSavedHook,
  setPdfSaveAsInFlight,
  preparePdfAgentSave,
} from '../../../pdf/src/main/pdf-main'
import { PDFDocument } from 'pdf-lib'
import { PDF_CHANNELS } from '../../../pdf/src/shared/ipc'
import { convertPdfFileToDocxLocalWithPrompt, PdfLoadError } from './pdf2docx-local'
import { convertPdfFileToPptxLocalWithPrompt } from './pdf2pptx-local'
import { convertPdfFileToXlsxLocalWithPrompt } from './pdf2xlsx-local'
import { closePdfPasswordDialog, promptPdfPassword } from './pdf-password-dialog'
import {
  configureMarkdownRuntime,
  exportMarkdownPdfHeadless,
  markdownDiscardPendingAssets,
  markdownFileRenamed,
  markdownReadText,
  markdownSaveToPath,
  requestMarkdownSave,
  sendMarkdownExportRequest,
  sendMarkdownPrintRequest,
  setMarkdownDocxExportedHook,
  setMarkdownFileSavedHook,
  prepareMarkdownAgentSave,
} from '../../../markdown/src/main/markdown-main'
import { configureLatexRuntime, shutdownLatexCompiler, registerLatexIpc, requestLatexSave, setLatexDirtyChangedHook, setLatexFileSavedHook, setLatexWorkspaceChangedHook } from '../../../latex/src/main/latex-main'
import { exportHtmlHeadless } from './html-headless-export'
import type {
  AutoSaveDefault,
  AuthorNameSetting,
  FolderListing,
  FolderRoot,
  MoveConflictPolicy,
  MoveResult,
  NewFileOpts,
  RecentEntry,
  RecentPage,
  RenameResult,
  DocTheme,
  UiTheme,
  FileSearchPage,
  FileSearchQuery,
} from '../shared/home-api'
import {
  CSV_IMPORT_LIMIT_CHOICES_MB,
  HOME_CHANNELS,
  PADDLE_OCR_TOKEN_URL,
  SUBAGENT_LIMIT_CHOICES,
  SUBAGENT_LIMIT_DEFAULT,
  type CommandMode,
  type SettingsSection,
} from '../shared/home-api'
import { csvImportLimitMb } from './csv-import-limit'
import {
  normalizeAiPanelPrefs,
  sameAiPanelPrefs,
  type AiPanelPrefs,
} from '@neuprose/ui/ai-panel-prefs'
import type { TabKind } from '../shared/tabs-api'
import { TABS_CHANNELS } from '../shared/tabs-api'
import { showErrorDialog } from './error-dialog'
import { startRendererWatchdog } from './renderer-watchdog'
import {
  capStatPaths,
  matchesExtFamily,
  normalizeRecentQuery,
  pageRecentPaths,
  statPathEntriesAsync,
} from './recent-files'
import { isMoveSource, isUserVisibleFile, type FileTargetSources } from './file-targets'
import {
  DOCX_RE,
  PDF_RE,
  LATEX_RE,
  PPTX_RE,
  TEXT_RE,
  XLSX_RE,
  appForPath,
  renameStaysInApp,
  ALL_DOCUMENT_EXTENSIONS,
  DOCUMENT_EXTENSIONS,
} from './app-routing'
import { isSameFile, pdfSaveAsTarget, isValidRawRenameName } from './rename-validation'
import {
  FolderWatcher,
  createFolder,
  describeRoot,
  isInsideRoot,
  pathsUnder,
  listFolder,
  movePathsInto,
  rebasePath,
  renameFolder,
  uniqueNameIn,
  type FolderErrors,
} from './folder-tree'
import {
  FOLDER_ROOTS_KEY,
  describeExtraRoot,
  readExtraRoots,
  withExtraRoot,
  withoutExtraRoot,
} from './folder-roots'
import extractWorkerPath from './file-index/extract-worker?modulePath'
import { FileIndexer } from './file-index/indexer'
import { FileIndexStore } from './file-index/store'
import {
  createKnowledgeDocument,
  listKnowledgeFiles,
  parseKbCreateRequest,
  readKnowledgeFilePage,
  readKnowledgeFileText,
  searchKnowledgeBase,
} from './knowledge-base'
import { createFileViaCli } from './mcp/headless-cli'
import { homeCliContext, runHomeCli, type HomeCliDeps } from './home-cli'
import { sanitizeFileBase } from './mcp/tools/document-tools'
import { runHeadlessExport, type HeadlessExporters } from './headless-export'
import { TabManager, canonicalPath } from './tab-manager'
import { changesOpenLatex as changesProtectedLatexPath, type ProtectedLatexPath } from './latex-path-protection'
import { tabMenuTemplate, type TabMenuActions, isProgramFile } from './tab-menu'
import { runTabDocumentAction, type TabDocumentAction } from './tab-document-actions'
import { duplicateDocumentFile } from './tab-duplicate'
import { closeTabsInOrder, createRecentlyClosedTracker } from './tab-lifecycle'
import {
  installShellWindowBoundsPersistence,
  readShellWindowState,
  SHELL_WINDOW_DEFAULT_HEIGHT,
  SHELL_WINDOW_DEFAULT_WIDTH,
  SHELL_WINDOW_MIN_HEIGHT,
  SHELL_WINDOW_MIN_WIDTH,
} from './window-bounds'
import { installShellCloseGuard, setShellConfirmedQuitListener } from './window-close-guard'
import {
  activateDetached,
  closeDetachedWithoutPrompt,
  createDetachedEditorWindow,
  describeDetachedWebContents,
  detachedFilePaths,
  detachedOpenDocuments,
  detachedRenameFile,
  detachedSetFileFor,
  detachedSetWorkspaceFor,
  detachedSetTitleFor,
  detachedWebContentsFor,
  detachedWindowForWebContents,
  dockBandFor,
  dragTornWindow,
  endTornDrag,
  findDetachedTabByPath,
  focusDetachedByPath,
  focusedDetachedKind,
  focusedDetachedTab,
  isDetachedEditorWindow,
  isDetachedTabId,
  isTearingOff,
  setDetachedChangedListener,
  setDockHost,
  takeTornTab,
} from './detached-windows'

for (const stream of [process.stdout, process.stderr]) {
  stream?.on('error', (err: NodeJS.ErrnoException) => {
    if (err.code !== 'EPIPE') throw err
  })
}

const legacyOrCurrentUserData = process.env.NEUPROSE_USER_DATA
if (legacyOrCurrentUserData) {
  app.setPath('userData', resolve(legacyOrCurrentUserData))
} else if (!app.isPackaged) {

  const appData = app.getPath('appData')
  const devDir = join(appData, 'Neuprose-Dev')
  const oldDevDir = join(appData, 'Neuprose Dev')
  let userData = devDir
  if (existsSync(oldDevDir) && !existsSync(devDir)) {
    try {
      renameSync(oldDevDir, devDir)
    } catch {

      userData = oldDevDir
    }
  }
  app.setPath('userData', userData)
}

const headlessArgv = parseHeadlessExportArgv(process.argv)
if (headlessArgv.kind !== 'none') {
  setHeadlessMode(true)
  app.dock?.hide()
}

registerRendererScheme()

const SIDECAR_EXE = process.platform === 'win32' ? 'xlsx-sidecar.exe' : 'xlsx-sidecar'
const APPS_ROOT = join(app.getAppPath(), '..')
let documentAgentRuntime: ReturnType<typeof installDocumentAgentRuntime> | undefined
let agentExtensionService: ReturnType<typeof installAgentExtensionIpc> | undefined
let agentPresentationService: ReturnType<typeof createAgentPresentationService> | undefined
let agentWorkflowService: ReturnType<typeof createAgentWorkflowService> | undefined
const agentRunLifecycleHooks = new Map<string, Set<() => void>>()
const DOCS_OUT = app.isPackaged
  ? join(process.resourcesPath, 'modules', 'docs')
  : join(APPS_ROOT, 'docs', 'out')
const SHEETS_OUT = app.isPackaged
  ? join(process.resourcesPath, 'modules', 'sheets')
  : join(APPS_ROOT, 'sheets', 'out')
const SLIDES_OUT = app.isPackaged
  ? join(process.resourcesPath, 'modules', 'slides')
  : join(APPS_ROOT, 'slides', 'out')
const PDF_OUT = app.isPackaged
  ? join(process.resourcesPath, 'modules', 'pdf')
  : join(APPS_ROOT, 'pdf', 'out')
let cliRunner: ReturnType<typeof createCliRunner> | null = null

function bundledCliRunner(): ReturnType<typeof createCliRunner> {
  cliRunner ??= createCliRunner({
    executable: process.execPath,
    entry: app.isPackaged
      ? join(process.resourcesPath, 'cli', 'neuprose.cjs')
      : join(APPS_ROOT, '..', 'packages', 'cli', 'dist', 'neuprose.cjs'),

    env: existsSync(SIDECAR_BIN) ? { XLSX_SIDECAR_PATH: SIDECAR_BIN } : {},
  })
  return cliRunner
}

const MARKDOWN_OUT = app.isPackaged
  ? join(process.resourcesPath, 'modules', 'markdown')
  : join(APPS_ROOT, 'markdown', 'out')
const LATEX_OUT = app.isPackaged
  ? join(process.resourcesPath, 'modules', 'latex')
  : join(APPS_ROOT, 'latex', 'out')
const SIDECAR_BIN = app.isPackaged
  ? join(process.resourcesPath, 'native', SIDECAR_EXE)
  : join(APPS_ROOT, 'sheets', 'native', 'xlsx-engine', 'target', 'release', SIDECAR_EXE)

configureDocsRuntime({
  preloadPath: join(DOCS_OUT, 'preload', 'index.js'),
  rendererUrl: process.env.DOCS_RENDERER_URL,
  rendererFile: join(DOCS_OUT, 'renderer', 'index.html'),
})
configureSheetsRuntime({
  preloadPath: join(SHEETS_OUT, 'preload', 'index.js'),
  rendererUrl: process.env.SHEETS_RENDERER_URL,
  rendererFile: join(SHEETS_OUT, 'renderer', 'index.html'),
  sidecarPath: SIDECAR_BIN,
  openGeneratedPath: (path) => openGeneratedDocument(path),

  createDocument: createAiDocument,
})
configureSlidesRuntime({
  preloadPath: join(SLIDES_OUT, 'preload', 'index.js'),
  rendererDevUrl: process.env.SLIDES_RENDERER_URL,
  rendererFilePath: join(SLIDES_OUT, 'renderer', 'index.html'),
  openGeneratedPath: (path) => openGeneratedDocument(path),
})
configurePdfRuntime({
  isDocumentOpen: (path) => !!(tabManager?.findTabByPath(path) ?? findDetachedTabByPath(path)),
  preloadPath: join(PDF_OUT, 'preload', 'index.js'),
  rendererUrl: process.env.PDF_RENDERER_URL,
  rendererFile: join(PDF_OUT, 'renderer', 'index.html'),
  openGeneratedPath: (path) => openGeneratedDocument(path),
  createDocument: createAiDocument,
})
configureMarkdownRuntime({
  isGeneratedPathOpen: (path) => isDocumentPathOpen(path),
  preloadPath: join(MARKDOWN_OUT, 'preload', 'index.js'),
  rendererUrl: process.env.MARKDOWN_RENDERER_URL,
  rendererFile: join(MARKDOWN_OUT, 'renderer', 'index.html'),
  openGeneratedPath: (path) => openGeneratedDocument(path),
})

configureLatexRuntime({
  preloadPath: join(LATEX_OUT, 'preload', 'index.js'),
  rendererUrl: process.env.LATEX_RENDERER_URL,
  rendererFile: join(LATEX_OUT, 'renderer', 'index.html'),
  ...(process.platform === 'win32' && process.arch === 'x64'
    ? {
        sandboxHelperPath: app.isPackaged
          ? join(process.resourcesPath, 'latex', 'win-sandbox', 'NeuProseLatexSandbox.exe')
          : join(APPS_ROOT, 'latex', 'native', 'win-sandbox', 'out', 'NeuProseLatexSandbox.exe'),
      }
    : {}),
})

const APP_SETTINGS_PATH = () => join(app.getPath('userData'), 'app-settings.json')
const OPEN_DOCUMENTS_PATH = () => join(app.getPath('userData'), OPEN_DOCUMENTS_FILE)

const sessionCheckpoint = createSessionCheckpoint((paths) => {
  try {
    if (restoreLastSessionEnabled(readAppSettings(APP_SETTINGS_PATH()))) {
      writeAppSettings(APP_SETTINGS_PATH(), { [LAST_SESSION_DOCUMENTS_KEY]: paths })
    }
  } catch (error) { console.warn('[shell] could not save the session documents:', error); return false }
  return true
})
let quittingSessionPaths: readonly string[] | undefined
setShellConfirmedQuitListener(() => {
  // Windows may close detached windows before the shell. Persist the whole
  // confirmed session once and do not replace it with the teardown order.
  quittingSessionPaths = [...(tabManager?.openFilePaths() ?? []), ...detachedFilePaths()]
  sessionCheckpoint.flush(quittingSessionPaths)
})
let ownsOpenDocumentsRegistry = false
const publishOpenDocumentsIfOwner = (paths: readonly string[]) => {
  if (ownsOpenDocumentsRegistry) {
    publishOpenDocuments(OPEN_DOCUMENTS_PATH(), paths)
    if (tabManager && !quittingSessionPaths) sessionCheckpoint.observe(paths)
  }
}

function isDocumentPathOpen(path: string): boolean {
  const wanted = canonicalPath(path)
  return [...(tabManager?.openFilePaths() ?? []), ...detachedFilePaths()].some(p => canonicalPath(p) === wanted)
}

function publishAllOpenDocuments(): void {
  publishOpenDocumentsIfOwner([...(tabManager?.openFilePaths() ?? []), ...detachedFilePaths()])
}
setDetachedChangedListener(publishAllOpenDocuments)

let uiLang: Lang | null = null

function currentLang(): Lang {
  if (uiLang) return uiLang
  if (process.env.NEUPROSE_LANG) {
    uiLang = normalizeLang(process.env.NEUPROSE_LANG)
    setUiLang(uiLang)
    return uiLang
  }
  const saved = readAppSettings(APP_SETTINGS_PATH()).language
  if (isLang(saved)) uiLang = saved
  uiLang ??= normalizeLang(app.getLocale())
  setUiLang(uiLang)
  return uiLang
}

function persistLang(lang: Lang): void {

  writeAppSettingThen(APP_SETTINGS_PATH(), 'language', lang, (persisted) => {
    uiLang = persisted
    setUiLang(persisted)
  })
}

let cachedTheme: UiTheme | null = null

function currentTheme(): UiTheme {
  if (cachedTheme) return cachedTheme
  const saved = readAppSettings(APP_SETTINGS_PATH()).theme
  cachedTheme = saved === 'light' || saved === 'dark' ? saved : 'system'
  return cachedTheme
}

let cachedDocTheme: DocTheme | null = null

function currentDocTheme(): DocTheme {
  if (cachedDocTheme) return cachedDocTheme
  const saved = readAppSettings(APP_SETTINGS_PATH()).documentTheme
  cachedDocTheme = saved === 'light' || saved === 'dark' ? saved : 'follow'
  return cachedDocTheme
}

function currentCsvImportLimitMb(): number {
  return csvImportLimitMb(readAppSettings(APP_SETTINGS_PATH()))
}

let cachedAutoSaveDefault: AutoSaveDefault | null = null

function currentAutoSaveDefault(): AutoSaveDefault {
  if (cachedAutoSaveDefault) return cachedAutoSaveDefault
  const saved = readAppSettings(APP_SETTINGS_PATH())
  const updatedAt = saved.autoSaveDefaultUpdatedAt
  cachedAutoSaveDefault = {
    on: saved.autoSaveDefault === true,
    updatedAt: typeof updatedAt === 'number' && updatedAt > 0 ? updatedAt : 0,
  }
  return cachedAutoSaveDefault
}

function currentMcpSettings(): McpSettings {
  const saved = readAppSettings(APP_SETTINGS_PATH())
  const port = saved.mcpPort
  return {
    enabled: saved.mcpEnabled === true,
    port:
      typeof port === 'number' && Number.isInteger(port) && port > 0 && port < 65536
        ? port
        : DEFAULT_MCP_PORT,
    background: saved.mcpBackground === true,
    logging: saved.mcpLogging === true,
  }
}

function currentSubagentLimit(): number {
  const saved = readAppSettings(APP_SETTINGS_PATH()).subagentLimit
  return SUBAGENT_LIMIT_CHOICES.includes(saved as (typeof SUBAGENT_LIMIT_CHOICES)[number])
    ? (saved as number)
    : SUBAGENT_LIMIT_DEFAULT
}

function currentCommandMode(): CommandMode {
  return readCommandModeSetting(APP_SETTINGS_PATH())
}
let cachedTabSleepEnabled: boolean | null = null

function tabSleepEnabled(): boolean {
  cachedTabSleepEnabled ??= readAppSettings(APP_SETTINGS_PATH()).tabSleepEnabled !== false
  return cachedTabSleepEnabled
}

let cachedAiPanelPrefs: AiPanelPrefs | null = null
function currentAiPanelPrefs(): AiPanelPrefs {
  if (cachedAiPanelPrefs) return cachedAiPanelPrefs
  const saved = readAppSettings(APP_SETTINGS_PATH())
  cachedAiPanelPrefs = normalizeAiPanelPrefs({
    side: saved.aiPanelSide,
    fontSize: saved.aiPanelFontSize,
    customFontSize: saved.aiPanelCustomFontSize,
    spellcheck: saved.aiPanelSpellcheck,
    openInNewDocs: saved.aiPanelOpenInNewDocs,
    showAiSidebar: saved.aiPanelShowSidebar,
  })
  return cachedAiPanelPrefs
}

const tMain = createI18n({
  zh: {
    menuTabSave: '保存',
    menuTabSaveAs: '另存为…',
    menuTabPrint: '打印…',
    menuTabRename: '重命名',
    menuTabDuplicate: '创建副本（复制已保存的文件）',
    menuTabSplitBeside: '左右分屏',
    menuTabCopyPath: '复制路径',
    menuTabCopyName: '复制文件名',
    menuTabReveal: '在文件夹中显示',
    menuTabOpenDefault: '使用默认应用打开',
    menuTabMoveLeft: '向左移动',
    menuTabMoveRight: '向右移动',
    menuTabCloseOthers: '关闭其他标签页',
    menuTabCloseRight: '关闭右侧标签页',
    menuTabCloseAll: '关闭所有标签页',
    menuTabReopen: '重新打开关闭的标签页',
    menuTabPin: '固定标签页（不休眠）',
    menuTabUnpin: '取消固定标签页',
    dlgAddFolderRoot: '添加文件夹到首页',
    watchdogTitle: '文档占用资源过高',
    watchdogBody:
      '“{title}” 已持续数分钟占用大量内存或 CPU（内存 {memory} MB，CPU {cpu}%）。可以继续等待，或关闭这个文档（有未保存的改动会先询问是否保存）。诊断信息已记录。',
    watchdogWait: '继续等待',
    watchdogClose: '关闭文档',
    watchdogIgnore: '本次不再提醒',
    errFolderRootUnusable: '无法读取所选文件夹',
    menuFile: '文件',
    menuSectionNew: '新建',
    menuOpenInNewWindow: '在新窗口中打开',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: '未命名表格',
    untitledDoc: '未命名文档',
    untitledDeck: '未命名演示文稿',
    untitledMarkdown: '未命名 Markdown',
    untitledPdf: '未命名 PDF',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewPdf: 'AI PDF',
    menuExportPdf: '导出为 PDF…',
    menuExportImages: '导出为图片…',
    menuOpenInDocs: '转换为 Docs 文档并打开',
    menuPrint: '打印…',
    menuOpen: '打开…',
    menuSave: '保存',
    menuSaveAs: '另存为…',
    menuClose: '关闭',
    menuEdit: '编辑',
    menuView: '视图',
    menuUiZoomIn: '界面放大',
    menuUiZoomOut: '界面缩小',
    menuUiZoomReset: '界面缩放重置为 100%',
    menuWindow: '窗口',
    menuHome: '首页',
    backToHome: '返回首页',
    returnToCitationOrigin: '返回稿件',
    dlgOpenTitle: '打开文件',
    filterSupported: '支持的文件',
    filterWord: 'Word 文档',
    filterExcel: 'Excel 工作簿',
    filterPpt: 'PowerPoint 演示文稿',
    filterMarkdown: '文本文件 (Markdown, TXT, JSON)',
    filterHtml: 'HTML 文档',
    filterPdf: 'PDF 文档',
    errBadArgs: '参数无效',
    errBadName: '文件名不合法',
    errBadExtension: '这个扩展名不受支持，改了文件就打不开了',
    errMissing: '文件不存在',
    errExists: '同名文件已存在',
    errRenameFailed: '重命名失败',
    errPdfSaveAsFailed: '另存为 PDF 失败',
    errNewTabFailed: '新建文档失败',
    errDuplicateFailed: '复制文件失败',
    errUnsupportedExt: '暂不支持 .{ext} 类型',
    copySuffix: '副本',
    menuHelp: '帮助',
    thirdPartyNotices: '第三方软件声明',
    menuExportDocx: '导出为 Word…',
    btnCancel: '取消',
    pdfDocxFailedMsg: '导出为 Word 失败',
    pdfConvertFailedMsg: '导出为 Markdown / HTML 失败',
    pdfDocxBusyMsg: '正在转换中，请等待当前导出完成。',
    menuExportPptx: '导出为 PPT…',
    pdfPptxFailedMsg: '导出为 PPT 失败',
    pdfPptxBusyMsg: '正在转换中，请等待当前导出完成。',
    pdfPptxLocalScannedDetail: '本地转换已按图片保真导出各页，幻灯片中的文字不可编辑。',
    menuExportXlsx: '导出为 Excel…',
    pdfXlsxFailedMsg: '导出为 Excel 失败',
    pdfXlsxBusyMsg: '正在转换中，请等待当前导出完成。',
    pdfXlsxLocalScannedDetail: '扫描页无法转换为单元格，对应工作表中已写入提示行。',
    pdfXlsxLocalSkippedMsg: '部分页面未转换为单元格',
    pdfXlsxLocalSkippedDetail: '第 {pages} 页无法转换为单元格，对应工作表中已写入提示行。',
    pdfDocxLocalScannedMsg: '检测到扫描件',
    pdfMdLocalMissingMsg: 'Markdown 中缺少部分内容',
    pdfMdLocalScannedDetail: '未能识别出可编辑的文本，Markdown 文件没有可用内容。',
    pdfMdLocalDroppedDetail: '第 {pages} 页无法可靠重建，Markdown 不含图片，该页内容已缺失。',
    pdfDocxLocalScannedDetail: '本地转换已按图片保真导出各页，未能识别出可编辑的文本。',
    pdfDocxLocalDegradedMsg: '部分页面已按图片导出',
    pdfDocxLocalDegradedDetail: '第 {pages} 页版面无法可靠重建，已按整页图片保真导出。',
    pdfDocxLocalOcrMsg: '扫描页已转换为可编辑文本',
    pdfDocxLocalOcrDetail:
      '第 {pages} 页为扫描件，已通过本地 OCR 识别为可编辑文字，建议校对识别结果。',
    pdfDocxLocalEncryptedDetail: '此 PDF 已加密，未提供正确的密码，无法转换。',
    pdfDocxLocalUnsupportedEncDetail: '该文件使用证书加密或不支持的加密方式，无法转换。',
    pdfPwdTitle: '输入密码',
    pdfPwdPrompt: '此 PDF 已加密，请输入打开密码：',
    pdfPwdRetryPrompt: '密码不正确，请重试。',
    pdfPwdOk: '确定',
    pdfPwdVerifying: '正在验证密码…',
    pdfPwdLabel: '密码',
    pdfPwdPlaceholder: '输入打开密码',
    pdfPwdShow: '显示密码',
    pdfPwdHide: '隐藏密码',
    pdfDocxLocalCorruptDetail: '文件已损坏或不是有效的 PDF，无法转换。',
    dlgPickSaveDir: '选择默认保存位置',
    errSaveDirUnusable: '所选文件夹不可写，无法用作默认保存位置',
  },
  en: {
    menuTabSave: 'Save',
    menuTabSaveAs: 'Save As…',
    menuTabPrint: 'Print…',
    menuTabRename: 'Rename',
    menuTabDuplicate: 'Duplicate (copy the saved file)',
    menuTabSplitBeside: 'Split side by side',
    menuTabCopyPath: 'Copy path',
    menuTabCopyName: 'Copy file name',
    menuTabReveal: 'Show in folder',
    menuTabOpenDefault: 'Open with the default app',
    menuTabMoveLeft: 'Move left',
    menuTabMoveRight: 'Move right',
    menuTabCloseOthers: 'Close other tabs',
    menuTabCloseRight: 'Close tabs to the right',
    menuTabCloseAll: 'Close all tabs',
    menuTabReopen: 'Reopen closed tab',
    menuTabPin: 'Pin tab (keep loaded)',
    menuTabUnpin: 'Unpin tab',
    dlgAddFolderRoot: 'Add Folder to Home',
    watchdogTitle: 'Document is using too many resources',
    watchdogBody:
      '"{title}" has been using a lot of memory or CPU for several minutes ({memory} MB, {cpu}% CPU). You can keep waiting, or close the document (you will be asked to save unsaved changes first). Diagnostics have been recorded.',
    watchdogWait: 'Keep Waiting',
    watchdogClose: 'Close Document',
    watchdogIgnore: "Don't Remind Again",
    errFolderRootUnusable: 'The selected folder cannot be read',
    menuFile: 'File',
    menuSectionNew: 'New',
    menuView: 'View',
    menuUiZoomIn: 'Interface Zoom In',
    menuUiZoomOut: 'Interface Zoom Out',
    menuUiZoomReset: 'Reset Interface Zoom',
    menuOpenInNewWindow: 'Open in New Window',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Untitled Spreadsheet',
    untitledDoc: 'Untitled Document',
    untitledDeck: 'Untitled Presentation',
    untitledMarkdown: 'Untitled Markdown',
    untitledPdf: 'Untitled PDF',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Export as PDF…',
    menuExportImages: 'Export as Images…',
    menuOpenInDocs: 'Convert and Open in Docs',
    menuPrint: 'Print…',
    menuOpen: 'Open…',
    menuSave: 'Save',
    menuSaveAs: 'Save As…',
    menuClose: 'Close',
    menuEdit: 'Edit',
    menuWindow: 'Window',
    menuHome: 'Home',
    backToHome: 'Back to Home',
    returnToCitationOrigin: 'Return to manuscript',
    dlgOpenTitle: 'Open File',
    filterSupported: 'Supported Files',
    filterWord: 'Word Documents',
    filterExcel: 'Excel Workbooks',
    filterPpt: 'PowerPoint Presentations',
    filterMarkdown: 'Text Files (Markdown, TXT, JSON)',
    filterHtml: 'HTML Documents',
    filterPdf: 'PDF Documents',
    errBadArgs: 'Invalid arguments',
    errBadName: 'Invalid file name',
    errBadExtension: 'That extension is not supported, and the file would no longer open',
    errMissing: 'File not found',
    errExists: 'A file with that name already exists',
    errRenameFailed: 'Rename failed',
    errPdfSaveAsFailed: 'Could not save the PDF copy',
    errNewTabFailed: 'Could not create the new document',
    errDuplicateFailed: 'Could not duplicate the file',
    errUnsupportedExt: '.{ext} files are not supported',
    copySuffix: 'copy',
    menuHelp: 'Help',
    thirdPartyNotices: 'Third-Party Notices',
    menuExportDocx: 'Export as Word…',
    btnCancel: 'Cancel',
    pdfDocxFailedMsg: 'Export as Word failed',
    pdfConvertFailedMsg: 'Export as Markdown / HTML failed',
    pdfDocxBusyMsg: 'A Word export is already in progress. Please wait for it to finish.',
    menuExportPptx: 'Export as PowerPoint…',
    pdfPptxFailedMsg: 'Export as PowerPoint failed',
    pdfPptxBusyMsg: 'An export is already in progress. Please wait for it to finish.',
    pdfPptxLocalScannedDetail:
      'Each page was exported as a full-page image; the text on the slides is not editable.',
    menuExportXlsx: 'Export as Excel…',
    pdfXlsxFailedMsg: 'Export as Excel failed',
    pdfXlsxBusyMsg: 'An export is already in progress. Please wait for it to finish.',
    pdfXlsxLocalScannedDetail:
      "Scanned pages cannot be converted to cells; each page's worksheet carries a notice row instead.",
    pdfXlsxLocalSkippedMsg: 'Some pages were not converted to cells',
    pdfXlsxLocalSkippedDetail:
      'Pages {pages} could not be converted to cells; their worksheets carry a notice row instead.',
    pdfDocxLocalScannedMsg: 'Scanned document detected',
    pdfMdLocalMissingMsg: 'Some content is missing from the Markdown',
    pdfMdLocalScannedDetail:
      'No editable text could be recognized, so the Markdown file has no usable content.',
    pdfMdLocalDroppedDetail:
      'Page(s) {pages} could not be reliably reconstructed; Markdown cannot carry images, so their content is missing.',
    pdfDocxLocalScannedDetail:
      'The pages were exported as images to preserve their appearance; no editable text could be recognized.',
    pdfDocxLocalDegradedMsg: 'Some pages were exported as images',
    pdfDocxLocalDegradedDetail:
      'Page(s) {pages} could not be reliably reconstructed and were exported as full-page images.',
    pdfDocxLocalOcrMsg: 'Scanned pages converted to editable text',
    pdfDocxLocalOcrDetail:
      'Page(s) {pages} were scans; their text was recovered with on-device OCR. Please proofread the result.',
    pdfDocxLocalEncryptedDetail:
      'This PDF is encrypted and could not be opened without the correct password.',
    pdfDocxLocalUnsupportedEncDetail:
      'This PDF uses certificate-based or otherwise unsupported encryption and cannot be converted.',
    pdfPwdTitle: 'Enter Password',
    pdfPwdPrompt: 'This PDF is encrypted. Enter the password to open it:',
    pdfPwdRetryPrompt: 'Incorrect password. Please try again.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Verifying password…',
    pdfPwdLabel: 'Password',
    pdfPwdPlaceholder: 'Enter the open password',
    pdfPwdShow: 'Show password',
    pdfPwdHide: 'Hide password',
    pdfDocxLocalCorruptDetail: 'The file is damaged or not a valid PDF and cannot be converted.',
    dlgPickSaveDir: 'Choose Default Save Location',
    errSaveDirUnusable:
      'The selected folder is not writable and cannot be used as the default save location',
  },
  vi: {
    menuTabSave: 'Lưu',
    menuTabSaveAs: 'Lưu thành…',
    menuTabPrint: 'In…',
    menuTabRename: 'Đổi tên',
    menuTabDuplicate: 'Nhân bản (sao chép file đã lưu)',
    menuTabSplitBeside: 'Chia đôi màn hình',
    menuTabCopyPath: 'Sao chép đường dẫn',
    menuTabCopyName: 'Sao chép tên file',
    menuTabReveal: 'Mở thư mục chứa file',
    menuTabOpenDefault: 'Mở bằng ứng dụng mặc định',
    menuTabMoveLeft: 'Dời sang trái',
    menuTabMoveRight: 'Dời sang phải',
    menuTabCloseOthers: 'Đóng các thẻ khác',
    menuTabCloseRight: 'Đóng các thẻ bên phải',
    menuTabCloseAll: 'Đóng tất cả các thẻ',
    menuTabReopen: 'Mở lại thẻ vừa đóng',
    menuTabPin: 'Ghim thẻ (luôn tải)',
    menuTabUnpin: 'Bỏ ghim thẻ',
    dlgAddFolderRoot: 'Thêm thư mục vào Trang chủ',
    watchdogTitle: 'Tài liệu đang dùng quá nhiều tài nguyên',
    watchdogBody:
      '"{title}" đã dùng nhiều bộ nhớ hoặc CPU trong vài phút ({memory} MB, {cpu}% CPU). Bạn có thể tiếp tục chờ hoặc đóng tài liệu này (sẽ hỏi lưu các thay đổi chưa lưu trước). Thông tin chẩn đoán đã được ghi lại.',
    watchdogWait: 'Tiếp tục chờ',
    watchdogClose: 'Đóng tài liệu',
    watchdogIgnore: 'Không nhắc lại nữa',
    errFolderRootUnusable: 'Không thể đọc thư mục đã chọn',
    menuFile: 'Tệp',
    menuSectionNew: 'Mới',
    menuOpenInNewWindow: 'Mở trong cửa sổ mới',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Bảng tính chưa có tiêu đề',
    untitledDoc: 'Tài liệu chưa có tiêu đề',
    untitledDeck: 'Bản trình bày chưa có tiêu đề',
    untitledMarkdown: 'Markdown chưa có tiêu đề',
    untitledPdf: 'PDF chưa có tiêu đề',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Xuất dưới dạng PDF…',
    menuExportImages: 'Xuất dưới dạng hình ảnh…',
    menuOpenInDocs: 'Chuyển đổi và mở trong Docs',
    menuPrint: 'In…',
    menuOpen: 'Mở…',
    menuSave: 'Lưu',
    menuSaveAs: 'Lưu dưới dạng…',
    menuClose: 'Đóng',
    menuEdit: 'Chỉnh sửa',
    menuView: 'Xem',
    menuUiZoomIn: 'Phóng to giao diện',
    menuUiZoomOut: 'Thu nhỏ giao diện',
    menuUiZoomReset: 'Đặt lại mức phóng giao diện về 100%',
    menuWindow: 'Cửa sổ',
    menuHome: 'Trang chủ',
    backToHome: 'Quay lại Trang chủ',
    returnToCitationOrigin: 'Quay lại bản thảo',
    dlgOpenTitle: 'Mở tệp',
    filterSupported: 'Các tệp được hỗ trợ',
    filterWord: 'Tài liệu Word',
    filterExcel: 'Sổ làm việc Excel',
    filterPpt: 'Bản trình bày PowerPoint',
    filterMarkdown: 'Tệp văn bản (Markdown, TXT, JSON)',
    filterHtml: 'Tài liệu HTML',
    filterPdf: 'Tài liệu PDF',
    errBadArgs: 'Đối số không hợp lệ',
    errBadName: 'Tên tệp không hợp lệ',
    errBadExtension: 'Phần mở rộng đó không được hỗ trợ và tệp sẽ không còn mở được',
    errMissing: 'Không tìm thấy tệp',
    errExists: 'Một tệp có tên đó đã tồn tại',
    errRenameFailed: 'Đổi tên thất bại',
    errPdfSaveAsFailed: 'Không thể lưu bản sao PDF',
    errNewTabFailed: 'Không thể tạo tài liệu mới',
    errDuplicateFailed: 'Không thể nhân bản tệp',
    errUnsupportedExt: 'Tệp .{ext} không được hỗ trợ',
    copySuffix: 'bản sao',
    menuHelp: 'Trợ giúp',
    thirdPartyNotices: 'Thông báo của bên thứ ba',
    menuExportDocx: 'Xuất dưới dạng Word…',
    btnCancel: 'Hủy',
    pdfDocxFailedMsg: 'Xuất dưới dạng Word thất bại',
    pdfConvertFailedMsg: 'Xuất dưới dạng Markdown / HTML thất bại',
    pdfDocxBusyMsg: 'Một tác vụ xuất Word đang được tiến hành. Vui lòng đợi tác vụ hoàn tất.',
    menuExportPptx: 'Xuất dưới dạng PowerPoint…',
    pdfPptxFailedMsg: 'Xuất dưới dạng PowerPoint thất bại',
    pdfPptxBusyMsg: 'Một tác vụ xuất đang được tiến hành. Vui lòng đợi tác vụ hoàn tất.',
    pdfPptxLocalScannedDetail:
      'Mỗi trang đã được xuất dưới dạng hình ảnh toàn trang; văn bản trên các trang trình bày không thể chỉnh sửa.',
    menuExportXlsx: 'Xuất dưới dạng Excel…',
    pdfXlsxFailedMsg: 'Xuất dưới dạng Excel thất bại',
    pdfXlsxBusyMsg: 'Một tác vụ xuất đang được tiến hành. Vui lòng đợi tác vụ hoàn tất.',
    pdfXlsxLocalScannedDetail:
      'Các trang quét không thể chuyển đổi thành các ô; thay vào đó, trang tính của mỗi trang có một hàng thông báo.',
    pdfXlsxLocalSkippedMsg: 'Một số trang không được chuyển đổi thành ô',
    pdfXlsxLocalSkippedDetail:
      'Các trang {pages} không thể chuyển đổi thành ô; thay vào đó bảng tính của chúng có một hàng thông báo.',
    pdfDocxLocalScannedMsg: 'Phát hiện tài liệu quét',
    pdfMdLocalMissingMsg: 'Markdown thiếu một phần nội dung',
    pdfMdLocalScannedDetail:
      'Không nhận dạng được văn bản có thể chỉnh sửa, tệp Markdown không có nội dung sử dụng được.',
    pdfMdLocalDroppedDetail:
      'Trang {pages} không thể tái dựng đáng tin cậy; Markdown không chứa được hình ảnh nên nội dung các trang này bị thiếu.',
    pdfDocxLocalScannedDetail:
      'Các trang được xuất dưới dạng hình ảnh để bảo toàn giao diện; không nhận dạng được văn bản có thể chỉnh sửa.',
    pdfDocxLocalDegradedMsg: 'Một số trang được xuất dưới dạng hình ảnh',
    pdfDocxLocalDegradedDetail:
      '(Các) trang {pages} không thể tái cấu trúc đáng tin cậy và đã được xuất dưới dạng hình ảnh toàn trang.',
    pdfDocxLocalOcrMsg: 'Các trang quét đã được chuyển đổi thành văn bản có thể chỉnh sửa',
    pdfDocxLocalOcrDetail:
      '(Các) trang {pages} là bản quét; văn bản của chúng đã được phục hồi bằng OCR trên thiết bị. Vui lòng kiểm tra lại kết quả.',
    pdfDocxLocalEncryptedDetail:
      'Tệp PDF này đã được mã hóa và không thể mở nếu không có mật khẩu chính xác.',
    pdfDocxLocalUnsupportedEncDetail:
      'Tệp PDF này sử dụng mã hóa dựa trên chứng thư số hoặc mã hóa không được hỗ trợ khác và không thể chuyển đổi.',
    pdfPwdTitle: 'Nhập mật khẩu',
    pdfPwdPrompt: 'Tệp PDF này đã được mã hóa. Nhập mật khẩu để mở:',
    pdfPwdRetryPrompt: 'Mật khẩu không chính xác. Vui lòng thử lại.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Đang xác minh mật khẩu…',
    pdfPwdLabel: 'Mật khẩu',
    pdfPwdPlaceholder: 'Nhập mật khẩu để mở',
    pdfPwdShow: 'Hiện mật khẩu',
    pdfPwdHide: 'Ẩn mật khẩu',
    pdfDocxLocalCorruptDetail:
      'Tệp bị hỏng hoặc không phải là tệp PDF hợp lệ và không thể chuyển đổi.',
    dlgPickSaveDir: 'Chọn vị trí lưu mặc định',
    errSaveDirUnusable: 'Thư mục đã chọn không thể ghi và không thể dùng làm vị trí lưu mặc định',
  },
  tr: {
    menuTabSave: 'Kaydet',
    menuTabSaveAs: 'Farklı Kaydet…',
    menuTabPrint: 'Yazdır…',
    menuTabRename: 'Yeniden Adlandır',
    menuTabDuplicate: 'Çoğalt (kayıtlı dosyayı kopyala)',
    menuTabSplitBeside: 'Yan yana böl',
    menuTabCopyPath: 'Yolu kopyala',
    menuTabCopyName: 'Dosya adını kopyala',
    menuTabReveal: 'Klasörde göster',
    menuTabOpenDefault: 'Varsayılan uygulamayla aç',
    menuTabMoveLeft: 'Sola taşı',
    menuTabMoveRight: 'Sağa taşı',
    menuTabCloseOthers: 'Diğer sekmeleri kapat',
    menuTabCloseRight: 'Sağdaki sekmeleri kapat',
    menuTabCloseAll: 'Tüm sekmeleri kapat',
    menuTabReopen: 'Kapatılan sekmeyi yeniden aç',
    menuTabPin: 'Sekmeyi sabitle (yüklü tut)',
    menuTabUnpin: 'Sekme sabitlemesini kaldır',
    dlgAddFolderRoot: 'Ana Sayfaya Klasör Ekle',
    watchdogTitle: 'Belge çok fazla kaynak kullanıyor',
    watchdogBody:
      '"{title}" birkaç dakikadır çok fazla bellek veya CPU kullanıyor ({memory} MB, %{cpu} CPU). Beklemeye devam edebilir ya da belgeyi kapatabilirsiniz (önce kaydedilmemiş değişiklikleri kaydetmeniz istenecek). Tanılama bilgileri kaydedildi.',
    watchdogWait: 'Beklemeye Devam Et',
    watchdogClose: 'Belgeyi Kapat',
    watchdogIgnore: 'Bir Daha Hatırlatma',
    errFolderRootUnusable: 'Seçilen klasör okunamıyor',
    menuFile: 'Dosya',
    menuSectionNew: 'Yeni',
    menuView: 'Görünüm',
    menuUiZoomIn: 'Arayüzü Yakınlaştır',
    menuUiZoomOut: 'Arayüzü Uzaklaştır',
    menuUiZoomReset: 'Arayüz Yakınlaştırmasını Sıfırla',
    menuOpenInNewWindow: 'Yeni Pencerede Aç',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Adsız Elektronik Tablo',
    untitledDoc: 'Adsız Belge',
    untitledDeck: 'Adsız Sunu',
    untitledMarkdown: 'Adsız Markdown',
    untitledPdf: 'Adsız PDF',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'PDF Olarak Dışa Aktar…',
    menuExportImages: 'Görüntü Olarak Dışa Aktar…',
    menuOpenInDocs: 'Dönüştür ve Docs ile Aç',
    menuPrint: 'Yazdır…',
    menuOpen: 'Aç…',
    menuSave: 'Kaydet',
    menuSaveAs: 'Farklı Kaydet…',
    menuClose: 'Kapat',
    menuEdit: 'Düzenle',
    menuWindow: 'Pencere',
    menuHome: 'Ana Sayfa',
    backToHome: 'Ana Sayfaya Dön',
    returnToCitationOrigin: 'Taslağa dön',
    dlgOpenTitle: 'Dosya Aç',
    filterSupported: 'Desteklenen Dosyalar',
    filterWord: 'Word Belgeleri',
    filterExcel: 'Excel Çalışma Kitapları',
    filterPpt: 'PowerPoint Sunuları',
    filterMarkdown: 'Metin Dosyaları (Markdown, TXT, JSON)',
    filterHtml: 'HTML Belgeleri',
    filterPdf: 'PDF Belgeleri',
    errBadArgs: 'Geçersiz bağımsız değişkenler',
    errBadName: 'Geçersiz dosya adı',
    errBadExtension: 'Bu uzantı desteklenmiyor ve dosya bir daha açılamaz',
    errMissing: 'Dosya bulunamadı',
    errExists: 'Bu adda bir dosya zaten var',
    errRenameFailed: 'Yeniden adlandırma başarısız oldu',
    errPdfSaveAsFailed: 'PDF kopyası kaydedilemedi',
    errNewTabFailed: 'Yeni belge oluşturulamadı',
    errDuplicateFailed: 'Dosya çoğaltılamadı',
    errUnsupportedExt: '.{ext} dosyaları desteklenmiyor',
    copySuffix: 'kopya',
    menuHelp: 'Yardım',
    thirdPartyNotices: 'Üçüncü Taraf Bildirimleri',
    menuExportDocx: 'Word Olarak Dışa Aktar…',
    btnCancel: 'İptal',
    pdfDocxFailedMsg: 'Word olarak dışa aktarma başarısız oldu',
    pdfConvertFailedMsg: 'Markdown / HTML olarak dışa aktarma başarısız oldu',
    pdfDocxBusyMsg: 'Zaten bir Word dışa aktarma işlemi sürüyor. Lütfen bitmesini bekleyin.',
    menuExportPptx: 'PowerPoint Olarak Dışa Aktar…',
    pdfPptxFailedMsg: 'PowerPoint olarak dışa aktarma başarısız oldu',
    pdfPptxBusyMsg: 'Zaten bir dışa aktarma işlemi sürüyor. Lütfen bitmesini bekleyin.',
    pdfPptxLocalScannedDetail:
      'Her sayfa tam sayfa görüntü olarak dışa aktarıldı; slaytlardaki metin düzenlenemez.',
    menuExportXlsx: 'Excel Olarak Dışa Aktar…',
    pdfXlsxFailedMsg: 'Excel olarak dışa aktarma başarısız oldu',
    pdfXlsxBusyMsg: 'Zaten bir dışa aktarma işlemi sürüyor. Lütfen bitmesini bekleyin.',
    pdfXlsxLocalScannedDetail:
      'Taranmış sayfalar hücrelere dönüştürülemez; bunun yerine her sayfanın çalışma sayfasında bir bildirim satırı bulunur.',
    pdfXlsxLocalSkippedMsg: 'Bazı sayfalar hücrelere dönüştürülmedi',
    pdfXlsxLocalSkippedDetail:
      '{pages} numaralı sayfalar hücrelere dönüştürülemedi; bunun yerine çalışma sayfalarında bir bildirim satırı bulunur.',
    pdfDocxLocalScannedMsg: 'Taranmış belge algılandı',
    pdfMdLocalMissingMsg: 'Markdown dosyasında bazı içerikler eksik',
    pdfMdLocalScannedDetail:
      'Düzenlenebilir metin tanınamadığından Markdown dosyasında kullanılabilir içerik yok.',
    pdfMdLocalDroppedDetail:
      '{pages} numaralı sayfa(lar) güvenilir biçimde yeniden oluşturulamadı; Markdown görüntü taşıyamadığından içerikleri eksik.',
    pdfDocxLocalScannedDetail:
      'Sayfalar görünümlerini korumak için görüntü olarak dışa aktarıldı; düzenlenebilir metin tanınamadı.',
    pdfDocxLocalDegradedMsg: 'Bazı sayfalar görüntü olarak dışa aktarıldı',
    pdfDocxLocalDegradedDetail:
      '{pages} numaralı sayfa(lar) güvenilir biçimde yeniden oluşturulamadı ve tam sayfa görüntü olarak dışa aktarıldı.',
    pdfDocxLocalOcrMsg: 'Taranmış sayfalar düzenlenebilir metne dönüştürüldü',
    pdfDocxLocalOcrDetail:
      '{pages} numaralı sayfa(lar) taramaydı; metinleri cihaz üzerinde OCR ile kurtarıldı. Lütfen sonucu gözden geçirin.',
    pdfDocxLocalEncryptedDetail: 'Bu PDF şifreli ve doğru parola olmadan açılamadı.',
    pdfDocxLocalUnsupportedEncDetail:
      'Bu PDF sertifika tabanlı veya desteklenmeyen başka bir şifreleme kullanıyor ve dönüştürülemez.',
    pdfPwdTitle: 'Parola Girin',
    pdfPwdPrompt: 'Bu PDF şifreli. Açmak için parolayı girin:',
    pdfPwdRetryPrompt: 'Parola yanlış. Lütfen yeniden deneyin.',
    pdfPwdOk: 'Tamam',
    pdfPwdVerifying: 'Parola doğrulanıyor…',
    pdfPwdLabel: 'Parola',
    pdfPwdPlaceholder: 'Açma parolasını girin',
    pdfPwdShow: 'Parolayı göster',
    pdfPwdHide: 'Parolayı gizle',
    pdfDocxLocalCorruptDetail: 'Dosya bozuk veya geçerli bir PDF değil ve dönüştürülemez.',
    dlgPickSaveDir: 'Varsayılan Kayıt Konumunu Seçin',
    errSaveDirUnusable:
      'Seçilen klasör yazılabilir değil ve varsayılan kayıt konumu olarak kullanılamaz',
  },
  ja: {
    menuTabSave: '保存',
    menuTabSaveAs: '名前を付けて保存…',
    menuTabPrint: '印刷…',
    menuTabRename: '名前を変更',
    menuTabDuplicate: '複製（保存済みファイルのコピー）',
    menuTabSplitBeside: '左右に分割',
    menuTabCopyPath: 'パスをコピー',
    menuTabCopyName: 'ファイル名をコピー',
    menuTabReveal: 'フォルダーで表示',
    menuTabOpenDefault: '既定のアプリで開く',
    menuTabMoveLeft: '左へ移動',
    menuTabMoveRight: '右へ移動',
    menuTabCloseOthers: '他のタブを閉じる',
    menuTabCloseRight: '右側のタブを閉じる',
    menuTabCloseAll: 'すべてのタブを閉じる',
    menuTabReopen: '閉じたタブを再度開く',
    menuTabPin: 'タブをピン留め（スリープしない）',
    menuTabUnpin: 'タブのピン留めを解除',
    dlgAddFolderRoot: 'フォルダーをホームに追加',
    watchdogTitle: 'ドキュメントのリソース使用量が過大です',
    watchdogBody:
      '「{title}」が数分間にわたり大量のメモリまたは CPU を使用しています（メモリ {memory} MB、CPU {cpu}%）。そのまま待つか、このドキュメントを閉じることができます（未保存の変更がある場合は保存を確認します）。診断情報を記録しました。',
    watchdogWait: '待つ',
    watchdogClose: 'ドキュメントを閉じる',
    watchdogIgnore: '今回は再通知しない',
    errFolderRootUnusable: '選択したフォルダーを読み取れません',
    menuFile: 'ファイル',
    menuSectionNew: '新規作成',
    menuOpenInNewWindow: '新しいウィンドウで開く',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: '無題のスプレッドシート',
    untitledDoc: '無題のドキュメント',
    untitledDeck: '無題のプレゼンテーション',
    untitledMarkdown: '無題の Markdown',
    untitledPdf: '無題の PDF',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'PDF として書き出す…',
    menuExportImages: '画像としてエクスポート…',
    menuOpenInDocs: 'Docs 文書に変換して開く',
    menuPrint: '印刷…',
    menuOpen: '開く…',
    menuSave: '保存',
    menuSaveAs: '名前を付けて保存…',
    menuClose: '閉じる',
    menuEdit: '編集',
    menuView: '表示',
    menuUiZoomIn: 'UI を拡大',
    menuUiZoomOut: 'UI を縮小',
    menuUiZoomReset: 'UI の拡大率を 100% にリセット',
    menuWindow: 'ウィンドウ',
    menuHome: 'ホーム',
    backToHome: 'ホームに戻る',
    returnToCitationOrigin: '原稿に戻る',
    dlgOpenTitle: 'ファイルを開く',
    filterSupported: '対応ファイル',
    filterWord: 'Word 文書',
    filterExcel: 'Excel ブック',
    filterPpt: 'PowerPoint プレゼンテーション',
    filterMarkdown: 'テキストファイル (Markdown, TXT, JSON)',
    filterHtml: 'HTML ドキュメント',
    filterPdf: 'PDF ドキュメント',
    errBadArgs: '引数が無効です',
    errBadName: 'ファイル名が無効です',
    errBadExtension: 'その拡張子はサポートされていないため、ファイルを開けなくなります',
    errMissing: 'ファイルが見つかりません',
    errExists: '同名のファイルが既に存在します',
    errRenameFailed: '名前の変更に失敗しました',
    errPdfSaveAsFailed: 'PDF のコピーを保存できませんでした',
    errNewTabFailed: '新規ドキュメントを作成できませんでした',
    errDuplicateFailed: 'ファイルを複製できませんでした',
    errUnsupportedExt: '.{ext} 形式には対応していません',
    copySuffix: 'コピー',
    menuHelp: 'ヘルプ',
    thirdPartyNotices: 'サードパーティソフトウェアに関する通知',
    menuExportDocx: 'Word として書き出す…',
    btnCancel: 'キャンセル',
    pdfDocxFailedMsg: 'Word への書き出しに失敗しました',
    pdfConvertFailedMsg: 'Markdown / HTML への書き出しに失敗しました',
    pdfDocxBusyMsg: 'Word への書き出しが進行中です。完了までお待ちください。',
    menuExportPptx: 'PowerPoint として書き出す…',
    pdfPptxFailedMsg: 'PowerPoint への書き出しに失敗しました',
    pdfPptxBusyMsg: '変換が進行中です。現在の書き出しが完了するまでお待ちください。',
    pdfPptxLocalScannedDetail:
      '各ページは画像として書き出されたため、スライド内のテキストは編集できません。',
    menuExportXlsx: 'Excel として書き出す…',
    pdfXlsxFailedMsg: 'Excel への書き出しに失敗しました',
    pdfXlsxBusyMsg: '変換が進行中です。現在の書き出しが完了するまでお待ちください。',
    pdfXlsxLocalScannedDetail:
      'スキャンされたページはセルに変換できないため、各ページのワークシートに通知行を書き込みました。',
    pdfXlsxLocalSkippedMsg: '一部のページはセルに変換されませんでした',
    pdfXlsxLocalSkippedDetail:
      'ページ {pages} はセルに変換できなかったため、対応するワークシートに通知行を書き込みました。',
    pdfDocxLocalScannedMsg: 'スキャン文書を検出しました',
    pdfMdLocalMissingMsg: 'Markdown に一部の内容が含まれていません',
    pdfMdLocalScannedDetail:
      '編集可能なテキストを認識できなかったため、Markdown ファイルに利用できる内容がありません。',
    pdfMdLocalDroppedDetail:
      'ページ {pages} はレイアウトを確実に再構築できませんでした。Markdown は画像を保持できないため、これらのページの内容は含まれていません。',
    pdfDocxLocalScannedDetail:
      '見た目を保つため各ページを画像として書き出しました。編集可能なテキストは認識できませんでした。',
    pdfDocxLocalDegradedMsg: '一部のページを画像として書き出しました',
    pdfDocxLocalDegradedDetail:
      'ページ {pages} はレイアウトを正確に再構築できなかったため、ページ全体を画像として書き出しました。',
    pdfDocxLocalOcrMsg: 'スキャンページを編集可能なテキストに変換しました',
    pdfDocxLocalOcrDetail:
      'ページ {pages} はスキャン画像のため、ローカル OCR でテキストを復元しました。内容の確認をおすすめします。',
    pdfDocxLocalEncryptedDetail:
      'このPDFは暗号化されており、正しいパスワードがないため変換できませんでした。',
    pdfDocxLocalUnsupportedEncDetail:
      'このPDFは証明書ベースまたは未対応の暗号化方式を使用しているため、変換できません。',
    pdfPwdTitle: 'パスワードを入力',
    pdfPwdPrompt: 'このPDFは暗号化されています。開くためのパスワードを入力してください：',
    pdfPwdRetryPrompt: 'パスワードが正しくありません。もう一度お試しください。',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'パスワードを確認しています…',
    pdfPwdLabel: 'パスワード',
    pdfPwdPlaceholder: '開くパスワードを入力',
    pdfPwdShow: 'パスワードを表示',
    pdfPwdHide: 'パスワードを非表示',
    pdfDocxLocalCorruptDetail: 'ファイルが破損しているか有効なPDFではないため、変換できません。',
    dlgPickSaveDir: '既定の保存先を選択',
    errSaveDirUnusable:
      '選択したフォルダーは書き込みできないため、既定の保存先として使用できません',
  },
  ko: {
    menuTabSave: '저장',
    menuTabSaveAs: '다른 이름으로 저장…',
    menuTabPrint: '인쇄…',
    menuTabRename: '이름 바꾸기',
    menuTabDuplicate: '복제(저장된 파일 복사)',
    menuTabSplitBeside: '나란히 분할',
    menuTabCopyPath: '경로 복사',
    menuTabCopyName: '파일 이름 복사',
    menuTabReveal: '폴더에서 표시',
    menuTabOpenDefault: '기본 앱으로 열기',
    menuTabMoveLeft: '왼쪽으로 이동',
    menuTabMoveRight: '오른쪽으로 이동',
    menuTabCloseOthers: '다른 탭 닫기',
    menuTabCloseRight: '오른쪽 탭 닫기',
    menuTabCloseAll: '모든 탭 닫기',
    menuTabReopen: '닫힌 탭 다시 열기',
    menuTabPin: '탭 고정(절전 안 함)',
    menuTabUnpin: '탭 고정 해제',
    dlgAddFolderRoot: '홈에 폴더 추가',
    watchdogTitle: '문서가 리소스를 과도하게 사용하고 있습니다',
    watchdogBody:
      '"{title}"이(가) 몇 분 동안 많은 메모리 또는 CPU를 사용하고 있습니다(메모리 {memory} MB, CPU {cpu}%). 계속 기다리거나 이 문서를 닫을 수 있습니다(저장되지 않은 변경 사항이 있으면 먼저 저장 여부를 묻습니다). 진단 정보가 기록되었습니다.',
    watchdogWait: '계속 기다리기',
    watchdogClose: '문서 닫기',
    watchdogIgnore: '다시 알리지 않음',
    errFolderRootUnusable: '선택한 폴더를 읽을 수 없습니다',
    menuFile: '파일',
    menuSectionNew: '새로 만들기',
    menuOpenInNewWindow: '새 창에서 열기',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: '제목 없는 스프레드시트',
    untitledDoc: '제목 없는 문서',
    untitledDeck: '제목 없는 프레젠테이션',
    untitledMarkdown: '제목 없는 Markdown',
    untitledPdf: '제목 없는 PDF',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'PDF로 내보내기…',
    menuExportImages: '이미지로 내보내기…',
    menuOpenInDocs: 'Docs 문서로 변환하여 열기',
    menuPrint: '인쇄…',
    menuOpen: '열기…',
    menuSave: '저장',
    menuSaveAs: '다른 이름으로 저장…',
    menuClose: '닫기',
    menuEdit: '편집',
    menuView: '보기',
    menuUiZoomIn: 'UI 확대',
    menuUiZoomOut: 'UI 축소',
    menuUiZoomReset: 'UI 배율을 100%로 다시 설정',
    menuWindow: '창',
    menuHome: '홈',
    backToHome: '홈으로 돌아가기',
    returnToCitationOrigin: '원고로 돌아가기',
    dlgOpenTitle: '파일 열기',
    filterSupported: '지원되는 파일',
    filterWord: 'Word 문서',
    filterExcel: 'Excel 통합 문서',
    filterPpt: 'PowerPoint 프레젠테이션',
    filterMarkdown: '텍스트 파일 (Markdown, TXT, JSON)',
    filterHtml: 'HTML 문서',
    filterPdf: 'PDF 문서',
    errBadArgs: '잘못된 인수입니다',
    errBadName: '파일 이름이 잘못되었습니다',
    errBadExtension: '지원하지 않는 확장자이며 파일을 열 수 없게 됩니다',
    errMissing: '파일을 찾을 수 없습니다',
    errExists: '같은 이름의 파일이 이미 있습니다',
    errRenameFailed: '이름 바꾸기에 실패했습니다',
    errPdfSaveAsFailed: 'PDF 복사본을 저장할 수 없습니다',
    errNewTabFailed: '새 문서를 만들지 못했습니다',
    errDuplicateFailed: '파일을 복제할 수 없습니다',
    errUnsupportedExt: '.{ext} 형식은 지원되지 않습니다',
    copySuffix: '복사본',
    menuHelp: '도움말',
    thirdPartyNotices: '타사 소프트웨어 고지',
    menuExportDocx: 'Word로 내보내기…',
    btnCancel: '취소',
    pdfDocxFailedMsg: 'Word로 내보내기 실패',
    pdfConvertFailedMsg: 'Markdown / HTML로 내보내기 실패',
    pdfDocxBusyMsg: 'Word 내보내기가 이미 진행 중입니다. 완료될 때까지 기다려 주세요.',
    menuExportPptx: 'PowerPoint로 내보내기…',
    pdfPptxFailedMsg: 'PowerPoint 내보내기 실패',
    pdfPptxBusyMsg: '변환이 진행 중입니다. 현재 내보내기가 완료될 때까지 기다려 주세요.',
    pdfPptxLocalScannedDetail:
      '각 페이지가 이미지로 내보내져 슬라이드의 텍스트를 편집할 수 없습니다.',
    menuExportXlsx: 'Excel로 내보내기…',
    pdfXlsxFailedMsg: 'Excel 내보내기 실패',
    pdfXlsxBusyMsg: '변환이 진행 중입니다. 현재 내보내기가 완료될 때까지 기다려 주세요.',
    pdfXlsxLocalScannedDetail:
      '스캔된 페이지는 셀로 변환할 수 없어 각 페이지의 워크시트에 알림 행을 기록했습니다.',
    pdfXlsxLocalSkippedMsg: '일부 페이지가 셀로 변환되지 않았습니다',
    pdfXlsxLocalSkippedDetail:
      '{pages} 페이지는 셀로 변환할 수 없어 해당 워크시트에 알림 행을 기록했습니다.',
    pdfDocxLocalScannedMsg: '스캔 문서가 감지되었습니다',
    pdfMdLocalMissingMsg: 'Markdown에 일부 내용이 빠져 있습니다',
    pdfMdLocalScannedDetail:
      '편집 가능한 텍스트를 인식하지 못해 Markdown 파일에 사용할 수 있는 내용이 없습니다.',
    pdfMdLocalDroppedDetail:
      '{pages} 페이지는 레이아웃을 안정적으로 재구성할 수 없었습니다. Markdown은 이미지를 담을 수 없어 해당 페이지의 내용이 빠져 있습니다.',
    pdfDocxLocalScannedDetail:
      '모양을 유지하기 위해 각 페이지를 이미지로 내보냈습니다. 편집 가능한 텍스트를 인식할 수 없었습니다.',
    pdfDocxLocalDegradedMsg: '일부 페이지가 이미지로 내보내졌습니다',
    pdfDocxLocalDegradedDetail:
      '{pages}쪽은 레이아웃을 안정적으로 재구성할 수 없어 전체 페이지 이미지로 내보냈습니다.',
    pdfDocxLocalOcrMsg: '스캔 페이지를 편집 가능한 텍스트로 변환했습니다',
    pdfDocxLocalOcrDetail:
      '{pages}페이지는 스캔 이미지로, 로컬 OCR로 텍스트를 복원했습니다. 결과를 검토해 주세요.',
    pdfDocxLocalEncryptedDetail:
      '이 PDF는 암호화되어 있으며 올바른 비밀번호가 없어 변환할 수 없습니다.',
    pdfDocxLocalUnsupportedEncDetail:
      '이 PDF는 인증서 기반이거나 지원되지 않는 암호화 방식을 사용하므로 변환할 수 없습니다.',
    pdfPwdTitle: '비밀번호 입력',
    pdfPwdPrompt: '이 PDF는 암호화되어 있습니다. 열기 위한 비밀번호를 입력하세요:',
    pdfPwdRetryPrompt: '비밀번호가 올바르지 않습니다. 다시 시도하세요.',
    pdfPwdOk: '확인',
    pdfPwdVerifying: '비밀번호 확인 중…',
    pdfPwdLabel: '암호',
    pdfPwdPlaceholder: '열기 암호 입력',
    pdfPwdShow: '암호 표시',
    pdfPwdHide: '암호 숨기기',
    pdfDocxLocalCorruptDetail: '파일이 손상되었거나 유효한 PDF가 아니어서 변환할 수 없습니다.',
    dlgPickSaveDir: '기본 저장 위치 선택',
    errSaveDirUnusable: '선택한 폴더에 쓸 수 없어 기본 저장 위치로 사용할 수 없습니다',
  },
  fr: {
    menuTabSave: 'Enregistrer',
    menuTabSaveAs: 'Enregistrer sous…',
    menuTabPrint: 'Imprimer…',
    menuTabRename: 'Renommer',
    menuTabDuplicate: 'Dupliquer (copier le fichier enregistré)',
    menuTabSplitBeside: 'Afficher côte à côte',
    menuTabCopyPath: 'Copier le chemin',
    menuTabCopyName: 'Copier le nom du fichier',
    menuTabReveal: 'Afficher dans le dossier',
    menuTabOpenDefault: "Ouvrir avec l'application par défaut",
    menuTabMoveLeft: 'Déplacer vers la gauche',
    menuTabMoveRight: 'Déplacer vers la droite',
    menuTabCloseOthers: 'Fermer les autres onglets',
    menuTabCloseRight: 'Fermer les onglets à droite',
    menuTabCloseAll: 'Fermer tous les onglets',
    menuTabReopen: "Rouvrir l'onglet fermé",
    menuTabPin: 'Épingler l’onglet (garder chargé)',
    menuTabUnpin: 'Désépingler l’onglet',
    dlgAddFolderRoot: "Ajouter un dossier à l'accueil",
    watchdogTitle: 'Le document consomme trop de ressources',
    watchdogBody:
      '« {title} » utilise beaucoup de mémoire ou de processeur depuis plusieurs minutes ({memory} Mo, {cpu} % CPU). Vous pouvez continuer à attendre ou fermer ce document (il vous sera d’abord demandé d’enregistrer les modifications non sauvegardées). Les diagnostics ont été enregistrés.',
    watchdogWait: 'Continuer d’attendre',
    watchdogClose: 'Fermer le document',
    watchdogIgnore: 'Ne plus rappeler',
    errFolderRootUnusable: 'Le dossier sélectionné ne peut pas être lu',
    menuFile: 'Fichier',
    menuSectionNew: 'Nouveau',
    menuOpenInNewWindow: 'Ouvrir dans une nouvelle fenêtre',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Feuille de calcul sans titre',
    untitledDoc: 'Document sans titre',
    untitledDeck: 'Présentation sans titre',
    untitledMarkdown: 'Markdown sans titre',
    untitledPdf: 'PDF sans titre',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Exporter en PDF…',
    menuExportImages: 'Exporter en images…',
    menuOpenInDocs: 'Convertir et ouvrir dans Docs',
    menuPrint: 'Imprimer…',
    menuOpen: 'Ouvrir…',
    menuSave: 'Enregistrer',
    menuSaveAs: 'Enregistrer sous…',
    menuClose: 'Fermer',
    menuEdit: 'Édition',
    menuView: 'Affichage',
    menuUiZoomIn: "Agrandir l'interface",
    menuUiZoomOut: "Réduire l'interface",
    menuUiZoomReset: "Réinitialiser le zoom de l'interface à 100%",
    menuWindow: 'Fenêtre',
    menuHome: 'Accueil',
    backToHome: "Retour à l'accueil",
    returnToCitationOrigin: 'Revenir au manuscrit',
    dlgOpenTitle: 'Ouvrir un fichier',
    filterSupported: 'Fichiers pris en charge',
    filterWord: 'Documents Word',
    filterExcel: 'Classeurs Excel',
    filterPpt: 'Présentations PowerPoint',
    filterMarkdown: 'Fichiers texte (Markdown, TXT, JSON)',
    filterHtml: 'Documents HTML',
    filterPdf: 'Documents PDF',
    errBadArgs: 'Arguments non valides',
    errBadName: 'Nom de fichier non valide',
    errBadExtension: 'Cette extension n’est pas prise en charge et le fichier ne s’ouvrirait plus',
    errMissing: 'Fichier introuvable',
    errExists: 'Un fichier du même nom existe déjà',
    errRenameFailed: 'Échec du renommage',
    errPdfSaveAsFailed: 'Impossible d’enregistrer la copie du PDF',
    errNewTabFailed: 'Impossible de créer le nouveau document',
    errDuplicateFailed: 'Impossible de dupliquer le fichier',
    errUnsupportedExt: 'les fichiers .{ext} ne sont pas pris en charge',
    copySuffix: 'copie',
    menuHelp: 'Aide',
    thirdPartyNotices: 'Mentions relatives aux logiciels tiers',
    menuExportDocx: 'Exporter en Word…',
    btnCancel: 'Annuler',
    pdfDocxFailedMsg: "Échec de l'export en Word",
    pdfConvertFailedMsg: "Échec de l'export en Markdown / HTML",
    pdfDocxBusyMsg: "Un export en Word est déjà en cours. Veuillez attendre qu'il se termine.",
    menuExportPptx: 'Exporter en PowerPoint…',
    pdfPptxFailedMsg: "Échec de l'exportation en PowerPoint",
    pdfPptxBusyMsg: "Une exportation est déjà en cours. Veuillez attendre qu'elle se termine.",
    pdfPptxLocalScannedDetail:
      "Chaque page a été exportée sous forme d'image ; le texte des diapositives n'est pas modifiable.",
    menuExportXlsx: 'Exporter en Excel…',
    pdfXlsxFailedMsg: "Échec de l'exportation en Excel",
    pdfXlsxBusyMsg: "Une exportation est déjà en cours. Veuillez attendre qu'elle se termine.",
    pdfXlsxLocalScannedDetail:
      "Les pages numérisées ne peuvent pas être converties en cellules ; la feuille de chaque page contient une ligne d'avertissement.",
    pdfXlsxLocalSkippedMsg: "Certaines pages n'ont pas été converties en cellules",
    pdfXlsxLocalSkippedDetail:
      "Les pages {pages} n'ont pas pu être converties en cellules ; leurs feuilles contiennent une ligne d'avertissement.",
    pdfDocxLocalScannedMsg: 'Document numérisé détecté',
    pdfMdLocalMissingMsg: 'Une partie du contenu manque dans le Markdown',
    pdfMdLocalScannedDetail:
      "Aucun texte modifiable n'a pu être reconnu ; le fichier Markdown ne contient aucun contenu exploitable.",
    pdfMdLocalDroppedDetail:
      "La ou les pages {pages} n'ont pas pu être reconstruites de façon fiable ; le Markdown ne peut pas contenir d'images, leur contenu est donc absent.",
    pdfDocxLocalScannedDetail:
      "Les pages ont été exportées sous forme d'images pour préserver leur apparence ; aucun texte modifiable n'a pu être reconnu.",
    pdfDocxLocalDegradedMsg: 'Certaines pages ont été exportées en images',
    pdfDocxLocalDegradedDetail:
      "Les pages {pages} n'ont pas pu être reconstruites de manière fiable et ont été exportées en images pleine page.",
    pdfDocxLocalOcrMsg: 'Pages numérisées converties en texte modifiable',
    pdfDocxLocalOcrDetail:
      'Les pages {pages} étaient des numérisations ; leur texte a été restitué par OCR local. Veuillez relire le résultat.',
    pdfDocxLocalEncryptedDetail:
      "Ce PDF est chiffré et n'a pas pu être ouvert sans le mot de passe correct.",
    pdfDocxLocalUnsupportedEncDetail:
      'Ce PDF utilise un chiffrement par certificat ou un chiffrement non pris en charge et ne peut pas être converti.',
    pdfPwdTitle: 'Saisir le mot de passe',
    pdfPwdPrompt: "Ce PDF est chiffré. Saisissez le mot de passe pour l'ouvrir :",
    pdfPwdRetryPrompt: 'Mot de passe incorrect. Veuillez réessayer.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Vérification du mot de passe…',
    pdfPwdLabel: 'Mot de passe',
    pdfPwdPlaceholder: 'Saisissez le mot de passe d’ouverture',
    pdfPwdShow: 'Afficher le mot de passe',
    pdfPwdHide: 'Masquer le mot de passe',
    pdfDocxLocalCorruptDetail:
      "Le fichier est endommagé ou n'est pas un PDF valide et ne peut pas être converti.",
    dlgPickSaveDir: "Choisir l'emplacement d'enregistrement par défaut",
    errSaveDirUnusable:
      "Le dossier sélectionné n'est pas accessible en écriture et ne peut pas servir d'emplacement d'enregistrement par défaut",
  },
  de: {
    menuTabSave: 'Speichern',
    menuTabSaveAs: 'Speichern unter…',
    menuTabPrint: 'Drucken…',
    menuTabRename: 'Umbenennen',
    menuTabDuplicate: 'Duplizieren (gespeicherte Datei kopieren)',
    menuTabSplitBeside: 'Nebeneinander teilen',
    menuTabCopyPath: 'Pfad kopieren',
    menuTabCopyName: 'Dateinamen kopieren',
    menuTabReveal: 'Im Ordner anzeigen',
    menuTabOpenDefault: 'Mit Standard-App öffnen',
    menuTabMoveLeft: 'Nach links verschieben',
    menuTabMoveRight: 'Nach rechts verschieben',
    menuTabCloseOthers: 'Andere Tabs schließen',
    menuTabCloseRight: 'Rechts liegende Tabs schließen',
    menuTabCloseAll: 'Alle Tabs schließen',
    menuTabReopen: 'Geschlossenen Tab wieder öffnen',
    menuTabPin: 'Tab anheften (geladen lassen)',
    menuTabUnpin: 'Tab lösen',
    dlgAddFolderRoot: 'Ordner zur Startseite hinzufügen',
    watchdogTitle: 'Dokument beansprucht zu viele Ressourcen',
    watchdogBody:
      '„{title}“ belegt seit mehreren Minuten viel Arbeitsspeicher oder CPU ({memory} MB, {cpu} % CPU). Sie können weiter warten oder das Dokument schließen (bei ungespeicherten Änderungen werden Sie zuerst zum Speichern gefragt). Diagnosedaten wurden aufgezeichnet.',
    watchdogWait: 'Weiter warten',
    watchdogClose: 'Dokument schließen',
    watchdogIgnore: 'Nicht mehr erinnern',
    errFolderRootUnusable: 'Der ausgewählte Ordner kann nicht gelesen werden',
    menuFile: 'Datei',
    menuSectionNew: 'Neu',
    menuOpenInNewWindow: 'In neuem Fenster öffnen',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Unbenannte Tabelle',
    untitledDoc: 'Unbenanntes Dokument',
    untitledDeck: 'Unbenannte Präsentation',
    untitledMarkdown: 'Unbenanntes Markdown',
    untitledPdf: 'Unbenanntes PDF',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Als PDF exportieren…',
    menuExportImages: 'Als Bilder exportieren…',
    menuOpenInDocs: 'In Docs umwandeln und öffnen',
    menuPrint: 'Drucken…',
    menuOpen: 'Öffnen…',
    menuSave: 'Speichern',
    menuSaveAs: 'Speichern unter…',
    menuClose: 'Schließen',
    menuEdit: 'Bearbeiten',
    menuView: 'Ansicht',
    menuUiZoomIn: 'Oberfläche vergrößern',
    menuUiZoomOut: 'Oberfläche verkleinern',
    menuUiZoomReset: 'Zoom der Oberfläche auf 100% zurücksetzen',
    menuWindow: 'Fenster',
    menuHome: 'Startseite',
    backToHome: 'Zurück zur Startseite',
    returnToCitationOrigin: 'Zum Manuskript zurückkehren',
    dlgOpenTitle: 'Datei öffnen',
    filterSupported: 'Unterstützte Dateien',
    filterWord: 'Word-Dokumente',
    filterExcel: 'Excel-Arbeitsmappen',
    filterPpt: 'PowerPoint-Präsentationen',
    filterMarkdown: 'Textdateien (Markdown, TXT, JSON)',
    filterHtml: 'HTML-Dokumente',
    filterPdf: 'PDF-Dokumente',
    errBadArgs: 'Ungültige Argumente',
    errBadName: 'Ungültiger Dateiname',
    errBadExtension:
      'Diese Erweiterung wird nicht unterstützt, die Datei ließe sich nicht mehr öffnen',
    errMissing: 'Datei nicht gefunden',
    errExists: 'Eine Datei mit diesem Namen existiert bereits',
    errRenameFailed: 'Umbenennen fehlgeschlagen',
    errPdfSaveAsFailed: 'Die PDF-Kopie konnte nicht gespeichert werden',
    errNewTabFailed: 'Neues Dokument konnte nicht erstellt werden',
    errDuplicateFailed: 'Datei konnte nicht dupliziert werden',
    errUnsupportedExt: '.{ext}-Dateien werden nicht unterstützt',
    copySuffix: 'Kopie',
    menuHelp: 'Hilfe',
    thirdPartyNotices: 'Hinweise zu Drittanbietersoftware',
    menuExportDocx: 'Als Word exportieren…',
    btnCancel: 'Abbrechen',
    pdfDocxFailedMsg: 'Word-Export fehlgeschlagen',
    pdfConvertFailedMsg: 'Markdown / HTML-Export fehlgeschlagen',
    pdfDocxBusyMsg: 'Ein Word-Export läuft bereits. Bitte warten Sie, bis er abgeschlossen ist.',
    menuExportPptx: 'Als PowerPoint exportieren…',
    pdfPptxFailedMsg: 'Export als PowerPoint fehlgeschlagen',
    pdfPptxBusyMsg: 'Ein Export läuft bereits. Bitte warten Sie, bis er abgeschlossen ist.',
    pdfPptxLocalScannedDetail:
      'Jede Seite wurde als Bild exportiert; der Text auf den Folien ist nicht bearbeitbar.',
    menuExportXlsx: 'Als Excel exportieren…',
    pdfXlsxFailedMsg: 'Export als Excel fehlgeschlagen',
    pdfXlsxBusyMsg: 'Ein Export läuft bereits. Bitte warten Sie, bis er abgeschlossen ist.',
    pdfXlsxLocalScannedDetail:
      'Gescannte Seiten können nicht in Zellen umgewandelt werden; das Arbeitsblatt jeder Seite enthält stattdessen eine Hinweiszeile.',
    pdfXlsxLocalSkippedMsg: 'Einige Seiten wurden nicht in Zellen umgewandelt',
    pdfXlsxLocalSkippedDetail:
      'Die Seiten {pages} konnten nicht in Zellen umgewandelt werden; ihre Arbeitsblätter enthalten stattdessen eine Hinweiszeile.',
    pdfDocxLocalScannedMsg: 'Gescanntes Dokument erkannt',
    pdfMdLocalMissingMsg: 'Im Markdown fehlt ein Teil des Inhalts',
    pdfMdLocalScannedDetail:
      'Es konnte kein bearbeitbarer Text erkannt werden, die Markdown-Datei enthält keinen verwertbaren Inhalt.',
    pdfMdLocalDroppedDetail:
      'Seite(n) {pages} konnten nicht zuverlässig rekonstruiert werden; Markdown kann keine Bilder enthalten, daher fehlt ihr Inhalt.',
    pdfDocxLocalScannedDetail:
      'Die Seiten wurden als Bilder exportiert, um ihr Aussehen zu erhalten. Es konnte kein bearbeitbarer Text erkannt werden.',
    pdfDocxLocalDegradedMsg: 'Einige Seiten wurden als Bilder exportiert',
    pdfDocxLocalDegradedDetail:
      'Seite(n) {pages} konnten nicht zuverlässig rekonstruiert werden und wurden als ganzseitige Bilder exportiert.',
    pdfDocxLocalOcrMsg: 'Gescannte Seiten in bearbeitbaren Text umgewandelt',
    pdfDocxLocalOcrDetail:
      'Seite(n) {pages} waren Scans; der Text wurde per lokaler OCR wiederhergestellt. Bitte prüfen Sie das Ergebnis.',
    pdfDocxLocalEncryptedDetail:
      'Diese PDF ist verschlüsselt und konnte ohne das richtige Passwort nicht geöffnet werden.',
    pdfDocxLocalUnsupportedEncDetail:
      'Diese PDF verwendet eine zertifikatsbasierte oder nicht unterstützte Verschlüsselung und kann nicht konvertiert werden.',
    pdfPwdTitle: 'Passwort eingeben',
    pdfPwdPrompt: 'Diese PDF ist verschlüsselt. Geben Sie das Passwort zum Öffnen ein:',
    pdfPwdRetryPrompt: 'Falsches Passwort. Bitte versuchen Sie es erneut.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Passwort wird überprüft…',
    pdfPwdLabel: 'Passwort',
    pdfPwdPlaceholder: 'Passwort zum Öffnen eingeben',
    pdfPwdShow: 'Passwort anzeigen',
    pdfPwdHide: 'Passwort ausblenden',
    pdfDocxLocalCorruptDetail:
      'Die Datei ist beschädigt oder keine gültige PDF und kann nicht konvertiert werden.',
    dlgPickSaveDir: 'Standard-Speicherort auswählen',
    errSaveDirUnusable:
      'Der ausgewählte Ordner ist nicht beschreibbar und kann nicht als Standard-Speicherort verwendet werden',
  },
  es: {
    menuTabSave: 'Guardar',
    menuTabSaveAs: 'Guardar como…',
    menuTabPrint: 'Imprimir…',
    menuTabRename: 'Cambiar nombre',
    menuTabDuplicate: 'Duplicar (copiar archivo guardado)',
    menuTabSplitBeside: 'Dividir en paralelo',
    menuTabCopyPath: 'Copiar ruta',
    menuTabCopyName: 'Copiar nombre de archivo',
    menuTabReveal: 'Mostrar en la carpeta',
    menuTabOpenDefault: 'Abrir con la aplicación predeterminada',
    menuTabMoveLeft: 'Mover a la izquierda',
    menuTabMoveRight: 'Mover a la derecha',
    menuTabCloseOthers: 'Cerrar las demás pestañas',
    menuTabCloseRight: 'Cerrar pestañas a la derecha',
    menuTabCloseAll: 'Cerrar todas las pestañas',
    menuTabReopen: 'Reabrir pestaña cerrada',
    menuTabPin: 'Fijar pestaña (mantener cargada)',
    menuTabUnpin: 'Desfijar pestaña',
    dlgAddFolderRoot: 'Añadir carpeta al inicio',
    watchdogTitle: 'El documento consume demasiados recursos',
    watchdogBody:
      '«{title}» lleva varios minutos usando mucha memoria o CPU ({memory} MB, {cpu} % de CPU). Puedes seguir esperando o cerrar el documento (antes se te pedirá guardar los cambios sin guardar). Se ha registrado el diagnóstico.',
    watchdogWait: 'Seguir esperando',
    watchdogClose: 'Cerrar documento',
    watchdogIgnore: 'No recordar de nuevo',
    errFolderRootUnusable: 'No se puede leer la carpeta seleccionada',
    menuFile: 'Archivo',
    menuSectionNew: 'Nuevo',
    menuOpenInNewWindow: 'Abrir en una ventana nueva',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Hoja de cálculo sin título',
    untitledDoc: 'Documento sin título',
    untitledDeck: 'Presentación sin título',
    untitledMarkdown: 'Markdown sin título',
    untitledPdf: 'PDF sin título',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Exportar como PDF…',
    menuExportImages: 'Exportar como imágenes…',
    menuOpenInDocs: 'Convertir y abrir en Docs',
    menuPrint: 'Imprimir…',
    menuOpen: 'Abrir…',
    menuSave: 'Guardar',
    menuSaveAs: 'Guardar como…',
    menuClose: 'Cerrar',
    menuEdit: 'Edición',
    menuView: 'Ver',
    menuUiZoomIn: 'Agrandar la interfaz',
    menuUiZoomOut: 'Reducir la interfaz',
    menuUiZoomReset: 'Restablecer el zoom de la interfaz al 100%',
    menuWindow: 'Ventana',
    menuHome: 'Inicio',
    backToHome: 'Volver al inicio',
    returnToCitationOrigin: 'Volver al manuscrito',
    dlgOpenTitle: 'Abrir archivo',
    filterSupported: 'Archivos compatibles',
    filterWord: 'Documentos de Word',
    filterExcel: 'Libros de Excel',
    filterPpt: 'Presentaciones de PowerPoint',
    filterMarkdown: 'Archivos de texto (Markdown, TXT, JSON)',
    filterHtml: 'Documentos HTML',
    filterPdf: 'Documentos PDF',
    errBadArgs: 'Argumentos no válidos',
    errBadName: 'Nombre de archivo no válido',
    errBadExtension: 'Esa extensión no es compatible y el archivo dejaría de abrirse',
    errMissing: 'Archivo no encontrado',
    errExists: 'Ya existe un archivo con ese nombre',
    errRenameFailed: 'No se pudo cambiar el nombre',
    errPdfSaveAsFailed: 'No se pudo guardar la copia del PDF',
    errNewTabFailed: 'No se pudo crear el nuevo documento',
    errDuplicateFailed: 'No se pudo duplicar el archivo',
    errUnsupportedExt: 'los archivos .{ext} no son compatibles',
    copySuffix: 'copia',
    menuHelp: 'Ayuda',
    thirdPartyNotices: 'Avisos de software de terceros',
    menuExportDocx: 'Exportar como Word…',
    btnCancel: 'Cancelar',
    pdfDocxFailedMsg: 'Error al exportar como Word',
    pdfConvertFailedMsg: 'Error al exportar como Markdown / HTML',
    pdfDocxBusyMsg: 'Ya hay una exportación a Word en curso. Espera a que termine.',
    menuExportPptx: 'Exportar como PowerPoint…',
    pdfPptxFailedMsg: 'Error al exportar como PowerPoint',
    pdfPptxBusyMsg: 'Ya hay una exportación en curso. Espere a que termine.',
    pdfPptxLocalScannedDetail:
      'Cada página se exportó como imagen; el texto de las diapositivas no es editable.',
    menuExportXlsx: 'Exportar como Excel…',
    pdfXlsxFailedMsg: 'Error al exportar como Excel',
    pdfXlsxBusyMsg: 'Ya hay una exportación en curso. Espere a que termine.',
    pdfXlsxLocalScannedDetail:
      'Las páginas escaneadas no se pueden convertir en celdas; la hoja de cada página incluye una fila de aviso.',
    pdfXlsxLocalSkippedMsg: 'Algunas páginas no se convirtieron en celdas',
    pdfXlsxLocalSkippedDetail:
      'Las páginas {pages} no se pudieron convertir en celdas; sus hojas incluyen una fila de aviso.',
    pdfDocxLocalScannedMsg: 'Documento escaneado detectado',
    pdfMdLocalMissingMsg: 'Falta parte del contenido en el Markdown',
    pdfMdLocalScannedDetail:
      'No se pudo reconocer texto editable, por lo que el archivo Markdown no tiene contenido utilizable.',
    pdfMdLocalDroppedDetail:
      'La(s) página(s) {pages} no se pudieron reconstruir de forma fiable; Markdown no admite imágenes, así que su contenido falta.',
    pdfDocxLocalScannedDetail:
      'Las páginas se exportaron como imágenes para conservar su aspecto. No se pudo reconocer texto editable.',
    pdfDocxLocalDegradedMsg: 'Algunas páginas se exportaron como imágenes',
    pdfDocxLocalDegradedDetail:
      'Las páginas {pages} no se pudieron reconstruir de forma fiable y se exportaron como imágenes de página completa.',
    pdfDocxLocalOcrMsg: 'Páginas escaneadas convertidas en texto editable',
    pdfDocxLocalOcrDetail:
      'Las páginas {pages} eran escaneos; su texto se recuperó con OCR local. Revise el resultado.',
    pdfDocxLocalEncryptedDetail:
      'Este PDF está cifrado y no se pudo abrir sin la contraseña correcta.',
    pdfDocxLocalUnsupportedEncDetail:
      'Este PDF usa cifrado basado en certificados u otro cifrado no compatible y no se puede convertir.',
    pdfPwdTitle: 'Introducir contraseña',
    pdfPwdPrompt: 'Este PDF está cifrado. Introduzca la contraseña para abrirlo:',
    pdfPwdRetryPrompt: 'Contraseña incorrecta. Inténtelo de nuevo.',
    pdfPwdOk: 'Aceptar',
    pdfPwdVerifying: 'Verificando la contraseña…',
    pdfPwdLabel: 'Contraseña',
    pdfPwdPlaceholder: 'Escriba la contraseña de apertura',
    pdfPwdShow: 'Mostrar contraseña',
    pdfPwdHide: 'Ocultar contraseña',
    pdfDocxLocalCorruptDetail:
      'El archivo está dañado o no es un PDF válido y no se puede convertir.',
    dlgPickSaveDir: 'Elegir ubicación de guardado predeterminada',
    errSaveDirUnusable:
      'La carpeta seleccionada no admite escritura y no puede usarse como ubicación de guardado predeterminada',
  },
  th: {
    menuTabSave: 'บันทึก',
    menuTabSaveAs: 'บันทึกเป็น…',
    menuTabPrint: 'พิมพ์…',
    menuTabRename: 'เปลี่ยนชื่อ',
    menuTabDuplicate: 'ทำสำเนา (คัดลอกไฟล์ที่บันทึกไว้)',
    menuTabSplitBeside: 'แบ่งหน้าต่างเคียงข้างกัน',
    menuTabCopyPath: 'คัดลอกเส้นทาง',
    menuTabCopyName: 'คัดลอกชื่อไฟล์',
    menuTabReveal: 'แสดงในโฟลเดอร์',
    menuTabOpenDefault: 'เปิดด้วยแอปเริ่มต้น',
    menuTabMoveLeft: 'ย้ายไปทางซ้าย',
    menuTabMoveRight: 'ย้ายไปทางขวา',
    menuTabCloseOthers: 'ปิดแท็บอื่น',
    menuTabCloseRight: 'ปิดแท็บทางขวา',
    menuTabCloseAll: 'ปิดแท็บทั้งหมด',
    menuTabReopen: 'เปิดแท็บที่ปิดไปอีกครั้ง',
    menuTabPin: 'ปักหมุดแท็บ (ไม่พักการทำงาน)',
    menuTabUnpin: 'เลิกปักหมุดแท็บ',
    dlgAddFolderRoot: 'เพิ่มโฟลเดอร์ไปยังหน้าแรก',
    watchdogTitle: 'เอกสารใช้ทรัพยากรมากเกินไป',
    watchdogBody:
      '"{title}" ใช้หน่วยความจำหรือ CPU จำนวนมากติดต่อกันหลายนาที (หน่วยความจำ {memory} MB, CPU {cpu}%) คุณสามารถรอต่อไปหรือปิดเอกสารนี้ได้ (หากมีการเปลี่ยนแปลงที่ยังไม่บันทึกจะถามให้บันทึกก่อน) บันทึกข้อมูลวินิจฉัยแล้ว',
    watchdogWait: 'รอต่อไป',
    watchdogClose: 'ปิดเอกสาร',
    watchdogIgnore: 'ไม่ต้องเตือนอีก',
    errFolderRootUnusable: 'ไม่สามารถอ่านโฟลเดอร์ที่เลือกได้',
    menuFile: 'ไฟล์',
    menuSectionNew: 'สร้างใหม่',
    menuOpenInNewWindow: 'เปิดในหน้าต่างใหม่',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'สเปรดชีตไม่มีชื่อ',
    untitledDoc: 'เอกสารไม่มีชื่อ',
    untitledDeck: 'งานนำเสนอไม่มีชื่อ',
    untitledMarkdown: 'Markdown ไม่มีชื่อ',
    untitledPdf: 'PDF ไม่มีชื่อ',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'ส่งออกเป็น PDF…',
    menuExportImages: 'ส่งออกเป็นรูปภาพ…',
    menuOpenInDocs: 'แปลงและเปิดใน Docs',
    menuPrint: 'พิมพ์…',
    menuOpen: 'เปิด…',
    menuSave: 'บันทึก',
    menuSaveAs: 'บันทึกเป็น…',
    menuClose: 'ปิด',
    menuEdit: 'แก้ไข',
    menuView: 'มุมมอง',
    menuUiZoomIn: 'ขยายส่วนติดต่อผู้ใช้',
    menuUiZoomOut: 'ย่อส่วนติดต่อผู้ใช้',
    menuUiZoomReset: 'รีเซ็ตสเกลส่วนติดต่อผู้ใช้เป็น 100%',
    menuWindow: 'หน้าต่าง',
    menuHome: 'หน้าแรก',
    backToHome: 'กลับไปหน้าแรก',
    returnToCitationOrigin: 'กลับไปยังต้นฉบับ',
    dlgOpenTitle: 'เปิดไฟล์',
    filterSupported: 'ไฟล์ที่รองรับ',
    filterWord: 'เอกสาร Word',
    filterExcel: 'เวิร์กบุ๊ก Excel',
    filterPpt: 'งานนำเสนอ PowerPoint',
    filterMarkdown: 'ไฟล์ข้อความ (Markdown, TXT, JSON)',
    filterHtml: 'เอกสาร HTML',
    filterPdf: 'เอกสาร PDF',
    errBadArgs: 'อาร์กิวเมนต์ไม่ถูกต้อง',
    errBadName: 'ชื่อไฟล์ไม่ถูกต้อง',
    errBadExtension: 'ไม่รองรับส่วนขยายนี้ ไฟล์จะเปิดไม่ได้',
    errMissing: 'ไม่พบไฟล์',
    errExists: 'มีไฟล์ชื่อเดียวกันอยู่แล้ว',
    errRenameFailed: 'เปลี่ยนชื่อไม่สำเร็จ',
    errPdfSaveAsFailed: 'บันทึกสำเนา PDF ไม่สำเร็จ',
    errNewTabFailed: 'สร้างเอกสารใหม่ไม่สำเร็จ',
    errDuplicateFailed: 'ไม่สามารถทำสำเนาไฟล์ได้',
    errUnsupportedExt: 'ไม่รองรับไฟล์ .{ext}',
    copySuffix: 'สำเนา',
    menuHelp: 'วิธีใช้',
    thirdPartyNotices: 'ประกาศเกี่ยวกับซอฟต์แวร์ของบุคคลที่สาม',
    menuExportDocx: 'ส่งออกเป็น Word…',
    btnCancel: 'ยกเลิก',
    pdfDocxFailedMsg: 'ส่งออกเป็น Word ไม่สำเร็จ',
    pdfConvertFailedMsg: 'ส่งออกเป็น Markdown / HTML ไม่สำเร็จ',
    pdfDocxBusyMsg: 'กำลังส่งออกเป็น Word อยู่ โปรดรอให้เสร็จสิ้นก่อน',
    menuExportPptx: 'ส่งออกเป็น PowerPoint…',
    pdfPptxFailedMsg: 'การส่งออกเป็น PowerPoint ล้มเหลว',
    pdfPptxBusyMsg: 'กำลังแปลงอยู่ โปรดรอให้การส่งออกปัจจุบันเสร็จสิ้น',
    pdfPptxLocalScannedDetail: 'แต่ละหน้าถูกส่งออกเป็นรูปภาพ ข้อความในสไลด์จึงแก้ไขไม่ได้',
    menuExportXlsx: 'ส่งออกเป็น Excel…',
    pdfXlsxFailedMsg: 'การส่งออกเป็น Excel ล้มเหลว',
    pdfXlsxBusyMsg: 'กำลังแปลงอยู่ โปรดรอให้การส่งออกปัจจุบันเสร็จสิ้น',
    pdfXlsxLocalScannedDetail:
      'หน้าที่สแกนไม่สามารถแปลงเป็นเซลล์ได้ เวิร์กชีตของแต่ละหน้าจึงมีแถวแจ้งเตือนแทน',
    pdfXlsxLocalSkippedMsg: 'บางหน้าไม่ได้ถูกแปลงเป็นเซลล์',
    pdfXlsxLocalSkippedDetail:
      'หน้า {pages} ไม่สามารถแปลงเป็นเซลล์ได้ เวิร์กชีตของหน้าดังกล่าวมีแถวแจ้งเตือนแทน',
    pdfDocxLocalScannedMsg: 'ตรวจพบเอกสารสแกน',
    pdfMdLocalMissingMsg: 'เนื้อหาบางส่วนหายไปจาก Markdown',
    pdfMdLocalScannedDetail:
      'ไม่สามารถรู้จำข้อความที่แก้ไขได้ ไฟล์ Markdown จึงไม่มีเนื้อหาที่ใช้งานได้',
    pdfMdLocalDroppedDetail:
      'หน้า {pages} ไม่สามารถสร้างเค้าโครงใหม่ได้อย่างน่าเชื่อถือ Markdown ไม่รองรับรูปภาพ เนื้อหาของหน้าเหล่านี้จึงหายไป',
    pdfDocxLocalScannedDetail:
      'ส่งออกแต่ละหน้าเป็นรูปภาพเพื่อคงรูปลักษณ์เดิม ไม่สามารถจดจำข้อความที่แก้ไขได้',
    pdfDocxLocalDegradedMsg: 'บางหน้าถูกส่งออกเป็นรูปภาพ',
    pdfDocxLocalDegradedDetail:
      'หน้า {pages} ไม่สามารถสร้างเลย์เอาต์ใหม่ได้อย่างน่าเชื่อถือ จึงส่งออกเป็นรูปภาพทั้งหน้า',
    pdfDocxLocalOcrMsg: 'แปลงหน้าสแกนเป็นข้อความที่แก้ไขได้แล้ว',
    pdfDocxLocalOcrDetail:
      'หน้า {pages} เป็นภาพสแกน ระบบกู้คืนข้อความด้วย OCR ในเครื่องแล้ว โปรดตรวจทานผลลัพธ์',
    pdfDocxLocalEncryptedDetail: 'PDF นี้ถูกเข้ารหัสและไม่สามารถเปิดได้โดยไม่มีรหัสผ่านที่ถูกต้อง',
    pdfDocxLocalUnsupportedEncDetail:
      'PDF นี้ใช้การเข้ารหัสแบบใบรับรองหรือการเข้ารหัสที่ไม่รองรับ จึงไม่สามารถแปลงได้',
    pdfPwdTitle: 'ป้อนรหัสผ่าน',
    pdfPwdPrompt: 'PDF นี้ถูกเข้ารหัส โปรดป้อนรหัสผ่านเพื่อเปิด:',
    pdfPwdRetryPrompt: 'รหัสผ่านไม่ถูกต้อง โปรดลองอีกครั้ง',
    pdfPwdOk: 'ตกลง',
    pdfPwdVerifying: 'กำลังตรวจสอบรหัสผ่าน…',
    pdfPwdLabel: 'รหัสผ่าน',
    pdfPwdPlaceholder: 'ป้อนรหัสผ่านเพื่อเปิด',
    pdfPwdShow: 'แสดงรหัสผ่าน',
    pdfPwdHide: 'ซ่อนรหัสผ่าน',
    pdfDocxLocalCorruptDetail: 'ไฟล์เสียหายหรือไม่ใช่ PDF ที่ถูกต้อง จึงไม่สามารถแปลงได้',
    dlgPickSaveDir: 'เลือกตำแหน่งบันทึกเริ่มต้น',
    errSaveDirUnusable: 'โฟลเดอร์ที่เลือกไม่สามารถเขียนได้ จึงใช้เป็นตำแหน่งบันทึกเริ่มต้นไม่ได้',
  },
  id: {
    menuTabSave: 'Simpan',
    menuTabSaveAs: 'Simpan sebagai…',
    menuTabPrint: 'Cetak…',
    menuTabRename: 'Ganti nama',
    menuTabDuplicate: 'Duplikat (salin berkas tersimpan)',
    menuTabSplitBeside: 'Bagi berdampingan',
    menuTabCopyPath: 'Salin lokasi',
    menuTabCopyName: 'Salin nama berkas',
    menuTabReveal: 'Tampilkan di folder',
    menuTabOpenDefault: 'Buka dengan aplikasi default',
    menuTabMoveLeft: 'Pindah ke kiri',
    menuTabMoveRight: 'Pindah ke kanan',
    menuTabCloseOthers: 'Tutup tab lain',
    menuTabCloseRight: 'Tutup tab di kanan',
    menuTabCloseAll: 'Tutup semua tab',
    menuTabReopen: 'Buka kembali tab tertutup',
    menuTabPin: 'Sematkan tab (tetap dimuat)',
    menuTabUnpin: 'Lepas sematan tab',
    dlgAddFolderRoot: 'Tambahkan Folder ke Beranda',
    watchdogTitle: 'Dokumen menggunakan terlalu banyak sumber daya',
    watchdogBody:
      '"{title}" telah menggunakan banyak memori atau CPU selama beberapa menit ({memory} MB, CPU {cpu}%). Anda dapat terus menunggu atau menutup dokumen ini (perubahan yang belum disimpan akan ditanyakan lebih dulu). Diagnostik telah dicatat.',
    watchdogWait: 'Terus Menunggu',
    watchdogClose: 'Tutup Dokumen',
    watchdogIgnore: 'Jangan ingatkan lagi',
    errFolderRootUnusable: 'Folder yang dipilih tidak dapat dibaca',
    menuFile: 'File',
    menuSectionNew: 'Baru',
    menuOpenInNewWindow: 'Buka di Jendela Baru',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Spreadsheet tanpa judul',
    untitledDoc: 'Dokumen tanpa judul',
    untitledDeck: 'Presentasi tanpa judul',
    untitledMarkdown: 'Markdown tanpa judul',
    untitledPdf: 'PDF tanpa judul',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Ekspor sebagai PDF…',
    menuExportImages: 'Ekspor sebagai gambar…',
    menuOpenInDocs: 'Konversi dan buka di Docs',
    menuPrint: 'Cetak…',
    menuOpen: 'Buka…',
    menuSave: 'Simpan',
    menuSaveAs: 'Simpan Sebagai…',
    menuClose: 'Tutup',
    menuEdit: 'Edit',
    menuView: 'Tampilan',
    menuUiZoomIn: 'Perbesar Antarmuka',
    menuUiZoomOut: 'Perkecil Antarmuka',
    menuUiZoomReset: 'Atur Ulang Skala Antarmuka ke 100%',
    menuWindow: 'Jendela',
    menuHome: 'Beranda',
    backToHome: 'Kembali ke Beranda',
    returnToCitationOrigin: 'Kembali ke naskah',
    dlgOpenTitle: 'Buka File',
    filterSupported: 'File yang Didukung',
    filterWord: 'Dokumen Word',
    filterExcel: 'Buku Kerja Excel',
    filterPpt: 'Presentasi PowerPoint',
    filterMarkdown: 'File teks (Markdown, TXT, JSON)',
    filterHtml: 'Dokumen HTML',
    filterPdf: 'Dokumen PDF',
    errBadArgs: 'Argumen tidak valid',
    errBadName: 'Nama file tidak valid',
    errBadExtension: 'Ekstensi itu tidak didukung dan berkas tidak akan bisa dibuka',
    errMissing: 'File tidak ditemukan',
    errExists: 'File dengan nama tersebut sudah ada',
    errRenameFailed: 'Gagal mengganti nama',
    errPdfSaveAsFailed: 'Gagal menyimpan salinan PDF',
    errNewTabFailed: 'Gagal membuat dokumen baru',
    errDuplicateFailed: 'Tidak dapat menduplikasi berkas',
    errUnsupportedExt: 'file .{ext} tidak didukung',
    copySuffix: 'salinan',
    menuHelp: 'Bantuan',
    thirdPartyNotices: 'Pemberitahuan Perangkat Lunak Pihak Ketiga',
    menuExportDocx: 'Ekspor sebagai Word…',
    btnCancel: 'Batal',
    pdfDocxFailedMsg: 'Gagal mengekspor sebagai Word',
    pdfConvertFailedMsg: 'Gagal mengekspor sebagai Markdown / HTML',
    pdfDocxBusyMsg: 'Ekspor ke Word sedang berlangsung. Harap tunggu hingga selesai.',
    menuExportPptx: 'Ekspor sebagai PowerPoint…',
    pdfPptxFailedMsg: 'Gagal mengekspor sebagai PowerPoint',
    pdfPptxBusyMsg: 'Ekspor sedang berlangsung. Harap tunggu hingga selesai.',
    pdfPptxLocalScannedDetail:
      'Setiap halaman diekspor sebagai gambar; teks pada slide tidak dapat diedit.',
    menuExportXlsx: 'Ekspor sebagai Excel…',
    pdfXlsxFailedMsg: 'Gagal mengekspor sebagai Excel',
    pdfXlsxBusyMsg: 'Ekspor sedang berlangsung. Harap tunggu hingga selesai.',
    pdfXlsxLocalScannedDetail:
      'Halaman hasil pindaian tidak dapat diubah menjadi sel; lembar kerja setiap halaman berisi baris pemberitahuan.',
    pdfXlsxLocalSkippedMsg: 'Beberapa halaman tidak diubah menjadi sel',
    pdfXlsxLocalSkippedDetail:
      'Halaman {pages} tidak dapat diubah menjadi sel; lembar kerjanya berisi baris pemberitahuan.',
    pdfDocxLocalScannedMsg: 'Dokumen hasil pindaian terdeteksi',
    pdfMdLocalMissingMsg: 'Sebagian konten hilang dari Markdown',
    pdfMdLocalScannedDetail:
      'Tidak ada teks yang dapat diedit yang dikenali, sehingga file Markdown tidak memiliki konten yang dapat digunakan.',
    pdfMdLocalDroppedDetail:
      'Halaman {pages} tidak dapat direkonstruksi dengan andal; Markdown tidak dapat memuat gambar, sehingga kontennya hilang.',
    pdfDocxLocalScannedDetail:
      'Halaman diekspor sebagai gambar untuk mempertahankan tampilannya. Tidak ada teks yang dapat diedit yang berhasil dikenali.',
    pdfDocxLocalDegradedMsg: 'Beberapa halaman diekspor sebagai gambar',
    pdfDocxLocalDegradedDetail:
      'Halaman {pages} tidak dapat direkonstruksi dengan andal dan diekspor sebagai gambar satu halaman penuh.',
    pdfDocxLocalOcrMsg: 'Halaman pindaian diubah menjadi teks yang dapat diedit',
    pdfDocxLocalOcrDetail:
      'Halaman {pages} adalah hasil pindaian; teksnya dipulihkan dengan OCR lokal. Harap periksa hasilnya.',
    pdfDocxLocalEncryptedDetail:
      'PDF ini terenkripsi dan tidak dapat dibuka tanpa kata sandi yang benar.',
    pdfDocxLocalUnsupportedEncDetail:
      'PDF ini menggunakan enkripsi berbasis sertifikat atau enkripsi yang tidak didukung dan tidak dapat dikonversi.',
    pdfPwdTitle: 'Masukkan Kata Sandi',
    pdfPwdPrompt: 'PDF ini terenkripsi. Masukkan kata sandi untuk membukanya:',
    pdfPwdRetryPrompt: 'Kata sandi salah. Silakan coba lagi.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Memverifikasi kata sandi…',
    pdfPwdLabel: 'Kata sandi',
    pdfPwdPlaceholder: 'Masukkan kata sandi buka',
    pdfPwdShow: 'Tampilkan kata sandi',
    pdfPwdHide: 'Sembunyikan kata sandi',
    pdfDocxLocalCorruptDetail:
      'File rusak atau bukan PDF yang valid sehingga tidak dapat dikonversi.',
    dlgPickSaveDir: 'Pilih Lokasi Penyimpanan Default',
    errSaveDirUnusable:
      'Folder yang dipilih tidak dapat ditulis dan tidak bisa digunakan sebagai lokasi penyimpanan default',
  },
  ru: {
    menuTabSave: 'Сохранить',
    menuTabSaveAs: 'Сохранить как…',
    menuTabPrint: 'Печать…',
    menuTabRename: 'Переименовать',
    menuTabDuplicate: 'Создать копию (сохранённый файл)',
    menuTabSplitBeside: 'Разделить экран',
    menuTabCopyPath: 'Копировать путь',
    menuTabCopyName: 'Копировать имя файла',
    menuTabReveal: 'Показать в папке',
    menuTabOpenDefault: 'Открыть в приложении по умолчанию',
    menuTabMoveLeft: 'Переместить влево',
    menuTabMoveRight: 'Переместить вправо',
    menuTabCloseOthers: 'Закрыть другие вкладки',
    menuTabCloseRight: 'Закрыть вкладки справа',
    menuTabCloseAll: 'Закрыть все вкладки',
    menuTabReopen: 'Открыть закрытую вкладку',
    menuTabPin: 'Закрепить вкладку (не усыплять)',
    menuTabUnpin: 'Открепить вкладку',
    dlgAddFolderRoot: 'Добавить папку на главную',
    watchdogTitle: 'Документ потребляет слишком много ресурсов',
    watchdogBody:
      '«{title}» уже несколько минут использует много памяти или процессора ({memory} МБ, {cpu}% CPU). Можно подождать ещё или закрыть документ (при несохранённых изменениях сначала будет предложено сохранить). Диагностика записана.',
    watchdogWait: 'Подождать',
    watchdogClose: 'Закрыть документ',
    watchdogIgnore: 'Больше не напоминать',
    errFolderRootUnusable: 'Не удалось прочитать выбранную папку',
    menuFile: 'Файл',
    menuSectionNew: 'Создать',
    menuOpenInNewWindow: 'Открыть в новом окне',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Таблица без названия',
    untitledDoc: 'Документ без названия',
    untitledDeck: 'Презентация без названия',
    untitledMarkdown: 'Markdown без названия',
    untitledPdf: 'PDF без названия',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Экспортировать в PDF…',
    menuExportImages: 'Экспорт в изображения…',
    menuOpenInDocs: 'Преобразовать и открыть в Docs',
    menuPrint: 'Печать…',
    menuOpen: 'Открыть…',
    menuSave: 'Сохранить',
    menuSaveAs: 'Сохранить как…',
    menuClose: 'Закрыть',
    menuEdit: 'Правка',
    menuView: 'Вид',
    menuUiZoomIn: 'Увеличить интерфейс',
    menuUiZoomOut: 'Уменьшить интерфейс',
    menuUiZoomReset: 'Сбросить масштаб интерфейса к 100%',
    menuWindow: 'Окно',
    menuHome: 'Главная',
    backToHome: 'Вернуться на главную',
    returnToCitationOrigin: 'Вернуться к рукописи',
    dlgOpenTitle: 'Открытие файла',
    filterSupported: 'Поддерживаемые файлы',
    filterWord: 'Документы Word',
    filterExcel: 'Книги Excel',
    filterPpt: 'Презентации PowerPoint',
    filterMarkdown: 'Текстовые файлы (Markdown, TXT, JSON)',
    filterHtml: 'Документы HTML',
    filterPdf: 'Документы PDF',
    errBadArgs: 'Недопустимые аргументы',
    errBadName: 'Недопустимое имя файла',
    errBadExtension: 'Это расширение не поддерживается, и файл больше не откроется',
    errMissing: 'Файл не найден',
    errExists: 'Файл с таким именем уже существует',
    errRenameFailed: 'Не удалось переименовать',
    errPdfSaveAsFailed: 'Не удалось сохранить копию PDF',
    errNewTabFailed: 'Не удалось создать новый документ',
    errDuplicateFailed: 'Не удалось создать копию файла',
    errUnsupportedExt: 'файлы .{ext} не поддерживаются',
    copySuffix: 'копия',
    menuHelp: 'Справка',
    thirdPartyNotices: 'Уведомления о стороннем ПО',
    menuExportDocx: 'Экспортировать в Word…',
    btnCancel: 'Отмена',
    pdfDocxFailedMsg: 'Не удалось экспортировать в Word',
    pdfConvertFailedMsg: 'Не удалось экспортировать в Markdown / HTML',
    pdfDocxBusyMsg: 'Экспорт в Word уже выполняется. Дождитесь его завершения.',
    menuExportPptx: 'Экспортировать в PowerPoint…',
    pdfPptxFailedMsg: 'Не удалось экспортировать в PowerPoint',
    pdfPptxBusyMsg: 'Экспорт уже выполняется. Дождитесь его завершения.',
    pdfPptxLocalScannedDetail:
      'Каждая страница экспортирована как изображение; текст на слайдах нельзя редактировать.',
    menuExportXlsx: 'Экспортировать в Excel…',
    pdfXlsxFailedMsg: 'Не удалось экспортировать в Excel',
    pdfXlsxBusyMsg: 'Экспорт уже выполняется. Дождитесь его завершения.',
    pdfXlsxLocalScannedDetail:
      'Отсканированные страницы нельзя преобразовать в ячейки; на листе каждой страницы добавлена строка с уведомлением.',
    pdfXlsxLocalSkippedMsg: 'Некоторые страницы не были преобразованы в ячейки',
    pdfXlsxLocalSkippedDetail:
      'Страницы {pages} не удалось преобразовать в ячейки; на их листах добавлена строка с уведомлением.',
    pdfDocxLocalScannedMsg: 'Обнаружен отсканированный документ',
    pdfMdLocalMissingMsg: 'В Markdown отсутствует часть содержимого',
    pdfMdLocalScannedDetail:
      'Редактируемый текст распознать не удалось, поэтому файл Markdown не содержит полезного содержимого.',
    pdfMdLocalDroppedDetail:
      'Страницы {pages} не удалось надёжно восстановить; Markdown не может содержать изображения, поэтому их содержимое отсутствует.',
    pdfDocxLocalScannedDetail:
      'Страницы экспортированы как изображения, чтобы сохранить их вид. Редактируемый текст распознать не удалось.',
    pdfDocxLocalDegradedMsg: 'Некоторые страницы экспортированы как изображения',
    pdfDocxLocalDegradedDetail:
      'Страницы {pages} не удалось надёжно реконструировать; они экспортированы как полностраничные изображения.',
    pdfDocxLocalOcrMsg: 'Отсканированные страницы преобразованы в редактируемый текст',
    pdfDocxLocalOcrDetail:
      'Страницы {pages} были сканами; текст восстановлен локальным OCR. Проверьте результат.',
    pdfDocxLocalEncryptedDetail:
      'Этот PDF зашифрован, и его не удалось открыть без правильного пароля.',
    pdfDocxLocalUnsupportedEncDetail:
      'Этот PDF использует шифрование на основе сертификата или другое неподдерживаемое шифрование и не может быть преобразован.',
    pdfPwdTitle: 'Введите пароль',
    pdfPwdPrompt: 'Этот PDF зашифрован. Введите пароль, чтобы открыть его:',
    pdfPwdRetryPrompt: 'Неверный пароль. Попробуйте ещё раз.',
    pdfPwdOk: 'ОК',
    pdfPwdVerifying: 'Проверка пароля…',
    pdfPwdLabel: 'Пароль',
    pdfPwdPlaceholder: 'Введите пароль для открытия',
    pdfPwdShow: 'Показать пароль',
    pdfPwdHide: 'Скрыть пароль',
    pdfDocxLocalCorruptDetail:
      'Файл повреждён или не является корректным PDF, преобразование невозможно.',
    dlgPickSaveDir: 'Выбрать папку сохранения по умолчанию',
    errSaveDirUnusable:
      'Выбранная папка недоступна для записи и не может использоваться как папка сохранения по умолчанию',
  },
  ar: {
    menuTabSave: 'حفظ',
    menuTabSaveAs: 'حفظ باسم…',
    menuTabPrint: 'طباعة…',
    menuTabRename: 'تغيير الاسم',
    menuTabDuplicate: 'تكرار (نسخ الملف المحفوظ)',
    menuTabSplitBeside: 'تقسيم جنبًا إلى جنب',
    menuTabCopyPath: 'نسخ المسار',
    menuTabCopyName: 'نسخ اسم الملف',
    menuTabReveal: 'إظهار في المجلد',
    menuTabOpenDefault: 'فتح بالتطبيق الافتراضي',
    menuTabMoveLeft: 'نقل إلى اليسار',
    menuTabMoveRight: 'نقل إلى اليمين',
    menuTabCloseOthers: 'إغلاق علامات التبويب الأخرى',
    menuTabCloseRight: 'إغلاق علامات التبويب على اليمين',
    menuTabCloseAll: 'إغلاق جميع علامات التبويب',
    menuTabReopen: 'إعادة فتح علامة التبويب المغلقة',
    menuTabPin: 'تثبيت علامة التبويب (إبقاؤها محمّلة)',
    menuTabUnpin: 'إلغاء تثبيت علامة التبويب',
    dlgAddFolderRoot: 'إضافة مجلد إلى الصفحة الرئيسية',
    watchdogTitle: 'المستند يستهلك موارد كثيرة جدًا',
    watchdogBody:
      'يستهلك "{title}" قدرًا كبيرًا من الذاكرة أو المعالج منذ عدة دقائق (الذاكرة {memory} م.ب، المعالج {cpu}%). يمكنك مواصلة الانتظار أو إغلاق هذا المستند (سيُطلب حفظ التغييرات غير المحفوظة أولًا). تم تسجيل بيانات التشخيص.',
    watchdogWait: 'مواصلة الانتظار',
    watchdogClose: 'إغلاق المستند',
    watchdogIgnore: 'عدم التذكير مجددًا',
    errFolderRootUnusable: 'لا يمكن قراءة المجلد المحدد',
    menuFile: 'ملف',
    menuSectionNew: 'جديد',
    menuOpenInNewWindow: 'فتح في نافذة جديدة',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'جدول بيانات بلا عنوان',
    untitledDoc: 'مستند بدون عنوان',
    untitledDeck: 'عرض تقديمي بدون عنوان',
    untitledMarkdown: 'Markdown بدون عنوان',
    untitledPdf: 'PDF بدون عنوان',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'تصدير بتنسيق PDF…',
    menuExportImages: 'تصدير كصور…',
    menuOpenInDocs: 'التحويل والفتح في Docs',
    menuPrint: 'طباعة…',
    menuOpen: 'فتح…',
    menuSave: 'حفظ',
    menuSaveAs: 'حفظ باسم…',
    menuClose: 'إغلاق',
    menuEdit: 'تحرير',
    menuView: 'عرض',
    menuUiZoomIn: 'تكبير واجهة المستخدم',
    menuUiZoomOut: 'تصغير واجهة المستخدم',
    menuUiZoomReset: 'إعادة تعيين مقياس الواجهة إلى 100%',
    menuWindow: 'نافذة',
    menuHome: 'الصفحة الرئيسية',
    backToHome: 'العودة إلى الصفحة الرئيسية',
    returnToCitationOrigin: 'العودة إلى المسودة',
    dlgOpenTitle: 'فتح ملف',
    filterSupported: 'الملفات المدعومة',
    filterWord: 'مستندات Word',
    filterExcel: 'مصنفات Excel',
    filterPpt: 'عروض PowerPoint التقديمية',
    filterMarkdown: 'ملفات نصية (Markdown, TXT, JSON)',
    filterHtml: 'مستندات HTML',
    filterPdf: 'مستندات PDF',
    errBadArgs: 'وسيطات غير صالحة',
    errBadName: 'اسم ملف غير صالح',
    errBadExtension: 'هذه الامتداد غير مدعوم وسيصبح الملف غير قابل للفتح',
    errMissing: 'الملف غير موجود',
    errExists: 'يوجد ملف بالاسم نفسه بالفعل',
    errRenameFailed: 'فشلت إعادة التسمية',
    errPdfSaveAsFailed: 'تعذّر حفظ نسخة PDF',
    errNewTabFailed: 'تعذّر إنشاء المستند الجديد',
    errDuplicateFailed: 'تعذر تكرار الملف',
    errUnsupportedExt: 'ملفات .{ext} غير مدعومة',
    copySuffix: 'نسخة',
    menuHelp: 'تعليمات',
    thirdPartyNotices: 'إشعارات برامج الجهات الخارجية',
    menuExportDocx: 'تصدير كملف Word…',
    btnCancel: 'إلغاء',
    pdfDocxFailedMsg: 'فشل التصدير كملف Word',
    pdfConvertFailedMsg: 'فشل التصدير كملف Markdown / HTML',
    pdfDocxBusyMsg: 'يجري حاليًا تصدير إلى Word. يُرجى الانتظار حتى يكتمل.',
    menuExportPptx: 'تصدير كملف PowerPoint…',
    pdfPptxFailedMsg: 'فشل التصدير كملف PowerPoint',
    pdfPptxBusyMsg: 'هناك عملية تصدير قيد التنفيذ. يرجى الانتظار حتى تكتمل.',
    pdfPptxLocalScannedDetail: 'تم تصدير كل صفحة كصورة؛ النص في الشرائح غير قابل للتحرير.',
    menuExportXlsx: 'تصدير كملف Excel…',
    pdfXlsxFailedMsg: 'فشل التصدير كملف Excel',
    pdfXlsxBusyMsg: 'هناك عملية تصدير قيد التنفيذ. يرجى الانتظار حتى تكتمل.',
    pdfXlsxLocalScannedDetail:
      'لا يمكن تحويل الصفحات الممسوحة ضوئيًا إلى خلايا؛ تحتوي ورقة كل صفحة على صف تنبيه بدلاً من ذلك.',
    pdfXlsxLocalSkippedMsg: 'لم يتم تحويل بعض الصفحات إلى خلايا',
    pdfXlsxLocalSkippedDetail:
      'تعذر تحويل الصفحات {pages} إلى خلايا؛ تحتوي أوراقها على صف تنبيه بدلاً من ذلك.',
    pdfDocxLocalScannedMsg: 'تم اكتشاف مستند ممسوح ضوئيًا',
    pdfMdLocalMissingMsg: 'بعض المحتوى مفقود من ملف Markdown',
    pdfMdLocalScannedDetail:
      'تعذر التعرف على نص قابل للتحرير، لذا لا يحتوي ملف Markdown على محتوى قابل للاستخدام.',
    pdfMdLocalDroppedDetail:
      'تعذر إعادة بناء الصفحة (الصفحات) {pages} بشكل موثوق؛ لا يمكن لـ Markdown حمل الصور، لذا محتواها مفقود.',
    pdfDocxLocalScannedDetail:
      'تم تصدير الصفحات كصور للحفاظ على مظهرها. لم يتم التعرف على أي نص قابل للتحرير.',
    pdfDocxLocalDegradedMsg: 'تم تصدير بعض الصفحات كصور',
    pdfDocxLocalDegradedDetail:
      'تعذّرت إعادة بناء الصفحات {pages} بشكل موثوق، وتم تصديرها كصور لكامل الصفحة.',
    pdfDocxLocalOcrMsg: 'تم تحويل الصفحات الممسوحة ضوئيًا إلى نص قابل للتحرير',
    pdfDocxLocalOcrDetail:
      'الصفحات {pages} كانت صورًا ممسوحة؛ تم استرداد النص عبر OCR المحلي. يُرجى مراجعة النتيجة.',
    pdfDocxLocalEncryptedDetail: 'هذا الملف PDF مشفّر وتعذّر فتحه دون كلمة المرور الصحيحة.',
    pdfDocxLocalUnsupportedEncDetail:
      'يستخدم ملف PDF هذا تشفيرًا قائمًا على الشهادات أو تشفيرًا غير مدعوم ولا يمكن تحويله.',
    pdfPwdTitle: 'إدخال كلمة المرور',
    pdfPwdPrompt: 'هذا الملف PDF مشفّر. أدخل كلمة المرور لفتحه:',
    pdfPwdRetryPrompt: 'كلمة المرور غير صحيحة. حاول مرة أخرى.',
    pdfPwdOk: 'موافق',
    pdfPwdVerifying: 'جارٍ التحقق من كلمة المرور…',
    pdfPwdLabel: 'كلمة المرور',
    pdfPwdPlaceholder: 'أدخل كلمة مرور الفتح',
    pdfPwdShow: 'إظهار كلمة المرور',
    pdfPwdHide: 'إخفاء كلمة المرور',
    pdfDocxLocalCorruptDetail: 'الملف تالف أو ليس ملف PDF صالحًا ولا يمكن تحويله.',
    dlgPickSaveDir: 'اختيار موقع الحفظ الافتراضي',
    errSaveDirUnusable: 'المجلد المحدد غير قابل للكتابة ولا يمكن استخدامه كموقع حفظ افتراضي',
  },
  pt: {
    menuTabSave: 'Salvar',
    menuTabSaveAs: 'Salvar como…',
    menuTabPrint: 'Imprimir…',
    menuTabRename: 'Renomear',
    menuTabDuplicate: 'Duplicar (copiar arquivo salvo)',
    menuTabSplitBeside: 'Dividir lado a lado',
    menuTabCopyPath: 'Copiar caminho',
    menuTabCopyName: 'Copiar nome do arquivo',
    menuTabReveal: 'Mostrar na pasta',
    menuTabOpenDefault: 'Abrir com aplicativo padrão',
    menuTabMoveLeft: 'Mover para a esquerda',
    menuTabMoveRight: 'Mover para a direita',
    menuTabCloseOthers: 'Fechar outras abas',
    menuTabCloseRight: 'Fechar abas à direita',
    menuTabCloseAll: 'Fechar todas as abas',
    menuTabReopen: 'Reabrir aba fechada',
    menuTabPin: 'Fixar guia (manter carregado)',
    menuTabUnpin: 'Desafixar guia',
    dlgAddFolderRoot: 'Adicionar pasta à página inicial',
    watchdogTitle: 'O documento está consumindo muitos recursos',
    watchdogBody:
      '"{title}" está usando muita memória ou CPU há vários minutos ({memory} MB, {cpu}% de CPU). Você pode aguardar ou fechar o documento (será solicitado que salve as alterações pendentes primeiro). O diagnóstico foi registrado.',
    watchdogWait: 'Continuar aguardando',
    watchdogClose: 'Fechar documento',
    watchdogIgnore: 'Não lembrar novamente',
    errFolderRootUnusable: 'Não é possível ler a pasta selecionada',
    menuFile: 'Arquivo',
    menuSectionNew: 'Novo',
    menuOpenInNewWindow: 'Abrir em nova janela',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Planilha sem título',
    untitledDoc: 'Documento sem título',
    untitledDeck: 'Apresentação sem título',
    untitledMarkdown: 'Markdown sem título',
    untitledPdf: 'PDF sem título',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Exportar como PDF…',
    menuExportImages: 'Exportar como imagens…',
    menuOpenInDocs: 'Converter e abrir no Docs',
    menuPrint: 'Imprimir…',
    menuOpen: 'Abrir…',
    menuSave: 'Salvar',
    menuSaveAs: 'Salvar Como…',
    menuClose: 'Fechar',
    menuEdit: 'Editar',
    menuView: 'Exibir',
    menuUiZoomIn: 'Aumentar a interface',
    menuUiZoomOut: 'Diminuir a interface',
    menuUiZoomReset: 'Redefinir a escala da interface para 100%',
    menuWindow: 'Janela',
    menuHome: 'Início',
    backToHome: 'Voltar ao início',
    returnToCitationOrigin: 'Voltar ao manuscrito',
    dlgOpenTitle: 'Abrir arquivo',
    filterSupported: 'Arquivos compatíveis',
    filterWord: 'Documentos do Word',
    filterExcel: 'Pastas de trabalho do Excel',
    filterPpt: 'Apresentações do PowerPoint',
    filterMarkdown: 'Arquivos de texto (Markdown, TXT, JSON)',
    filterHtml: 'Documentos HTML',
    filterPdf: 'Documentos PDF',
    errBadArgs: 'Argumentos inválidos',
    errBadName: 'Nome de arquivo inválido',
    errBadExtension: 'Essa extensão não é suportada e o arquivo deixaria de abrir',
    errMissing: 'Arquivo não encontrado',
    errExists: 'Já existe um arquivo com esse nome',
    errRenameFailed: 'Falha ao renomear',
    errPdfSaveAsFailed: 'Falha ao salvar a cópia do PDF',
    errNewTabFailed: 'Falha ao criar o novo documento',
    errDuplicateFailed: 'Não foi possível duplicar o arquivo',
    errUnsupportedExt: 'arquivos .{ext} não são suportados',
    copySuffix: 'cópia',
    menuHelp: 'Ajuda',
    thirdPartyNotices: 'Avisos de software de terceiros',
    menuExportDocx: 'Exportar como Word…',
    btnCancel: 'Cancelar',
    pdfDocxFailedMsg: 'Falha ao exportar como Word',
    pdfConvertFailedMsg: 'Falha ao exportar como Markdown / HTML',
    pdfDocxBusyMsg: 'Já há uma exportação para Word em andamento. Aguarde a conclusão.',
    menuExportPptx: 'Exportar como PowerPoint…',
    pdfPptxFailedMsg: 'Falha ao exportar como PowerPoint',
    pdfPptxBusyMsg: 'Já há uma exportação em andamento. Aguarde a conclusão.',
    pdfPptxLocalScannedDetail:
      'Cada página foi exportada como imagem; o texto dos slides não é editável.',
    menuExportXlsx: 'Exportar como Excel…',
    pdfXlsxFailedMsg: 'Falha ao exportar como Excel',
    pdfXlsxBusyMsg: 'Já há uma exportação em andamento. Aguarde a conclusão.',
    pdfXlsxLocalScannedDetail:
      'Páginas digitalizadas não podem ser convertidas em células; a planilha de cada página contém uma linha de aviso.',
    pdfXlsxLocalSkippedMsg: 'Algumas páginas não foram convertidas em células',
    pdfXlsxLocalSkippedDetail:
      'As páginas {pages} não puderam ser convertidas em células; suas planilhas contêm uma linha de aviso.',
    pdfDocxLocalScannedMsg: 'Documento digitalizado detectado',
    pdfMdLocalMissingMsg: 'Falta parte do conteúdo no Markdown',
    pdfMdLocalScannedDetail:
      'Nenhum texto editável pôde ser reconhecido, por isso o arquivo Markdown não tem conteúdo utilizável.',
    pdfMdLocalDroppedDetail:
      'A(s) página(s) {pages} não puderam ser reconstruídas com confiança; o Markdown não comporta imagens, então o conteúdo delas está ausente.',
    pdfDocxLocalScannedDetail:
      'As páginas foram exportadas como imagens para preservar a aparência. Não foi possível reconhecer texto editável.',
    pdfDocxLocalDegradedMsg: 'Algumas páginas foram exportadas como imagens',
    pdfDocxLocalDegradedDetail:
      'As páginas {pages} não puderam ser reconstruídas de forma confiável e foram exportadas como imagens de página inteira.',
    pdfDocxLocalOcrMsg: 'Páginas digitalizadas convertidas em texto editável',
    pdfDocxLocalOcrDetail:
      'As páginas {pages} eram digitalizações; o texto foi recuperado com OCR local. Revise o resultado.',
    pdfDocxLocalEncryptedDetail:
      'Este PDF está criptografado e não pôde ser aberto sem a senha correta.',
    pdfDocxLocalUnsupportedEncDetail:
      'Este PDF usa criptografia baseada em certificado ou outra criptografia sem suporte e não pode ser convertido.',
    pdfPwdTitle: 'Digitar senha',
    pdfPwdPrompt: 'Este PDF está criptografado. Digite a senha para abri-lo:',
    pdfPwdRetryPrompt: 'Senha incorreta. Tente novamente.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Verificando a senha…',
    pdfPwdLabel: 'Senha',
    pdfPwdPlaceholder: 'Digite a senha de abertura',
    pdfPwdShow: 'Mostrar senha',
    pdfPwdHide: 'Ocultar senha',
    pdfDocxLocalCorruptDetail:
      'O arquivo está danificado ou não é um PDF válido e não pode ser convertido.',
    dlgPickSaveDir: 'Escolher local de salvamento padrão',
    errSaveDirUnusable:
      'A pasta selecionada não permite gravação e não pode ser usada como local de salvamento padrão',
  },
  it: {
    menuTabSave: 'Salva',
    menuTabSaveAs: 'Salva con nome…',
    menuTabPrint: 'Stampa…',
    menuTabRename: 'Rinomina',
    menuTabDuplicate: 'Duplica (copia il file salvato)',
    menuTabSplitBeside: 'Affianca',
    menuTabCopyPath: 'Copia percorso',
    menuTabCopyName: 'Copia nome file',
    menuTabReveal: 'Mostra nella cartella',
    menuTabOpenDefault: "Apri con l'applicazione predefinita",
    menuTabMoveLeft: 'Sposta a sinistra',
    menuTabMoveRight: 'Sposta a destra',
    menuTabCloseOthers: 'Chiudi altre schede',
    menuTabCloseRight: 'Chiudi schede a destra',
    menuTabCloseAll: 'Chiudi tutte le schede',
    menuTabReopen: 'Riapri scheda chiusa',
    menuTabPin: 'Fissa scheda (mantieni caricata)',
    menuTabUnpin: 'Sblocca scheda',
    dlgAddFolderRoot: 'Aggiungi cartella alla Home',
    watchdogTitle: 'Il documento sta usando troppe risorse',
    watchdogBody:
      '"{title}" sta usando molta memoria o CPU da diversi minuti ({memory} MB, {cpu}% CPU). Puoi continuare ad attendere o chiudere il documento (ti verrà chiesto prima di salvare le modifiche non salvate). La diagnostica è stata registrata.',
    watchdogWait: 'Continua ad attendere',
    watchdogClose: 'Chiudi documento',
    watchdogIgnore: 'Non ricordare più',
    errFolderRootUnusable: 'Impossibile leggere la cartella selezionata',
    menuFile: 'File',
    menuSectionNew: 'Nuovo',
    menuOpenInNewWindow: 'Apri in una nuova finestra',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Foglio di calcolo senza titolo',
    untitledDoc: 'Documento senza titolo',
    untitledDeck: 'Presentazione senza titolo',
    untitledMarkdown: 'Markdown senza titolo',
    untitledPdf: 'PDF senza titolo',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Esporta come PDF…',
    menuExportImages: 'Esporta come immagini…',
    menuOpenInDocs: 'Converti e apri in Docs',
    menuPrint: 'Stampa…',
    menuOpen: 'Apri…',
    menuSave: 'Salva',
    menuSaveAs: 'Salva con nome…',
    menuClose: 'Chiudi',
    menuEdit: 'Modifica',
    menuView: 'Visualizza',
    menuUiZoomIn: 'Ingrandisci interfaccia',
    menuUiZoomOut: 'Riduci interfaccia',
    menuUiZoomReset: "Reimposta la scala dell'interfaccia al 100%",
    menuWindow: 'Finestra',
    menuHome: 'Home',
    backToHome: 'Torna alla Home',
    returnToCitationOrigin: 'Torna al manoscritto',
    dlgOpenTitle: 'Apri file',
    filterSupported: 'File supportati',
    filterWord: 'Documenti Word',
    filterExcel: 'Cartelle di lavoro Excel',
    filterPpt: 'Presentazioni PowerPoint',
    filterMarkdown: 'File di testo (Markdown, TXT, JSON)',
    filterHtml: 'Documenti HTML',
    filterPdf: 'Documenti PDF',
    errBadArgs: 'Argomenti non validi',
    errBadName: 'Nome file non valido',
    errBadExtension: 'Questa estensione non è supportata e il file non si aprirebbe più',
    errMissing: 'File non trovato',
    errExists: 'Esiste già un file con questo nome',
    errRenameFailed: 'Impossibile rinominare',
    errPdfSaveAsFailed: 'Impossibile salvare la copia del PDF',
    errNewTabFailed: 'Impossibile creare il nuovo documento',
    errDuplicateFailed: 'Impossibile duplicare il file',
    errUnsupportedExt: 'i file .{ext} non sono supportati',
    copySuffix: 'copia',
    menuHelp: 'Aiuto',
    thirdPartyNotices: 'Note sul software di terze parti',
    menuExportDocx: 'Esporta come Word…',
    btnCancel: 'Annulla',
    pdfDocxFailedMsg: 'Esportazione in Word non riuscita',
    pdfConvertFailedMsg: 'Esportazione in Markdown / HTML non riuscita',
    pdfDocxBusyMsg: "Un'esportazione in Word è già in corso. Attendi il completamento.",
    menuExportPptx: 'Esporta come PowerPoint…',
    pdfPptxFailedMsg: 'Esportazione come PowerPoint non riuscita',
    pdfPptxBusyMsg: "Un'esportazione è già in corso. Attendere che finisca.",
    pdfPptxLocalScannedDetail:
      'Ogni pagina è stata esportata come immagine; il testo delle diapositive non è modificabile.',
    menuExportXlsx: 'Esporta come Excel…',
    pdfXlsxFailedMsg: 'Esportazione come Excel non riuscita',
    pdfXlsxBusyMsg: "Un'esportazione è già in corso. Attendere che finisca.",
    pdfXlsxLocalScannedDetail:
      'Le pagine scansionate non possono essere convertite in celle; il foglio di ogni pagina contiene una riga di avviso.',
    pdfXlsxLocalSkippedMsg: 'Alcune pagine non sono state convertite in celle',
    pdfXlsxLocalSkippedDetail:
      'Le pagine {pages} non hanno potuto essere convertite in celle; i loro fogli contengono una riga di avviso.',
    pdfDocxLocalScannedMsg: 'Rilevato documento scansionato',
    pdfMdLocalMissingMsg: 'Nel Markdown manca parte del contenuto',
    pdfMdLocalScannedDetail:
      'Non è stato riconosciuto testo modificabile, quindi il file Markdown non ha contenuto utilizzabile.',
    pdfMdLocalDroppedDetail:
      'Le pagine {pages} non sono state ricostruite in modo affidabile; il Markdown non può contenere immagini, quindi il loro contenuto manca.',
    pdfDocxLocalScannedDetail:
      "Le pagine sono state esportate come immagini per preservarne l'aspetto. Non è stato possibile riconoscere testo modificabile.",
    pdfDocxLocalDegradedMsg: 'Alcune pagine sono state esportate come immagini',
    pdfDocxLocalDegradedDetail:
      'Non è stato possibile ricostruire in modo affidabile le pagine {pages}; sono state esportate come immagini a pagina intera.',
    pdfDocxLocalOcrMsg: 'Pagine scansionate convertite in testo modificabile',
    pdfDocxLocalOcrDetail:
      'Le pagine {pages} erano scansioni; il testo è stato recuperato con OCR locale. Si consiglia di rileggere il risultato.',
    pdfDocxLocalEncryptedDetail:
      'Questo PDF è crittografato e non è stato possibile aprirlo senza la password corretta.',
    pdfDocxLocalUnsupportedEncDetail:
      'Questo PDF usa una crittografia basata su certificati o comunque non supportata e non può essere convertito.',
    pdfPwdTitle: 'Inserisci password',
    pdfPwdPrompt: 'Questo PDF è crittografato. Inserisci la password per aprirlo:',
    pdfPwdRetryPrompt: 'Password errata. Riprova.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Verifica della password…',
    pdfPwdLabel: 'Password',
    pdfPwdPlaceholder: 'Inserisci la password di apertura',
    pdfPwdShow: 'Mostra password',
    pdfPwdHide: 'Nascondi password',
    pdfDocxLocalCorruptDetail:
      'Il file è danneggiato o non è un PDF valido e non può essere convertito.',
    dlgPickSaveDir: 'Scegli la posizione di salvataggio predefinita',
    errSaveDirUnusable:
      'La cartella selezionata non è scrivibile e non può essere usata come posizione di salvataggio predefinita',
  },
  pl: {
    menuTabSave: 'Zapisz',
    menuTabSaveAs: 'Zapisz jako…',
    menuTabPrint: 'Drukuj…',
    menuTabRename: 'Zmień nazwę',
    menuTabDuplicate: 'Powiel (skopiuj zapisany plik)',
    menuTabSplitBeside: 'Podziel obok siebie',
    menuTabCopyPath: 'Kopiuj ścieżkę',
    menuTabCopyName: 'Kopiuj nazwę pliku',
    menuTabReveal: 'Pokaż w folderze',
    menuTabOpenDefault: 'Otwórz w domyślnej aplikacji',
    menuTabMoveLeft: 'Przesuń w lewo',
    menuTabMoveRight: 'Przesuń w prawo',
    menuTabCloseOthers: 'Zamknij inne karty',
    menuTabCloseRight: 'Zamknij karty po prawej',
    menuTabCloseAll: 'Zamknij wszystkie karty',
    menuTabReopen: 'Otwórz ponownie zamkniętą kartę',
    menuTabPin: 'Przypnij kartę (nie usypiaj)',
    menuTabUnpin: 'Odepnij kartę',
    dlgAddFolderRoot: 'Dodaj folder do strony głównej',
    watchdogTitle: 'Dokument zużywa zbyt dużo zasobów',
    watchdogBody:
      '„{title}” od kilku minut zużywa dużo pamięci lub procesora ({memory} MB, {cpu}% CPU). Możesz dalej czekać albo zamknąć dokument (najpierw pojawi się pytanie o zapisanie niezapisanych zmian). Dane diagnostyczne zostały zapisane.',
    watchdogWait: 'Czekaj dalej',
    watchdogClose: 'Zamknij dokument',
    watchdogIgnore: 'Nie przypominaj ponownie',
    errFolderRootUnusable: 'Nie można odczytać wybranego folderu',
    menuFile: 'Plik',
    menuSectionNew: 'Nowy',
    menuOpenInNewWindow: 'Otwórz w nowym oknie',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Arkusz bez tytułu',
    untitledDoc: 'Dokument bez tytułu',
    untitledDeck: 'Prezentacja bez tytułu',
    untitledMarkdown: 'Markdown bez tytułu',
    untitledPdf: 'PDF bez tytułu',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Eksportuj jako PDF…',
    menuExportImages: 'Eksportuj jako obrazy…',
    menuOpenInDocs: 'Konwertuj i otwórz w Docs',
    menuPrint: 'Drukuj…',
    menuOpen: 'Otwórz…',
    menuSave: 'Zapisz',
    menuSaveAs: 'Zapisz jako…',
    menuClose: 'Zamknij',
    menuEdit: 'Edycja',
    menuView: 'Widok',
    menuUiZoomIn: 'Powiększ interfejs',
    menuUiZoomOut: 'Pomniejsz interfejs',
    menuUiZoomReset: 'Resetuj skalę interfejsu do 100%',
    menuWindow: 'Okno',
    menuHome: 'Strona główna',
    backToHome: 'Wróć do strony głównej',
    returnToCitationOrigin: 'Wróć do manuskryptu',
    dlgOpenTitle: 'Otwieranie pliku',
    filterSupported: 'Obsługiwane pliki',
    filterWord: 'Dokumenty programu Word',
    filterExcel: 'Skoroszyty programu Excel',
    filterPpt: 'Prezentacje programu PowerPoint',
    filterMarkdown: 'Pliki tekstowe (Markdown, TXT, JSON)',
    filterHtml: 'Dokumenty HTML',
    filterPdf: 'Dokumenty PDF',
    errBadArgs: 'Nieprawidłowe argumenty',
    errBadName: 'Nieprawidłowa nazwa pliku',
    errBadExtension: 'To rozszerzenie nie jest obsługiwane i plik przestałby się otwierać',
    errMissing: 'Nie znaleziono pliku',
    errExists: 'Plik o tej nazwie już istnieje',
    errRenameFailed: 'Nie udało się zmienić nazwy',
    errPdfSaveAsFailed: 'Nie udało się zapisać kopii PDF',
    errNewTabFailed: 'Nie udało się utworzyć nowego dokumentu',
    errDuplicateFailed: 'Nie udało się zduplikować pliku',
    errUnsupportedExt: 'pliki .{ext} nie są obsługiwane',
    copySuffix: 'kopia',
    menuHelp: 'Pomoc',
    thirdPartyNotices: 'Informacje o oprogramowaniu innych firm',
    menuExportDocx: 'Eksportuj jako Word…',
    btnCancel: 'Anuluj',
    pdfDocxFailedMsg: 'Eksport do formatu Word nie powiódł się',
    pdfConvertFailedMsg: 'Eksport do formatu Markdown / HTML nie powiódł się',
    pdfDocxBusyMsg: 'Eksport do formatu Word już trwa. Poczekaj na jego zakończenie.',
    menuExportPptx: 'Eksportuj jako PowerPoint…',
    pdfPptxFailedMsg: 'Eksport jako PowerPoint nie powiódł się',
    pdfPptxBusyMsg: 'Eksport już trwa. Poczekaj na jego zakończenie.',
    pdfPptxLocalScannedDetail:
      'Każda strona została wyeksportowana jako obraz; tekst na slajdach nie jest edytowalny.',
    menuExportXlsx: 'Eksportuj jako Excel…',
    pdfXlsxFailedMsg: 'Eksport jako Excel nie powiódł się',
    pdfXlsxBusyMsg: 'Eksport już trwa. Poczekaj na jego zakończenie.',
    pdfXlsxLocalScannedDetail:
      'Zeskanowanych stron nie można przekształcić w komórki; arkusz każdej strony zawiera wiersz z informacją.',
    pdfXlsxLocalSkippedMsg: 'Niektóre strony nie zostały przekształcone w komórki',
    pdfXlsxLocalSkippedDetail:
      'Stron {pages} nie udało się przekształcić w komórki; ich arkusze zawierają wiersz z informacją.',
    pdfDocxLocalScannedMsg: 'Wykryto zeskanowany dokument',
    pdfMdLocalMissingMsg: 'W pliku Markdown brakuje części treści',
    pdfMdLocalScannedDetail:
      'Nie rozpoznano edytowalnego tekstu, więc plik Markdown nie zawiera użytecznej treści.',
    pdfMdLocalDroppedDetail:
      'Stron {pages} nie udało się wiarygodnie odtworzyć; Markdown nie może zawierać obrazów, więc ich treści brakuje.',
    pdfDocxLocalScannedDetail:
      'Strony zostały wyeksportowane jako obrazy, aby zachować ich wygląd. Nie udało się rozpoznać edytowalnego tekstu.',
    pdfDocxLocalDegradedMsg: 'Niektóre strony wyeksportowano jako obrazy',
    pdfDocxLocalDegradedDetail:
      'Stron {pages} nie udało się wiarygodnie odtworzyć; wyeksportowano je jako obrazy całych stron.',
    pdfDocxLocalOcrMsg: 'Zeskanowane strony przekonwertowano na edytowalny tekst',
    pdfDocxLocalOcrDetail:
      'Strony {pages} były skanami; tekst odzyskano lokalnym OCR. Sprawdź wynik.',
    pdfDocxLocalEncryptedDetail:
      'Ten PDF jest zaszyfrowany i nie można go otworzyć bez prawidłowego hasła.',
    pdfDocxLocalUnsupportedEncDetail:
      'Ten PDF używa szyfrowania opartego na certyfikatach lub innego nieobsługiwanego szyfrowania i nie można go przekonwertować.',
    pdfPwdTitle: 'Wprowadź hasło',
    pdfPwdPrompt: 'Ten PDF jest zaszyfrowany. Wprowadź hasło, aby go otworzyć:',
    pdfPwdRetryPrompt: 'Nieprawidłowe hasło. Spróbuj ponownie.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Weryfikowanie hasła…',
    pdfPwdLabel: 'Hasło',
    pdfPwdPlaceholder: 'Wprowadź hasło otwarcia',
    pdfPwdShow: 'Pokaż hasło',
    pdfPwdHide: 'Ukryj hasło',
    pdfDocxLocalCorruptDetail:
      'Plik jest uszkodzony lub nie jest prawidłowym plikiem PDF i nie można go przekonwertować.',
    dlgPickSaveDir: 'Wybierz domyślną lokalizację zapisu',
    errSaveDirUnusable:
      'Wybrany folder nie pozwala na zapis i nie może być domyślną lokalizacją zapisu',
  },
  cs: {
    menuTabSave: 'Uložit',
    menuTabSaveAs: 'Uložit jako…',
    menuTabPrint: 'Tisk…',
    menuTabRename: 'Přejmenovat',
    menuTabDuplicate: 'Duplikovat (zkopírovat uložený soubor)',
    menuTabSplitBeside: 'Rozdělit vedle sebe',
    menuTabCopyPath: 'Kopírovat cestu',
    menuTabCopyName: 'Kopírovat název souboru',
    menuTabReveal: 'Zobrazit ve složce',
    menuTabOpenDefault: 'Otevřít ve výchozí aplikaci',
    menuTabMoveLeft: 'Přesunout vlevo',
    menuTabMoveRight: 'Přesunout vpravo',
    menuTabCloseOthers: 'Zavřít ostatní karty',
    menuTabCloseRight: 'Zavřít karty vpravo',
    menuTabCloseAll: 'Zavřít všechny karty',
    menuTabReopen: 'Znovu otevřít zavřenou kartu',
    menuTabPin: 'Připnout kartu (neuspávat)',
    menuTabUnpin: 'Odepnout kartu',
    dlgAddFolderRoot: 'Přidat složku na domovskou stránku',
    watchdogTitle: 'Dokument spotřebovává příliš mnoho prostředků',
    watchdogBody:
      '„{title}“ už několik minut využívá hodně paměti nebo procesoru ({memory} MB, {cpu} % CPU). Můžete dál čekat, nebo dokument zavřít (u neuložených změn se nejdřív zeptáme na uložení). Diagnostika byla zaznamenána.',
    watchdogWait: 'Dál čekat',
    watchdogClose: 'Zavřít dokument',
    watchdogIgnore: 'Znovu nepřipomínat',
    errFolderRootUnusable: 'Vybranou složku nelze načíst',
    menuFile: 'Soubor',
    menuSectionNew: 'Nový',
    menuOpenInNewWindow: 'Otevřít v novém okně',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Sešit bez názvu',
    untitledDoc: 'Dokument bez názvu',
    untitledDeck: 'Prezentace bez názvu',
    untitledMarkdown: 'Markdown bez názvu',
    untitledPdf: 'PDF bez názvu',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Exportovat jako PDF…',
    menuExportImages: 'Exportovat jako obrázky…',
    menuOpenInDocs: 'Převést a otevřít v Docs',
    menuPrint: 'Tisk…',
    menuOpen: 'Otevřít…',
    menuSave: 'Uložit',
    menuSaveAs: 'Uložit jako…',
    menuClose: 'Zavřít',
    menuEdit: 'Úpravy',
    menuView: 'Zobrazení',
    menuUiZoomIn: 'Zvětšit rozhraní',
    menuUiZoomOut: 'Zmenšit rozhraní',
    menuUiZoomReset: 'Obnovit měřítko rozhraní na 100%',
    menuWindow: 'Okno',
    menuHome: 'Domů',
    backToHome: 'Zpět na domovskou stránku',
    returnToCitationOrigin: 'Zpět k rukopisu',
    dlgOpenTitle: 'Otevřít soubor',
    filterSupported: 'Podporované soubory',
    filterWord: 'Dokumenty Word',
    filterExcel: 'Sešity Excel',
    filterPpt: 'Prezentace PowerPoint',
    filterMarkdown: 'Textové soubory (Markdown, TXT, JSON)',
    filterHtml: 'Dokumenty HTML',
    filterPdf: 'Dokumenty PDF',
    errBadArgs: 'Neplatné argumenty',
    errBadName: 'Neplatný název souboru',
    errBadExtension: 'Toto rozšíření není podporováno a soubor by se neotevíral',
    errMissing: 'Soubor nebyl nalezen',
    errExists: 'Soubor s tímto názvem už existuje',
    errRenameFailed: 'Přejmenování se nezdařilo',
    errPdfSaveAsFailed: 'Kopii PDF se nepodařilo uložit',
    errNewTabFailed: 'Nový dokument se nepodařilo vytvořit',
    errDuplicateFailed: 'Soubor se nepodařilo duplikovat',
    errUnsupportedExt: 'Soubory .{ext} nejsou podporovány',
    copySuffix: 'kopie',
    menuHelp: 'Nápověda',
    thirdPartyNotices: 'Informace o softwaru třetích stran',
    menuExportDocx: 'Exportovat jako Word…',
    btnCancel: 'Zrušit',
    pdfDocxFailedMsg: 'Export do Wordu se nezdařil',
    pdfConvertFailedMsg: 'Export do Markdown / HTMLu se nezdařil',
    pdfDocxBusyMsg: 'Export do Wordu už probíhá. Počkejte, až se dokončí.',
    menuExportPptx: 'Exportovat jako PowerPoint…',
    pdfPptxFailedMsg: 'Export do PowerPointu se nezdařil',
    pdfPptxBusyMsg: 'Export už probíhá. Počkejte, až se dokončí.',
    pdfPptxLocalScannedDetail:
      'Každá stránka byla exportována jako celostránkový obrázek; text na snímcích nelze upravovat.',
    menuExportXlsx: 'Exportovat jako Excel…',
    pdfXlsxFailedMsg: 'Export do Excelu se nezdařil',
    pdfXlsxBusyMsg: 'Export už probíhá. Počkejte, až se dokončí.',
    pdfXlsxLocalScannedDetail:
      'Naskenované stránky nelze převést na buňky; list každé stránky místo toho obsahuje řádek s upozorněním.',
    pdfXlsxLocalSkippedMsg: 'Některé stránky nebyly převedeny na buňky',
    pdfXlsxLocalSkippedDetail:
      'Stránky {pages} nebylo možné převést na buňky; jejich listy místo toho obsahují řádek s upozorněním.',
    pdfDocxLocalScannedMsg: 'Zjištěn naskenovaný dokument',
    pdfMdLocalMissingMsg: 'V Markdownu chybí část obsahu',
    pdfMdLocalScannedDetail:
      'Nepodařilo se rozpoznat upravitelný text, soubor Markdown proto neobsahuje použitelný obsah.',
    pdfMdLocalDroppedDetail:
      'Stránky {pages} se nepodařilo spolehlivě rekonstruovat; Markdown nemůže obsahovat obrázky, takže jejich obsah chybí.',
    pdfDocxLocalScannedDetail:
      'Stránky byly exportovány jako obrázky, aby se zachoval jejich vzhled; nepodařilo se rozpoznat žádný upravitelný text.',
    pdfDocxLocalDegradedMsg: 'Některé stránky byly exportovány jako obrázky',
    pdfDocxLocalDegradedDetail:
      'Stránky {pages} nebylo možné spolehlivě rekonstruovat a byly exportovány jako celostránkové obrázky.',
    pdfDocxLocalOcrMsg: 'Naskenované stránky převedeny na upravitelný text',
    pdfDocxLocalOcrDetail:
      'Stránky {pages} byly skeny; jejich text byl obnoven pomocí OCR v zařízení. Výsledek si prosím zkontrolujte.',
    pdfDocxLocalEncryptedDetail: 'Toto PDF je šifrované a bez správného hesla ho nelze otevřít.',
    pdfDocxLocalUnsupportedEncDetail:
      'Toto PDF používá šifrování založené na certifikátu nebo jiné nepodporované šifrování a nelze ho převést.',
    pdfPwdTitle: 'Zadejte heslo',
    pdfPwdPrompt: 'Toto PDF je šifrované. Pro otevření zadejte heslo:',
    pdfPwdRetryPrompt: 'Nesprávné heslo. Zkuste to znovu.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Ověřování hesla…',
    pdfPwdLabel: 'Heslo',
    pdfPwdPlaceholder: 'Zadejte heslo pro otevření',
    pdfPwdShow: 'Zobrazit heslo',
    pdfPwdHide: 'Skrýt heslo',
    pdfDocxLocalCorruptDetail: 'Soubor je poškozený nebo není platným PDF a nelze ho převést.',
    dlgPickSaveDir: 'Zvolte výchozí umístění pro ukládání',
    errSaveDirUnusable:
      'Do vybrané složky nelze zapisovat a nelze ji použít jako výchozí umístění pro ukládání',
  },
  nl: {
    menuTabSave: 'Opslaan',
    menuTabSaveAs: 'Opslaan als…',
    menuTabPrint: 'Afdrukken…',
    menuTabRename: 'Naam wijzigen',
    menuTabDuplicate: 'Dupliceren (opgeslagen bestand kopiëren)',
    menuTabSplitBeside: 'Naast elkaar splitsen',
    menuTabCopyPath: 'Pad kopiëren',
    menuTabCopyName: 'Bestandsnaam kopiëren',
    menuTabReveal: 'Weergeven in map',
    menuTabOpenDefault: 'Openen met standaardapp',
    menuTabMoveLeft: 'Naar links verplaatsen',
    menuTabMoveRight: 'Naar rechts verplaatsen',
    menuTabCloseOthers: 'Andere tabbladen sluiten',
    menuTabCloseRight: 'Tabbladen rechts sluiten',
    menuTabCloseAll: 'Alle tabbladen sluiten',
    menuTabReopen: 'Gesloten tabblad opnieuw openen',
    menuTabPin: 'Tabblad vastmaken (geladen houden)',
    menuTabUnpin: 'Tabblad losmaken',
    dlgAddFolderRoot: 'Map toevoegen aan startpagina',
    watchdogTitle: 'Document gebruikt te veel systeembronnen',
    watchdogBody:
      '"{title}" gebruikt al enkele minuten veel geheugen of CPU ({memory} MB, {cpu}% CPU). U kunt blijven wachten of het document sluiten (bij niet-opgeslagen wijzigingen wordt eerst gevraagd of u wilt opslaan). Diagnostische gegevens zijn vastgelegd.',
    watchdogWait: 'Blijven wachten',
    watchdogClose: 'Document sluiten',
    watchdogIgnore: 'Niet opnieuw herinneren',
    errFolderRootUnusable: 'De geselecteerde map kan niet worden gelezen',
    menuFile: 'Bestand',
    menuSectionNew: 'Nieuw',
    menuOpenInNewWindow: 'Openen in nieuw venster',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Naamloze spreadsheet',
    untitledDoc: 'Naamloos document',
    untitledDeck: 'Naamloze presentatie',
    untitledMarkdown: 'Naamloos Markdown',
    untitledPdf: 'Naamloze PDF',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Exporteren als PDF…',
    menuExportImages: 'Exporteren als afbeeldingen…',
    menuOpenInDocs: 'Converteren en openen in Docs',
    menuPrint: 'Afdrukken…',
    menuOpen: 'Openen…',
    menuSave: 'Opslaan',
    menuSaveAs: 'Opslaan als…',
    menuClose: 'Sluiten',
    menuEdit: 'Bewerken',
    menuView: 'Beeld',
    menuUiZoomIn: 'Interface vergroten',
    menuUiZoomOut: 'Interface verkleinen',
    menuUiZoomReset: 'Interfaceschaal herstellen naar 100%',
    menuWindow: 'Venster',
    menuHome: 'Start',
    backToHome: 'Terug naar start',
    returnToCitationOrigin: 'Terug naar het manuscript',
    dlgOpenTitle: 'Bestand openen',
    filterSupported: 'Ondersteunde bestanden',
    filterWord: 'Word-documenten',
    filterExcel: 'Excel-werkmappen',
    filterPpt: 'PowerPoint-presentaties',
    filterMarkdown: 'Tekstbestanden (Markdown, TXT, JSON)',
    filterHtml: 'HTML-documenten',
    filterPdf: 'PDF-documenten',
    errBadArgs: 'Ongeldige argumenten',
    errBadName: 'Ongeldige bestandsnaam',
    errBadExtension: 'Die extensie wordt niet ondersteund en het bestand zou niet meer openen',
    errMissing: 'Bestand niet gevonden',
    errExists: 'Er bestaat al een bestand met die naam',
    errRenameFailed: 'Naam wijzigen mislukt',
    errPdfSaveAsFailed: 'PDF-kopie kon niet worden opgeslagen',
    errNewTabFailed: 'Kan het nieuwe document niet maken',
    errDuplicateFailed: 'Kan het bestand niet dupliceren',
    errUnsupportedExt: '.{ext}-bestanden worden niet ondersteund',
    copySuffix: 'kopie',
    menuHelp: 'Help',
    thirdPartyNotices: 'Kennisgevingen over software van derden',
    menuExportDocx: 'Exporteren als Word…',
    btnCancel: 'Annuleren',
    pdfDocxFailedMsg: 'Exporteren als Word mislukt',
    pdfConvertFailedMsg: 'Exporteren als Markdown / HTML mislukt',
    pdfDocxBusyMsg: 'Er is al een Word-export bezig. Wacht tot deze is voltooid.',
    menuExportPptx: 'Exporteren als PowerPoint…',
    pdfPptxFailedMsg: 'Exporteren als PowerPoint mislukt',
    pdfPptxBusyMsg: 'Er is al een export bezig. Wacht tot deze is voltooid.',
    pdfPptxLocalScannedDetail:
      'Elke pagina is als afbeelding geëxporteerd; de tekst op de dia’s is niet bewerkbaar.',
    menuExportXlsx: 'Exporteren als Excel…',
    pdfXlsxFailedMsg: 'Exporteren als Excel mislukt',
    pdfXlsxBusyMsg: 'Er is al een export bezig. Wacht tot deze is voltooid.',
    pdfXlsxLocalScannedDetail:
      "Gescande pagina's kunnen niet naar cellen worden omgezet; het werkblad van elke pagina bevat een meldingsrij.",
    pdfXlsxLocalSkippedMsg: "Sommige pagina's zijn niet naar cellen omgezet",
    pdfXlsxLocalSkippedDetail:
      "Pagina's {pages} konden niet naar cellen worden omgezet; hun werkbladen bevatten een meldingsrij.",
    pdfDocxLocalScannedMsg: 'Gescand document gedetecteerd',
    pdfMdLocalMissingMsg: 'Een deel van de inhoud ontbreekt in de Markdown',
    pdfMdLocalScannedDetail:
      'Er is geen bewerkbare tekst herkend, dus het Markdown-bestand bevat geen bruikbare inhoud.',
    pdfMdLocalDroppedDetail:
      "Pagina('s) {pages} konden niet betrouwbaar worden gereconstrueerd; Markdown kan geen afbeeldingen bevatten, dus hun inhoud ontbreekt.",
    pdfDocxLocalScannedDetail:
      "De pagina's zijn als afbeeldingen geëxporteerd om hun uiterlijk te behouden. Er kon geen bewerkbare tekst worden herkend.",
    pdfDocxLocalDegradedMsg: "Sommige pagina's zijn als afbeeldingen geëxporteerd",
    pdfDocxLocalDegradedDetail:
      "Pagina's {pages} konden niet betrouwbaar worden gereconstrueerd en zijn als paginagrote afbeeldingen geëxporteerd.",
    pdfDocxLocalOcrMsg: 'Gescande pagina’s omgezet naar bewerkbare tekst',
    pdfDocxLocalOcrDetail:
      'Pagina(’s) {pages} waren scans; de tekst is hersteld met lokale OCR. Controleer het resultaat.',
    pdfDocxLocalEncryptedDetail:
      'Deze PDF is versleuteld en kon niet worden geopend zonder het juiste wachtwoord.',
    pdfDocxLocalUnsupportedEncDetail:
      'Deze PDF gebruikt certificaatgebaseerde of anderszins niet-ondersteunde versleuteling en kan niet worden geconverteerd.',
    pdfPwdTitle: 'Wachtwoord invoeren',
    pdfPwdPrompt: 'Deze PDF is versleuteld. Voer het wachtwoord in om te openen:',
    pdfPwdRetryPrompt: 'Onjuist wachtwoord. Probeer het opnieuw.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Wachtwoord controleren…',
    pdfPwdLabel: 'Wachtwoord',
    pdfPwdPlaceholder: 'Voer het openingswachtwoord in',
    pdfPwdShow: 'Wachtwoord tonen',
    pdfPwdHide: 'Wachtwoord verbergen',
    pdfDocxLocalCorruptDetail:
      'Het bestand is beschadigd of geen geldige PDF en kan niet worden geconverteerd.',
    dlgPickSaveDir: 'Standaard opslaglocatie kiezen',
    errSaveDirUnusable:
      'De geselecteerde map is niet beschrijfbaar en kan niet als standaard opslaglocatie worden gebruikt',
  },
  ms: {
    menuTabSave: 'Simpan',
    menuTabSaveAs: 'Simpan sebagai…',
    menuTabPrint: 'Cetak…',
    menuTabRename: 'Namakan semula',
    menuTabDuplicate: 'Duplikasi (salin fail yang disimpan)',
    menuTabSplitBeside: 'Pisahkan bersebelahan',
    menuTabCopyPath: 'Salin laluan',
    menuTabCopyName: 'Salin nama fail',
    menuTabReveal: 'Tunjukkan dalam folder',
    menuTabOpenDefault: 'Buka dengan aplikasi lalai',
    menuTabMoveLeft: 'Alih ke kiri',
    menuTabMoveRight: 'Alih ke kanan',
    menuTabCloseOthers: 'Tutup tab lain',
    menuTabCloseRight: 'Tutup tab di sebelah kanan',
    menuTabCloseAll: 'Tutup semua tab',
    menuTabReopen: 'Buka semula tab yang ditutup',
    menuTabPin: 'Semat tab (kekal dimuat)',
    menuTabUnpin: 'Nyahsemat tab',
    dlgAddFolderRoot: 'Tambah Folder ke Laman Utama',
    watchdogTitle: 'Dokumen menggunakan terlalu banyak sumber',
    watchdogBody:
      '"{title}" telah menggunakan banyak memori atau CPU selama beberapa minit ({memory} MB, CPU {cpu}%). Anda boleh terus menunggu atau menutup dokumen ini (perubahan yang belum disimpan akan ditanya dahulu). Diagnostik telah direkodkan.',
    watchdogWait: 'Terus Menunggu',
    watchdogClose: 'Tutup Dokumen',
    watchdogIgnore: 'Jangan ingatkan lagi',
    errFolderRootUnusable: 'Folder yang dipilih tidak dapat dibaca',
    menuFile: 'Fail',
    menuSectionNew: 'Baharu',
    menuOpenInNewWindow: 'Buka dalam Tetingkap Baharu',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Hamparan tanpa tajuk',
    untitledDoc: 'Dokumen tanpa tajuk',
    untitledDeck: 'Persembahan tanpa tajuk',
    untitledMarkdown: 'Markdown tanpa tajuk',
    untitledPdf: 'PDF tanpa tajuk',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Eksport sebagai PDF…',
    menuExportImages: 'Eksport sebagai imej…',
    menuOpenInDocs: 'Tukar dan buka dalam Docs',
    menuPrint: 'Cetak…',
    menuOpen: 'Buka…',
    menuSave: 'Simpan',
    menuSaveAs: 'Simpan Sebagai…',
    menuClose: 'Tutup',
    menuEdit: 'Edit',
    menuView: 'Lihat',
    menuUiZoomIn: 'Besarkan Antara Muka',
    menuUiZoomOut: 'Kecilkan Antara Muka',
    menuUiZoomReset: 'Set semula Skala Antara Muka kepada 100%',
    menuWindow: 'Tetingkap',
    menuHome: 'Laman Utama',
    backToHome: 'Kembali ke Laman Utama',
    returnToCitationOrigin: 'Kembali ke manuskrip',
    dlgOpenTitle: 'Buka Fail',
    filterSupported: 'Fail yang Disokong',
    filterWord: 'Dokumen Word',
    filterExcel: 'Buku Kerja Excel',
    filterPpt: 'Persembahan PowerPoint',
    filterMarkdown: 'Fail teks (Markdown, TXT, JSON)',
    filterHtml: 'Dokumen HTML',
    filterPdf: 'Dokumen PDF',
    errBadArgs: 'Argumen tidak sah',
    errBadName: 'Nama fail tidak sah',
    errBadExtension: 'Sambungan itu tidak disokong dan fail tidak akan dibuka',
    errMissing: 'Fail tidak ditemui',
    errExists: 'Fail dengan nama yang sama sudah wujud',
    errRenameFailed: 'Gagal menamakan semula',
    errPdfSaveAsFailed: 'Gagal menyimpan salinan PDF',
    errNewTabFailed: 'Gagal mencipta dokumen baharu',
    errDuplicateFailed: 'Tidak dapat menduplikasi fail',
    errUnsupportedExt: 'fail .{ext} tidak disokong',
    copySuffix: 'salinan',
    menuHelp: 'Bantuan',
    thirdPartyNotices: 'Notis Perisian Pihak Ketiga',
    menuExportDocx: 'Eksport sebagai Word…',
    btnCancel: 'Batal',
    pdfDocxFailedMsg: 'Gagal mengeksport sebagai Word',
    pdfConvertFailedMsg: 'Gagal mengeksport sebagai Markdown / HTML',
    pdfDocxBusyMsg: 'Eksport ke Word sedang dijalankan. Sila tunggu sehingga selesai.',
    menuExportPptx: 'Eksport sebagai PowerPoint…',
    pdfPptxFailedMsg: 'Eksport sebagai PowerPoint gagal',
    pdfPptxBusyMsg: 'Eksport sedang berjalan. Sila tunggu sehingga selesai.',
    pdfPptxLocalScannedDetail:
      'Setiap halaman dieksport sebagai imej; teks pada slaid tidak boleh diedit.',
    menuExportXlsx: 'Eksport sebagai Excel…',
    pdfXlsxFailedMsg: 'Eksport sebagai Excel gagal',
    pdfXlsxBusyMsg: 'Eksport sedang berjalan. Sila tunggu sehingga selesai.',
    pdfXlsxLocalScannedDetail:
      'Halaman imbasan tidak boleh ditukar kepada sel; helaian setiap halaman mengandungi baris makluman.',
    pdfXlsxLocalSkippedMsg: 'Sesetengah halaman tidak ditukar kepada sel',
    pdfXlsxLocalSkippedDetail:
      'Halaman {pages} tidak dapat ditukar kepada sel; helaiannya mengandungi baris makluman.',
    pdfDocxLocalScannedMsg: 'Dokumen imbasan dikesan',
    pdfMdLocalMissingMsg: 'Sebahagian kandungan tiada dalam Markdown',
    pdfMdLocalScannedDetail:
      'Tiada teks boleh edit yang dapat dikenal pasti, jadi fail Markdown tidak mempunyai kandungan yang boleh digunakan.',
    pdfMdLocalDroppedDetail:
      'Halaman {pages} tidak dapat dibina semula dengan boleh dipercayai; Markdown tidak boleh memuatkan imej, jadi kandungannya tiada.',
    pdfDocxLocalScannedDetail:
      'Halaman dieksport sebagai imej untuk mengekalkan rupanya. Tiada teks boleh edit yang dapat dikenali.',
    pdfDocxLocalDegradedMsg: 'Sesetengah halaman dieksport sebagai imej',
    pdfDocxLocalDegradedDetail:
      'Halaman {pages} tidak dapat dibina semula dengan pasti dan telah dieksport sebagai imej halaman penuh.',
    pdfDocxLocalOcrMsg: 'Halaman imbasan ditukar kepada teks boleh edit',
    pdfDocxLocalOcrDetail:
      'Halaman {pages} ialah imbasan; teksnya dipulihkan dengan OCR setempat. Sila semak hasilnya.',
    pdfDocxLocalEncryptedDetail:
      'PDF ini disulitkan dan tidak dapat dibuka tanpa kata laluan yang betul.',
    pdfDocxLocalUnsupportedEncDetail:
      'PDF ini menggunakan penyulitan berasaskan sijil atau penyulitan yang tidak disokong dan tidak boleh ditukar.',
    pdfPwdTitle: 'Masukkan Kata Laluan',
    pdfPwdPrompt: 'PDF ini disulitkan. Masukkan kata laluan untuk membukanya:',
    pdfPwdRetryPrompt: 'Kata laluan salah. Sila cuba lagi.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Mengesahkan kata laluan…',
    pdfPwdLabel: 'Kata laluan',
    pdfPwdPlaceholder: 'Masukkan kata laluan buka',
    pdfPwdShow: 'Tunjukkan kata laluan',
    pdfPwdHide: 'Sembunyikan kata laluan',
    pdfDocxLocalCorruptDetail: 'Fail rosak atau bukan PDF yang sah dan tidak dapat ditukar.',
    dlgPickSaveDir: 'Pilih Lokasi Simpanan Lalai',
    errSaveDirUnusable:
      'Folder yang dipilih tidak boleh ditulis dan tidak dapat digunakan sebagai lokasi simpanan lalai',
  },
  he: {
    menuTabSave: 'שמירה',
    menuTabSaveAs: 'שמירה בשם…',
    menuTabPrint: 'הדפסה…',
    menuTabRename: 'שינוי שם',
    menuTabDuplicate: 'שכפול (העתקת הקובץ השמור)',
    menuTabSplitBeside: 'פיצול זה לצד זה',
    menuTabCopyPath: 'העתקת נתיב',
    menuTabCopyName: 'העתקת שם קובץ',
    menuTabReveal: 'הצגה בתיקייה',
    menuTabOpenDefault: 'פתיחה ביישום ברירת המחדל',
    menuTabMoveLeft: 'העברה שמאלה',
    menuTabMoveRight: 'העברה ימינה',
    menuTabCloseOthers: 'סגירת הכרטיסיות האחרות',
    menuTabCloseRight: 'סגירת הכרטיסיות מימין',
    menuTabCloseAll: 'סגירת כל הכרטיסיות',
    menuTabReopen: 'פתיחה מחדש של הכרטיסייה שנסגרה',
    menuTabPin: 'הצמד כרטיסייה (השאר טעונה)',
    menuTabUnpin: 'בטל הצמדת כרטיסייה',
    dlgAddFolderRoot: 'הוספת תיקייה לדף הבית',
    watchdogTitle: 'המסמך צורך יותר מדי משאבים',
    watchdogBody:
      '"{title}" משתמש בהרבה זיכרון או מעבד כבר כמה דקות (זיכרון {memory} MB, מעבד {cpu}%). אפשר להמשיך לחכות או לסגור את המסמך (אם יש שינויים שלא נשמרו, תתבקשו לשמור קודם). נתוני האבחון נרשמו.',
    watchdogWait: 'להמשיך לחכות',
    watchdogClose: 'סגירת המסמך',
    watchdogIgnore: 'לא להזכיר שוב',
    errFolderRootUnusable: 'לא ניתן לקרוא את התיקייה שנבחרה',
    menuFile: 'קובץ',
    menuSectionNew: 'חדש',
    menuOpenInNewWindow: 'פתח בחלון חדש',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'גיליון אלקטרוני ללא שם',
    untitledDoc: 'מסמך ללא שם',
    untitledDeck: 'מצגת ללא שם',
    untitledMarkdown: 'Markdown ללא שם',
    untitledPdf: 'PDF ללא שם',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'ייצוא כ-PDF…',
    menuExportImages: 'ייצוא כתמונות…',
    menuOpenInDocs: 'המרה ופתיחה ב-Docs',
    menuPrint: 'הדפסה…',
    menuOpen: 'פתיחה…',
    menuSave: 'שמירה',
    menuSaveAs: 'שמירה בשם…',
    menuClose: 'סגירה',
    menuEdit: 'עריכה',
    menuView: 'תצוגה',
    menuUiZoomIn: 'הגדלת ממשק',
    menuUiZoomOut: 'הקטנת ממשק',
    menuUiZoomReset: 'איפוס מקנה המידה של הממשק ל־100%',
    menuWindow: 'חלון',
    menuHome: 'דף הבית',
    backToHome: 'חזרה לדף הבית',
    returnToCitationOrigin: 'חזרה לכתב היד',
    dlgOpenTitle: 'פתיחת קובץ',
    filterSupported: 'קבצים נתמכים',
    filterWord: 'מסמכי Word',
    filterExcel: 'חוברות עבודה של Excel',
    filterPpt: 'מצגות PowerPoint',
    filterMarkdown: 'קובצי טקסט (Markdown, TXT, JSON)',
    filterHtml: 'מסמכי HTML',
    filterPdf: 'מסמכי PDF',
    errBadArgs: 'ארגומנטים לא חוקיים',
    errBadName: 'שם קובץ לא חוקי',
    errBadExtension: 'הסיומת אינה נתמכת והקובץ לא ייפתח יותר',
    errMissing: 'הקובץ לא נמצא',
    errExists: 'כבר קיים קובץ באותו שם',
    errRenameFailed: 'שינוי השם נכשל',
    errPdfSaveAsFailed: 'לא ניתן לשמור את עותק ה-PDF',
    errNewTabFailed: 'יצירת המסמך החדש נכשלה',
    errDuplicateFailed: 'לא ניתן לשכפל את הקובץ',
    errUnsupportedExt: 'קובצי .{ext} אינם נתמכים',
    copySuffix: 'עותק',
    menuHelp: 'עזרה',
    thirdPartyNotices: 'הודעות על תוכנות צד שלישי',
    menuExportDocx: 'ייצוא כ-Word…',
    btnCancel: 'ביטול',
    pdfDocxFailedMsg: 'הייצוא כ-Word נכשל',
    pdfConvertFailedMsg: 'הייצוא כ-Markdown / HTML נכשל',
    pdfDocxBusyMsg: 'ייצוא ל-Word כבר מתבצע. נא להמתין לסיומו.',
    menuExportPptx: 'ייצוא כ-PowerPoint…',
    pdfPptxFailedMsg: 'הייצוא כ-PowerPoint נכשל',
    pdfPptxBusyMsg: 'ייצוא כבר מתבצע. יש להמתין לסיומו.',
    pdfPptxLocalScannedDetail: 'כל עמוד יוצא כתמונה; הטקסט בשקופיות אינו ניתן לעריכה.',
    menuExportXlsx: 'ייצוא כ-Excel…',
    pdfXlsxFailedMsg: 'הייצוא כ-Excel נכשל',
    pdfXlsxBusyMsg: 'ייצוא כבר מתבצע. יש להמתין לסיומו.',
    pdfXlsxLocalScannedDetail:
      'עמודים סרוקים אינם ניתנים להמרה לתאים; בגיליון של כל עמוד נוספה שורת הודעה.',
    pdfXlsxLocalSkippedMsg: 'חלק מהעמודים לא הומרו לתאים',
    pdfXlsxLocalSkippedDetail:
      'לא ניתן היה להמיר את העמודים {pages} לתאים; בגיליונות שלהם נוספה שורת הודעה.',
    pdfDocxLocalScannedMsg: 'זוהה מסמך סרוק',
    pdfMdLocalMissingMsg: 'חלק מהתוכן חסר ב-Markdown',
    pdfMdLocalScannedDetail: 'לא זוהה טקסט הניתן לעריכה, ולכן בקובץ ה-Markdown אין תוכן שימושי.',
    pdfMdLocalDroppedDetail:
      'לא ניתן היה לשחזר באופן אמין את עמוד(ים) {pages}; Markdown אינו יכול להכיל תמונות, ולכן תוכנם חסר.',
    pdfDocxLocalScannedDetail:
      'העמודים יוצאו כתמונות כדי לשמר את המראה. לא ניתן היה לזהות טקסט הניתן לעריכה.',
    pdfDocxLocalDegradedMsg: 'חלק מהעמודים יוצאו כתמונות',
    pdfDocxLocalDegradedDetail:
      'לא ניתן היה לשחזר באופן אמין את עמודים {pages}, והם יוצאו כתמונות של עמוד מלא.',
    pdfDocxLocalOcrMsg: 'עמודים סרוקים הומרו לטקסט הניתן לעריכה',
    pdfDocxLocalOcrDetail:
      'עמודים {pages} היו סריקות; הטקסט שוחזר באמצעות OCR מקומי. מומלץ להגיה את התוצאה.',
    pdfDocxLocalEncryptedDetail: 'קובץ PDF זה מוצפן ולא ניתן היה לפתוח אותו ללא הסיסמה הנכונה.',
    pdfDocxLocalUnsupportedEncDetail:
      'קובץ PDF זה משתמש בהצפנה מבוססת אישורים או בהצפנה שאינה נתמכת ולא ניתן להמירו.',
    pdfPwdTitle: 'הזנת סיסמה',
    pdfPwdPrompt: 'קובץ PDF זה מוצפן. הזינו את הסיסמה כדי לפתוח אותו:',
    pdfPwdRetryPrompt: 'סיסמה שגויה. נסו שוב.',
    pdfPwdOk: 'אישור',
    pdfPwdVerifying: 'מאמת את הסיסמה…',
    pdfPwdLabel: 'סיסמה',
    pdfPwdPlaceholder: 'הזינו את סיסמת הפתיחה',
    pdfPwdShow: 'הצג סיסמה',
    pdfPwdHide: 'הסתר סיסמה',
    pdfDocxLocalCorruptDetail: 'הקובץ פגום או שאינו PDF תקין ולא ניתן להמירו.',
    dlgPickSaveDir: 'בחירת מיקום שמירה כברירת מחדל',
    errSaveDirUnusable:
      'התיקייה שנבחרה אינה ניתנת לכתיבה ולא ניתן להשתמש בה כמיקום שמירה כברירת מחדל',
  },
  hi: {
    menuTabSave: 'सहेजें',
    menuTabSaveAs: 'इस रूप में सहेजें…',
    menuTabPrint: 'प्रिंट करें…',
    menuTabRename: 'नाम बदलें',
    menuTabDuplicate: 'प्रतिलिपि बनाएँ (सहेजी गई फ़ाइल की कॉपी)',
    menuTabSplitBeside: 'अगल-बगल विभाजित करें',
    menuTabCopyPath: 'पथ कॉपी करें',
    menuTabCopyName: 'फ़ाइल का नाम कॉपी करें',
    menuTabReveal: 'फ़ोल्डर में दिखाएँ',
    menuTabOpenDefault: 'डिफ़ॉल्ट ऐप से खोलें',
    menuTabMoveLeft: 'बाईं ओर ले जाएँ',
    menuTabMoveRight: 'दाईं ओर ले जाएँ',
    menuTabCloseOthers: 'अन्य टैब बंद करें',
    menuTabCloseRight: 'दाईं ओर के टैब बंद करें',
    menuTabCloseAll: 'सभी टैब बंद करें',
    menuTabReopen: 'बंद किया गया टैब फिर से खोलें',
    menuTabPin: 'टैब पिन करें (लोड रखें)',
    menuTabUnpin: 'टैब अनपिन करें',
    dlgAddFolderRoot: 'होम में फ़ोल्डर जोड़ें',
    watchdogTitle: 'दस्तावेज़ बहुत अधिक संसाधन ले रहा है',
    watchdogBody:
      '"{title}" कई मिनटों से बहुत अधिक मेमोरी या CPU इस्तेमाल कर रहा है (मेमोरी {memory} MB, CPU {cpu}%)। आप इंतज़ार जारी रख सकते हैं या यह दस्तावेज़ बंद कर सकते हैं (बिना सहेजे बदलाव होने पर पहले सहेजने के लिए पूछा जाएगा)। निदान जानकारी दर्ज कर ली गई है।',
    watchdogWait: 'इंतज़ार जारी रखें',
    watchdogClose: 'दस्तावेज़ बंद करें',
    watchdogIgnore: 'दोबारा याद न दिलाएँ',
    errFolderRootUnusable: 'चयनित फ़ोल्डर पढ़ा नहीं जा सका',
    menuFile: 'फ़ाइल',
    menuSectionNew: 'नया',
    menuOpenInNewWindow: 'नई विंडो में खोलें',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'शीर्षकहीन स्प्रेडशीट',
    untitledDoc: 'बिना शीर्षक दस्तावेज़',
    untitledDeck: 'बिना शीर्षक प्रस्तुति',
    untitledMarkdown: 'अनाम Markdown',
    untitledPdf: 'अनाम PDF',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'PDF के रूप में निर्यात…',
    menuExportImages: 'छवियों के रूप में निर्यात…',
    menuOpenInDocs: 'Docs में बदलें और खोलें',
    menuPrint: 'प्रिंट करें…',
    menuOpen: 'खोलें…',
    menuSave: 'सहेजें',
    menuSaveAs: 'इस रूप में सहेजें…',
    menuClose: 'बंद करें',
    menuEdit: 'संपादन',
    menuView: 'दृश्य',
    menuUiZoomIn: 'इंटरफ़ेस बड़ा करें',
    menuUiZoomOut: 'इंटरफ़ेस छोटा करें',
    menuUiZoomReset: 'इंटरफ़ेस स्केल को 100% पर रीसेट करें',
    menuWindow: 'विंडो',
    menuHome: 'होम',
    backToHome: 'होम पर वापस जाएँ',
    returnToCitationOrigin: 'पांडुलिपि पर लौटें',
    dlgOpenTitle: 'फ़ाइल खोलें',
    filterSupported: 'समर्थित फ़ाइलें',
    filterWord: 'Word दस्तावेज़',
    filterExcel: 'Excel वर्कबुक',
    filterPpt: 'PowerPoint प्रस्तुतियाँ',
    filterMarkdown: 'पाठ फ़ाइलें (Markdown, TXT, JSON)',
    filterHtml: 'HTML दस्तावेज़',
    filterPdf: 'PDF दस्तावेज़',
    errBadArgs: 'अमान्य आर्ग्युमेंट',
    errBadName: 'अमान्य फ़ाइल नाम',
    errBadExtension: 'वह एक्सटेंशन समर्थित नहीं है और फ़ाइल फिर नहीं खुलेगी',
    errMissing: 'फ़ाइल नहीं मिली',
    errExists: 'इस नाम की फ़ाइल पहले से मौजूद है',
    errRenameFailed: 'नाम बदलने में विफल',
    errPdfSaveAsFailed: 'PDF की प्रति सहेजी नहीं जा सकी',
    errNewTabFailed: 'नया दस्तावेज़ बनाने में विफल',
    errDuplicateFailed: 'फ़ाइल की प्रतिलिपि नहीं बनाई जा सकी',
    errUnsupportedExt: '.{ext} फ़ाइलें समर्थित नहीं हैं',
    copySuffix: 'प्रतिलिपि',
    menuHelp: 'सहायता',
    thirdPartyNotices: 'तृतीय-पक्ष सॉफ़्टवेयर सूचनाएँ',
    menuExportDocx: 'Word के रूप में निर्यात करें…',
    btnCancel: 'रद्द करें',
    pdfDocxFailedMsg: 'Word के रूप में निर्यात विफल रहा',
    pdfConvertFailedMsg: 'Markdown / HTML के रूप में निर्यात विफल रहा',
    pdfDocxBusyMsg: 'Word के रूप में निर्यात पहले से चल रहा है। कृपया पूरा होने तक प्रतीक्षा करें।',
    menuExportPptx: 'PowerPoint के रूप में निर्यात करें…',
    pdfPptxFailedMsg: 'PowerPoint के रूप में निर्यात विफल रहा',
    pdfPptxBusyMsg: 'एक निर्यात पहले से चल रहा है। कृपया उसके पूरा होने की प्रतीक्षा करें।',
    pdfPptxLocalScannedDetail:
      'प्रत्येक पृष्ठ छवि के रूप में निर्यात किया गया; स्लाइड का टेक्स्ट संपादन योग्य नहीं है।',
    menuExportXlsx: 'Excel के रूप में निर्यात करें…',
    pdfXlsxFailedMsg: 'Excel के रूप में निर्यात विफल रहा',
    pdfXlsxBusyMsg: 'एक निर्यात पहले से चल रहा है। कृपया उसके पूरा होने की प्रतीक्षा करें।',
    pdfXlsxLocalScannedDetail:
      'स्कैन किए गए पेज सेल में परिवर्तित नहीं किए जा सकते; प्रत्येक पेज की वर्कशीट में एक सूचना पंक्ति जोड़ी गई है।',
    pdfXlsxLocalSkippedMsg: 'कुछ पेज सेल में परिवर्तित नहीं हुए',
    pdfXlsxLocalSkippedDetail:
      'पेज {pages} सेल में परिवर्तित नहीं किए जा सके; उनकी वर्कशीट में एक सूचना पंक्ति जोड़ी गई है।',
    pdfDocxLocalScannedMsg: 'स्कैन किया गया दस्तावेज़ मिला',
    pdfMdLocalMissingMsg: 'Markdown में कुछ सामग्री गायब है',
    pdfMdLocalScannedDetail:
      'कोई संपादन योग्य पाठ पहचाना नहीं जा सका, इसलिए Markdown फ़ाइल में उपयोगी सामग्री नहीं है।',
    pdfMdLocalDroppedDetail:
      'पृष्ठ {pages} को विश्वसनीय रूप से पुनर्निर्मित नहीं किया जा सका; Markdown में छवियाँ नहीं रखी जा सकतीं, इसलिए उनकी सामग्री गायब है।',
    pdfDocxLocalScannedDetail:
      'पृष्ठों का स्वरूप बनाए रखने के लिए उन्हें छवियों के रूप में निर्यात किया गया। संपादन योग्य टेक्स्ट को पहचाना नहीं जा सका।',
    pdfDocxLocalDegradedMsg: 'कुछ पृष्ठ छवियों के रूप में निर्यात किए गए',
    pdfDocxLocalDegradedDetail:
      'पृष्ठ {pages} का लेआउट विश्वसनीय रूप से पुनर्निर्मित नहीं हो सका, इसलिए उन्हें पूर्ण-पृष्ठ छवियों के रूप में निर्यात किया गया।',
    pdfDocxLocalOcrMsg: 'स्कैन किए गए पृष्ठ संपादन योग्य टेक्स्ट में बदले गए',
    pdfDocxLocalOcrDetail:
      'पृष्ठ {pages} स्कैन थे; स्थानीय OCR से टेक्स्ट पुनर्प्राप्त किया गया। कृपया परिणाम जाँचें।',
    pdfDocxLocalEncryptedDetail:
      'यह PDF एन्क्रिप्टेड है और सही पासवर्ड के बिना इसे खोला नहीं जा सका।',
    pdfDocxLocalUnsupportedEncDetail:
      'यह PDF प्रमाणपत्र-आधारित या असमर्थित एन्क्रिप्शन का उपयोग करता है और इसे परिवर्तित नहीं किया जा सकता।',
    pdfPwdTitle: 'पासवर्ड दर्ज करें',
    pdfPwdPrompt: 'यह PDF एन्क्रिप्टेड है। खोलने के लिए पासवर्ड दर्ज करें:',
    pdfPwdRetryPrompt: 'पासवर्ड गलत है। कृपया फिर से प्रयास करें।',
    pdfPwdOk: 'ठीक है',
    pdfPwdVerifying: 'पासवर्ड सत्यापित किया जा रहा है…',
    pdfPwdLabel: 'पासवर्ड',
    pdfPwdPlaceholder: 'खोलने का पासवर्ड दर्ज करें',
    pdfPwdShow: 'पासवर्ड दिखाएँ',
    pdfPwdHide: 'पासवर्ड छिपाएँ',
    pdfDocxLocalCorruptDetail:
      'फ़ाइल क्षतिग्रस्त है या मान्य PDF नहीं है, इसलिए रूपांतरण नहीं हो सकता।',
    dlgPickSaveDir: 'डिफ़ॉल्ट सहेजने का स्थान चुनें',
    errSaveDirUnusable:
      'चयनित फ़ोल्डर में लिखा नहीं जा सकता, इसलिए इसे डिफ़ॉल्ट सहेजने के स्थान के रूप में उपयोग नहीं किया जा सकता',
  },
  'zh-TW': {
    menuTabSave: '儲存',
    menuTabSaveAs: '另存新檔…',
    menuTabPrint: '列印…',
    menuTabRename: '重新命名',
    menuTabDuplicate: '建立複本（複製已儲存的檔案）',
    menuTabSplitBeside: '並排顯示',
    menuTabCopyPath: '複製路徑',
    menuTabCopyName: '複製檔案名稱',
    menuTabReveal: '在資料夾中顯示',
    menuTabOpenDefault: '使用預設應用程式開啟',
    menuTabMoveLeft: '向左移動',
    menuTabMoveRight: '向右移動',
    menuTabCloseOthers: '關閉其他分頁',
    menuTabCloseRight: '關閉右側分頁',
    menuTabCloseAll: '關閉所有分頁',
    menuTabReopen: '重新開啟已關閉的分頁',
    menuTabPin: '釘選標籤頁（不休眠）',
    menuTabUnpin: '取消釘選標籤頁',
    dlgAddFolderRoot: '將資料夾加入首頁',
    watchdogTitle: '文件佔用資源過高',
    watchdogBody:
      '「{title}」已持續數分鐘佔用大量記憶體或 CPU（記憶體 {memory} MB，CPU {cpu}%）。可以繼續等待，或關閉這個文件（有未儲存的變更會先詢問是否儲存）。診斷資訊已記錄。',
    watchdogWait: '繼續等待',
    watchdogClose: '關閉文件',
    watchdogIgnore: '本次不再提醒',
    errFolderRootUnusable: '無法讀取所選資料夾',
    menuFile: '檔案',
    menuSectionNew: '新增',
    menuOpenInNewWindow: '在新視窗中開啟',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: '未命名試算表',
    untitledDoc: '未命名文件',
    untitledDeck: '未命名簡報',
    untitledMarkdown: '未命名 Markdown',
    untitledPdf: '未命名 PDF',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewPdf: 'AI PDF',
    menuExportPdf: '匯出為 PDF…',
    menuExportImages: '匯出為圖片…',
    menuOpenInDocs: '轉換為 Docs 文件並開啟',
    menuPrint: '列印…',
    menuOpen: '開啟…',
    menuSave: '儲存',
    menuSaveAs: '另存新檔…',
    menuClose: '關閉',
    menuEdit: '編輯',
    menuView: '檢視',
    menuUiZoomIn: '放大介面',
    menuUiZoomOut: '縮小介面',
    menuUiZoomReset: '將介面縮放重設為 100%',
    menuWindow: '視窗',
    menuHome: '首頁',
    backToHome: '返回首頁',
    returnToCitationOrigin: '返回稿件',
    dlgOpenTitle: '開啟檔案',
    filterSupported: '支援的檔案',
    filterWord: 'Word 文件',
    filterExcel: 'Excel 活頁簿',
    filterPpt: 'PowerPoint 簡報',
    filterMarkdown: '文字檔 (Markdown, TXT, JSON)',
    filterHtml: 'HTML 文件',
    filterPdf: 'PDF 文件',
    errBadArgs: '參數無效',
    errBadName: '檔案名稱不合法',
    errBadExtension: '這個副檔名不受支援，改了檔案就打不開了',
    errMissing: '檔案不存在',
    errExists: '同名檔案已存在',
    errRenameFailed: '重新命名失敗',
    errPdfSaveAsFailed: '另存為 PDF 失敗',
    errNewTabFailed: '新建文件失敗',
    errDuplicateFailed: '複製檔案失敗',
    errUnsupportedExt: '暫不支援 .{ext} 類型',
    copySuffix: '副本',
    menuHelp: '說明',
    thirdPartyNotices: '第三方軟體聲明',
    menuExportDocx: '匯出為 Word…',
    btnCancel: '取消',
    pdfDocxFailedMsg: '匯出為 Word 失敗',
    pdfConvertFailedMsg: '匯出為 Markdown / HTML 失敗',
    pdfDocxBusyMsg: '正在轉換中，請等待目前的匯出完成。',
    menuExportPptx: '匯出為 PPT…',
    pdfPptxFailedMsg: '匯出為 PPT 失敗',
    pdfPptxBusyMsg: '正在轉換中，請等待目前匯出完成。',
    pdfPptxLocalScannedDetail: '本機轉換已將各頁以圖片保真匯出，簡報中的文字無法編輯。',
    menuExportXlsx: '匯出為 Excel…',
    pdfXlsxFailedMsg: '匯出為 Excel 失敗',
    pdfXlsxBusyMsg: '正在轉換中，請等待目前匯出完成。',
    pdfXlsxLocalScannedDetail: '掃描頁無法轉換為儲存格，對應工作表中已寫入提示列。',
    pdfXlsxLocalSkippedMsg: '部分頁面未轉換為儲存格',
    pdfXlsxLocalSkippedDetail: '第 {pages} 頁無法轉換為儲存格，對應工作表中已寫入提示列。',
    pdfDocxLocalScannedMsg: '偵測到掃描文件',
    pdfMdLocalMissingMsg: 'Markdown 中缺少部分內容',
    pdfMdLocalScannedDetail: '未能辨識出可編輯的文字，Markdown 檔案沒有可用內容。',
    pdfMdLocalDroppedDetail: '第 {pages} 頁無法可靠重建，Markdown 不含圖片，該頁內容已缺失。',
    pdfDocxLocalScannedDetail: '本機轉換已將各頁以圖片方式保真匯出，未能辨識出可編輯的文字。',
    pdfDocxLocalDegradedMsg: '部分頁面已以圖片匯出',
    pdfDocxLocalDegradedDetail: '第 {pages} 頁的版面無法可靠重建，已以整頁圖片保真匯出。',
    pdfDocxLocalOcrMsg: '掃描頁已轉換為可編輯文字',
    pdfDocxLocalOcrDetail:
      '第 {pages} 頁為掃描件，已透過本機 OCR 辨識為可編輯文字，建議校對辨識結果。',
    pdfDocxLocalEncryptedDetail: '此 PDF 已加密，未提供正確的密碼，無法轉換。',
    pdfDocxLocalUnsupportedEncDetail: '該檔案使用憑證加密或不支援的加密方式，無法轉換。',
    pdfPwdTitle: '輸入密碼',
    pdfPwdPrompt: '此 PDF 已加密，請輸入開啟密碼：',
    pdfPwdRetryPrompt: '密碼不正確，請重試。',
    pdfPwdOk: '確定',
    pdfPwdVerifying: '正在驗證密碼…',
    pdfPwdLabel: '密碼',
    pdfPwdPlaceholder: '輸入開啟密碼',
    pdfPwdShow: '顯示密碼',
    pdfPwdHide: '隱藏密碼',
    pdfDocxLocalCorruptDetail: '檔案已損壞或不是有效的 PDF，無法轉換。',
    dlgPickSaveDir: '選擇預設儲存位置',
    errSaveDirUnusable: '所選資料夾無法寫入，無法作為預設儲存位置',
  },
})

const tm = (key: Parameters<typeof tMain>[1], params?: Parameters<typeof tMain>[2]) =>
  tMain(currentLang(), key, params)

let shellWindow: BrowserWindow | null = null
let tabManager: TabManager | null = null

function extraFolderRoots(): string[] {
  return readExtraRoots(readAppSettings(APP_SETTINGS_PATH()), defaultSaveDir())
}

function folderRootPaths(): string[] {
  return [defaultSaveDir(), ...extraFolderRoots()]
}

function addFolderRoot(path: string): FolderRoot | null {
  const extras = withExtraRoot(extraFolderRoots(), defaultSaveDir(), path)
  if (!extras) return null
  writeAppSetting(APP_SETTINGS_PATH(), FOLDER_ROOTS_KEY, extras)
  ensureFolderWatchers()
  fileIndexer?.refresh()
  return describeExtraRoot(path)
}

function insideAnyRoot(path: string): boolean {
  return folderRootPaths().some((root) => isInsideRoot(root, path))
}

function isAnyRoot(path: string): boolean {
  const key = resolve(path)
  return folderRootPaths().some((root) => resolve(root) === key)
}

const latexProtectedPaths = new Map<number, ProtectedLatexPath>()

function rememberLatexPath(wc: WebContents, path: string, directory: boolean): void {
  if (!latexProtectedPaths.has(wc.id)) wc.once('destroyed', () => latexProtectedPaths.delete(wc.id))
  latexProtectedPaths.set(wc.id, { path, directory })
}

function changesOpenLatex(path: string): boolean {
  return changesProtectedLatexPath(path, latexProtectedPaths.values())
}

function latexPathBusyMessage(): string {
  return currentLang() === 'zh' ? '请先关闭正在编辑的 LaTeX 项目。' : 'Close the open LaTeX project first.'
}

const pendingNewFileDir = new Map<string, { dir: string; setAt: number }>()

const pendingDirByWc = new Map<number, { dir: string; setAt: number }>()

const PENDING_DIR_TTL_MS = 30 * 60 * 1000

function rememberPendingDir(kind: string, opts?: NewFileOpts): void {
  const dir = opts?.dir
  if (!dir || resolve(dir) === resolve(defaultSaveDir()) || !insideAnyRoot(dir)) {
    pendingNewFileDir.delete(kind)
    return
  }
  pendingNewFileDir.set(kind, { dir, setAt: Date.now() })
}

function takePendingDir(kind: string): { dir: string; setAt: number } | null {
  const pending = pendingNewFileDir.get(kind)
  pendingNewFileDir.delete(kind)
  if (!pending) return null
  if (Date.now() - pending.setAt > PENDING_DIR_TTL_MS) return null
  return existsSync(pending.dir) ? pending : null
}

function newFileDir(kind: string): string {
  return takePendingDir(kind)?.dir ?? defaultSaveDir()
}

function bindPendingDir(kind: string, tabId: string | undefined): void {
  const pending = takePendingDir(kind)
  const wc = tabId ? tabManager?.webContentsForTab(tabId) : undefined
  if (pending && wc) pendingDirByWc.set(wc.id, pending)
}

function applyPendingDir(wcId: number, filePath: string): { finalPath: string; moved?: Promise<void> } {
  const pending = pendingDirByWc.get(wcId)
  if (!pending) return { finalPath: filePath }
  if (Date.now() - pending.setAt > PENDING_DIR_TTL_MS) {
    pendingDirByWc.delete(wcId)
    return { finalPath: filePath }
  }
  if (resolve(dirname(filePath)) !== resolve(defaultSaveDir())) return { finalPath: filePath }
  try {
    const stat = statSync(filePath)
    const born = stat.birthtimeMs || stat.mtimeMs
    if (born < pending.setAt - 2000) return { finalPath: filePath }
  } catch {
    return { finalPath: filePath }
  }
  pendingDirByWc.delete(wcId)
  if (!existsSync(pending.dir)) return { finalPath: filePath }

  const target = join(pending.dir, uniqueNameIn(pending.dir, basename(filePath)))
  try {
    renameSync(filePath, target)
  } catch (err) {
    console.warn('[shell] move new file into folder failed:', err)
    return { finalPath: filePath }
  }
  return { finalPath: target, moved: afterFileMoved(filePath, target) }
}

function afterFileMoved(oldPath: string, newPath: string): Promise<void> {
  replaceRecentFile(oldPath, newPath)
  projectFileRenamed(oldPath, newPath)
  if (/\.pptx$/i.test(newPath)) void replaceSlidesRecentFile(oldPath, newPath)
  const affected = tabManager?.renameTabFile(oldPath, newPath) ?? []
  const detachedAffected = detachedRenameFile(oldPath, newPath)
  if (detachedAffected) affected.push(detachedAffected)
  for (const t of affected) {
    if (t.kind === 'slides') slidesFileRenamed(t.webContents, oldPath, newPath)
    else if (t.kind === 'docs') docsFileRenamed(t.webContents, oldPath, newPath)
    else if (t.kind === 'sheets') sheetsFileRenamed(t.webContents, oldPath, newPath)
    else if (t.kind === 'markdown') markdownFileRenamed(t.webContents, oldPath, newPath)
    else if (t.kind === 'pdf') pdfFileRenamed(t.webContents, oldPath, newPath)
  }
  const renameNotify = documentAgentRuntime?.service.notifyRenamed(oldPath, newPath)
  if (!renameNotify) return Promise.resolve()
  return renameNotify.catch(() => {
    console.warn('[agent] document rename metadata requires reconciliation')
  })
}

function renameAuthorizedFile(
  path: string,
  newName: string,
): RenameResult & { movedTask?: Promise<void> } {

  if (changesOpenLatex(path)) return { ok: false, error: latexPathBusyMessage() }
  if (!isValidRawRenameName(newName)) return { ok: false, error: tm('errBadName') }
  if (!renameStaysInApp(path, newName.trim()))
    return { ok: false, error: tm('errBadExtension') }
  if (!isUserVisibleFile(path, fileTargetSources()))
    return { ok: false, error: tm('errBadArgs') }
  const name = newName.trim()
  if (!existsSync(path)) return { ok: false, error: tm('errMissing') }
  const target = join(dirname(path), name)
  if (target === path) return { ok: true, path, movedTask: Promise.resolve() }

  if (existsSync(target) && !isSameFile(path, target)) {
    return { ok: false, error: tm('errExists') }
  }
  try {
    renameSync(path, target)
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : tm('errRenameFailed') }
  }
  const movedTask = afterFileMoved(path, target)
  return { ok: true, path: target, movedTask }
}

function trackedFilesUnder(dir: string): string[] {
  return pathsUnder(dir, [
    ...readRecentFiles(),
    ...readStarredFiles(),
    ...projectFilePaths(),
    ...readSlidesRecentFiles(),
    ...(tabManager?.openFilePaths() ?? []),
    ...detachedFilePaths(),
  ])
}

function statMaybeFile(path: string): { isFile: () => boolean } | null {
  try {
    return statSync(path)
  } catch {
    return null
  }
}

function fileTargetSources(): FileTargetSources {
  return {
    insideAnyRoot: (p) => insideAnyRoot(p),
    trackedPaths: [
      ...readRecentFiles(),
      ...readStarredFiles(),
      ...projectFilePaths(),
      ...readSlidesRecentFiles(),
      ...(tabManager?.openFilePaths() ?? []),
      ...detachedFilePaths(),
    ],
  }
}

function afterFolderMoved(oldDir: string, newDir: string, filesBefore: readonly string[]): void {
  for (const file of filesBefore) afterFileMoved(file, rebasePath(file, oldDir, newDir))
}

const folderWatchers = new Map<string, FolderWatcher>()

let fileIndexStore: FileIndexStore | null = null
let fileIndexer: FileIndexer | null = null

function ensureFileIndexer(): FileIndexer | null {
  if (fileIndexer) return fileIndexer
  try {
    fileIndexStore = new FileIndexStore(join(app.getPath('userData'), 'file-index.db'))
  } catch (e) {
    console.warn('[file-index] unavailable:', e instanceof Error ? e.message : e)
    return null
  }
  const workerPath = app.isPackaged
    ? join(process.resourcesPath, 'app.asar.unpacked', 'out', 'main', basename(extractWorkerPath))
    : extractWorkerPath
  fileIndexer = new FileIndexer(fileIndexStore, workerPath, {
    roots: () => folderRootPaths().filter((root) => existsSync(root)),
    extraPaths: () => [...readRecentFiles(), ...readStarredFiles()],
  })
  return fileIndexer
}

const SEARCH_EXT_FAMILY: Record<string, readonly string[]> = {
  docx: DOCUMENT_EXTENSIONS.docs,
  xlsx: DOCUMENT_EXTENSIONS.sheets,
  pptx: DOCUMENT_EXTENSIONS.slides,
  md: DOCUMENT_EXTENSIONS.markdown,
}

function ensureFolderWatchers(): void {
  const wanted = new Set(folderRootPaths().filter((root) => existsSync(root)))
  for (const [root, watcher] of folderWatchers) {
    if (wanted.has(root) && watcher.active) continue
    watcher.close()
    folderWatchers.delete(root)
  }
  for (const root of wanted) {
    if (folderWatchers.has(root)) continue
    const watcher = new FolderWatcher(root, (dirs) => {
      fileIndexer?.refresh()
      for (const wc of webContents.getAllWebContents()) {
        if (!wc.isDestroyed()) wc.send(HOME_CHANNELS.folderChanged, dirs)
      }
    })
    folderWatchers.set(root, watcher)
  }
}

function applyMenuFor(kind: TabKind): void {
  switch (kind) {
    case 'docs':
      buildDocsMenu()
      break
    case 'sheets':
      installSheetsMenu()
      break
    case 'slides':
      installSlidesMenu()
      break
    case 'pdf':
      buildPdfMenu()
      break
    case 'latex': {
      const labels = appMenuLabels(currentLang())
      const appMenu = appMenuTemplate(process.platform, labels, { appLabel: app.name, extra: [settingsMenuItem(labels)] })
      Menu.setApplicationMenu(Menu.buildFromTemplate([
        ...(appMenu ? [appMenu] : []),
        { label: tm('menuFile'), submenu: [
          { label: `${tm('menuSectionNew')} LaTeX`, accelerator: 'CmdOrCtrl+N', click: () => newLatexTab() },
          { label: tm('menuSave'), accelerator: 'CmdOrCtrl+S', click: () => {
            const detached = focusedDetachedTab()
            const tab = tabManager?.list().find(t => t.active && t.kind === 'latex')
            const wc = detached ? (detached.kind === 'latex' ? detached.webContents : undefined) : tab && tabManager?.webContentsForTab(tab.id)
            if (wc) requestLatexSave(wc)
          } },
          { label: tm('menuClose'), accelerator: 'CmdOrCtrl+W', click: closeFocusedEditor },
          { label: tm('backToHome'), accelerator: 'Shift+CmdOrCtrl+H', click: () => {
            tabManager?.openHomeTab()
            shellWindow?.show()
            shellWindow?.focus()
          } },
        ] }, viewMenuTemplate(), editMenuTemplate(process.platform, labels), windowMenuTemplate(process.platform, labels),
      ]))
      break
    }
    case 'markdown':
      buildMarkdownMenu()
      break
    default:
      buildHomeMenu()
  }
  withViewMenu()
}

function uiScaleMenuItems(): MenuItemConstructorOptions[] {
  return [
    {
      label: tm('menuUiZoomIn'),
      accelerator: 'CmdOrCtrl+Alt+=',
      click: () => changeUiScale(APP_SETTINGS_PATH(), 1),
    },
    {
      label: tm('menuUiZoomOut'),
      accelerator: 'CmdOrCtrl+Alt+-',
      click: () => changeUiScale(APP_SETTINGS_PATH(), -1),
    },
    { type: 'separator' },
    {
      label: tm('menuUiZoomReset'),
      accelerator: 'CmdOrCtrl+Alt+0',
      click: () => changeUiScale(APP_SETTINGS_PATH(), 0),
    },
  ]
}

function viewMenuTemplate(): MenuItemConstructorOptions {
  return { label: tm('menuView'), submenu: uiScaleMenuItems() }
}

function withViewMenu(): void {
  const menu = Menu.getApplicationMenu()
  if (!menu) return
  const hasScale = menu.items.some((item) =>
    item.submenu?.items.some((i) => i.accelerator === 'CmdOrCtrl+Alt+='),
  )
  if (hasScale) return
  const view = menu.items.find((item) => item.label === tm('menuView'))
  if (view?.submenu) {

    for (const item of Menu.buildFromTemplate([{ type: 'separator' }, ...uiScaleMenuItems()])
      .items) {
      view.submenu.append(item)
    }
    return
  }
  const viewItem = Menu.buildFromTemplate([viewMenuTemplate()]).items[0]!
  const helpIdx = menu.items.findIndex((item) => item.role === 'help')
  if (helpIdx === -1) menu.append(viewItem)
  else menu.insert(helpIdx, viewItem)
}

let currentUiScale = 1

function installUiScale(): void {
  currentUiScale = readUiScale(APP_SETTINGS_PATH())
  app.on('web-contents-created', (_event, contents) => {
    contents.on('did-finish-load', () => applyUiScaleTo(contents, currentUiScale))
  })
  applyUiScaleToAll(currentUiScale)

  onUiScaleChanged((scale) => {
    currentUiScale = scale
    tabManager?.layout()
    refreshTitleBarOverlay()
  })
}

function refreshTitleBarOverlay(): void {
  if (process.platform === 'darwin' || !shellWindow || shellWindow.isDestroyed()) return
  shellWindow.setTitleBarOverlay(tabStripOverlay(nativeTheme.shouldUseDarkColors, currentUiScale))
}

function createShellWindow(): void {

  const restored = readShellWindowState(
    APP_SETTINGS_PATH(),
    screen.getAllDisplays().map((display) => display.workArea),
  )
  const win = new BrowserWindow({
    width: restored?.width ?? SHELL_WINDOW_DEFAULT_WIDTH,
    height: restored?.height ?? SHELL_WINDOW_DEFAULT_HEIGHT,

    ...(restored ? { x: restored.x, y: restored.y } : {}),
    minWidth: SHELL_WINDOW_MIN_WIDTH,
    minHeight: SHELL_WINDOW_MIN_HEIGHT,
    title: 'Neuprose',

    ...(process.platform === 'darwin'
      ? {}
      : { backgroundColor: shellWindowBackground(nativeTheme.shouldUseDarkColors) }),

    ...(process.platform === 'darwin'
      ? { titleBarStyle: 'hiddenInset' as const, vibrancy: 'sidebar' as const }
      : {

          titleBarStyle: 'hidden' as const,
          titleBarOverlay: tabStripOverlay(nativeTheme.shouldUseDarkColors, currentUiScale),
          autoHideMenuBar: true,
        }),
    webPreferences: {
      preload: join(__dirname, '../preload/index.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })

  if (restored?.maximized) win.maximize()
  shellWindow = win
  nativeTheme.on('updated', refreshTitleBarOverlay)
  win.once('closed', () => nativeTheme.off('updated', refreshTitleBarOverlay))

  win.on('will-move', () => broadcastChromePressed())

  installShellWindowBoundsPersistence(APP_SETTINGS_PATH(), win)

  win.on('focus', () => {
    tabManager?.refreshActiveTargets()
    if (!focusSettingsOverlay(win)) tabManager?.focusActiveView()
  })

  let activePrewarmScheduled = false
  const scheduleActiveTabPrewarm = () => {
    if (activePrewarmScheduled) return
    activePrewarmScheduled = true
    setImmediate(() => {
      activePrewarmScheduled = false
      if (win.isDestroyed() || tabManager !== manager) return
      const active = manager.list().find((t) => t.active)
      const targetWc =
        !active || active.id === 'home'
          ? win.webContents
          : manager.webContentsForTab(active.id)
      if (targetWc && !targetWc.isDestroyed()) {
        documentAgentRuntime?.service.notifyActiveView(targetWc)
      }
    })
  }
  const manager = new TabManager(
    win,
    () => {
      raiseSettingsOverlay(win)
      win.webContents.send(TABS_CHANNELS.changed, manager.list())
      publishOpenDocumentsIfOwner([...manager.openFilePaths(), ...detachedFilePaths()])
      scheduleActiveTabPrewarm()
    },
    applyMenuFor,

    (kind) =>
      kind === 'docs'
        ? tm('untitledDoc')
        : kind === 'slides'
          ? tm('untitledDeck')
          : kind === 'latex'
            ? 'LaTeX'
            : kind === 'markdown'
              ? tm('untitledMarkdown')
            : tm('untitledSheet'),

    () => currentUiScale,
  )
  tabManager = manager
  scheduleActiveTabPrewarm()
  manager.setClosedListener((closed) => recentlyClosed.push(closed))
  // Keep evidence for blank-tab reports: which editor failed, how, and on which URL.
  manager.setFailureListener((failure) => {
    const line = JSON.stringify({ at: new Date().toISOString(), ...failure, title: undefined })
    console.warn(`[shell] tab view failure ${line}`)
    void appendFile(join(app.getPath('userData'), 'tab-failures.log'), `${line}\n`).catch(() => {})
  })
  const stopSleepSweeper = manager.startSleepSweeper(tabSleepEnabled)
  win.once('closed', stopSleepSweeper)

  setDockHost({
    band: () => dockBandFor(win, currentUiScale),
    preview: (x) => {
      if (!win.isDestroyed())
        win.webContents.send(TABS_CHANNELS.dockPreview, x === null ? null : { x })
    },
    dock: (tab) => {
      const index = lastDockIndex
      lastDockIndex = undefined
      if (!win.isDestroyed()) win.webContents.send(TABS_CHANNELS.dockPreview, null)
      manager.attachTab(tab, index)
      if (win.isMinimized()) win.restore()
      win.show()
      win.focus()
    },
  })

  setDocsMenuGate(
    () =>
      focusedDetachedKind() === 'docs' || manager.list().some((t) => t.active && t.kind === 'docs'),
  )

  setDocsShellWindow(win)
  setSheetsShellWindow(win)
  setDocsHostWindowHook((wc) => detachedWindowForWebContents(wc.id))
  setSheetsHostWindowHook((wc) => detachedWindowForWebContents(wc.id))

  setSheetsActivateTabHook((wcId) => {
    const tabId = tabManager?.tabIdForWebContents(wcId)
    if (tabId !== undefined) tabManager?.activateTab(tabId)
  })
  setSlidesShellWindow(win)
  setSlidesHostWindowHook((wc) => detachedWindowForWebContents(wc.id))
  setSlidesShowBleed((wc, on) => manager.setContentBleed(wc, on))

  setDocsShellHooks({
    openTab: (openPath, options) => ensureTabManager().openDocsTab(openPath, options),
    openAiDocTab: (content) =>
      ensureTabManager().openDocsTab(undefined, { newBlank: true, aiContent: content }),
    listTabs: () =>
      (tabManager?.list() ?? [])
        .filter((t) => t.kind === 'docs')
        .map((t) => ({ id: t.id, title: t.title, focused: t.active })),
    focusTab: (id) => tabManager?.activateTab(id),

    closeActiveTab: () => {
      const focused = BrowserWindow.getFocusedWindow()
      if (focused && focused !== win) focused.close()
      else tabManager?.closeActiveTab()
    },
    openGeneratedPath: (path) => openGeneratedDocument(path),
  })
  setSheetsCloseTabHook(() => {
    const focused = BrowserWindow.getFocusedWindow()
    if (focused && focused !== win) focused.close()
    else tabManager?.closeActiveTab()
  })

  setSlidesCloseTabHook(() => {
    const focused = BrowserWindow.getFocusedWindow()
    if (focused && focused !== win) focused.close()
    else manager.closeActiveTab()
  })

  setSheetsWorkbookOpenedHook((wc, path) => {
    manager.setTabFileFor(wc.id, path)
    detachedSetFileFor(wc.id, path)
    recordRecentFile(path)
    void documentAgentRuntime?.service
      .notifySaved(wc, path)
      .catch(() => console.warn('[agent] workbook identity requires reconciliation'))
  })
  setSlidesOpenedHook((wc, path) => {
    manager.setTabFileFor(wc.id, path)
    detachedSetFileFor(wc.id, path)
    recordRecentFile(path)
    const { finalPath, moved } = applyPendingDir(wc.id, path)
    void Promise.resolve(moved).then(() => documentAgentRuntime?.service.notifySaved(wc, finalPath))
      .catch(() => console.warn('[agent] presentation identity requires reconciliation'))
  })

  setDocsSaveAsCopyHook({
    shouldSaveAsCopy: (wc) => documentAgentRuntime?.service.hasActiveEditorRun(wc) ?? false,
    async openCopy(source, path) {
      const id = manager.findTabByPath(path)?.id ?? manager.openDocsTab(path)
      const target = manager.webContentsForTab(id)
      if (target === source || !target) throw new Error('另存文件已写入，但无法打开独立的 Word 标签。')
      manager.activateTab(id)
      await documentAgentRuntime?.service.linkSavedCopy(source, target)
    },
  })
  setDocsFileSavedHook((wc, path) => {
    manager.setTabFileFor(wc.id, path)
    detachedSetFileFor(wc.id, path)
    recordRecentFile(path)
    const { finalPath, moved } = applyPendingDir(wc.id, path)
    void Promise.resolve(moved).then(() => documentAgentRuntime?.service.notifySaved(wc, finalPath, { preserveConversation: true }))
      .catch(() => console.warn('[agent] document identity requires reconciliation'))
    return finalPath
  })

  setDocsFileOpenedHook((wcId, path) => {
    manager.setTabFileFor(wcId, path)
    detachedSetFileFor(wcId, path)
    recordRecentFile(path)
    const { finalPath, moved } = applyPendingDir(wcId, path)
    const wc = webContents.fromId(wcId)
    if (wc)
      void Promise.resolve(moved).then(() => documentAgentRuntime?.service.notifySaved(wc, finalPath))
        .catch(() => console.warn('[agent] opened document identity requires reconciliation'))
  })

  setMarkdownFileSavedHook((wc, path) => {
    manager.setTabFileFor(wc.id, path)
    detachedSetFileFor(wc.id, path)
    recordRecentFile(path)
    const { finalPath, moved } = applyPendingDir(wc.id, path)
    void Promise.resolve(moved).then(() => documentAgentRuntime?.service.notifySaved(wc, finalPath))
      .catch(() => console.warn('[agent] Markdown identity requires reconciliation'))
  })

  setLatexDirtyChangedHook((wc) => manager.notifyLatexDirtyFor(wc.id))

  setLatexFileSavedHook((wc, path) => {
    rememberLatexPath(wc, path, false)
    manager.setTabFileFor(wc.id, path)
    detachedSetFileFor(wc.id, path)
    recordRecentFile(path)
    if (shellWindow && !shellWindow.isDestroyed())
      shellWindow.webContents.send(HOME_CHANNELS.recentsChanged)
    void documentAgentRuntime?.service
      .notifySaved(wc, path, { preserveConversation: true })
      .catch(() => console.warn('[agent] LaTeX save identity requires reconciliation'))
  })

  setLatexWorkspaceChangedHook((wc, name, rootPath) => {
    rememberLatexPath(wc, rootPath, true)
    manager.setTabWorkspaceFor(wc.id, name)
    detachedSetWorkspaceFor(wc.id, name)
    void documentAgentRuntime?.service
      .notifyWorkspaceChanged(wc)
      .catch(() => console.warn('[agent] LaTeX workspace identity requires reconciliation'))
  })

  setPdfRedactionSavedHook((wc, path) => {
    manager.setTabFileFor(wc.id, path)
    detachedSetFileFor(wc.id, path)
    recordRecentFile(path)
    const { finalPath, moved } = applyPendingDir(wc.id, path)
    void Promise.resolve(moved).then(() => documentAgentRuntime?.service.notifySaved(wc, finalPath))
      .catch(() => console.warn('[agent] PDF identity requires reconciliation'))
  })

  setPdfRenamedHook((wc, oldPath, newPath) => {
    manager.setTabFileFor(wc.id, newPath)
    detachedSetFileFor(wc.id, newPath)
    replaceRecentFile(oldPath, newPath)
    projectFileRenamed(oldPath, newPath)
    void documentAgentRuntime?.service
      .notifyRenamed(oldPath, newPath)
      .catch(() => console.warn('[agent] PDF rename identity requires reconciliation'))
  })

  setMarkdownDocxExportedHook((path) => {
    openDocumentPath(path)
  })

  installShellCloseGuard(win, manager)

  win.on('closed', () => {
    if (shellWindow === win) shellWindow = null
    if (tabManager === manager) {

      sessionCheckpoint.flush(quittingSessionPaths ?? [...manager.openFilePaths(), ...detachedFilePaths()])
      tabManager = null
      setDockHost(null)
      publishAllOpenDocuments()
    }
  })

  if (process.env.ELECTRON_RENDERER_URL) {
    void win.loadURL(process.env.ELECTRON_RENDERER_URL)
  } else {
    void win.loadFile(join(__dirname, '../renderer/index.html'))
  }
}

const OPEN_DIALOG_EXTENSIONS = ALL_DOCUMENT_EXTENSIONS

function notifyUnsupportedFile(filePath: string): void {
  const ext = extname(filePath).slice(1).toLowerCase() || basename(filePath)
  showAppWarning(tm('errUnsupportedExt', { ext }))
}

function showAppWarning(message: string): void {
  const options = { type: 'warning' as const, message }
  if (shellWindow) {
    shellWindow.show()
    shellWindow.focus()
    void dialog.showMessageBox(shellWindow, options)
  } else {
    void dialog.showMessageBox(options)
  }
}

const droppedFilesDeps = () => ({
  openDocumentPath,
  revealShellWindow,
  showWarning: showAppWarning,
  unsupportedMessage: (exts: string[]) => tm('errUnsupportedExt', { ext: exts.join(', ') }),
})

async function copyDroppedWorkspaceFiles(window: BrowserWindow, raw: unknown, destination: string): Promise<void> {
  const workspace = folderRootPaths().filter(root => isInsideRoot(root, destination)).sort((a, b) => b.length - a.length)[0]
  if (!workspace) return
  const policy = createAccessPolicy({ authorizedRoots: () => insideAnyRoot(destination) ? [workspace] : [] })
  const { supported, unsupportedExts } = partitionDropPayload(raw)
  for (const source of supported) {
    if (isInsideRoot(workspace, source)) {
      handleDroppedFiles([source], droppedFilesDeps())
      continue
    }
    try {
      if (!isAbsolute(source) || !lstatSync(source).isFile()) throw new Error(tm('errBadArgs'))
      const parent = policy.check(destination, 'read').path
      const picked = await dialog.showSaveDialog(window, {
        title: tm('menuSaveAs'),
        defaultPath: join(parent, basename(source)),
        properties: ['dontAddToRecent'],
      })
      if (picked.canceled || !picked.filePath) continue
      if (window.isDestroyed() || policy.check(destination, 'read').path !== parent ||
          extname(picked.filePath).toLowerCase() !== extname(source).toLowerCase() || !lstatSync(source).isFile())
        throw new Error(tm('errBadArgs'))
      const target = policy.check(picked.filePath, 'create').path
      await copyFile(source, target, constants.COPYFILE_EXCL)
      fileIndexer?.refresh()
      handleDroppedFiles([target], droppedFilesDeps())
    } catch (error) {
      showAppWarning((error as NodeJS.ErrnoException)?.code === 'EEXIST' ? tm('errExists') : tm('errDuplicateFailed'))
    }
  }
  if (unsupportedExts.length > 0) showAppWarning(tm('errUnsupportedExt', { ext: unsupportedExts.join(', ') }))
}

function registerDroppedFilesIpc(): void {
  ipcMain.on(DROP_OPEN_CHANNEL, (event, raw: unknown) => {
    const window = shellWindow
    const destination = window && event.sender === window.webContents
      ? documentAgentRuntime?.service.homeWorkspaceDirectory(event.sender)
      : undefined
    if (window && destination) void copyDroppedWorkspaceFiles(window, raw, destination)
    else handleDroppedFiles(raw, droppedFilesDeps())
  })
}

function openDocumentPath(filePath: string): boolean {
  return routeDocumentPath(filePath)
}

function openGeneratedDocument(filePath: string): boolean {
  if (tabManager && PDF_RE.test(filePath)) {
    const existing = tabManager.findPdfTabByPath(filePath)
    if (existing) {
      tabManager.reloadTab(existing)
      tabManager.activateTab(existing)
      return true
    }
  }

  if (!appForPath(filePath)) return false
  return openDocumentPath(filePath)
}

function routeDocumentPath(filePath: string): boolean {
  if (!existsSync(filePath)) return false

  if (focusDetachedByPath(filePath)) return true
  if (!tabManager) return false
  if (DOCX_RE.test(filePath)) {
    const existing = tabManager.findDocsTabByPath(filePath)
    if (existing) tabManager.activateTab(existing)
    else tabManager.openDocsTab(filePath)
    return true
  }
  if (XLSX_RE.test(filePath)) {
    recordRecentFile(filePath)
    const existing = tabManager.findSheetsTabByPath(filePath)
    if (existing) {
      tabManager.activateTab(existing)
    } else {
      tabManager.openSheetsTab(filePath)
      startQueuedWorkbookNudge()
    }
    return true
  }
  if (PPTX_RE.test(filePath)) {
    recordRecentFile(filePath)
    const existing = tabManager.findSlidesTabByPath(filePath)
    if (existing) {
      tabManager.activateTab(existing)
    } else {

      tabManager.openSlidesTab(filePath)
    }
    return true
  }
  if (PDF_RE.test(filePath)) {
    recordRecentFile(filePath)
    const existing = tabManager.findPdfTabByPath(filePath)
    if (existing) tabManager.activateTab(existing)
    else tabManager.openPdfTab(filePath)
    return true
  }
  if (LATEX_RE.test(filePath)) {
    recordRecentFile(filePath)
    const existing = tabManager.findLatexTabByPath(filePath)
    if (existing) tabManager.activateTab(existing)
    else {
      const id = tabManager.openLatexTab(filePath)
      const wc = tabManager.webContentsForTab(id)
      if (wc) rememberLatexPath(wc, filePath, false)
    }
    return true
  }
  if (TEXT_RE.test(filePath)) {
    recordRecentFile(filePath)
    const existing = tabManager.findMarkdownTabByPath(filePath)
    if (existing) tabManager.activateTab(existing)
    else tabManager.openMarkdownTab(filePath)
    return true
  }
  notifyUnsupportedFile(filePath)
  return false
}

async function newSheetTab(recoverAs?: string): Promise<void> {

  const dir = newFileDir('sheet')
  let suggestedPath = recoverAs ?? uniquePathIn(dir, `${tm('untitledSheet')}.xlsx`)

  for (let i = 2; !recoverAs && sheetsSuggestedPathTaken(suggestedPath); i++)
    suggestedPath = uniquePathIn(dir, `${tm('untitledSheet')} ${i}.xlsx`)
  try {

    const tempDir = join(app.getPath('temp'), 'neuprose-imports', randomUUID())
    mkdirSync(tempDir, { recursive: true })
    const backingPath = join(tempDir, basename(suggestedPath))

    markSheetsUnsavedNew(backingPath, suggestedPath, tempDir)
    try {
      await createNewFile(backingPath, await blankXlsxBuffer(), () => {})
    } catch (err) {
      unmarkSheetsUnsavedNew(backingPath)
      throw err
    }

    markSheetsUntitledPath(backingPath)
    tabManager?.openSheetsTab(backingPath)
    startQueuedWorkbookNudge()
  } catch (err) {
    console.warn('[shell] temp workbook create failed, writing to the default folder:', err)
    try {
      const filePath = await publishNewBlank(suggestedPath, await blankXlsxBuffer(), p =>
        existsSync(p) || isDocumentPathOpen(p) || sheetsSuggestedPathTaken(p))
      markSheetsUntitledPath(filePath)
      routeDocumentPath(filePath)
    } catch (fallbackErr) {
      console.warn(
        '[shell] blank workbook create failed, opening in-memory blank tab:',
        fallbackErr,
      )
      try {
        tabManager?.openSheetsTab(undefined, { newBlank: true })
      } catch (finalErr) {
        surfaceNewTabError(finalErr)
      }
    }
  }
}

function surfaceNewTabError(err: unknown): void {
  console.error('[shell] new tab failed:', err)
  showErrorDialog(shellWindow, tm('errNewTabFailed'), err)
}

function canCreateInSelectedFolder(opts?: NewFileOpts): boolean {
  const dir = opts?.dir
  if (dir === undefined || (typeof dir === 'string' && insideAnyRoot(dir) && describeExtraRoot(dir).usable)) return true
  showErrorDialog(shellWindow, tm('errNewTabFailed'), typeof dir === 'string' ? dir : '')
  return false
}

function newDocTab(): void {
  try {
    bindPendingDir('doc', tabManager?.openDocsTab(undefined, { newBlank: true }))
  } catch (err) {
    surfaceNewTabError(err)
  }
}

function openBlankDocsTabForMcp(): number {
  if (!tabManager) throw new Error('Neuprose is not ready')
  const tabId = tabManager.openDocsTab(undefined, { newBlank: true })
  const view = tabManager.docsTabs().find((t) => t.id === tabId)
  if (!view) throw new Error('the new document tab could not be opened')
  return view.webContents.id
}

async function openBlankSheetsTabForMcp(): Promise<number> {
  if (!tabManager) throw new Error('Neuprose is not ready')
  const filePath = await publishNewBlank(join(defaultSaveDir(), `${tm('untitledSheet')}.xlsx`),
    await blankXlsxBuffer(), p => existsSync(p) || isDocumentPathOpen(p) || sheetsSuggestedPathTaken(p))
  const tabId = tabManager.openSheetsTab(filePath)
  const view = tabManager.sheetsTabs().find((t) => t.id === tabId)
  if (!view) throw new Error('The blank workbook was created but its tab could not be opened: ' + filePath)
  const wcId = view.webContents.id
  mcpBlankSheetPaths.set(wcId, filePath)
  view.webContents.once('destroyed', () => mcpBlankSheetPaths.delete(wcId))

  startQueuedWorkbookNudge()
  return view.webContents.id
}

const mcpBlankSheetPaths = new Map<number, string>()

function abandonBlankSheetsTabForMcp(wcId: number): void {
  const manager = tabManager
  const filePath = mcpBlankSheetPaths.get(wcId)
  mcpBlankSheetPaths.delete(wcId)
  if (!manager) return

  if (manager.dirtySheetsTabs().some((t) => t.webContents.id === wcId)) return
  if (!abandonBlankTabForMcp(manager.sheetsTabs(), wcId)) return
  if (!filePath) return
  try {
    if (existsSync(filePath)) rmSync(filePath)
  } catch (error) {
    console.warn('[mcp] could not remove the unused blank workbook:', error)
  }
}

function abandonBlankTabForMcp(
  tabs: Array<{ id: string; webContents: WebContents }>,
  wcId: number,
): boolean {
  const tab = tabs.find((t) => t.webContents.id === wcId)
  if (!tab || !tabManager) return false
  try {
    return tabManager.closeTabWithoutPrompt(tab.id)
  } catch (error) {
    console.warn('[mcp] could not close the unused tab:', error)
    return false
  }
}

function openBlankSlidesTabForMcp(): number {
  if (!tabManager) throw new Error('Neuprose is not ready')
  const tabId = tabManager.openSlidesTab()
  const view = tabManager.slidesTabs().find((t) => t.id === tabId)
  if (!view) throw new Error('the new presentation tab could not be opened')
  return view.webContents.id
}

function newSlideTab(): void {
  try {
    bindPendingDir('slide', tabManager?.openSlidesTab())
  } catch (err) {
    surfaceNewTabError(err)
  }
}

function newMarkdownTab(): void {
  try {
    bindPendingDir('markdown', tabManager?.openMarkdownTab())
  } catch (err) {
    surfaceNewTabError(err)
  }
}

function newLatexTab(opts?: NewFileOpts): void {
  try {
    const preferredDirectory = opts?.dir && insideAnyRoot(opts.dir) ? opts.dir : undefined
    tabManager?.openLatexTab(undefined, preferredDirectory)
  } catch (err) {
    surfaceNewTabError(err)
  }
}

async function newPdfTab(): Promise<void> {
  try {
    const filePath = await publishNewBlank(join(newFileDir('pdf'), `${tm('untitledPdf')}.pdf`),
      await blankPdfBuffer(), p => existsSync(p) || isDocumentPathOpen(p))

    markPdfUntitledPath(filePath)
    routeDocumentPath(filePath)
  } catch (err) {
    surfaceNewTabError(err)
  }
}

let workbookNudgeTimer: ReturnType<typeof setInterval> | null = null

function startQueuedWorkbookNudge(): void {
  if (workbookNudgeTimer) clearInterval(workbookNudgeTimer)
  const startedAt = Date.now()
  sendSheetsMenuAction('open')
  workbookNudgeTimer = setInterval(() => {
    if (
      !hasActiveQueuedWorkbook() ||
      Date.now() - startedAt > 30_000 ||
      !tabManager?.findSheetsTab()
    ) {
      if (workbookNudgeTimer) clearInterval(workbookNudgeTimer)
      workbookNudgeTimer = null
      return
    }
    sendSheetsMenuAction('open')
  }, 700)
}

function statEntries(paths: string[]): Promise<RecentEntry[]> {
  return statPathEntriesAsync(paths, new Set(readStarredFiles()))
}

function registerHomeIpc(): void {
  ipcMain.handle(HOME_CHANNELS.getAppVersion, (): string => app.getVersion())
  ipcMain.handle(HOME_CHANNELS.openPaddleOcrTokenPage, async (event) => {
    const { sender, senderFrame } = event
    if (sender.isDestroyed() || senderFrame !== sender.mainFrame) return
    if (sender !== shellWindow?.webContents && !isSettingsOverlay(sender)) return
    const target = safeExternalUrl(PADDLE_OCR_TOKEN_URL)
    if (target) await shell.openExternal(target)
  })

  ipcMain.handle(HOME_CHANNELS.recents, (_event, query: unknown): Promise<RecentPage> =>
    pageRecentPaths(readRecentFiles(), query, new Set(readStarredFiles())),
  )

  ipcMain.handle(HOME_CHANNELS.searchFiles, (_event, raw: unknown): FileSearchPage => {
    const query = (raw && typeof raw === 'object' ? raw : {}) as Partial<FileSearchQuery>
    const indexer = ensureFileIndexer()
    if (!indexer || !fileIndexStore) {
      return { hits: [], total: 0, index: { indexed: 0, pending: 0, scanning: false } }
    }

    indexer.refreshIfStale(60_000)
    const q = typeof query.q === 'string' ? query.q.trim().slice(0, 200) : ''
    const filter = typeof query.ext === 'string' ? query.ext : ''
    const exts = filter && filter !== 'all' ? (SEARCH_EXT_FAMILY[filter] ?? [filter]) : undefined
    const offset = Number.isFinite(query.offset) ? Math.max(0, Math.floor(query.offset!)) : 0
    const limit = Number.isFinite(query.limit) ? Math.max(0, Math.floor(query.limit!)) : 50
    const starred = new Set(readStarredFiles())
    const result = q ? fileIndexStore.search(q, { exts, offset, limit }) : { hits: [], total: 0 }
    return {
      hits: result.hits.map((h) => ({ ...h, starred: starred.has(h.path) })),
      total: result.total,
      index: indexer.progress(),
    }
  })

  ipcMain.handle('kb:list', (): unknown => listKnowledgeFiles(readStarredFiles()))

  ipcMain.handle('kb:search', (_event, raw: unknown): unknown => {
    const query = (raw && typeof raw === 'object' ? raw : {}) as { q?: unknown; limit?: unknown }
    const q = typeof query.q === 'string' ? query.q : ''
    const limitRaw = Number(query.limit)
    const limit = Number.isFinite(limitRaw) ? Math.max(1, Math.floor(limitRaw)) : 8
    const store = fileIndexStore
    if (!q.trim() || !store) return []
    ensureFileIndexer()?.refreshIfStale(60_000)
    const starred = readStarredFiles()
    const hits = searchKnowledgeBase(
      (qq, pool, includePaths) =>
        store.search(qq, { limit: pool, includePaths }).hits.map((h) => ({
          path: h.path,
          name: h.name,
          ext: h.ext,
          snippetText: (h.snippet ?? []).map((part) => part.text).join(''),
        })),
      q,
      starred,
      Math.min(limit, 20),
    )
    return hits
  })

  ipcMain.handle('kb:read', async (_event, raw: unknown): Promise<unknown> => {
    const req = (raw && typeof raw === 'object' ? raw : {}) as {
      path?: unknown
      offset?: unknown
    }
    const path = typeof req.path === 'string' ? req.path : ''
    const offsetRaw = Number(req.offset)
    const offset = Number.isFinite(offsetRaw) ? Math.floor(offsetRaw) : 0
    if (!path || !readStarredFiles().includes(path)) {
      throw new Error('path is not in the knowledge base')
    }
    return readKnowledgeFilePage(path, offset)
  })

  ipcMain.handle('kb:create-document', async (_event, raw: unknown): Promise<unknown> => {
    const req = parseKbCreateRequest(raw)
    return createKnowledgeDocument(
      {
        dir: defaultSaveDir,
        uniquePath: uniquePathIn,
        sanitizeBase: sanitizeFileBase,
        writeText: (path, text) => atomicWriteFile(path, Buffer.from(text, 'utf8')),
        markdownToDocx: async (markdown, out) => {
          await createFileViaCli(bundledCliRunner(), {
            type: 'docx',
            input: { name: 'content.md', content: markdown },
            out,
          })
        },
        recordRecent: recordRecentFile,
      },
      req,
    )
  })

  const homeCliDeps: HomeCliDeps = {
    runner: bundledCliRunner,
    workRoot: () => join(app.getPath('userData'), 'ask-ai-work'),
    outDir: defaultSaveDir,
    sourcePaths: readStarredFiles,
    recordRecent: recordRecentFile,
  }
  ipcMain.handle('kb:cli-context', (_event, sessionId: unknown): unknown =>
    homeCliContext(homeCliDeps, typeof sessionId === 'string' ? sessionId : ''),
  )
  ipcMain.handle('kb:run-cli', async (_event, raw: unknown): Promise<unknown> => {
    const req = (raw && typeof raw === 'object' ? raw : {}) as {
      sessionId?: unknown
      args?: unknown
      files?: unknown
      sources?: unknown
    }
    return runHomeCli(homeCliDeps, typeof req.sessionId === 'string' ? req.sessionId : '', {
      args: Array.isArray(req.args) ? (req.args as string[]) : [],
      files: Array.isArray(req.files) ? (req.files as { name: string; content: string }[]) : [],
      sources: Array.isArray(req.sources) ? (req.sources as string[]) : [],
    })
  })

  ipcMain.handle(HOME_CHANNELS.starred, async (_event, query: unknown): Promise<RecentPage> => {
    const { offset, limit, ext } = normalizeRecentQuery(query)

    const raw = (query && typeof query === 'object' ? query : {}) as { group?: unknown }
    const group = typeof raw.group === 'string' && raw.group ? raw.group : undefined
    const groupOf = readStarredGroupMap()
    const paths = readStarredFiles()
    const scoped = group ? paths.filter((p) => groupOf.get(p) === group) : paths
    const all = (await statEntries(scoped))
      .sort((a, b) => b.mtimeMs - a.mtimeMs)
      .map((entry) => {
        const g = groupOf.get(entry.path)
        return g ? { ...entry, group: g } : entry
      })
    const filtered = ext ? all.filter((entry) => matchesExtFamily(entry.ext, ext)) : all
    return {
      entries: limit === 0 ? [] : filtered.slice(offset, offset + limit),
      total: filtered.length,
      totalAll: all.length,
    }
  })

  ipcMain.handle(HOME_CHANNELS.starredGroups, (): string[] => readStarredGroups())

  ipcMain.handle(HOME_CHANNELS.setStarredGroup, (_event, paths: unknown, group: unknown) => {
    setStarredGroup(stringPaths(paths), typeof group === 'string' && group ? group : null)
  })

  ipcMain.handle(HOME_CHANNELS.statPaths, (_event, paths: unknown): Promise<RecentEntry[]> =>
    statEntries(capStatPaths(stringPaths(paths))),
  )

  ipcMain.handle(HOME_CHANNELS.toggleStar, (_event, path: unknown) => {
    if (typeof path === 'string') toggleStarredFile(path)
  })

  ipcMain.handle(HOME_CHANNELS.openPath, (event, path: unknown, source?: unknown) => {
    if (typeof path !== 'string' || !path || path.length > 4096) return
    const sender = event.sender
    const description = tabManager?.describeWebContents(sender.id) ?? describeDetachedWebContents(sender.id)
    if (source === 'latex-source-link' || description?.kind === 'latex') {
      const frame = event.senderFrame
      if (description?.kind !== 'latex' || sender.isDestroyed() || !frame || frame !== sender.mainFrame || !isAbsolute(path)) return
      try {
        const actual = new URL(frame.url)
        const expected = new URL(rendererUrl(process.env.LATEX_RENDERER_URL, 'latex'))
        if (actual.protocol !== expected.protocol || actual.host !== expected.host || actual.pathname !== expected.pathname) return
        const canonical = realpathSync.native(path)
        const info = statSync(canonical)
        if (!info.isFile()) return
        const project = latexProtectedPaths.get(sender.id)
        // 项目根在授权时已规范化；不要重新跟随可能被替换的目录链接。
        const projectRelative = project?.directory ? relative(project.path, canonical) : undefined
        const inProject = Boolean(info.nlink === 1 && projectRelative && projectRelative !== '..' &&
          !projectRelative.startsWith(`..${sep}`) && !isAbsolute(projectRelative))
        const openFiles = [...(tabManager?.openFilePaths() ?? []), ...detachedFilePaths()]
        if (!inProject && !insideAnyRoot(canonical) && !openFiles.some((openPath) => isSameFile(openPath, canonical)))
          return
        openDocumentPath(canonical)
      } catch {
        return
      }
    } else openDocumentPath(path)
    fileIndexer?.refresh()
  })

  ipcMain.handle(HOME_CHANNELS.browse, async (event) => {
    const win = BrowserWindow.fromWebContents(event.sender) ?? shellWindow
    if (!win) return
    const result = await showOpenDialogWithMemory(dialog, win, {
      title: tm('dlgOpenTitle'),
      filters: [
        { name: tm('filterSupported'), extensions: OPEN_DIALOG_EXTENSIONS },
        { name: tm('filterWord'), extensions: [...DOCUMENT_EXTENSIONS.docs] },
        {
          name: tm('filterExcel'),
          extensions: [...DOCUMENT_EXTENSIONS.sheets],
        },
        { name: tm('filterPpt'), extensions: [...DOCUMENT_EXTENSIONS.slides] },
        { name: tm('filterPdf'), extensions: [...DOCUMENT_EXTENSIONS.pdf] },
        { name: tm('filterMarkdown'), extensions: [...DOCUMENT_EXTENSIONS.markdown] },
        { name: 'LaTeX', extensions: [...DOCUMENT_EXTENSIONS.latex] },
      ],
      properties: ['openFile', 'multiSelections'],
    })
    if (!result.canceled) for (const path of result.filePaths) openDocumentPath(path)
  })

  ipcMain.handle(HOME_CHANNELS.newDoc, (_event, opts?: NewFileOpts) => {
    if (!canCreateInSelectedFolder(opts)) return
    rememberPendingDir('doc', opts)
    newDocTab()
  })

  ipcMain.handle(HOME_CHANNELS.newSheet, (_event, opts?: NewFileOpts) => {
    if (!canCreateInSelectedFolder(opts)) return
    rememberPendingDir('sheet', opts)
    void newSheetTab()
  })

  ipcMain.handle(HOME_CHANNELS.newSlide, (_event, opts?: NewFileOpts) => {
    if (!canCreateInSelectedFolder(opts)) return
    rememberPendingDir('slide', opts)
    newSlideTab()
  })

  ipcMain.handle(HOME_CHANNELS.newMarkdown, (_event, opts?: NewFileOpts) => {
    if (!canCreateInSelectedFolder(opts)) return
    rememberPendingDir('markdown', opts)
    newMarkdownTab()
  })

  ipcMain.handle(HOME_CHANNELS.newLatex, (_event, opts?: NewFileOpts) => {
    if (!canCreateInSelectedFolder(opts)) return
    newLatexTab(opts)
  })

  ipcMain.handle(HOME_CHANNELS.newPdf, (_event, opts?: NewFileOpts) => {
    if (!canCreateInSelectedFolder(opts)) return
    rememberPendingDir('pdf', opts)
    void newPdfTab()
  })

  ipcMain.handle(HOME_CHANNELS.removeRecent, (_event, paths: unknown) => {
    const list = stringPaths(paths)
    removeRecentFiles(list)

    removeStarredFiles(list.filter((p) => !existsSync(p)))
  })

  ipcMain.handle(HOME_CHANNELS.unstarPaths, (_event, paths: unknown) => {
    removeStarredFiles(stringPaths(paths))
  })

  ipcMain.handle(HOME_CHANNELS.revealPath, (_event, path: unknown) => {
    if (typeof path === 'string' && existsSync(path)) shell.showItemInFolder(path)
  })

  ipcMain.handle(
    HOME_CHANNELS.renameFile,
    (_event, path: unknown, newName: unknown): RenameResult => {
      if (typeof path !== 'string' || typeof newName !== 'string')
        return { ok: false, error: tm('errBadArgs') }
      const result = renameAuthorizedFile(path, newName)
      return result.ok ? { ok: true, path: result.path } : { ok: false, error: result.error }
    },
  )

  ipcMain.handle(HOME_CHANNELS.duplicateFile, async (_event, path: unknown) => {
    if (typeof path !== 'string' || !existsSync(path)) return
    if (!isUserVisibleFile(path, fileTargetSources())) return
    await duplicateFile(path)
  })

  ipcMain.handle(HOME_CHANNELS.deleteFiles, async (_event, paths: unknown) => {
    const targets = fileTargetSources()
    if (stringPaths(paths).some(changesOpenLatex)) showAppWarning(latexPathBusyMessage())

    const list = stringPaths(paths).filter(
      (p) => !changesOpenLatex(p) && isUserVisibleFile(p, targets) && statMaybeFile(p)?.isFile() !== false,
    )
    const trashed: string[] = []
    const failed: string[] = []
    for (const p of list) {
      try {
        await shell.trashItem(p)
        trashed.push(p)
      } catch {
        failed.push(p)
      }
    }
    removeRecentFiles(trashed)
    removeStarredFiles(trashed)
    if (failed.length) showAppWarning((currentLang() === 'zh' ? '未能移入回收站：' : 'Could not move to the recycle bin: ') + failed.join('\n'))
  })

  ipcMain.handle(HOME_CHANNELS.openTrash, () => {
    if (process.platform === 'darwin') {
      void shell.openPath(join(app.getPath('home'), '.Trash'))
    } else if (process.platform === 'win32') {
      spawn('explorer.exe', ['shell:RecycleBin'], { detached: true }).unref()
    } else {
      void shell.openPath(join(app.getPath('home'), '.local', 'share', 'Trash', 'files'))
    }
  })

  ipcMain.handle(HOME_CHANNELS.getLanguage, (): Lang => currentLang())

  ipcMain.handle(HOME_CHANNELS.setLanguage, (_event, lang: unknown) => {
    if (!isLang(lang) || lang === currentLang()) return
    persistLang(lang)
    installDockMenu()
    installBackToHomeItems()
    applyMenuFor(focusedDetachedKind() ?? tabManager?.list().find((tab) => tab.active)?.kind ?? 'home')
    for (const wc of webContents.getAllWebContents()) wc.send('app:language-changed', lang)
  })

  ipcMain.handle(
    HOME_CHANNELS.onboardingSeen,
    (): boolean =>
      // E2E runs start from a fresh profile; the first-run tour would cover Home in every spec.
      // Specs that test the tour opt back in with NEUPROSE_E2E_ONBOARDING=1.
      (process.env.NEUPROSE_E2E === '1' && process.env.NEUPROSE_E2E_ONBOARDING !== '1') ||
      readAppSettings(APP_SETTINGS_PATH()).onboardingSeen === true,
  )

  ipcMain.handle(HOME_CHANNELS.setOnboardingSeen, (): boolean => {
    try {
      writeAppSetting(APP_SETTINGS_PATH(), 'onboardingSeen', true)
      return true
    } catch {
      return false
    }
  })

  ipcMain.handle(HOME_CHANNELS.getTheme, (): UiTheme => currentTheme())

  ipcMain.handle('app:get-theme', (): UiTheme => currentTheme())

  ipcMain.handle(HOME_CHANNELS.setTheme, (_event, theme: unknown) => {
    if (theme !== 'light' && theme !== 'dark' && theme !== 'system') return
    if (theme === currentTheme()) return
    cachedTheme = theme
    writeAppSetting(APP_SETTINGS_PATH(), 'theme', theme)
    nativeTheme.themeSource = theme
    refreshTitleBarOverlay()
    for (const wc of webContents.getAllWebContents()) wc.send('app:theme-changed', theme)
  })

  ipcMain.handle(HOME_CHANNELS.getDocumentTheme, (): DocTheme => currentDocTheme())

  ipcMain.handle('app:get-document-theme', (): DocTheme => currentDocTheme())

  ipcMain.handle(HOME_CHANNELS.setDocumentTheme, (_event, theme: unknown) => {
    if (theme !== 'light' && theme !== 'dark' && theme !== 'follow') return
    if (theme === currentDocTheme()) return
    cachedDocTheme = theme
    writeAppSetting(APP_SETTINGS_PATH(), 'documentTheme', theme)

    for (const wc of webContents.getAllWebContents()) wc.send('app:document-theme-changed', theme)
  })

  const authorNameSetting = (): AuthorNameSetting => ({
    value: readAuthorNameSetting(APP_SETTINGS_PATH()),
    fallback: systemAuthorName(),
  })
  ipcMain.handle(HOME_CHANNELS.getAuthorName, (): AuthorNameSetting => authorNameSetting())
  ipcMain.handle('app:get-author-name', (): string => {
    const { value, fallback } = authorNameSetting()
    return value || fallback
  })
  ipcMain.handle(HOME_CHANNELS.setAuthorName, (_event, raw: unknown): AuthorNameSetting => {
    const value = sanitizeAuthorName(raw)
    if (value !== readAuthorNameSetting(APP_SETTINGS_PATH())) {
      writeAppSetting(APP_SETTINGS_PATH(), AUTHOR_NAME_KEY, value)
      const effective = value || systemAuthorName()
      for (const wc of webContents.getAllWebContents())
        wc.send('app:author-name-changed', effective)
    }
    return authorNameSetting()
  })

  ipcMain.handle(HOME_CHANNELS.getLegacyImportPrompt, (): boolean =>
    readLegacyImportPrompt(APP_SETTINGS_PATH()),
  )
  ipcMain.handle(HOME_CHANNELS.setLegacyImportPrompt, (_event, prompt: unknown): boolean => {
    writeLegacyImportPrompt(APP_SETTINGS_PATH(), prompt !== false)
    return readLegacyImportPrompt(APP_SETTINGS_PATH())
  })

  ipcMain.handle(HOME_CHANNELS.getAutoSaveDefault, (): AutoSaveDefault => currentAutoSaveDefault())
  ipcMain.handle('app:get-auto-save-default', (): AutoSaveDefault => currentAutoSaveDefault())

  ipcMain.handle(HOME_CHANNELS.setAutoSaveDefault, (_event, on: unknown) => {
    if (typeof on !== 'boolean') return
    if (on === currentAutoSaveDefault().on) return
    const next: AutoSaveDefault = { on, updatedAt: Date.now() }
    cachedAutoSaveDefault = next
    writeAppSettings(APP_SETTINGS_PATH(), {
      autoSaveDefault: next.on,
      autoSaveDefaultUpdatedAt: next.updatedAt,
    })
    for (const wc of webContents.getAllWebContents()) wc.send('app:auto-save-default-changed', next)
  })

  ipcMain.handle(HOME_CHANNELS.getCsvImportLimit, (): number => currentCsvImportLimitMb())
  ipcMain.handle('app:get-csv-import-limit', (): number => currentCsvImportLimitMb())
  ipcMain.handle(HOME_CHANNELS.setCsvImportLimit, (_event, mb: unknown) => {
    if (typeof mb !== 'number' || !Number.isInteger(mb)) return
    if (!CSV_IMPORT_LIMIT_CHOICES_MB.includes(mb as (typeof CSV_IMPORT_LIMIT_CHOICES_MB)[number])) {
      return
    }
    if (mb === currentCsvImportLimitMb()) return
    writeAppSettings(APP_SETTINGS_PATH(), { csvImportLimitMb: mb })
    setDelimitedImportLimit(mb * 1024 * 1024)
  })

  ipcMain.handle(HOME_CHANNELS.getSubagentLimit, (): number => currentSubagentLimit())
  ipcMain.handle(HOME_CHANNELS.setSubagentLimit, (_event, count: unknown) => {
    if (!SUBAGENT_LIMIT_CHOICES.includes(count as (typeof SUBAGENT_LIMIT_CHOICES)[number])) return
    writeAppSettings(APP_SETTINGS_PATH(), { subagentLimit: count })
  })
  ipcMain.handle(HOME_CHANNELS.getCommandMode, (): CommandMode => currentCommandMode())
  ipcMain.handle(HOME_CHANNELS.setCommandMode, (_event, mode: unknown) => {
    if (writeCommandModeSetting(APP_SETTINGS_PATH(), mode)) {
      documentAgentRuntime?.service.refreshAll()
    }
  })
  ipcMain.handle(HOME_CHANNELS.getTabSleepEnabled, () => tabSleepEnabled())
  ipcMain.handle(HOME_CHANNELS.setTabSleepEnabled, (_event, on: unknown) => {
    if (typeof on !== 'boolean') return
    cachedTabSleepEnabled = on
    writeAppSettings(APP_SETTINGS_PATH(), { tabSleepEnabled: on })
  })

  ipcMain.handle(HOME_CHANNELS.getRestoreLastSession, () =>
    restoreLastSessionEnabled(readAppSettings(APP_SETTINGS_PATH())),
  )
  ipcMain.handle(HOME_CHANNELS.setRestoreLastSession, (_event, on: unknown) => {
    if (typeof on !== 'boolean') return

    writeAppSettings(APP_SETTINGS_PATH(), {
      [RESTORE_LAST_SESSION_KEY]: on,
      ...(on ? {} : { [LAST_SESSION_DOCUMENTS_KEY]: undefined }),
    })
    sessionCheckpoint.reset()
    if (on) publishAllOpenDocuments()
  })

  ipcMain.handle(HOME_CHANNELS.getAiPanelPrefs, (): AiPanelPrefs => currentAiPanelPrefs())
  ipcMain.handle('app:get-ai-panel-prefs', (): AiPanelPrefs => currentAiPanelPrefs())

  const setAiPanelPrefs = (patch: unknown): AiPanelPrefs => {
    const prev = currentAiPanelPrefs()
    const raw =
      patch !== null && typeof patch === 'object' ? (patch as Record<string, unknown>) : {}

    const next = normalizeAiPanelPrefs({
      side: raw.side === 'left' || raw.side === 'right' ? raw.side : prev.side,
      fontSize: 'fontSize' in raw ? raw.fontSize : prev.fontSize,
      customFontSize: 'customFontSize' in raw ? raw.customFontSize : prev.customFontSize,
      spellcheck: 'spellcheck' in raw ? raw.spellcheck : prev.spellcheck,
      openInNewDocs: 'openInNewDocs' in raw ? raw.openInNewDocs : prev.openInNewDocs,
      showAiSidebar: 'showAiSidebar' in raw ? raw.showAiSidebar : prev.showAiSidebar,
    })
    if (sameAiPanelPrefs(next, prev)) return prev
    cachedAiPanelPrefs = next
    writeAppSettings(APP_SETTINGS_PATH(), {
      aiPanelSide: next.side,
      aiPanelFontSize: next.fontSize,
      aiPanelCustomFontSize: next.customFontSize,
      aiPanelSpellcheck: next.spellcheck,
      aiPanelOpenInNewDocs: next.openInNewDocs,
      aiPanelShowSidebar: next.showAiSidebar,
    })
    for (const wc of webContents.getAllWebContents()) wc.send('app:ai-panel-prefs-changed', next)
    return next
  }
  ipcMain.handle(HOME_CHANNELS.setAiPanelPrefs, (_event, patch) => setAiPanelPrefs(patch))
  ipcMain.handle('app:set-ai-panel-prefs', (_event, patch) => setAiPanelPrefs(patch))

  const folderErrors = (): FolderErrors => ({
    badArgs: tm('errBadArgs'),
    badName: tm('errBadName'),
    missing: tm('errMissing'),
    exists: tm('errExists'),
    failed: tm('errRenameFailed'),
  })
  const insideRoot = (path: unknown): path is string =>
    typeof path === 'string' && insideAnyRoot(path)
  const isRoot = (path: string) => isAnyRoot(path)

  ipcMain.handle(HOME_CHANNELS.formatCopy, async (event, input) => {
    if (event.sender !== shellWindow?.webContents) throw new Error('Choose a manuscript in the Home folder view.')
    const abort = new AbortController()
    const stop = () => abort.abort()
    event.sender.once('destroyed', stop)
    try { return await homeFormatCopy(input, isRoot, path => !!(tabManager?.findTabByPath(path) ?? findDetachedTabByPath(path)), abort.signal) }
    finally { event.sender.removeListener('destroyed', stop) }
  })

  ipcMain.handle(HOME_CHANNELS.prepareDelivery, async (event, input) => {
    if (event.sender !== shellWindow?.webContents) throw new Error('Select deliverables in the Home folder view.')
    const abort = new AbortController()
    const stop = () => abort.abort()
    event.sender.once('destroyed', stop)
    try { return await homeDelivery(input, isRoot, abort.signal) }
    finally { event.sender.removeListener('destroyed', stop) }
  })

  installHomeContinuity({
    window: () => shellWindow,
    runtime: () => documentAgentRuntime,
    openFolder: addFolderRoot,
  })
  const organizeMarkdown = createHomeMarkdownOrganizer(isRoot)
  ipcMain.handle(HOME_CHANNELS.organizeMarkdown, (event, command) => {
    if (event.sender !== shellWindow?.webContents) throw new Error('Select the Markdown files in the Home folder view.')
    return organizeMarkdown(command, () => event.sender.isDestroyed())
  })

  ipcMain.handle(HOME_CHANNELS.folderRoots, (): FolderRoot[] => {

    const roots = [describeRoot(defaultSaveDir()), ...extraFolderRoots().map(describeExtraRoot)]
    ensureFolderWatchers()
    return roots
  })

  ipcMain.handle(HOME_CHANNELS.addFolderRoot, async (): Promise<FolderRoot | null> => {
    const result = await showOpenDialogWithMemory(dialog, shellWindow, {
      title: tm('dlgAddFolderRoot'),
      properties: ['openDirectory'],
    })
    const picked = result.filePaths[0]
    if (result.canceled || !picked) return null
    if (!describeExtraRoot(picked).readable) {
      showErrorDialog(shellWindow, tm('errFolderRootUnusable'), picked)
      return null
    }
    return addFolderRoot(picked)
  })

  ipcMain.handle(HOME_CHANNELS.dropFolderRoots, async (event, paths: unknown, destination: unknown): Promise<FolderRoot[]> => {
    const window = shellWindow
    if (!window || event.sender !== window.webContents) return []
    const added: FolderRoot[] = []
    const files: string[] = []
    for (const path of stringPaths(paths)) {
      if (!describeExtraRoot(path).readable) {
        files.push(path)
        continue
      }
      const root = addFolderRoot(path)
      if (root) added.push(root)
    }
    if (files.length > 0 && insideRoot(destination)) {
      await copyDroppedWorkspaceFiles(window, files, destination)
    } else if (files.length > 0 && destination === undefined) {
      handleDroppedFiles(files, droppedFilesDeps())
    }
    return added
  })

  ipcMain.handle(HOME_CHANNELS.removeFolderRoot, (_event, path: unknown) => {
    if (typeof path !== 'string') return
    const extras = withoutExtraRoot(extraFolderRoots(), path)
    writeAppSetting(APP_SETTINGS_PATH(), FOLDER_ROOTS_KEY, extras)
    ensureFolderWatchers()
    fileIndexer?.refresh()
  })

  ipcMain.handle(HOME_CHANNELS.listFolder, (_event, dir: unknown): FolderListing => {
    if (!insideRoot(dir)) return { dir: String(dir), folders: [], files: [] }
    return listFolder(dir, new Set(readStarredFiles()))
  })

  ipcMain.handle(
    HOME_CHANNELS.createFolder,
    (_event, parent: unknown, name: unknown): RenameResult => {
      if (!insideRoot(parent) || typeof name !== 'string')
        return { ok: false, error: tm('errBadArgs') }
      return createFolder(parent, name, folderErrors())
    },
  )

  ipcMain.handle(
    HOME_CHANNELS.renameFolder,
    (_event, dir: unknown, newName: unknown): RenameResult => {
      if (!insideRoot(dir) || isRoot(dir) || typeof newName !== 'string')
        return { ok: false, error: tm('errBadArgs') }
      if (changesOpenLatex(dir)) return { ok: false, error: latexPathBusyMessage() }
      const filesBefore = trackedFilesUnder(dir)
      const result = renameFolder(dir, newName, folderErrors())
      if (result.ok && result.path && result.path !== dir) {
        afterFolderMoved(dir, result.path, filesBefore)
      }
      return result
    },
  )

  ipcMain.handle(
    HOME_CHANNELS.movePaths,
    async (_event, paths: unknown, targetDir: unknown, policy: unknown): Promise<MoveResult> => {
      const list = stringPaths(paths)
      if (!insideRoot(targetDir)) {
        const error = tm('errBadArgs')
        return { moved: [], conflicts: [], failed: list.map((path) => ({ path, error })) }
      }
      const conflictPolicy: MoveConflictPolicy =
        policy === 'replace' || policy === 'keepBoth' || policy === 'skip' ? policy : 'ask'
      const isDir = (p: string) => {
        try {
          return statSync(p).isDirectory()
        } catch {
          return false
        }
      }

      const moveSources = { ...fileTargetSources(), isDirectory: isDir, isAnyRoot }
      const blocked = list.filter(changesOpenLatex)
      const sources = list.filter((p) => !changesOpenLatex(p) && isMoveSource(p, moveSources))
      const dirFiles = new Map(sources.filter(isDir).map((p) => [p, trackedFilesUnder(p)]))

      const displaced: string[] = []
      const result = movePathsInto(sources, targetDir, conflictPolicy, folderErrors(), {
        replaceExisting: (path) => {
          if (changesOpenLatex(path)) throw new Error(latexPathBusyMessage())
          if (changesProtectedLatexPath(path, [...(tabManager?.openFilePaths() ?? []), ...detachedFilePaths()].map(path => ({ path, directory: false })))) {
            throw new Error(currentLang() === 'zh' ? '请先关闭目标文档，再替换。' : 'Close the destination document before replacing it.')
          }
          const parked = join(dirname(path), `.neuprose-replaced-${randomUUID()}-${basename(path)}`)
          const files = isDir(path) ? trackedFilesUnder(path) : [path]
          renameSync(path, parked)
          return {
            commit: () => {
              displaced.push(parked)
              removeRecentFiles(files)
              removeStarredFiles(files)
              for (const file of files) projectFileRenamed(file, rebasePath(file, path, parked))
            },
            rollback: () => {
              if (existsSync(path)) throw new Error('Destination is occupied; original retained at ' + parked)
              try { renameSync(parked, path) } catch (error) {
                throw new Error('Could not restore original from ' + parked, { cause: error })
              }
            },
          }
        },
      })
      result.failed.push(...blocked.map((path) => ({ path, error: latexPathBusyMessage() })))
      for (const parked of displaced) {
        try {
          await shell.trashItem(parked)
        } catch {
          const message = currentLang() === 'zh' ? '旧文件未能移入回收站，已保留备份：' : 'Could not move the old file to the recycle bin. Backup retained: '
          result.failed.push({ path: parked, error: message + parked })
          showAppWarning(message + parked)
        }
      }
      for (const { from, to } of result.moved) {
        const files = dirFiles.get(from)
        if (files) afterFolderMoved(from, to, files)
        else afterFileMoved(from, to)
      }
      return result
    },
  )

  ipcMain.handle(HOME_CHANNELS.deleteFolder, async (_event, dir: unknown) => {
    if (!insideRoot(dir) || isRoot(dir)) return
    if (changesOpenLatex(dir)) { showAppWarning(latexPathBusyMessage()); return }
    const files = trackedFilesUnder(dir)
    try {
      await shell.trashItem(dir)
    } catch {
      return
    }
    removeRecentFiles(files)
    removeStarredFiles(files)
  })

  ipcMain.handle(HOME_CHANNELS.getDefaultSaveDir, (): string => defaultSaveDir())

  const defaultApp = createDefaultAppService({
    platform: process.platform,
    packaged: app.isPackaged,
    exePath: app.getPath('exe'),
    run: execFileRunner,
    openExternal: (url) => shell.openExternal(url),
  })
  ipcMain.handle(HOME_CHANNELS.getDefaultAppStatus, () => defaultApp.status())
  ipcMain.handle(HOME_CHANNELS.setDefaultApp, () => defaultApp.set())

  ipcMain.handle(HOME_CHANNELS.pickDefaultSaveDir, async (): Promise<string | null> => {
    const result = await showOpenDialogWithMemory(dialog, shellWindow, {
      title: tm('dlgPickSaveDir'),
      defaultPath: defaultSaveDir(),
      properties: ['openDirectory', 'createDirectory'],
    })
    const picked = result.filePaths[0]
    if (result.canceled || !picked) return null
    if (!isUsableSaveDir(picked)) {
      showErrorDialog(shellWindow, tm('errSaveDirUnusable'), picked)
      return null
    }
    writeAppSetting(APP_SETTINGS_PATH(), DEFAULT_SAVE_DIR_KEY, picked)
    ensureFolderWatchers()
    return picked
  })
}

function stringPaths(value: unknown): string[] {
  return Array.isArray(value) ? value.filter((p): p is string => typeof p === 'string') : []
}

function loadMenuIcon(path1x: string, path2x: string): NativeImage {
  const icon = nativeImage.createFromPath(path1x)
  icon.addRepresentation({ scaleFactor: 2, buffer: readFileSync(path2x) })
  return icon
}

interface MenuIconSet {
  docx: NativeImage
  xlsx: NativeImage
  pptx: NativeImage
  pdf: NativeImage
  md: NativeImage
  home: NativeImage
}
let menuIconCache: MenuIconSet | null = null
function menuIcons(): MenuIconSet {
  menuIconCache ??= {
    docx: loadMenuIcon(menuDocxIcon1x, menuDocxIcon2x),
    xlsx: loadMenuIcon(menuXlsxIcon1x, menuXlsxIcon2x),
    pptx: loadMenuIcon(menuPptxIcon1x, menuPptxIcon2x),
    pdf: loadMenuIcon(menuPdfIcon1x, menuPdfIcon2x),
    md: loadMenuIcon(menuMdIcon1x, menuMdIcon2x),
    home: loadMenuIcon(menuHomeIcon1x, menuHomeIcon2x),
  }
  return menuIconCache
}

const TAB_MENU_ICON: Record<TabKind, keyof MenuIconSet> = {
  home: 'home',
  docs: 'docx',
  sheets: 'xlsx',
  slides: 'pptx',
  pdf: 'pdf',
  markdown: 'md',
  latex: 'md',
}

function broadcastChromePressed(exclude?: WebContents): void {
  for (const wc of webContents.getAllWebContents()) {
    if (wc !== exclude) wc.send('app:chrome-pressed')
  }
}

function ensureTabManager(): TabManager {
  if (!tabManager) createShellWindow()
  if (!tabManager) throw new Error('the shell window could not be created')
  return tabManager
}

function detachTabToWindow(id: string): void {
  if (!tabManager) return
  const record = tabManager.detachTab(id)
  if (!record) return
  const win = createDetachedEditorWindow({ ...record, applyMenuFor })
  win.focus()
}

function tearOffTabToWindow(id: string, x: number, y: number): boolean {
  if (!tabManager || isTearingOff() || !tabManager.canDetachTab(id)) return false
  const record = tabManager.detachTab(id)
  if (!record) return false
  createDetachedEditorWindow({ ...record, applyMenuFor, tearOffAt: { x, y } })
  return true
}

let lastDockIndex: number | undefined

function activeEditorTarget(
  kind: TabKind,
  fromTabs: () => { id: string; webContents: WebContents; filePath?: string } | undefined,
): { id: string; webContents: WebContents; filePath?: string } | undefined {
  const detachedTab = focusedDetachedTab()
  if (detachedTab?.kind === kind) return detachedTab
  return fromTabs()
}
function activePdfTarget() {
  return activeEditorTarget('pdf', () => tabManager?.activePdfTab())
}

function closeFocusedEditor(): void {
  const focused = BrowserWindow.getFocusedWindow()
  if (focused && focused !== shellWindow && isDetachedEditorWindow(focused)) focused.close()
  else tabManager?.closeActiveTab()
}

function pdfHostWindow(tab: { webContents: WebContents } | undefined): BrowserWindow | null {
  if (!tab) return null
  return detachedWindowForWebContents(tab.webContents.id) ?? shellWindow
}
function activeMarkdownTarget() {
  return activeEditorTarget('markdown', () => tabManager?.activeMarkdownTab())
}

const recentlyClosed = createRecentlyClosedTracker()

function duplicateFile(path: string): Promise<string | undefined> {
  return duplicateDocumentFile(path, {
    copySuffix: tm('copySuffix'),
    recordRecentFile,
    onError: (error) => showErrorDialog(shellWindow, tm('errDuplicateFailed'), error),
  })
}

function tabMenuActions(): TabMenuActions {
  const documentAction = (id: string, action: TabDocumentAction) => {
    if (!tabManager) return
    runTabDocumentAction(
      {
        tabs: tabManager,
        savePdf: (contents) => {
          void flushPdfSave(contents)
        },
        savePdfAs: (target) => {
          void savePdfAs(target)
        },
        printPdf: sendPdfPrintRequest,
        saveMarkdown: (contents, mode) => {
          void requestMarkdownSave(contents, mode)
        },
        printMarkdown: sendMarkdownPrintRequest,
        saveLatex: requestLatexSave,
      },
      id,
      action,
    )
  }
  return {
    save: (id) => documentAction(id, 'save'),
    saveAs: (id) => documentAction(id, 'saveAs'),
    print: (id) => documentAction(id, 'print'),
    openInNewWindow: (id) => detachTabToWindow(id),
    pin: (id, pinned) => tabManager?.setPinned(id, pinned),

    splitBeside: (id) => {
      if (!tabManager || !shellWindow) return
      const record = tabManager.detachTab(id)
      if (!record) return
      const win = createDetachedEditorWindow({ ...record, applyMenuFor })
      const area = screen.getDisplayMatching(shellWindow.getBounds()).workArea
      const half = Math.floor(area.width / 2)
      if (shellWindow.isMaximized()) shellWindow.unmaximize()
      const tile = () => {
        if (!shellWindow || shellWindow.isDestroyed()) return
        shellWindow.setBounds({ x: area.x, y: area.y, width: half, height: area.height })
      }

      if (shellWindow.isFullScreen()) {
        shellWindow.once('leave-full-screen', tile)
        shellWindow.setFullScreen(false)
      } else {
        tile()
      }
      win.setBounds({ x: area.x + half, y: area.y, width: area.width - half, height: area.height })
      win.focus()
    },
    rename: (id) => {
      if (shellWindow && !shellWindow.isDestroyed())
        shellWindow.webContents.send(TABS_CHANNELS.startRename, id)
    },
    duplicate: (path) => {
      void duplicateFile(path).then((target) => {
        if (target) openDocumentPath(target)
      })
    },
    copyText: (text) => clipboard.writeText(text),
    reveal: (path) => shell.showItemInFolder(path),
    openDefault: (path) => {

      if (!isProgramFile(path)) void shell.openPath(path)
    },
    move: (id, toIndex) => tabManager?.reorderTab(id, toIndex),
    closeTabs: (ids) => void (tabManager && closeTabsInOrder(tabManager, ids)),
    reopenClosed: () => recentlyClosed.reopenNext(openDocumentPath, existsSync),
  }
}

function registerTabsIpc(): void {
  ipcMain.on(TABS_CHANNELS.chromePressed, (event) => broadcastChromePressed(event.sender))
  ipcMain.handle(TABS_CHANNELS.list, () => tabManager?.list() ?? [])
  ipcMain.handle(TABS_CHANNELS.activate, (_event, id: unknown) => {
    if (typeof id !== 'string' || !id) return
    tabManager?.activateTab(id)
  })
  ipcMain.handle(TABS_CHANNELS.close, (_event, id: unknown) => {
    if (typeof id !== 'string' || !id) return
    return tabManager?.closeTab(id)
  })
  ipcMain.handle(TABS_CHANNELS.reloadFailed, (_event, id: unknown) => {
    if (typeof id !== 'string' || !id) return
    const owner = shellWindow
    if (!owner || owner.isDestroyed()) return false
    return tabManager?.requestFailedReload(id, async title => {
      const zh = currentLang() === 'zh'
      const result = await dialog.showMessageBox(owner, {
        type: 'warning', buttons: zh ? ['取消', '重新载入'] : ['Cancel', 'Reload'],
        defaultId: 0, cancelId: 0, message: zh ? '重新载入此标签页？' : 'Reload this tab?',
        detail: zh ? title + '：编辑器未正常响应，尚未保存的修改可能丢失。' : title + ': the editor is unavailable. Unsaved changes may be lost.',
      })
      return result.response === 1
    })
  })
  ipcMain.handle(TABS_CHANNELS.reorder, (_event, id: string, toIndex: number) => {
    if (typeof id === 'string' && Number.isInteger(toIndex)) tabManager?.reorderTab(id, toIndex)
  })

  ipcMain.handle(TABS_CHANNELS.showAppMenu, (_event, x: unknown, y: unknown) => {
    if (!shellWindow) return
    Menu.getApplicationMenu()?.popup({
      window: shellWindow,
      ...(typeof x === 'number' && typeof y === 'number'
        ? { x: Math.round(x), y: Math.round(y) }
        : {}),
    })
  })
  ipcMain.handle(TABS_CHANNELS.showMenu, (_event, x: unknown, y: unknown) => {
    if (!tabManager || !shellWindow) return
    const menu = Menu.buildFromTemplate(
      tabManager.list().map((tab) => ({
        label: tab.title,
        type: 'checkbox' as const,
        checked: tab.active,
        icon: menuIcons()[TAB_MENU_ICON[tab.kind]],
        click: () => tabManager?.activateTab(tab.id),
      })),
    )
    menu.popup({
      window: shellWindow,
      ...(typeof x === 'number' && typeof y === 'number'
        ? { x: Math.round(x), y: Math.round(y) }
        : {}),
    })
  })
  ipcMain.handle(TABS_CHANNELS.detach, (_event, id: unknown) => {
    if (typeof id !== 'string' || !tabManager?.canDetachTab(id)) return
    detachTabToWindow(id)
  })

  ipcMain.handle(TABS_CHANNELS.tearOff, (_event, id: unknown, x: unknown, y: unknown) => {
    if (typeof id !== 'string' || typeof x !== 'number' || typeof y !== 'number') return false
    if (!Number.isFinite(x) || !Number.isFinite(y)) return false
    return tearOffTabToWindow(id, x, y)
  })
  ipcMain.on(TABS_CHANNELS.dragTornWindow, (_event, x: unknown, y: unknown) => {
    if (typeof x === 'number' && typeof y === 'number' && Number.isFinite(x) && Number.isFinite(y))
      dragTornWindow(x, y)
  })
  ipcMain.handle(TABS_CHANNELS.dockTornWindow, (_event, index: unknown) => {
    const tab = takeTornTab()
    if (!tab) return
    ensureTabManager().attachTab(tab, typeof index === 'number' ? index : undefined)
  })
  ipcMain.handle(TABS_CHANNELS.endTornDrag, () => endTornDrag())
  ipcMain.on(TABS_CHANNELS.dockIndex, (_event, index: unknown) => {
    lastDockIndex = typeof index === 'number' && Number.isInteger(index) ? index : undefined
  })

  ipcMain.handle(TABS_CHANNELS.showTabMenu, (_event, id: unknown, x: unknown, y: unknown) => {
    if (!tabManager || !shellWindow || typeof id !== 'string') return
    const tab = tabManager.list().find((t) => t.id === id)
    if (!tab || tab.kind === 'home') return
    const template = tabMenuTemplate({
      tab,
      tabs: tabManager.list(),
      canDetach: tabManager.canDetachTab(id),
      fileExists: !!tab.filePath && existsSync(tab.filePath),
      canReopen: recentlyClosed.getEntries().length > 0,
      tm,
      actions: tabMenuActions(),
    })
    Menu.buildFromTemplate(template).popup({
      window: shellWindow,
      ...(typeof x === 'number' && typeof y === 'number'
        ? { x: Math.round(x), y: Math.round(y) }
        : {}),
    })
  })

  ipcMain.handle(TABS_CHANNELS.showNewMenu, (_event, x: unknown, y: unknown) => {
    if (!tabManager || !shellWindow) return
    const menu = Menu.buildFromTemplate([

      { label: tm('menuSectionNew'), type: 'header', enabled: false },
      {
        label: tm('menuNewDoc'),
        icon: menuIcons().docx,
        click: () => newDocTab(),
      },
      {
        label: tm('menuNewSheet'),
        icon: menuIcons().xlsx,
        click: () => void newSheetTab(),
      },
      {
        label: tm('menuNewSlide'),
        icon: menuIcons().pptx,
        click: () => newSlideTab(),
      },
      {
        label: tm('menuNewMarkdown'),
        icon: menuIcons().md,
        click: () => newMarkdownTab(),
      },
      {
        label: 'LaTeX',
        icon: menuIcons().md,
        click: () => newLatexTab(),
      },
      {
        label: tm('menuNewPdf'),
        icon: menuIcons().pdf,
        click: () => void newPdfTab(),
      },
      { type: 'separator' },
      { label: tm('menuOpen'), click: () => void openFileViaDialog() },
    ])
    menu.popup({
      window: shellWindow,
      ...(typeof x === 'number' && typeof y === 'number'
        ? { x: Math.round(x), y: Math.round(y) }
        : {}),
    })
  })
}

async function openFileViaDialog(): Promise<void> {
  const win = shellWindow ?? BrowserWindow.getFocusedWindow()
  if (!win) return
  const result = await showOpenDialogWithMemory(dialog, win, {
    filters: [{ name: tm('filterSupported'), extensions: OPEN_DIALOG_EXTENSIONS }],
    properties: ['openFile', 'multiSelections'],
  })
  if (!result.canceled) for (const path of result.filePaths) openDocumentPath(path)
}

function buildHomeMenu(): void {
  const labels = appMenuLabels(currentLang())

  const appMenu = appMenuTemplate(process.platform, labels, {
    appLabel: app.name,
    extra: [settingsMenuItem(labels)],
  })
  const template: MenuItemConstructorOptions[] = [
    ...(appMenu ? [appMenu] : []),
    {
      label: tm('menuFile'),
      submenu: [
        { label: tm('menuSectionNew'), type: 'header', enabled: false },
        {
          label: tm('menuNewDoc'),
          accelerator: 'CmdOrCtrl+N',
          click: () => newDocTab(),
        },
        {
          label: tm('menuNewSheet'),
          click: () => void newSheetTab(),
        },
        { label: tm('menuNewSlide'), click: () => newSlideTab() },
        { label: tm('menuNewMarkdown'), click: () => newMarkdownTab() },
        { label: 'LaTeX', click: () => newLatexTab() },
        { label: tm('menuNewPdf'), click: () => void newPdfTab() },
        { type: 'separator' },
        {
          label: tm('menuOpen'),
          accelerator: 'CmdOrCtrl+O',
          click: () => void openFileViaDialog(),
        },
        { type: 'separator' },
        { role: 'close', label: tm('menuClose') },
        { type: 'separator' },
        settingsMenuItem(labels),
      ],
    },
    viewMenuTemplate(),
    editMenuTemplate(process.platform, appMenuLabels(currentLang())),
    windowMenuTemplate(process.platform, appMenuLabels(currentLang())),
    {
      role: 'help',
      label: tm('menuHelp'),
      submenu: [
        { label: tm('thirdPartyNotices'), click: () => void openThirdPartyNotices() },
        { type: 'separator' },
        aboutMenuItem(appMenuLabels(currentLang())),
      ],
    },
  ]
  Menu.setApplicationMenu(Menu.buildFromTemplate(template))
}

function buildPdfMenu(): void {
  const labels = appMenuLabels(currentLang())

  const appMenu = appMenuTemplate(process.platform, labels, {
    appLabel: app.name,
    extra: [settingsMenuItem(labels)],
  })
  const template: MenuItemConstructorOptions[] = [
    ...(appMenu ? [appMenu] : []),
    {
      label: tm('menuFile'),
      submenu: [
        {
          label: tm('menuOpen'),
          accelerator: 'CmdOrCtrl+O',
          click: () => void openFileViaDialog(),
        },
        { type: 'separator' },
        {
          label: tm('backToHome'),
          accelerator: 'Shift+CmdOrCtrl+H',
          click: () => tabManager?.openHomeTab(),
        },
        { type: 'separator' },
        {
          label: tm('menuSave'),
          accelerator: 'CmdOrCtrl+S',
          click: () => {
            const tab = activePdfTarget()
            if (tab) void flushPdfSave(tab.webContents)
          },
        },
        {
          label: tm('menuSaveAs'),
          accelerator: 'CmdOrCtrl+Shift+S',
          click: () => void savePdfAs(),
        },
        { type: 'separator' },

        {
          label: tm('menuExportDocx'),
          click: () => void exportPdfAsDocxLocal(),
        },

        {
          label: tm('menuExportPptx'),
          click: () => void exportPdfAsPptxLocal(),
        },

        {
          label: tm('menuExportXlsx'),
          click: () => void exportPdfAsXlsxLocal(),
        },
        { type: 'separator' },
        {
          label: tm('menuPrint'),
          accelerator: 'CmdOrCtrl+P',
          click: () => {
            const tab = activePdfTarget()
            if (tab) sendPdfPrintRequest(tab.webContents)
          },
        },
        { type: 'separator' },
        {
          label: tm('menuClose'),
          accelerator: 'CmdOrCtrl+W',
          click: () => closeFocusedEditor(),
        },
        { type: 'separator' },
        settingsMenuItem(labels),
      ],
    },
    editMenuTemplate(process.platform, appMenuLabels(currentLang())),
    windowMenuTemplate(process.platform, appMenuLabels(currentLang())),
    {
      role: 'help',
      label: tm('menuHelp'),
      submenu: [
        { label: tm('thirdPartyNotices'), click: () => void openThirdPartyNotices() },
        { type: 'separator' },
        aboutMenuItem(appMenuLabels(currentLang())),
      ],
    },
  ]
  Menu.setApplicationMenu(Menu.buildFromTemplate(template))
}

function buildMarkdownMenu(): void {
  const labels = appMenuLabels(currentLang())

  const appMenu = appMenuTemplate(process.platform, labels, {
    appLabel: app.name,
    extra: [settingsMenuItem(labels)],
  })
  const template: MenuItemConstructorOptions[] = [
    ...(appMenu ? [appMenu] : []),
    {
      label: tm('menuFile'),
      submenu: [
        {
          label: tm('menuOpen'),
          accelerator: 'CmdOrCtrl+O',
          click: () => void openFileViaDialog(),
        },
        { type: 'separator' },
        {
          label: tm('backToHome'),
          accelerator: 'Shift+CmdOrCtrl+H',
          click: () => tabManager?.openHomeTab(),
        },
        { type: 'separator' },
        {
          label: tm('menuSave'),
          accelerator: 'CmdOrCtrl+S',
          click: () => {
            const tab = activeMarkdownTarget()
            if (tab) void requestMarkdownSave(tab.webContents, 'save')
          },
        },
        {
          label: tm('menuSaveAs'),
          accelerator: 'CmdOrCtrl+Shift+S',
          click: () => {
            const tab = activeMarkdownTarget()
            if (tab) void requestMarkdownSave(tab.webContents, 'saveAs')
          },
        },
        { type: 'separator' },
        {
          label: tm('menuExportDocx'),
          click: () => {
            const tab = activeMarkdownTarget()
            if (tab) sendMarkdownExportRequest(tab.webContents, 'docx')
          },
        },
        {
          label: tm('menuExportPdf'),
          click: () => {
            const tab = activeMarkdownTarget()
            if (tab) sendMarkdownExportRequest(tab.webContents, 'pdf')
          },
        },
        {
          label: tm('menuExportImages'),
          click: () => {
            const tab = activeMarkdownTarget()
            if (tab) sendMarkdownExportRequest(tab.webContents, 'png')
          },
        },
        {
          label: tm('menuOpenInDocs'),
          click: () => {
            const tab = activeMarkdownTarget()
            if (tab) sendMarkdownExportRequest(tab.webContents, 'docs')
          },
        },
        { type: 'separator' },
        {
          label: tm('menuPrint'),
          accelerator: 'CmdOrCtrl+P',
          click: () => {
            const tab = activeMarkdownTarget()
            if (tab) sendMarkdownPrintRequest(tab.webContents)
          },
        },
        { type: 'separator' },
        {
          label: tm('menuClose'),
          accelerator: 'CmdOrCtrl+W',
          click: () => closeFocusedEditor(),
        },
        { type: 'separator' },
        settingsMenuItem(labels),
      ],
    },
    editMenuTemplate(process.platform, appMenuLabels(currentLang())),
    windowMenuTemplate(process.platform, appMenuLabels(currentLang())),
    {
      role: 'help',
      label: tm('menuHelp'),
      submenu: [
        { label: tm('thirdPartyNotices'), click: () => void openThirdPartyNotices() },
        { type: 'separator' },
        aboutMenuItem(appMenuLabels(currentLang())),
      ],
    },
  ]
  Menu.setApplicationMenu(Menu.buildFromTemplate(template))
}

let savingPdfAs = false

function prepareExportTarget(path: string): ShellPublication {
  const zh = currentLang() === 'zh'
  return planExportTarget(path, isDocumentPathOpen, {
    open: zh ? '目标文档已打开，请先关闭它或另选文件名。' : 'The output is open. Close it or choose another name.',
    changed: zh ? '目标文件在导出期间已更改，请另选文件名或重新确认覆盖。' : 'The output changed during export. Pick another name or confirm replacement again.',
  })
}

async function savePdfAs(tab = activePdfTarget()): Promise<void> {
  const host = pdfHostWindow(tab)
  if (!tab?.filePath || !host || savingPdfAs) return
  savingPdfAs = true

  setPdfSaveAsInFlight(tab.webContents, true)
  try {
    const picked = await showSaveDialogWithMemory(dialog, host, {
      defaultPath: tab.filePath,
      filters: [{ name: tm('filterPdf'), extensions: ['pdf'] }],
    })
    const target = pdfSaveAsTarget(picked, tab.filePath)
    if (!target) return
    const destination = prepareExportTarget(target)
    if (pdfIsDirty(tab.webContents.id)) {

      if (!(await requestPdfSaveAs(tab.webContents, target, destination.beforeCommit, { exclusive: destination.exclusive }))) return
    } else {

      await publishExportCopy(tab.filePath, target, destination)
    }
    openDocumentPath(target)
  } catch (err) {
    console.error('[shell] pdf save as failed:', err)
    showErrorDialog(host, tm('errPdfSaveAsFailed'), err)
  } finally {
    savingPdfAs = false
    setPdfSaveAsInFlight(tab.webContents, false)
  }
}

let exportingPdfDocx = false

async function exportPdfAsDocxLocal(format: 'docx' | 'md' | 'html' = 'docx'): Promise<void> {
  const tab = activePdfTarget()
  const host = pdfHostWindow(tab)
  if (!tab?.filePath || !host) return
  if (exportingPdfDocx) {
    void dialog.showMessageBox(host, {
      type: 'info',
      message: tm('pdfDocxBusyMsg'),
    })
    return
  }
  exportingPdfDocx = true
  try {
    if (!(await flushPdfSave(tab.webContents, true))) return
    const picked = await showSaveDialogWithMemory(dialog, host, {
      defaultPath: tab.filePath.replace(/\.pdf$/i, `.${format}`),
      filters: [
        format === 'docx'
          ? { name: tm('filterWord'), extensions: ['docx'] }
          : format === 'md'
            ? { name: 'Markdown', extensions: ['md'] }
            : { name: tm('filterHtml'), extensions: ['html'] },
      ],
    })
    if (picked.canceled || !picked.filePath) return

    const destination = prepareExportTarget(picked.filePath)
    host.setProgressBar(2)

    const pdfPath = tab.filePath
    const result = await convertPdfFileToDocxLocalWithPrompt(
      pdfPath,
      (retry) =>
        promptPdfPassword(host, {
          fileName: basename(pdfPath),
          retry,
          busy: false,
          lang: currentLang(),
          strings: {
            title: tm('pdfPwdTitle'),
            prompt: tm('pdfPwdPrompt'),
            retryPrompt: tm('pdfPwdRetryPrompt'),
            ok: tm('pdfPwdOk'),
            cancel: tm('btnCancel'),
            verifying: tm('pdfPwdVerifying'),
            label: tm('pdfPwdLabel'),
            placeholder: tm('pdfPwdPlaceholder'),
            show: tm('pdfPwdShow'),
            hide: tm('pdfPwdHide'),
          },
        }),
      (page, total) => {
        if (host && !host.isDestroyed() && total > 0) {
          host.setProgressBar(page / total)
        }
      },
    )
    if (result === null) return
    if (format === 'docx') await atomicWriteFile(picked.filePath, result.docx, destination)
    else await exportDocxBytesHeadless(result.docx, picked.filePath, format, basename(pdfPath), destination)

    const ocrPages = result.pageResults.filter((r) => r.status === 'ocr').map((r) => r.page)
    const imagePages = result.pageResults
      .filter((r) => r.status !== 'ok' && r.status !== 'ocr')
      .map((r) => r.page)

    const imagesLost = format === 'md'

    const nothingLeft = imagesLost
      ? result.pageResults.every((r) => r.status === 'scanned')
      : result.scannedDocument
    if (nothingLeft) {
      await dialog.showMessageBox(host, {
        type: 'info',
        message: tm(imagesLost ? 'pdfMdLocalMissingMsg' : 'pdfDocxLocalScannedMsg'),
        detail: tm(imagesLost ? 'pdfMdLocalScannedDetail' : 'pdfDocxLocalScannedDetail'),
      })
    } else if (imagePages.length > 0 && ocrPages.length > 0) {

      await dialog.showMessageBox(host, {
        type: 'info',
        message: tm(imagesLost ? 'pdfMdLocalMissingMsg' : 'pdfDocxLocalDegradedMsg'),
        detail:
          tm(imagesLost ? 'pdfMdLocalDroppedDetail' : 'pdfDocxLocalDegradedDetail', {
            pages: imagePages.join(', '),
          }) +
          '\n\n' +
          tm('pdfDocxLocalOcrDetail', { pages: ocrPages.join(', ') }),
      })
    } else if (imagePages.length > 0) {
      await dialog.showMessageBox(host, {
        type: 'info',
        message: tm(imagesLost ? 'pdfMdLocalMissingMsg' : 'pdfDocxLocalDegradedMsg'),
        detail: tm(imagesLost ? 'pdfMdLocalDroppedDetail' : 'pdfDocxLocalDegradedDetail', {
          pages: imagePages.join(', '),
        }),
      })
    } else if (ocrPages.length > 0) {
      await dialog.showMessageBox(host, {
        type: 'info',
        message: tm('pdfDocxLocalOcrMsg'),
        detail: tm('pdfDocxLocalOcrDetail', { pages: ocrPages.join(', ') }),
      })
    }

    if (format === 'html') shell.showItemInFolder(picked.filePath)
    else openDocumentPath(picked.filePath)
  } catch (err) {
    if (host && !host.isDestroyed()) {

      const detail =
        err instanceof PdfLoadError
          ? err.code === 'password-required'
            ? tm('pdfDocxLocalEncryptedDetail')
            : err.code === 'unsupported'
              ?

                tm('pdfDocxLocalUnsupportedEncDetail')
              : tm('pdfDocxLocalCorruptDetail')
          : err instanceof Error
            ? err.message
            : String(err)
      void dialog.showMessageBox(host, {
        type: 'error',
        message: tm(format === 'docx' ? 'pdfDocxFailedMsg' : 'pdfConvertFailedMsg'),
        detail,
      })
    }
  } finally {

    closePdfPasswordDialog()
    exportingPdfDocx = false
    if (host && !host.isDestroyed()) host.setProgressBar(-1)
  }
}

async function exportDocxBytesHeadless(
  docx: Uint8Array,
  outPath: string,
  format: 'md' | 'html',
  sourceName: string,
  publication: ShellPublication,
): Promise<void> {
  const dir = await mkdtemp(join(tmpdir(), 'neuprose-pdf-convert-'))
  try {
    const docxPath = join(dir, sourceName.replace(/\.pdf$/i, '') + '.docx')
    await atomicWriteFile(docxPath, docx)
    const stagedOutput = join(dir, 'result.' + format)
    await exportDocsHeadless(docxPath, stagedOutput, format)
    await publishExportCopy(stagedOutput, outPath, publication)
  } finally {
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
}

async function exportPdfAsPptxLocal(): Promise<void> {
  const tab = activePdfTarget()
  const host = pdfHostWindow(tab)
  if (!tab?.filePath || !host) return
  if (exportingPdfDocx) {
    void dialog.showMessageBox(host, {
      type: 'info',
      message: tm('pdfPptxBusyMsg'),
    })
    return
  }
  exportingPdfDocx = true
  try {
    if (!(await flushPdfSave(tab.webContents, true))) return
    const picked = await showSaveDialogWithMemory(dialog, host, {
      defaultPath: tab.filePath.replace(/\.pdf$/i, '.pptx'),
      filters: [{ name: tm('filterPpt'), extensions: ['pptx'] }],
    })
    if (picked.canceled || !picked.filePath) return

    const destination = prepareExportTarget(picked.filePath)
    host.setProgressBar(2)

    const pdfPath = tab.filePath
    const result = await convertPdfFileToPptxLocalWithPrompt(
      pdfPath,
      (retry) =>
        promptPdfPassword(host, {
          fileName: basename(pdfPath),
          retry,
          busy: false,
          lang: currentLang(),
          strings: {
            title: tm('pdfPwdTitle'),
            prompt: tm('pdfPwdPrompt'),
            retryPrompt: tm('pdfPwdRetryPrompt'),
            ok: tm('pdfPwdOk'),
            cancel: tm('btnCancel'),
            verifying: tm('pdfPwdVerifying'),
            label: tm('pdfPwdLabel'),
            placeholder: tm('pdfPwdPlaceholder'),
            show: tm('pdfPwdShow'),
            hide: tm('pdfPwdHide'),
          },
        }),
      (page, total) => {
        if (host && !host.isDestroyed() && total > 0) {
          host.setProgressBar(page / total)
        }
      },
    )
    if (result === null) return
    await atomicWriteFile(picked.filePath, result.pptx, destination)

    const imagePages = result.pageResults.filter((r) => r.status !== 'ok').map((r) => r.page)
    if (result.scannedDocument) {
      await dialog.showMessageBox(host, {
        type: 'info',
        message: tm('pdfDocxLocalScannedMsg'),
        detail: tm('pdfPptxLocalScannedDetail'),
      })
    } else if (imagePages.length > 0) {
      await dialog.showMessageBox(host, {
        type: 'info',
        message: tm('pdfDocxLocalDegradedMsg'),
        detail: tm('pdfDocxLocalDegradedDetail', { pages: imagePages.join(', ') }),
      })
    }
    openDocumentPath(picked.filePath)
  } catch (err) {
    if (host && !host.isDestroyed()) {

      const detail =
        err instanceof PdfLoadError
          ? err.code === 'password-required'
            ? tm('pdfDocxLocalEncryptedDetail')
            : err.code === 'unsupported'
              ? tm('pdfDocxLocalUnsupportedEncDetail')
              : tm('pdfDocxLocalCorruptDetail')
          : err instanceof Error
            ? err.message
            : String(err)
      void dialog.showMessageBox(host, {
        type: 'error',
        message: tm('pdfPptxFailedMsg'),
        detail,
      })
    }
  } finally {
    closePdfPasswordDialog()
    exportingPdfDocx = false
    if (host && !host.isDestroyed()) host.setProgressBar(-1)
  }
}

async function exportPdfAsXlsxLocal(): Promise<void> {
  const tab = activePdfTarget()
  const host = pdfHostWindow(tab)
  if (!tab?.filePath || !host) return
  if (exportingPdfDocx) {
    void dialog.showMessageBox(host, {
      type: 'info',
      message: tm('pdfXlsxBusyMsg'),
    })
    return
  }
  exportingPdfDocx = true
  try {
    if (!(await flushPdfSave(tab.webContents, true))) return
    const picked = await showSaveDialogWithMemory(dialog, host, {
      defaultPath: tab.filePath.replace(/\.pdf$/i, '.xlsx'),
      filters: [{ name: tm('filterExcel'), extensions: ['xlsx'] }],
    })
    if (picked.canceled || !picked.filePath) return

    const destination = prepareExportTarget(picked.filePath)
    host.setProgressBar(2)

    const pdfPath = tab.filePath
    const result = await convertPdfFileToXlsxLocalWithPrompt(
      pdfPath,
      (retry) =>
        promptPdfPassword(host, {
          fileName: basename(pdfPath),
          retry,
          busy: false,
          lang: currentLang(),
          strings: {
            title: tm('pdfPwdTitle'),
            prompt: tm('pdfPwdPrompt'),
            retryPrompt: tm('pdfPwdRetryPrompt'),
            ok: tm('pdfPwdOk'),
            cancel: tm('btnCancel'),
            verifying: tm('pdfPwdVerifying'),
            label: tm('pdfPwdLabel'),
            placeholder: tm('pdfPwdPlaceholder'),
            show: tm('pdfPwdShow'),
            hide: tm('pdfPwdHide'),
          },
        }),
      (page, total) => {
        if (host && !host.isDestroyed() && total > 0) {
          host.setProgressBar(page / total)
        }
      },
    )
    if (result === null) return
    await atomicWriteFile(picked.filePath, result.xlsx, destination)

    const noticePages = result.pageResults.filter((r) => r.status !== 'ok').map((r) => r.page)
    if (result.scannedDocument) {
      await dialog.showMessageBox(host, {
        type: 'info',
        message: tm('pdfDocxLocalScannedMsg'),
        detail: tm('pdfXlsxLocalScannedDetail'),
      })
    } else if (noticePages.length > 0) {
      await dialog.showMessageBox(host, {
        type: 'info',
        message: tm('pdfXlsxLocalSkippedMsg'),
        detail: tm('pdfXlsxLocalSkippedDetail', { pages: noticePages.join(', ') }),
      })
    }
    openDocumentPath(picked.filePath)
  } catch (err) {
    if (host && !host.isDestroyed()) {

      const detail =
        err instanceof PdfLoadError
          ? err.code === 'password-required'
            ? tm('pdfDocxLocalEncryptedDetail')
            : err.code === 'unsupported'
              ? tm('pdfDocxLocalUnsupportedEncDetail')
              : tm('pdfDocxLocalCorruptDetail')
          : err instanceof Error
            ? err.message
            : String(err)
      void dialog.showMessageBox(host, {
        type: 'error',
        message: tm('pdfXlsxFailedMsg'),
        detail,
      })
    }
  } finally {
    closePdfPasswordDialog()
    exportingPdfDocx = false
    if (host && !host.isDestroyed()) host.setProgressBar(-1)
  }
}

ipcMain.handle(PDF_CHANNELS.convertOffice, async (e, format: unknown) => {

  if (activePdfTarget()?.webContents.id !== e.sender.id) return
  if (format === 'docx' || format === 'md' || format === 'html') await exportPdfAsDocxLocal(format)
  else if (format === 'xlsx') await exportPdfAsXlsxLocal()
  else if (format === 'pptx') await exportPdfAsPptxLocal()
})

function openThirdPartyNotices(): Promise<string> {
  const path = app.isPackaged
    ? join(process.resourcesPath, 'THIRD-PARTY-NOTICES.txt')
    : join(app.getAppPath(), 'build', 'THIRD-PARTY-NOTICES.txt')
  return shell.openPath(path)
}

function installBackToHomeItems(): void {
  const backToHomeItem: MenuItemConstructorOptions = {
    label: tm('backToHome'),
    accelerator: 'Shift+CmdOrCtrl+H',
    click: () => tabManager?.openHomeTab(),
  }
  setDocsExtraFileMenuItems([backToHomeItem])
  setSheetsExtraFileMenuItems([backToHomeItem])
  setSlidesExtraFileMenuItems([backToHomeItem])
}

function openSettingsView(section: SettingsSection = 'general', sender?: WebContents): void {
  const detached = sender ? undefined : focusedDetachedTab()
  const detachedHost = sender ? detachedWindowForWebContents(sender.id) : detached?.window
  const win = detachedHost ?? shellWindow
  if (!win || win.isDestroyed()) return
  if (
    sender &&
    !detachedHost &&
    sender !== win.webContents &&
    !tabManager?.tabIdForWebContents(sender.id)
  ) return

  if (win.isMinimized()) win.restore()
  win.show()
  win.focus()
  if (detachedHost) {
    const editor = sender ?? detached?.webContents
    showSettingsOverlay(win, section, () => {
      if (editor && !editor.isDestroyed()) editor.focus()
    })
  } else if (tabManager?.list().some((tab) => tab.active && tab.kind !== 'home')) {
    showSettingsOverlay(win, section, () => tabManager?.focusActiveView())
  } else {
    win.webContents.send(HOME_CHANNELS.openSettings, { section })
  }
}

function installDockMenu(): void {
  if (process.platform !== 'darwin') return
  app.dock?.setMenu(
    Menu.buildFromTemplate([
      { label: tm('menuHome'), click: () => tabManager?.openHomeTab() },
      {
        label: tm('menuNewDoc'),
        click: () => newDocTab(),
      },
      {
        label: tm('menuNewSheet'),
        click: () => void newSheetTab(),
      },
      { label: tm('menuNewSlide'), click: () => newSlideTab() },
      { label: tm('menuNewMarkdown'), click: () => newMarkdownTab() },
      { label: 'LaTeX', click: () => newLatexTab() },
      { label: tm('menuNewPdf'), click: () => void newPdfTab() },
    ]),
  )
}

async function installMainProcessProxy(): Promise<void> {
  let proxyUrl = [
    process.env.HTTPS_PROXY,
    process.env.https_proxy,
    process.env.HTTP_PROXY,
    process.env.http_proxy,
    process.env.ALL_PROXY,
    process.env.all_proxy,
  ].find((v) => v && /^https?:\/\//.test(v))
  if (!proxyUrl) {
    try {

      const resolved = await session.defaultSession.resolveProxy('https://api.openai.com/')
      const m = /PROXY\s+([^;\s]+)/.exec(resolved)
      if (m) proxyUrl = `http://${m[1]}`
    } catch {

    }
  }
  if (!proxyUrl) return
  try {
    const { setGlobalDispatcher } = await import('undici')

    setGlobalDispatcher(await createMainProcessProxyDispatcher(proxyUrl))

    console.log('[proxy] main-process fetch via', proxyUrl.replace(/\/\/[^@/]*@/, '//***@'))
  } catch (e) {
    console.warn('[proxy] failed to set proxy dispatcher:', e)
  }
}

let pendingLaunchPaths = collectLaunchPaths(process.argv)
let controlServer: ControlServer | null = null

function revealShellWindow(): void {
  if (!shellWindow) createShellWindow()
  if (shellWindow?.isMinimized()) shellWindow.restore()
  shellWindow?.show()
  shellWindow?.focus()
}

function openLaunchPaths(paths: readonly string[]): void {
  let opened = false
  for (const filePath of paths) opened = openDocumentPath(filePath) || opened
  if (!opened) tabManager?.openHomeTab()
}

app.on('open-file', (event, filePath) => {
  event.preventDefault()
  if (!app.isReady()) {
    if (!pendingLaunchPaths.includes(filePath)) pendingLaunchPaths.push(filePath)
    return
  }
  revealShellWindow()
  openLaunchPaths([filePath])
})

app.on('second-instance', (_event, argv, _cwd, additionalData) => {
  const paths = collectLaunchPaths(argv, additionalData)
  revealShellWindow()
  openLaunchPaths(paths)
})

installNavigationGuard(app)
installContextMenu(app, () => contextMenuLabels(currentLang()))
registerAiIpc()
registerSettingsOverlayIpc()
ipcMain.handle('ai:open-model-settings', (event) => openSettingsView('aiModel', event.sender))
ipcMain.handle('ai:open-skills-settings', (event) => openSettingsView('skills', event.sender))


registerAiNamingIpc(() => currentLang())
registerProjectIpc()
registerDocsIpc()
registerLatexIpc()
registerHomeIpc()
registerIntegrationsIpc({
  window: () => shellWindow,
  authorizeSender: (event) =>
    event.sender === shellWindow?.webContents || isSettingsOverlay(event.sender),
})
registerTabsIpc()
registerDroppedFilesIpc()
registerUserSkillsIpc()

setSessionPathResolver(resolveSheetsSessionPath)

const devPidFile = () => join(app.getPath('userData'), 'dev-instance.pid')

const headlessExporters: HeadlessExporters = {
  docs: exportDocsHeadless,
  sheets: (input, outPath) => exportSheetsPdfHeadless(input, outPath),
  slides: (input, outPath) => exportSlidesPdfHeadless(input, outPath),
  markdown: (input, outPath) => exportMarkdownPdfHeadless(input, outPath),
  html: exportHtmlHeadless,
}

async function runHeadlessExportEntry(
  parsed: Exclude<HeadlessArgvParse, { kind: 'none' }>,
): Promise<void> {
  const outcome =
    parsed.kind === 'error'
      ? ({ ok: false, code: HEADLESS_EXIT.badArgs, message: parsed.message } as const)
      : await runHeadlessExport(parsed.request, headlessExporters)
  const json = parsed.kind === 'error' ? parsed.json : parsed.request.json
  stopSheetsSidecar()
  for (const win of BrowserWindow.getAllWindows()) if (!win.isDestroyed()) win.destroy()

  const line = formatHeadlessEnvelope(outcome, json) + '\n'
  await new Promise<void>((resolve) => {
    const bail = setTimeout(resolve, 2000)
    process.stdout.write(line, () => {
      clearTimeout(bail)
      resolve()
    })
  })

  app.exit(headlessExitCode(outcome))
}

app.whenReady().then(async () => {

  setDelimitedImportLimit(currentCsvImportLimitMb() * 1024 * 1024)

  setTimeout(() => ensureFileIndexer()?.refresh(), 4000)
  installRendererProtocol({
    docs: join(DOCS_OUT, 'renderer'),
    sheets: join(SHEETS_OUT, 'renderer'),
    slides: join(SLIDES_OUT, 'renderer'),
    pdf: join(PDF_OUT, 'renderer'),
    markdown: join(MARKDOWN_OUT, 'renderer'),
    latex: join(LATEX_OUT, 'renderer'),
  })
  if (headlessArgv.kind !== 'none') {
    await runHeadlessExportEntry(headlessArgv)
    return
  }
  const lockData = () =>
    pendingLaunchPaths.length > 0
      ? { launchPath: pendingLaunchPaths[0], launchPaths: pendingLaunchPaths }
      : {}
  let hasLock = app.requestSingleInstanceLock(lockData())
  if (!hasLock && !app.isPackaged) {

    try {
      const oldPid = Number(readFileSync(devPidFile(), 'utf-8').trim())
      if (Number.isFinite(oldPid) && oldPid > 0 && oldPid !== process.pid) {

        const cmd = execSync(`ps -o command= -p ${oldPid}`).toString()
        if (cmd.includes('Electron')) process.kill(oldPid, 'SIGKILL')
      }
    } catch {

    }
    for (let i = 0; i < 20 && !hasLock; i++) {
      await new Promise((r) => setTimeout(r, 150))
      hasLock = app.requestSingleInstanceLock(lockData())
    }
  }
  if (!hasLock) {
    app.quit()
    return
  }

  ownsOpenDocumentsRegistry = true
  publishOpenDocuments(OPEN_DOCUMENTS_PATH(), [])
  if (!app.isPackaged) {
    try {
      writeFileSync(devPidFile(), String(process.pid))
    } catch {

    }
  }

  void installMainProcessProxy()
  app.setAccessibilitySupportEnabled(true)

  currentLang()
  const builtinSkillsDirectory = app.isPackaged
    ? join(process.resourcesPath, 'agent-runtime', 'skills')
    : join(APPS_ROOT, '..', 'skills')
  const describeAgentDocument = (wc: WebContents) => {
    if (shellWindow?.webContents.id === wc.id)
      return {
        kind: 'workspace' as const,
        title: '资料问答',
        stableCreationKey: HOME_KNOWLEDGE_WORKSPACE_KEY,
      }
    const description = tabManager?.describeWebContents(wc.id) ?? describeDetachedWebContents(wc.id)
    if (!description || !['docs', 'slides', 'sheets', 'markdown', 'pdf', 'latex'].includes(description.kind))
      return undefined
    const latexPath = description.kind === 'latex' ? latexProtectedPaths.get(wc.id) : undefined
    if (latexPath?.directory) {
      // 项目权限层提供经过 realpath 的根目录；不能把目录当成已保存文档或授予同目录权限。
      const root = process.platform === 'win32' ? latexPath.path.toLowerCase() : latexPath.path
      return {
        kind: 'latex' as const,
        title: description.title,
        filePath: undefined,
        projectDirectory: latexPath.path,
        stableCreationKey: `latex-directory:${createHash('sha256').update(root).digest('hex')}`,
      }
    }
    if (description.kind === 'docs') return { ...description, kind: 'docs' as const, filePath: docsFilePath(wc.id) }
    if (description.kind === 'sheets') return { ...description, kind: 'sheets' as const, filePath: sheetsFilePath(wc.id, description.filePath) }
    return { ...description, kind: description.kind as AgentDocumentKind }
  }
  ipcMain.handle('neuprose:open-extensions', (event) => {
    const editor = event.sender
    if (editor.isDestroyed() || event.senderFrame !== editor.mainFrame || !describeAgentDocument(editor)) return false
    const detached = detachedWindowForWebContents(editor.id)
    const tabId = tabManager?.tabIdForWebContents(editor.id)
    if (!detached && !tabManager?.list().some((tab) => tab.id === tabId && tab.active)) return false
    const win = detached ?? shellWindow
    if (!win || win.isDestroyed()) return false
    return new Promise<boolean>((resolve) => {
      showSettingsOverlay(win, 'extensions', () => {
        if (detached) {
          if (!editor.isDestroyed()) editor.focus()
        } else tabManager?.focusActiveView()
      }, resolve)
    })
  })
  const homeAuthorities = new Map<
    number,
    { epoch: number; handler: ReturnType<typeof createHomeAgentWorkspace> }
  >()
  installZhihuWriting({
    fallback: defaultSaveDir(),
    async bound(wc) {
      const desc = describeAgentDocument(wc)
      if (!documentAgentRuntime || !desc || (desc.kind !== 'docs' && desc.kind !== 'markdown') ||
          (desc.filePath && !/\.(docx|md|markdown)$/i.test(desc.filePath))) return undefined
      const { document, scope } = await documentAgentRuntime.service.binding(wc)
      const project = scope?.projectWorkspaceId ? documentAgentRuntime.index.getWorkspace(document.accountScope, scope.projectWorkspaceId) : undefined
      return { kind: desc.kind, title: desc.title || document.title, path: desc.filePath, root: project?.directory,
        documentId: document.documentId, workspaceId: JSON.stringify([project?.projectWorkspaceId ?? document.workspaceId, scope?.conversationId]) }
    },
    async open(wc, path, copy) {
      if (!routeDocumentPath(path)) return false
      const tab = tabManager?.findTabByPath(path)
      const target = tab ? tabManager?.webContentsForTab(tab.id) : findDetachedTabByPath(path)?.webContents
      if (copy && target && wc !== target) await documentAgentRuntime?.service.linkSavedCopy(wc,target)
      return true
    },
    async locate(path,version,anchor,excerpt) {
      if (!documentAgentRuntime) return false
      await documentAgentRuntime.service.openVerifiedSource(path,version,/^L\d+$/.test(anchor)?'quote: '+excerpt:anchor,dirname(path))
      return true
    },
  })
  const mcpCredentials = createAgentMcpCredentials(app.getPath('userData'), safeStorage)
  const zhihuKnowledge = createZhihuKnowledgeService({ userData: app.getPath('userData'), secureStorage: safeStorage })
  const closeZhihuKnowledge = installZhihuKnowledgeIpc({
    ipcMain,
    service: zhihuKnowledge,
    canManage: sender => sender === shellWindow?.webContents || isSettingsOverlay(sender),
    canLookup: sender => {
      const kind = describeAgentDocument(sender)?.kind
      return kind === 'docs' || kind === 'markdown'
    },
    openSettings: sender => openSettingsView('zhihuKnowledge', isSettingsOverlay(sender) ? undefined : sender),
    openExternal: url => shell.openExternal(url),
  })
  app.once('will-quit', closeZhihuKnowledge)
  const isShellRenderer = (sender: WebContents) => sender === shellWindow?.webContents || isSettingsOverlay(sender)
  const zhihuAccount = createZhihuAccount({
    userData: app.getPath('userData'),
    secureStorage: safeStorage,
    config: resolveZhihuOAuthConfig(process.env, typeof __NEUPROSE_ZHIHU_OAUTH__ === 'undefined' ? undefined : __NEUPROSE_ZHIHU_OAUTH__),
    bases: zhihuAccountBases(process.env),
    savedAccessSecret: () => zhihuKnowledge.accessSecret(),
    openExternal: url => shell.openExternal(url),
    focusApp() {
      const win = shellWindow
      if (!win || win.isDestroyed()) return
      if (win.isMinimized()) win.restore()
      win.show()
      win.moveTop()
      win.focus()
    },
    onChanged(status) {
      for (const wc of webContents.getAllWebContents())
        if (!wc.isDestroyed() && isShellRenderer(wc)) wc.send(HOME_CHANNELS.zhihuAccountChanged, status)
    },
  })
  const closeZhihuAccount = installZhihuAccountIpc({
    ipcMain,
    account: zhihuAccount,
    allowed: isShellRenderer,
    openExternal: url => shell.openExternal(url),
  })
  app.once('will-quit', closeZhihuAccount)
  const appUpdater = createAppUpdater({
    currentVersion: app.getVersion(),
    packaged: app.isPackaged,
    userData: app.getPath('userData'),
    settingsPath: APP_SETTINGS_PATH(),
    env: process.env,
    // Loaded lazily (first check runs 25 s after launch). The package is CommonJS, so the ESM
    // namespace exposes `module.exports` as `default`; its lazy `autoUpdater` getter lives there.
    loadUpdater: async () => {
      type UpdaterModule = {
        autoUpdater?: unknown
        CancellationToken?: new () => CancellationTokenLike
      }
      const ns = (await import('electron-updater')) as unknown as UpdaterModule & { default?: UpdaterModule }
      const mod = ns.default ?? ns
      const instance = mod.autoUpdater ?? ns.autoUpdater
      if (!instance) throw new Error('electron-updater did not provide autoUpdater')
      const Token = mod.CancellationToken ?? ns.CancellationToken
      return {
        updater: instance as UpdaterLike,
        ...(Token ? { createCancellationToken: () => new Token() } : {}),
      }
    },
    fetchRelease: version => fetchGitHubRelease((url, init) => net.fetch(url, init), version),
    onChanged(status) {
      for (const wc of webContents.getAllWebContents())
        if (!wc.isDestroyed() && isShellRenderer(wc)) wc.send(HOME_CHANNELS.updaterChanged, status)
    },
    requestQuit: () => app.quit(),
    onQuit: (handler) => app.prependOnceListener('quit', handler),
  })
  const closeAppUpdater = installAppUpdaterIpc({
    ipcMain,
    updater: appUpdater,
    allowed: isShellRenderer,
    openExternal: url => shell.openExternal(url),
  })
  app.once('will-quit', closeAppUpdater)
  appUpdater.start()
  const onExtensionsChanged = () => {
    void documentAgentRuntime?.retireIdleWorkers().catch(error => console.warn('回收空闲工具进程失败', error))
    for (const wc of webContents.getAllWebContents()) if (!wc.isDestroyed()) wc.send('neuprose:extensions:changed')
  }
  agentExtensionService = installAgentExtensionIpc({
    onExtensionsChanged,
    marketplace: { fetch: (url, init) => net.fetch(url, init), openExternal: (url) => shell.openExternal(url) },
    ipcMain,
    userData: app.getPath('userData'),
    builtinSkillsDirectory,
    authorizeSender: (event, command) => {
      if (event.senderFrame !== event.sender.mainFrame || event.sender.isDestroyed()) return false
      const isSettingsWindow =
        shellWindow?.webContents === event.sender || isSettingsOverlay(event.sender)
      if (!isSettingsWindow && !describeAgentDocument(event.sender)) return false
      if (command.type === 'mcp-register') {
        const target =
          command.config.transport.kind === 'http'
            ? command.config.transport.url
            : `${command.config.transport.command} ${command.config.transport.args.join(' ')}`
        return (
          dialog.showMessageBoxSync({
            type: 'question',
            title: '配置外部 MCP',
            message: `允许配置 ${command.config.extensionId}？`,
            detail: `${target}\n外部服务或进程按其自身权限运行。`,
            buttons: ['允许配置', '取消'],
            defaultId: 1,
            cancelId: 1,
          }) === 0
        )
      }
      return true
    },
    authorizeMcpCall: (request, signal) =>
      !signal.aborted && documentAgentRuntime?.authorizeRun(request.runId) === true,
    resolveHttpHeaders: mcpCredentials.resolveHttpHeaders,
    httpCredentials: mcpCredentials,
    recordMcpEvent: (event) => {
      if (!documentAgentRuntime) throw new Error('MCP_RUNTIME_UNAVAILABLE')
      documentAgentRuntime.recordMcpEvent(event)
    },
    chooseSkillSource: async (kind) => {
      const result = await dialog.showOpenDialog({
        title: '导入 Skill',
        properties: [kind === 'folder' ? 'openDirectory' : 'openFile'],
        ...(kind === 'folder'
          ? {}
          : {
              filters: [
                {
                  name: kind === 'zip' ? 'Skill ZIP' : 'Skill Markdown',
                  extensions: [kind === 'zip' ? 'zip' : 'md'],
                },
              ],
            }),
      })
      return result.canceled ? undefined : result.filePaths[0]
    },
  })
  const runtimeDirectory = app.isPackaged
    ? join(process.resourcesPath, 'agent-runtime')
    : join(APPS_ROOT, '..', 'tools', 'runtime')
  const userData = app.getPath('userData')
  const deepSeekAccount = installDeepSeekAccount(runtimeDirectory, userData)
  documentAgentRuntime = installDocumentAgentRuntime({
    onExtensionsChanged,
    userData,
    runtimeDirectory,
    deepSeekAccount,
    builtinSkillsDirectory,
    defaultSaveDirectory: defaultSaveDir,
    writableRoots: folderRootPaths,
    openedFolder(path) { addFolderRoot(path) },
    sharesWindow(first, second) {
      const owner = (wc: WebContents) => detachedWindowForWebContents(wc.id) ?? shellWindow
      return owner(first) === owner(second)
    },
    maxActiveSubagents: currentSubagentLimit,
    commandMode: currentCommandMode,
    setCommandMode(mode) {
      writeCommandModeSetting(APP_SETTINGS_PATH(), mode)
    },
    skills: agentExtensionService.skills,
    mcp: agentExtensionService.mcp,
    describe: describeAgentDocument,
    isForeground(wc) {
      if (shellWindow?.webContents.id === wc.id) {
        const tabs = tabManager?.list() ?? []
        return !tabs.some((tab) => tab.active && tab.id !== 'home')
      }
      const tabId = tabManager?.tabIdForWebContents(wc.id)
      if (tabId !== undefined) {
        return tabManager?.list().some((tab) => tab.id === tabId && tab.active) === true
      }
      return Boolean(describeDetachedWebContents(wc.id))
    },
    prepareNativeSave(wc, capture, signal) {
      const kind = describeAgentDocument(wc)?.kind
      if (kind === 'docs') return prepareDocsAgentSave(wc, capture, signal)
      if (kind === 'markdown') return prepareMarkdownAgentSave(wc, capture, signal)
      if (kind === 'sheets') return prepareSheetsAgentSave(wc, capture, signal)
      if (kind === 'pdf') return preparePdfAgentSave(wc, capture, signal)
      if (kind === 'slides') return prepareSlidesAgentSave(wc, capture, signal)
      throw new Error('CAPABILITY_UNSUPPORTED: 当前文档的原生保存适配尚不可用。')
    },
    assertNativeSavePolicy(context) {
      if (!agentPresentationService) throw new Error('SAVE_POLICY_UNKNOWN: presentation save policy is unavailable')
      agentPresentationService.assertCurrentNativeSave(context)
    },
    async renameDocument(wc, newName) {
      const desc = describeAgentDocument(wc)
      if (!desc) {
        throw Object.assign(new Error('当前活动文档不可用，无法执行重命名。'), {
          code: 'HOST_UNAVAILABLE',
        })
      }
      const filePath = 'filePath' in desc ? desc.filePath : undefined
      if (!filePath) {
        throw Object.assign(
          new Error('当前文档尚未保存到本地磁盘，请先使用 office_save 保存后再重命名。'),
          { code: 'PRECONDITION_REQUIRED' },
        )
      }
      if (!isValidRawRenameName(newName)) {
        throw Object.assign(new Error(tm('errBadName')), { code: 'INVALID_ARGUMENT' })
      }
      const origExt = extname(filePath)
      const trimmed = newName.trim()
      const effectiveName = !extname(trimmed) && origExt ? `${trimmed}${origExt}` : newName
      const res = renameAuthorizedFile(filePath, effectiveName)
      if (!res.ok) {
        throw Object.assign(new Error(res.error || tm('errRenameFailed')), {
          code: 'INVALID_ARGUMENT',
        })
      }
      await res.movedTask
      const resolvedPath = res.path ?? filePath
      return {
        oldPath: filePath,
        newPath: resolvedPath,
        title: basename(resolvedPath),
        synced: true,
      }
    },
    openDocumentPathsSnapshot: () => [...(tabManager?.openFilePaths() ?? []), ...detachedFilePaths()],
    listOpenDocuments: async () => {
      const tabs = tabManager ? await tabManager.openDocuments() : []
      return [...tabs, ...(await detachedOpenDocuments())]
    },
    isDocumentDirty: async (wc) => {
      if (shellWindow?.webContents.id === wc.id) return false
      const tabId = tabManager?.tabIdForWebContents(wc.id) ?? `detached:${wc.id}`
      const tabs = tabManager ? await tabManager.openDocuments() : []
      const match = [...tabs, ...(await detachedOpenDocuments())].find((item) => item.id === tabId)
      return match?.dirty ?? false
    },
    listRecentFiles: () => readRecentFiles(),
    listStarredFiles: () => readStarredFiles(),
    recordRecentFile: (path) => recordRecentFile(path),
    copySuffix: () => tm('copySuffix'),
    openDocument: (path) => openDocumentPath(path),
    offerReturnToCitationOrigin: async (origin, message) => {
      const host = detachedWindowForWebContents(origin.id) ?? shellWindow
      if (!host || host.isDestroyed()) return
      const answer = await dialog.showMessageBox(host, {
        type: 'warning', message, buttons: [tm('returnToCitationOrigin'), tm('btnCancel')], defaultId: 0, cancelId: 1,
      })
      if (answer.response !== 0 || host.isDestroyed() || origin.isDestroyed()) return
      const tabId = tabManager?.tabIdForWebContents(origin.id)
      if (tabId) tabManager?.activateTab(tabId)
      host.focus()
      origin.focus()
    },
    revealInFolder: (path) => shell.showItemInFolder(path),
    exportPdf: async (sourcePath, outputPath, kind) => {
      if (kind === 'docs') return exportDocsHeadless(sourcePath, outputPath, 'pdf')
      if (kind === 'sheets') return exportSheetsPdfHeadless(sourcePath, outputPath)
      if (kind === 'slides') return exportSlidesPdfHeadless(sourcePath, outputPath)
      if (kind === 'markdown') return exportMarkdownPdfHeadless(sourcePath, outputPath)
      throw new Error('CAPABILITY_UNSUPPORTED: PDF export is unavailable for this document kind')
    },
    undoRedo: (wc, direction, steps) => {
      if (wc.isDestroyed()) return
      const kind = describeAgentDocument(wc)?.kind
      for (let i = 0; i < steps; i++) {
        if (kind === 'docs') wc.send('menu:command', direction)
        else if (kind === 'sheets') wc.send('menu:action', direction)
        else if (kind === 'slides') wc.send('slides:menu', direction)
        else if (direction === 'undo') wc.undo()
        else wc.redo()
      }
    },
    setDisplayTitle: (wc, title) => {
      tabManager?.setTabTitleFor(wc.id, title)
      detachedSetTitleFor(wc.id, title)
    },
    pickFiles: async (_wc, selection, defaultPath) =>
      dialog.showOpenDialog({
        ...(defaultPath ? { defaultPath } : {}),
        title: selection === 'directory' ? '选择资料目录' : '附加任务材料',
        properties: selection === 'directory' ? ['openDirectory'] : ['openFile', 'multiSelections'],
      }),
    bindWorkspace(wc, binding) {
      if (shellWindow?.webContents.id !== wc.id) return false
      let entry = homeAuthorities.get(wc.id)
      if (!entry || entry.epoch !== binding.hostEpoch) {
        entry = {
          epoch: binding.hostEpoch,
          handler: createHomeAgentWorkspace({
            list: () => listKnowledgeFiles(readStarredFiles()),
            search: (query, limit) => {
              if (!fileIndexStore) return []
              ensureFileIndexer()?.refreshIfStale(60_000)
              return searchKnowledgeBase(
                (q, pool, includePaths) =>
                  fileIndexStore!.search(q, { limit: pool, includePaths }).hits.map((hit) => ({
                    path: hit.path,
                    name: hit.name,
                    ext: hit.ext,
                    snippetText: (hit.snippet ?? []).map((part) => part.text).join(''),
                  })),
                query,
                readStarredFiles(),
                limit,
              )
            },
            read: async (path) => {
              if (!readStarredFiles().includes(path))
                throw new Error('REFERENCE_REVOKED: source is no longer starred')
              return readKnowledgeFileText(path)
            },
          }),
        }
        homeAuthorities.set(wc.id, entry)
      }
      bindAgentWorkspace(wc, binding, entry.handler)
      return true
    },
    findByPath: (path) =>
      (tabManager?.findTabByPath(path) ?? findDetachedTabByPath(path))?.webContents,
    extraTools: async (target, run) => {
      return [
        ...(agentWorkflowService?.tools(target) ?? []),
        ...zhihuKnowledgeTools(zhihuKnowledge, target,
          runId => documentAgentRuntime?.authorizeRun(runId) === true, currentLang()),
        ...(target.documentKind === 'slides'
          ? ((await agentPresentationService?.tools(target, run)) ?? [])
          : []),
        ...(target.documentKind === 'pdf'
          ? [
              {
                name: 'pdf_extract_pages',
                effect: 'write' as const,
                description:
                  'Extract 1-based visible pages from the current saved PDF into a new standalone PDF file in the default save directory and return savedPath.',
                inputSchema: {
                  type: 'object',
                  additionalProperties: false,
                  required: ['pages'],
                  properties: {
                    pages: {
                      type: 'array',
                      minItems: 1,
                      items: { type: 'integer', minimum: 1 },
                    },
                    fileName: { type: 'string', minLength: 1, maxLength: 120 },
                  },
                },
                async execute(input: Record<string, unknown>, context: RuntimeToolContext) {
                  const wc = documentAgentRuntime?.service.webContentsFor(context.scope)
                  const desc = wc ? describeAgentDocument(wc) : undefined
                  const sourcePath = desc && 'filePath' in desc ? desc.filePath : undefined
                  if (!wc || !sourcePath || !existsSync(sourcePath)) {
                    throw new RuntimeError(
                      'PRECONDITION_REQUIRED',
                      'Current PDF must be saved on disk before extracting pages',
                    )
                  }
                  const snap = await callAgentWorkspace(wc, 'snapshot', {})
                  const pageOrder = Array.isArray((snap.value as { pageOrder?: unknown })?.pageOrder)
                    ? (snap.value as { pageOrder: number[] }).pageOrder
                    : []
                  const pages = Array.isArray(input.pages) ? input.pages : []
                  if (
                    !pages.length ||
                    pages.some(
                      (p) =>
                        !Number.isInteger(p) || (p as number) < 1 || (p as number) > pageOrder.length,
                    )
                  ) {
                    throw new RuntimeError(
                      'INVALID_ARGUMENT',
                      `pages must contain 1-based page numbers within 1..${pageOrder.length}`,
                    )
                  }
                  const source = await PDFDocument.load(readFileSync(sourcePath), { updateMetadata: false })
                  const sourcePageCount = source.getPageCount()
                  const selected: { page: number; index: number }[] = []
                  const missingPages: number[] = []
                  for (const page of pages as number[]) {
                    const index = pageOrder[page - 1]
                    if (index !== undefined && Number.isInteger(index) && index >= 0 && index < sourcePageCount) {
                      selected.push({ page, index })
                    } else {
                      missingPages.push(page)
                    }
                  }
                  const warning = missingPages.length
                    ? `Pages missing from the saved PDF: ${missingPages.join(', ')}. Save the current PDF before extracting them.`
                    : undefined
                  if (!selected.length) {
                    throw new RuntimeError('PRECONDITION_REQUIRED', warning!)
                  }
                  const rawName =
                    typeof input.fileName === 'string' && input.fileName.trim()
                      ? basename(input.fileName.trim())
                      : `${basename(sourcePath, extname(sourcePath))}-extracted-p${pages.join('-')}.pdf`
                  const safeName = rawName.toLowerCase().endsWith('.pdf')
                    ? rawName
                    : `${rawName}.pdf`
                  const output = await PDFDocument.create()
                  const copied = await output.copyPages(source, selected.map(({ index }) => index))
                  for (const page of copied) output.addPage(page)
                  const bytes = await output.save({ useObjectStreams: false })
                  const destination = () => context.scope.projectWorkspaceId
                    ? documentAgentRuntime!.index.taskDirectory(context.scope.accountScope, context.scope.projectWorkspaceId, context.scope.projectLocationVersion)
                    : defaultSaveDir()
                  const outPath = uniquePathIn(destination(), safeName)
                  await createNewFile(outPath, bytes, () => {
                    if (context.signal.aborted || resolve(destination()) !== dirname(outPath))
                      throw new RuntimeError('CONFLICT', 'PDF extraction destination changed.')
                  })
                  return {
                    ok: true,
                    savedPath: outPath,
                    sha256: createHash('sha256').update(bytes).digest('hex'),
                    pageCount: copied.length,
                    pages: selected.map(({ page }) => page),
                    ...(warning ? { missingPages, warning } : {}),
                  }
                },
              },
            ]
          : []),
      ]
    },
    resolveCompletionFailures: async (run, candidates) => {
      const document = documentAgentRuntime!.index.getDocument(
        run.scope.accountScope,
        run.scope.documentId,
      )
      if (document.kind !== 'slides' || document.workspaceId !== run.scope.workspaceId) return []
      return agentPresentationService?.resolveCompletionFailures(run, candidates) ?? []
    },
    verifyCompletion: async (run) => {
      const workflow = await agentWorkflowService?.verifyCompletion(run)
      const presentation = await verifyBoundPresentationCompletion(documentAgentRuntime!.index, run, agentPresentationService)
      return workflow?.status === 'partial' ? workflow : (presentation ?? { status: 'completed' })
    },
    fenceRun: async (run) => {
      const workflow = await agentWorkflowService?.fenceRun(run)
      const presentation = await agentPresentationService?.fenceRun(run)
      return {
        state:
          workflow?.state === 'unknown' || presentation?.state === 'unknown'
            ? 'unknown'
            : 'revoked',
      }
    },
    settleRun: async (run) => {
      await agentPresentationService?.settleRun(run)
      for (const unregister of agentRunLifecycleHooks.get(run.runId) ?? []) unregister()
      agentRunLifecycleHooks.delete(run.runId)
    },
    allowSourceDetach: (run) =>
      agentWorkflowService?.sourceReadOnlyContinuationAllowed(run) === true,
    readOnlySourceRun: (run) =>
      (agentWorkflowService?.inspectSourceRun(run)?.targets.length ?? 0) > 0,
    readContextResource: (scope, resourceId) =>
      agentWorkflowService?.readContextResource(scope, resourceId),
  })
  const readLiveSource = async (
    scope: import('../../../../packages/agent-runtime/src/types').ConversationScope,
    runId?: string,
  ) => {
    const wc = documentAgentRuntime!.service.webContentsFor(scope)
    const source = await (async () => {
      if (!scope.projectWorkspaceId || describeAgentDocument(wc)?.kind !== 'workspace')
        return readAgentSourceSnapshot(scope, () => ({ webContents: wc, title: documentAgentRuntime!.index.getDocument(scope.accountScope, scope.documentId).title }))
      const root = documentAgentRuntime!.index.taskDirectory(scope.accountScope, scope.projectWorkspaceId, scope.projectLocationVersion)
      const binding = agentWorkspaceBinding(wc)
      if (!binding || binding.documentId !== scope.documentId || binding.workspaceId !== scope.workspaceId)
        throw new RuntimeError('CAPABILITY_DENIED', 'Project source binding changed.')
      const excerpts: string[] = []
      let cursor: string | undefined, size = 0
      while (runId) {
        const page = documentAgentRuntime!.router.replay(scope, cursor, 500)
        if (page.reset) throw new RuntimeError('CONFLICT', 'The source history changed during capture.')
        for (const event of page.events) {
          if (event.runId !== runId || event.kind !== 'tool') continue
          const tool = event.payload as { stage?: string; toolName?: string; result?: Record<string, unknown> }
          const result = tool.result
          if (tool.stage !== 'completed' || !result || !['folder_read', 'folder_table_summary'].includes(tool.toolName ?? '')) continue
          const excerpt = JSON.stringify({ path: result.path, version: result.version, offset: result.offset, page: result.page,
            ...(tool.toolName === 'folder_read' ? { text: result.text } : { calculation: result }) })
          size += excerpt.length
          if (size > 8_000_000) throw new RuntimeError('PAYLOAD_LIMIT', 'Read fewer source excerpts for this workflow.')
          excerpts.push(excerpt)
        }
        if (page.events.length < 500) break
        cursor = page.events.at(-1)!.cursor
      }
      const text = excerpts.join('\n\n')
      const snapshot: Awaited<ReturnType<typeof readAgentSourceSnapshot>> = {
        binding, title: basename(root), text, revision: createHash('sha256').update(text).digest('hex'), complete: true,
      }
      return snapshot
    })()
    const documentKind = source.binding.kind
    if (documentKind === 'latex')
      throw new RuntimeError('CAPABILITY_UNSUPPORTED', 'LaTeX does not expose a presentation source snapshot')
    const attached = await documentAgentRuntime!.contextResources.readAttachedSources(scope)
    if (!attached.references.length) return source
    if (
      attached.references.some(
        (reference) => reference.kind !== 'image' && reference.parseStatus !== 'ready',
      )
    )
      throw new Error(
        'MODEL_CAPABILITY_MISSING: attached material has no complete text extraction; resolve its OCR or parser requirement before generating a deck',
      )
    const text = [source.text, attached.text].filter(Boolean).join('\n\n')
    const revision = createHash('sha256')
      .update(source.revision)
      .update(
        JSON.stringify(
          attached.references.map((reference) => [reference.referenceId, reference.sha256]),
        ),
      )
      .update(text)
      .digest('hex')
    const assets = [...(source.assets ?? []), ...(attached.assets ?? [])].map((asset) => ({
      ...asset,
      semanticSource: {
        ...asset.semanticSource,
        documentId: source.binding.documentId,
        documentKind,
        revision,
      },
    }))
    const baseCoverage = source.assetCoverage
    return {
      ...source,
      revision,
      targetRevision: source.targetRevision ?? source.revision,
      text,
      assets,
      assetCoverage: {
        complete: baseCoverage?.complete ?? source.assets?.length === 0,
        discovered:
          (baseCoverage?.discovered ?? source.assets?.length ?? 0) + (attached.assets?.length ?? 0),
        captured: assets.length,
        totalOriginalBytes: assets.reduce((sum, asset) => sum + asset.byteLength, 0),
        omissions: [...(baseCoverage?.omissions ?? [])],
      },
    }
  }
  agentWorkflowService = createAgentWorkflowService({
    ledger: documentAgentRuntime.ledger,
    index: documentAgentRuntime.index,
    resourceDirectory: join(app.getPath('userData'), 'agent-workflow-resources'),
    router: () => documentAgentRuntime!.router,
    readSource: readLiveSource,
    authorizeRun: (runId) => documentAgentRuntime?.authorizeRun(runId) === true,
    async createTarget(input) {
      if (!tabManager) throw new Error('HOST_UNAVAILABLE: document window is unavailable')
      let tabId: string
      if (input.kind === 'docs') tabId = tabManager.openDocsTab(undefined, { newBlank: true })
      else if (input.kind === 'slides') tabId = tabManager.openSlidesTab()
      else if (input.kind === 'sheets')
        tabId = tabManager.openSheetsTab(undefined, { newBlank: true })
      else if (input.kind === 'markdown') tabId = tabManager.openMarkdownTab()
      else if (input.kind === 'pdf') {
        const directory = () => input.sourceScope.projectWorkspaceId
          ? documentAgentRuntime!.index.taskDirectory(input.sourceScope.accountScope, input.sourceScope.projectWorkspaceId, input.sourceScope.projectLocationVersion)
          : defaultSaveDir()
        const path = uniquePathIn(
          directory(),
          // eslint-disable-next-line no-control-regex -- Windows file names exclude ASCII control characters.
          `${input.title.replace(/[<>:"/\\|?*\x00-\x1f]/g, '_').slice(0, 100) || 'Neuprose'}.pdf`,
        )
        await createNewFile(path, await blankPdfBuffer(), () => {
          if (resolve(directory()) !== dirname(path)) throw new RuntimeError('CONFLICT', 'PDF workflow destination changed.')
        })
        tabId = tabManager.openPdfTab(path)
      } else throw new Error(`UNSUPPORTED_KIND: cannot create ${input.kind} workflow target`)
      const wc = tabManager.webContentsForTab(tabId)
      if (!wc) throw new Error('HOST_UNAVAILABLE: new target editor was not created')
      tabManager.setTabTitleFor(wc.id, input.title)
      await documentAgentRuntime!.service.bindWorkflowTarget(wc, input.targetScope)
      if (input.kind === 'slides') {
        const deadline = Date.now() + 30_000
        while (!agentSlidesSessions.has(wc.id)) {
          if (wc.isDestroyed() || Date.now() > deadline)
            throw new Error('HOST_UNAVAILABLE: new presentation target did not initialize')
          await new Promise((resolve) => setTimeout(resolve, 25))
        }
      }
      return { scope: input.targetScope, binding: agentWorkspaceBinding(wc) }
    },
    receiptIds: (run) =>
      documentAgentRuntime!.router
        .replay(run.scope, undefined, 500)
        .events.filter((event) => event.runId === run.runId && event.kind === 'tool')
        .flatMap((event) => {
          const result = (
            event.payload as {
              result?: {
                receiptId?: unknown
                saveId?: unknown
                state?: string
                operationId?: unknown
                checkpointReceipt?: { checkpointId?: unknown }
                receipt?: { commitId?: unknown }
              }
            }
          ).result
          return [
            result?.receiptId,
            result?.saveId,
            result?.receipt?.commitId,
            result?.checkpointReceipt?.checkpointId,
            ...(result?.state === 'saved' ? [result.operationId] : []),
          ].filter((value): value is string => typeof value === 'string')
        }),
  })
  agentPresentationService = createAgentPresentationService({
    ledger: documentAgentRuntime.ledger,
    requireCreationReview: true,

    maxRepairRounds: 3,
    ...(process.platform === 'win32' ? { image2pptRuntimeModulePath: app.isPackaged
      ? join(process.resourcesPath, 'image2ppt-runtime', 'index.cjs')
      : join(APPS_ROOT, '..', 'tools', 'image2ppt-runtime', 'index.cjs') } : {}),
    userData: app.getPath('userData'),
    defaultSaveDirectory: defaultSaveDir,
    projectDirectory: scope => scope.projectWorkspaceId
      ? documentAgentRuntime!.index.taskDirectory(scope.accountScope, scope.projectWorkspaceId, scope.projectLocationVersion)
      : undefined,
    authorizeRun: (runId) => documentAgentRuntime?.authorizeRun(runId) === true,
    authorizeVerification: (runId) => documentAgentRuntime?.authorizeVerification(runId) === true,
    saveCurrentNative: context => documentAgentRuntime!.saveCurrentNative(context),
    resolveCurrentTarget(scope) {
      const wc = documentAgentRuntime!.service.webContentsFor(scope)
      const binding = agentWorkspaceBinding(wc)
      const session = agentSlidesSessions.get(wc.id)
      if (
        !session ||
        !binding ||
        binding.kind !== 'slides' ||
        binding.documentId !== scope.documentId ||
        binding.workspaceId !== scope.workspaceId
      ) return undefined
      return {
        workspaceId: scope.workspaceId,
        documentId: scope.documentId,
        conversationId: scope.conversationId,
        session,
      }
    },
    readCurrentPublication(scope) {
      const wc = documentAgentRuntime!.service.webContentsFor(scope),
        session = agentSlidesSessions.get(wc.id),
        binding = agentWorkspaceBinding(wc)
      if (!session || !binding || binding.kind !== 'slides' || binding.documentId !== scope.documentId || binding.workspaceId !== scope.workspaceId)
        throw new Error('DOCUMENT_CLOSED: current native presentation provenance is unavailable')
      return session.presentationPublication
    },
    readAttention(scope, runId) {
      const session = agentSlidesSessions.get(
        documentAgentRuntime!.service.webContentsFor(scope).id,
      )
      return session ? readSlidesAgentAttention(session, runId) : undefined
    },
    async resolveSource(scope, runId) {
      const reference = agentWorkflowService!.readReference(scope)
      if (!reference) return readLiveSource(scope, runId)
      const targetBinding = agentWorkspaceBinding(
        documentAgentRuntime!.service.webContentsFor(scope),
      )
      const authorizedReference = documentAgentRuntime!.index
        .listReferences(scope)
        .find(
          (item) => item.status === 'active' && item.referenceId === reference.sourceReferenceId,
        )
      if (!targetBinding || !authorizedReference)
        throw new Error('REFERENCE_REVOKED: workflow source binding is unavailable')
      const session = agentSlidesSessions.get(
        documentAgentRuntime!.service.webContentsFor(scope).id,
      )
      return {
        ...reference,
        authorizedTargetScope: scope,
        sourceReferenceId: authorizedReference.referenceId,
        targetBinding,
        ...(session ? { targetRevision: slidesAuthorityRevision(session) } : {}),
      }
    },
    async createTarget(input) {
      const wc = documentAgentRuntime!.service.webContentsFor(input.sourceScope)
      const deadline = Date.now() + 30_000
      while (!agentSlidesSessions.has(wc.id)) {
        if (wc.isDestroyed() || Date.now() > deadline)
          throw new Error('HOST_UNAVAILABLE: presentation target did not initialize')
        await new Promise((resolve) => setTimeout(resolve, 25))
      }
      const session = agentSlidesSessions.get(wc.id)!
      const sourceRecord = documentAgentRuntime!.ledger.getControl<{
        source: { targetRevision?: string; revision: string }
      }>('presentation-sources', input.runId)
      const expected = sourceRecord?.source.targetRevision ?? sourceRecord?.source.revision
      if (expected && expected !== slidesAuthorityRevision(session))
        throw new Error('REVISION_CONFLICT: the target changed after the task source was fixed')
      const originalPrompt = documentAgentRuntime!.ledger.getInput(
        input.sourceScope,
        input.runId,
      ).prompt
      const workflowReference = agentWorkflowService!.readReference(input.sourceScope)
      const hasExistingContent = session.opened.deck.slides.some(
        (slide) =>
          slide.elements.length > 0 ||
          agentGetSlideNotes(session.opened.archive, slide.path).trim().length > 0,
      )
      const explicitReplacement =
        /(?:替换|覆盖|重做|重建)\s*(?:当前|本|这份|这个)|(?:replace|overwrite|regenerate)\s+(?:the\s+)?current/iu.test(
          originalPrompt,
        )
      if (hasExistingContent && !workflowReference && !explicitReplacement)
        throw new Error(
          'TARGET_REQUIRED: existing presentation content requires an independent workflow target for a new deck',
        )
      const hooks = agentRunLifecycleHooks.get(input.runId) ?? new Set<() => void>()
      if (!hooks.size)
        hooks.add(
          registerAgentWorkspaceLifecycleFence(wc, `presentation:${input.runId}`, async () => {
            const run = await documentAgentRuntime!.router.cancel({
              scope: input.sourceScope,
              runId: input.runId,
            })
            return {
              state: ['cancelled', 'completed', 'partial', 'failed', 'interrupted'].includes(
                run.status,
              )
                ? 'revoked'
                : 'unknown',
            }
          }),
        )
      agentRunLifecycleHooks.set(input.runId, hooks)
      return {
        workspaceId: input.sourceScope.workspaceId,
        session,
        documentId: input.sourceScope.documentId,
        conversationId: input.sourceScope.conversationId,
      }
    },
    targetIsOpen: (target) => [...agentSlidesSessions.values()].includes(target.session),
  })

  nativeTheme.themeSource = currentTheme()

  setTimeout(() => installCliLinkBestEffort(APP_SETTINGS_PATH()), 3000)
  startSheetsCaptureServer()

  installDocsBridge()
  installSheetsBridge()

  const mcpDocsControl = createDocsControl({
    openBlankTab: () => openBlankDocsTabForMcp(),
    authorizeSave: authorizeMcpDocWrite,
    abandonBlankTab: (wcId) => {
      if (tabManager) abandonBlankTabForMcp(tabManager.docsTabs(), wcId)
    },
  })
  const mcpSlidesControl = createSlidesControl({
    openBlankTab: () => openBlankSlidesTabForMcp(),
    abandonBlankTab: (wcId) => {
      if (tabManager) abandonBlankTabForMcp(tabManager.slidesTabs(), wcId)
    },
  })
  const mcpSheetsControl = createSheetsControl({
    openBlankTab: () => openBlankSheetsTabForMcp(),
    authorizeSave: authorizeMcpSheetWrite,
    abandonBlankTab: (wcId) => abandonBlankSheetsTabForMcp(wcId),
  })
  configureMcpRuntime({
    agentControl: documentAgentRuntime.agentControl,
    version: app.getVersion(),
    defaultSaveDir: () => defaultSaveDir(),
    openPath: (filePath) => routeDocumentPath(filePath),
    docsControl: mcpDocsControl,
    slidesControl: mcpSlidesControl,
    sheetsControl: mcpSheetsControl,

    openDocumentsControl: createOpenDocumentsControl({
      list: async () => {
        const tabs = tabManager ? await tabManager.openDocuments() : []
        return [...tabs, ...(await detachedOpenDocuments())]
      },
      webContentsFor: (tabId) =>
        tabManager?.webContentsForTab(tabId) ?? detachedWebContentsFor(tabId),
      closeTab: (tabId) =>
        closeDetachedWithoutPrompt(tabId) || (tabManager?.closeTabWithoutPrompt(tabId) ?? false),
      defaultSaveDir: () => defaultSaveDir(),
      docs: mcpDocsControl,
      sheets: mcpSheetsControl,
      slides: mcpSlidesControl,
      slidesDiscard: discardSlidesRecovery,
      markdown: {
        read: markdownReadText,
        save: markdownSaveToPath,
        discard: markdownDiscardPendingAssets,
      },
    }),

    cliRunner: bundledCliRunner(),

    resolveTarget: createOpenTargetResolver({
      list: async () => {
        const tabs = tabManager ? await tabManager.openDocuments() : []
        return [...tabs, ...(await detachedOpenDocuments())]
      },
      webContentsFor: (tabId) =>
        tabManager?.webContentsForTab(tabId) ?? detachedWebContentsFor(tabId),

      activate: (tabId) => {
        if (!activateDetached(tabId)) tabManager?.activateTab(tabId)
      },
      revealWindow: (tabId) => {
        if (!isDetachedTabId(tabId)) revealShellWindow()
      },
    }),
    logFilePath: join(app.getPath('userData'), 'mcp-log.txt'),
  })
  void startMcpFromSettings(currentMcpSettings()).catch((error) => {
    console.error('[mcp] failed to start on boot:', error)
  })
  installUiScale()
  createShellWindow()

  installBackToHomeItems()
  installDockMenu()

  setSettingsInvoker(() => openSettingsView())

  if (headlessArgv.kind === 'none') {
    startRendererWatchdog({
      describe: (wc) => tabManager?.describeWebContents(wc.id) ?? describeDetachedWebContents(wc.id) ?? null,
      parentWindow: (wc) => BrowserWindow.fromWebContents(wc) ?? shellWindow,
      closeDocument: async (wc) => {
        const id = tabManager?.tabIdForWebContents(wc.id)
        if (id && tabManager) await tabManager.closeTab(id)
        else BrowserWindow.fromWebContents(wc)?.close()
      },
      t: (key, params) => tm(key, params),
    })
  }

  const launchSettings = readAppSettings(APP_SETTINGS_PATH())
  const launchPaths = launchPathsWithLastSession(launchSettings, pendingLaunchPaths)
  // Never publish an intermediate (possibly empty) list while rebuilding the saved window.
  openLaunchPaths(launchPaths)
  sessionCheckpoint.start()
  const opened = [...(tabManager?.openFilePaths() ?? []), ...detachedFilePaths()]
  if (opened.length && launchPaths.every(isDocumentPathOpen)) sessionCheckpoint.observe(opened)
  pendingLaunchPaths = []
  for (const recoverAs of pendingUnsavedNewRecoveries()) void newSheetTab(recoverAs)

  startControlServer(
    app.getPath('userData'),
    controlHandler({
      agentControl: documentAgentRuntime.agentControl,
      reveal: revealShellWindow,
      openDocument: openDocumentPath,
      activateTab: (id) => {
        if (!activateDetached(id)) tabManager?.activateTab(id)
      },
      findTab: (path) => tabManager?.findTabByPath(path) ?? findDetachedTabByPath(path),
    }),
  ).then(
    (server) => {
      controlServer = server
    },
    (err: unknown) => console.warn('[control] not listening:', err),
  )

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createShellWindow()
  })
})

app.on('window-all-closed', () => {

  if (headlessArgv.kind !== 'none') return
  if (process.platform !== 'darwin') app.quit()
})

let agentShutdownStarted = false
let agentShutdownComplete = false
app.once('will-quit', () => {
  // 所有窗口通过关闭确认后才停止服务。
  shutdownLatexCompiler()
  markSheetsShuttingDown()
  stopSheetsSidecar()

  stopMcpSync()
})

app.on('will-quit', (event) => {

  if (!agentShutdownComplete) {
    event.preventDefault()
    if (!agentShutdownStarted) {
      agentShutdownStarted = true
      void (async () => {
        await Promise.allSettled([documentAgentRuntime?.close(), drainElectronAiSettingsWrites()])
        await Promise.allSettled([
          agentPresentationService?.close(),
          agentExtensionService?.dispose(),
        ])
        agentWorkflowService?.close()
        agentShutdownComplete = true

        setImmediate(() => app.quit())
      })()
    }
    return
  }
  fileIndexer?.stop()
  fileIndexStore?.close()
  for (const watcher of folderWatchers.values()) watcher.close()
  controlServer?.close()

  if (ownsOpenDocumentsRegistry) clearOpenDocuments(OPEN_DOCUMENTS_PATH())
})
