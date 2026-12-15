import { grantInlineCompletion } from '../../../../packages/electron-utils/src/inline-completion-main'
import { loadElectronAiSettings, loadElectronAiSettingsAsync, updateElectronAiSettings } from '../../../../packages/electron-utils/src/ai-settings-main'
import { RendererSaveQueue } from '../../../../packages/electron-utils/src/renderer-save-queue'
import { createQuitCoordinator } from '../../../../packages/electron-utils/src/confirmed-quit'
import { registerRetiredAgentIpc, rejectLegacyChatWrite } from '@neuprose/electron-utils'
import { createHash, randomUUID } from 'node:crypto'
import {
  registerAgentWorkspaceIpc,
  fenceAgentWorkspaceAuthority,
  requireAgentWorkspaceFence,
  agentWorkspaceBinding,
} from '../../../../packages/electron-utils/src/agent-workspace-main'
import {
  prepareNativeSaveIdentity,
  reserveNativeDocumentSave,
  type PreparedAgentNativeSave,
} from '../../../../packages/electron-utils/src/agent-native-save-main'
import type { AgentNativeSaveCapture } from '../../../../packages/electron-utils/src/agent-workspace-save-wire'
import {
  createReadStream,
  existsSync,
  mkdirSync,
  readFileSync,
  renameSync,
  statSync,
  unlinkSync,
  writeFileSync,
} from 'node:fs'
import {
  copyFile,
  mkdir,
  mkdtemp,
  open,
  readFile,
  readdir,
  rm,
  stat,
  writeFile,
} from 'node:fs/promises'
import { isBoundCsvSheet, sameCsvTarget } from './csv-digest'
import { ImportRegistry } from './import-registry'
import { createServer } from 'node:http'
import { basename, dirname, isAbsolute, join } from 'node:path'

import {
  app,
  BrowserWindow,
  desktopCapturer,
  dialog,
  ipcMain,
  Menu,
  net,
  screen,
  session as electronSession,
  shell,
  systemPreferences,
  webContents,
  WebContentsView,
} from 'electron'
import type {
  IpcMainInvokeEvent,
  MenuItemConstructorOptions,
  OpenDialogOptions,
  SaveDialogOptions,
  WebContents,
} from 'electron'
import { z } from 'zod'
import {
  decryptOoxml,
  encryptOoxml,
  isCfbFile,
  isEncryptedOoxml,
  appMenuLabels,
  appMenuTemplate,
  buildPrintableHtml,
  configuredDefaultSaveDir,
  contextMenuLabels,
  fetchRemoteImage,
  installContextMenu,
  installNavigationGuard,
  isHeadlessMode,
  printHtmlToPdf,
  safeExternalUrl,
  showOpenDialogWithMemory,
  showSaveDialogWithMemory,
  helpMenuTemplate,
  viewMenuTemplate,
  windowMenuTemplate,
  settingsMenuItem,
  installRendererProtocol,
  registerRendererScheme,
  rendererUrl,
  recoveryCopyDiskNewer,
  configuredAuthorName,
  readLegacyImportSkip,
  writeLegacyImportSkip,
} from '@neuprose/electron-utils'
import { createMainProcessProxyDispatcher } from '@neuprose/electron-utils/main-proxy'
import { fetchRemoteTable } from '@neuprose/electron-utils/remote-table'
import { createI18n, getUiLang, normalizeLang, setUiLang } from '@neuprose/i18n'
import { ProjectStore } from '@neuprose/project-store'

import {
  activeProvider,
  setAiUserAgent,
  setRescueFetch,
  type AiSettings,
} from '@neuprose/ai-provider'
import { shutdownCodexAppServers } from '@neuprose/ai-provider/codex-app-server'
import { decodeCsvBuffer } from '@neuprose/xlsx-gateway/gateway/csv-import'
import type { CsvImportProgress } from '@neuprose/xlsx-gateway/gateway/csv-import'
import { delimitedImportLimit } from './csv-import-limit'
import {
  csvToXlsxBufferForOpen,
  sheetCsvToXlsxBuffer,
} from '@neuprose/xlsx-gateway/gateway/csv-import-xlsx'
import {
  webSearchTool,
  imageSearchTool,
  generateImageTool,
  localMediaRoots,
} from '@neuprose/ai-search'
import { parseFileToText } from '@neuprose/file-parse'
import type { CellEdit, SheetStructuralOps } from '@neuprose/xlsx-gateway/gateway/xlsx-gateway'
import {
  readArchiveEntriesText,
  readArchiveEntryText,
  saveWorkbookViaSidecar,
  type ArchiveClient,
} from '@neuprose/xlsx-gateway/gateway/xlsx-package-io'
import {
  connectionSourceOf,
  refreshableQueriesOf,
} from '@neuprose/xlsx-gateway/gateway/xlsx-connection-refresh'
import type { PartReader } from '@neuprose/xlsx-gateway/gateway/xlsx-connections'
import { parsePivotDefinition } from '@neuprose/xlsx-gateway/gateway/xlsx-pivot'
import { parseSlicerState } from '@neuprose/xlsx-gateway/gateway/xlsx-slicer'
import { listWorkbookQueries } from '@neuprose/xlsx-gateway/gateway/xlsx-connections'
import type { SheetEditPlan } from '@neuprose/xlsx-gateway/gateway/xlsx-sheets'
import { manifestNamesSchema, readWorkbookRedactionPart } from './workbook-redactions'
import type {
  AttachmentAddResult,
  AttachmentImageResult,
  AttachmentMeta,
  AttachmentReadResult,
  WorkbookFile,
} from '../shared/desktop-api'
import {
  ATTACHMENT_IMAGE_EXTS,
  aiSettingsInputSchema,
  workbookFileSchema,
  workbookFormulaCellsRequestSchema,
  workbookRowOutlineResultSchema,
  workbookFormulaCellsResultSchema,
  workbookFindCellsRequestSchema,
  workbookFindCellsResultSchema,
  workbookRecalcRequestSchema,
  workbookRecalcResultSchema,
  workbookPickSelectionSchema,
  externalLinksRequestSchema,
  externalLinksResultSchema,
  externalLinksUpdateResultSchema,
  externalLinkRevealRequestSchema,
  workbookMediaRequestSchema,
  workbookMediaResultSchema,
  workbookConnectionsRequestSchema,
  workbookConnectionsResultSchema,
  workbookPivotRequestSchema,
  workbookRefreshRequestSchema,
  workbookRefreshResultSchema,
  workbookRedactionsRequestSchema,
  workbookRedactionsResultSchema,
  workbookQueriesRequestSchema,
  workbookQueriesResultSchema,
  localImageRequestSchema,
  localImageResultSchema,
  screenCaptureRequestSchema,
  screenCaptureResultSchema,
  screenSourcesResultSchema,
  workbookPivotDefinitionSchema,
  workbookCreateDocumentRequestSchema,
  workbookExportCsvRequestSchema,
  workbookExportPdfRequestSchema,
  printerInfoSchema,
  workbookRangeRequestSchema,
  workbookRangeResultSchema,
  workbookSaveEditsAbortSchema,
  workbookSaveEditsBeginSchema,
  saveEditsChunkArraySchema,
  workbookSaveEditsChunkSchema,
  workbookSaveRequestSchema,
  workbookSlicerStateRequestSchema,
  workbookSlicerStateResultSchema,
  type WorkbookCreateDocumentResult,
  type WorkbookSaveRequest,
} from '../shared/desktop-api'
import { IPC_CHANNELS } from '../shared/ipc-channels'
import { atomicWriteFile, atomicWriteVia } from './atomic-write'
import { closeGuardDecision, ShutdownLatch } from './close-guard'
import { SaveEditsTransferStore } from './save-edits-transfer'
import { exportPdf, printWorkbook, renderAgentPdf } from './pdf-export'
import { allowsAutomaticWorkbookRecovery } from './recovery-policy'
import {
  setSystemShortDate,
  shortDatePatternForSystemLocale,
} from '@neuprose/xlsx-gateway/shared/short-date'
import {
  cleanupExpiredPastedFiles,
  cleanupImportTempDirectory,
  cleanupSessionResources,
} from './temp-files'
import { XlsxSidecarClient } from './xlsx-sidecar-client'
import { sessionAfterRename } from './session-rename'

const tMain = createI18n({
  zh: {
    filterSpreadsheets: '电子表格',
    filterXlsx: 'Excel 工作簿',
    filterXlsm: 'Excel 启用宏的工作簿',
    odsImportMsg: '转换 .{ext} 工作簿？',
    odsImportDetail:
      'Neuprose 只编辑 .xlsx，不编辑 ODF。数值、公式和日期会被转换过来（公式改写为 Excel 语法，无法安全改写的只保留它的当前结果）；图片、合并单元格和列宽行高会一并带过来；边框等样式和图表不会保留。原文件不会被修改，转换出的副本首次保存时另存为 .xlsx。',
    odsImportConvertBtn: '转换并打开',
    importSkipConfirm: '下次直接转换，不再提示',
    dlgAddAttachment: '添加附件',
    filterSupported: '支持的文件',
    filterAll: '所有文件',
    errUnsupportedExt: '暂不支持 .{ext} 类型',
    errNotFile: '不是文件',
    errTooLarge: '超过 {mb}MB 上限',
    errImageTooLarge: '图片超过 5MB 上限',
    errUnreadable: '无法读取',
    errFileTooLarge: '文件超过大小上限',
    errParseFailed: '文件解析失败',
    errImageNoText: '图片附件不提供文本,已作为图像随用户消息发送,直接看图即可',
    errNotImage: '不是支持的图片类型',
    errNoApiKey: '未配置 {provider} 的 API Key',
    errAiRegion: '该模型的厂商不向当前地区提供服务，请换一个模型或切换网络',
    errAiBusy: 'AI 服务当前繁忙，请稍后重试',
    errNoModel: '未配置模型名称',
    errImgAbsPath: '图片路径必须是绝对路径。',
    errImgNotFound: '找不到图片文件: {path}',
    errImgTooLarge20: '图片超过 20MB,不支持插入。',
    errImgBadType: '该文件不是 PNG/JPEG/GIF 图片。',
    errDiskChanged: '工作簿在打开后被磁盘上的改动覆盖——请改用另存为。',
    autosaveFoundTitle: '发现自动恢复版本',
    autosaveDiskNewer: '注意：此恢复副本保存后，磁盘上的文件又被修改过。恢复将替换这些较新的更改。',
    autosaveFoundBody:
      '上次会话有未保存的更改。要恢复自动保存的版本吗?恢复后,保存将直接覆盖原文件。',
    autosaveRestore: '恢复',
    autosaveDiscard: '放弃',
    menuFile: '文件',
    menuOpenWorkbook: '打开工作簿…',
    menuSave: '保存',
    menuSaveAs: '另存为…',
    menuExportPdf: '导出 PDF…',
    menuPrint: '打印…',
    menuClose: '关闭',
    menuQuit: '退出',
    menuEdit: '编辑',
    menuUndo: '撤销',
    menuRedo: '重做',
    closeUnsavedMsg: '有 {count} 处未保存的修改',
    closeUnsavedDetail: '不保存直接关闭,这些修改将丢失。',
    btnDontSave: '不保存',
    btnCancel: '取消',
    csvSaveAsNotice: 'CSV 格式不保留样式等格式修改——另存为 .xlsx 可保留全部内容。',
    menuExportCsv: '导出 CSV…',
    filterCsv: 'CSV (逗号分隔)',
    csvFormulaLossMsg: '当前工作表包含公式,CSV 格式无法保留。',
    csvFormulaLossDetail: 'CSV 只保留纯文本值——公式会被替换为当前计算结果,格式也会丢失。',
    csvKeepXlsxBtn: '另存为 .xlsx',
    csvContinueBtn: '继续保存为 CSV',
    csvActiveSheetOnlyNotice: 'CSV 文件只包含一张工作表——只会导出当前工作表“{name}”。',
    csvKeepFormatMsg: '继续以 CSV 格式保存吗?',
    csvKeepFormatDetail:
      'CSV 只保留单张工作表的纯文本值——公式、格式和其他工作表不会存入 .csv 文件。',
  },
  en: {
    filterSpreadsheets: 'Spreadsheets',
    filterXlsx: 'Excel Workbooks',
    filterXlsm: 'Excel Macro-Enabled Workbooks',
    odsImportMsg: 'Convert this .{ext} workbook?',
    odsImportDetail:
      'Neuprose edits .xlsx, not ODF. Values, formulas and dates carry over (formulas are rewritten into Excel syntax, and any that cannot be rewritten safely keeps its current result). Pictures, merged cells, column widths and row heights come along too; other styling such as borders, and charts, are not carried over. The original file is never changed; the converted copy saves as .xlsx the first time you save.',
    odsImportConvertBtn: 'Convert and open',
    importSkipConfirm: 'Convert without asking next time',
    dlgAddAttachment: 'Add Attachments',
    filterSupported: 'Supported Files',
    filterAll: 'All Files',
    errUnsupportedExt: '.{ext} files are not supported',
    errNotFile: 'not a file',
    errTooLarge: 'exceeds the {mb}MB limit',
    errImageTooLarge: 'image exceeds the 5MB limit',
    errUnreadable: 'cannot be read',
    errFileTooLarge: 'File exceeds the size limit',
    errParseFailed: 'Failed to parse file',
    errImageNoText: 'Image attachments have no text; the image is sent along with the user message',
    errNotImage: 'not a supported image type',
    errNoApiKey: 'No API key configured for {provider}',
    errAiRegion:
      "This model's provider does not serve your current region — pick another model or change your network",
    errAiBusy: 'The AI service is busy right now — please try again in a moment',
    errNoModel: 'No model name configured',
    errImgAbsPath: 'Image path must be absolute.',
    errImgNotFound: 'Image file not found: {path}',
    errImgTooLarge20: 'Image exceeds 20MB and cannot be inserted.',
    errImgBadType: 'The file is not a PNG/JPEG/GIF image.',
    errDiskChanged: 'The workbook changed on disk after it was opened — use Save As instead.',
    autosaveFoundTitle: 'Recovered version found',
    autosaveDiskNewer:
      'Note: the file on disk was modified after this recovery copy was saved. Restoring replaces those newer changes.',
    autosaveFoundBody:
      'There are unsaved changes from your last session. Restore the autosaved version? Saving after a restore overwrites the original file.',
    autosaveRestore: 'Restore',
    autosaveDiscard: 'Discard',
    menuFile: 'File',
    menuOpenWorkbook: 'Open Workbook…',
    menuSave: 'Save',
    menuSaveAs: 'Save As…',
    menuExportPdf: 'Export PDF…',
    menuPrint: 'Print…',
    menuClose: 'Close',
    menuQuit: 'Quit',
    menuEdit: 'Edit',
    menuUndo: 'Undo',
    menuRedo: 'Redo',
    closeUnsavedMsg: '{count} unsaved change(s)',
    closeUnsavedDetail: 'Your changes will be lost if you close without saving.',
    btnDontSave: "Don't Save",
    btnCancel: 'Cancel',
    csvSaveAsNotice: "CSV files can't keep formatting — saving as .xlsx keeps all your changes.",
    menuExportCsv: 'Export CSV…',
    filterCsv: 'CSV (Comma delimited)',
    csvFormulaLossMsg: 'This sheet contains formulas that CSV cannot keep.',
    csvFormulaLossDetail:
      'CSV keeps plain values only — formulas are flattened to their current results, and formatting is lost.',
    csvKeepXlsxBtn: 'Save as .xlsx',
    csvContinueBtn: 'Continue as CSV',
    csvActiveSheetOnlyNotice:
      'CSV files hold a single sheet — only the active sheet "{name}" will be exported.',
    csvKeepFormatMsg: 'Keep saving in CSV format?',
    csvKeepFormatDetail:
      'CSV keeps plain values of a single sheet only — formulas, formatting, and any additional sheets are not saved to the .csv file.',
  },
  'zh-TW': {
    filterSpreadsheets: '電子試算表',
    filterXlsx: 'Excel 活頁簿',
    filterXlsm: 'Excel 啟用巨集的活頁簿',
    odsImportMsg: '轉換這個 .{ext} 工作簿？',
    odsImportDetail:
      'Neuprose 只編輯 .xlsx，不編輯 ODF。數值、公式與日期會被轉換（公式改寫為 Excel 語法，無法安全改寫的僅保留其目前結果）；圖片、合併儲存格與欄寬列高會一併帶入；框線等其他樣式與圖表不會保留。原始檔案不會被修改，轉換後的複本第一次儲存時會另存為 .xlsx。',
    odsImportConvertBtn: '轉換並開啟',
    importSkipConfirm: '下次直接轉換，不再提示',
    dlgAddAttachment: '新增附件',
    filterSupported: '支援的檔案',
    filterAll: '所有檔案',
    errUnsupportedExt: '暫不支援 .{ext} 類型',
    errNotFile: '不是檔案',
    errTooLarge: '超過 {mb}MB 上限',
    errImageTooLarge: '圖片超過 5MB 上限',
    errUnreadable: '無法讀取',
    errFileTooLarge: '檔案超過大小上限',
    errParseFailed: '檔案解析失敗',
    errImageNoText: '圖片附件不提供文字,已作為影像隨使用者訊息傳送,直接看圖即可',
    errNotImage: '不是支援的圖片類型',
    errNoApiKey: '未設定 {provider} 的 API Key',
    errAiRegion: '該模型的廠商不向目前地區提供服務，請換一個模型或切換網路',
    errAiBusy: 'AI 服務目前繁忙，請稍後重試',
    errNoModel: '未設定模型名稱',
    errImgAbsPath: '圖片路徑必須是絕對路徑。',
    errImgNotFound: '找不到圖片檔案: {path}',
    errImgTooLarge20: '圖片超過 20MB,不支援插入。',
    errImgBadType: '該檔案不是 PNG/JPEG/GIF 圖片。',
    errDiskChanged: '活頁簿在開啟後被磁碟上的變更覆蓋——請改用另存新檔。',
    autosaveFoundTitle: '發現自動復原版本',
    autosaveDiskNewer: '注意：此復原副本儲存後，磁碟上的檔案又被修改過。復原將取代這些較新的變更。',
    autosaveFoundBody:
      '上次工作階段有未儲存的變更。要復原自動儲存的版本嗎?復原後,儲存將直接覆寫原檔案。',
    autosaveRestore: '復原',
    autosaveDiscard: '放棄',
    menuFile: '檔案',
    menuOpenWorkbook: '開啟活頁簿…',
    menuSave: '儲存',
    menuSaveAs: '另存新檔…',
    menuExportPdf: '匯出 PDF…',
    menuPrint: '列印…',
    menuClose: '關閉',
    menuQuit: '結束',
    menuEdit: '編輯',
    menuUndo: '復原',
    menuRedo: '重做',
    closeUnsavedMsg: '有 {count} 處未儲存的修改',
    closeUnsavedDetail: '不儲存直接關閉,這些修改將遺失。',
    btnDontSave: '不儲存',
    btnCancel: '取消',
    csvSaveAsNotice: 'CSV 格式不保留樣式等格式修改——另存為 .xlsx 可保留全部內容。',
    menuExportCsv: '匯出 CSV…',
    filterCsv: 'CSV (逗號分隔)',
    csvFormulaLossMsg: '目前工作表包含公式,CSV 格式無法保留。',
    csvFormulaLossDetail: 'CSV 只保留純文字值——公式會被取代為目前計算結果,格式也會遺失。',
    csvKeepXlsxBtn: '另存為 .xlsx',
    csvContinueBtn: '繼續儲存為 CSV',
    csvActiveSheetOnlyNotice: 'CSV 檔案只包含一張工作表——只會匯出目前工作表「{name}」。',
    csvKeepFormatMsg: '要繼續以 CSV 格式儲存嗎?',
    csvKeepFormatDetail: 'CSV 只保留單張工作表的純值——公式、格式和其他工作表不會存入 .csv 檔案。',
  },
})
const tm = (key: Parameters<typeof tMain>[1], params?: Parameters<typeof tMain>[2]) =>
  tMain(getUiLang(), key, params)

interface SessionInfo {
  readonly committedNeedsReopen?: string
  readonly committedPath?: string
  readonly path: string

  readonly snapshotPath: string

  readonly password?: string

  readonly sha256: string
  readonly sheetNames: ReadonlyMap<string, string>
  readonly automaticRecoveryDisabled: boolean

  readonly suggestSaveAs?: string

  readonly unsavedNew?: boolean

  readonly csvImport?: boolean

  readonly csvSourcePath?: string

  readonly csvSourceSha?: string

  readonly importTempDir?: string

  readonly restoreTarget?: string

  readonly restoreTargetSha?: string

  readonly emptySource?: boolean
}

export interface SheetsAiHostDocumentRequest {
  type: 'docx' | 'pdf' | 'md' | 'html'
  title: string
  content: string
}

interface SheetsRuntimeConfig {

  preloadPath: string

  rendererUrl?: string | undefined

  rendererFile: string

  sidecarPath?: string | undefined

  openGeneratedPath?: (path: string) => boolean

  createDocument?: (request: SheetsAiHostDocumentRequest) => Promise<WorkbookCreateDocumentResult>
}

let runtime: SheetsRuntimeConfig = {
  preloadPath: join(__dirname, '../preload/index.js'),
  rendererUrl: process.env.ELECTRON_RENDERER_URL,
  rendererFile: join(__dirname, '../renderer/index.html'),
  createDocument: createStandaloneSheetsDocument,
}

export function configureSheetsRuntime(config: SheetsRuntimeConfig): void {
  runtime = config
}

function openGeneratedFile(path: string): void {

  if (isHeadlessMode()) return
  try {
    if (runtime.openGeneratedPath?.(path)) return
  } catch (err) {
    console.warn('[sheets] Failed to open generated file:', err)
  }
  shell.showItemInFolder(path)
}

export function sanitizeGeneratedFileBase(title: string): string {
  const cleaned = String(title ?? '')
    // eslint-disable-next-line no-control-regex -- generated file names must reject controls
    .replace(/[/\\:*?"<>|\u0000-\u001f]/g, '_')
    .trim()
    .slice(0, 80)
    .trim()
  return cleaned && cleaned !== '.' && cleaned !== '..' ? cleaned : 'Untitled'
}

export function uniquePathIn(dir: string, fileName: string): string {
  const dot = fileName.lastIndexOf('.')
  const base = dot > 0 ? fileName.slice(0, dot) : fileName
  const ext = dot > 0 ? fileName.slice(dot) : ''
  let candidate = join(dir, fileName)
  for (let i = 2; existsSync(candidate); i++) candidate = join(dir, `${base}-${i}${ext}`)
  return candidate
}

async function createStandaloneSheetsDocument(
  request: SheetsAiHostDocumentRequest,
): Promise<WorkbookCreateDocumentResult> {
  if (request.type === 'docx') {
    return { ok: false, error: 'Creating DOCX files requires the Neuprose shell or Docs app.' }
  }
  const title = sanitizeGeneratedFileBase(request.title)
  try {
    if (request.type === 'pdf') {
      const bytes = await printHtmlToPdf(
        buildPrintableHtml(title, request.content),
        () =>
          new BrowserWindow({ show: false, webPreferences: { sandbox: true, javascript: false } }),
      )
      const path = uniquePathIn(configuredDefaultSaveDir(app), `${title}.pdf`)
      await writeFile(path, bytes)
      openGeneratedFile(path)
      return { ok: true, path }
    }
    const path = uniquePathIn(configuredDefaultSaveDir(app), `${title}.${request.type}`)
    await writeFile(path, request.content, 'utf8')
    openGeneratedFile(path)
    return { ok: true, path }
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) }
  }
}

let mainWindow: BrowserWindow | null = null
let sidecar: XlsxSidecarClient | null = null

let sheetsShellWindow: BrowserWindow | null = null
export function setSheetsShellWindow(win: BrowserWindow | null): void {
  sheetsShellWindow = win
}

let hostWindowHook: ((wc: WebContents) => BrowserWindow | undefined) | null = null
export function setSheetsHostWindowHook(
  fn: ((wc: WebContents) => BrowserWindow | undefined) | null,
): void {
  hostWindowHook = fn
}

let activateTabHook: ((wcId: number) => void) | null = null
export function setSheetsActivateTabHook(fn: ((wcId: number) => void) | null): void {
  activateTabHook = fn
}

function hostWindowFor(wc: WebContents): BrowserWindow | undefined {
  const own = hostWindowHook?.(wc) ?? BrowserWindow.fromWebContents(wc)
  if (own && !own.isDestroyed()) return own
  return sheetsShellWindow && !sheetsShellWindow.isDestroyed() ? sheetsShellWindow : undefined
}

interface SheetsTabSession {
  readonly webContents: WebContents
  readonly client: XlsxSidecarClient
  readonly sessions: Map<string, SessionInfo>

  readonly saveTransfers: SaveEditsTransferStore

  currentPath: string | null
}

const MAX_REMOTE_IMAGE_BYTES = 20 * 1024 * 1024

const pendingImports = new ImportRegistry()

const sheetsTabs = new Map<number, SheetsTabSession>()
export function sheetsOpenedSourceSha256(wcId: number, path: string): string | undefined {
  const entry = sheetsTabs.get(wcId)
  if (entry?.currentPath !== path) return undefined
  const sessions = [...entry.sessions.values()].filter(session => !session.committedNeedsReopen &&
    !session.restoreTarget && !session.unsavedNew && (session.csvSourcePath ?? session.path) === path)
  const session = sessions.length === 1 ? sessions[0] : undefined
  return session?.csvImport ? session.csvSourceSha : session?.sha256
}
export function sheetsFilePath(webContentsId: number, openingPath?: string): string | undefined {
  const entry = sheetsTabs.get(webContentsId),
    current = entry?.currentPath ?? openingPath
  if (
    !current ||
    unsavedNewWorkbooks.has(current) ||
    [...(entry?.sessions.values() ?? [])].some(
      (session) => session.unsavedNew && session.path === current,
    )
  )
    return undefined
  return current
}
let activeSheetsWebContents: WebContents | null = null
let pastedTempCleanupStarted = false

function startPastedTempCleanup(): void {
  if (pastedTempCleanupStarted) return
  pastedTempCleanupStarted = true
  void cleanupExpiredPastedFiles(app.getPath('temp'))
}

function sessionFor(event: IpcMainInvokeEvent): SheetsTabSession {
  const entry = sheetsTabs.get(event.sender.id)
  if (!entry) throw new Error('Untrusted IPC sender.')
  return entry
}

function isConnectionWalkPart(name: string): boolean {
  return (
    name === 'xl/connections.xml' ||
    name === 'xl/workbook.xml' ||
    name === 'xl/_rels/workbook.xml.rels' ||
    name.startsWith('xl/tables/') ||
    name.startsWith('xl/queryTables/') ||
    /^xl\/worksheets\/_rels\/[^/]+\.rels$/.test(name)
  )
}

async function connectionPartReader(
  client: ArchiveClient,
  snapshotPath: string,
): Promise<PartReader> {
  const manifest = z
    .object({ entries: z.array(z.object({ name: z.string() })) })
    .parse(await client.archiveManifest(snapshotPath))
  const wanted = manifest.entries.map((entry) => entry.name).filter(isConnectionWalkPart)
  const texts = await readArchiveEntriesText(client, snapshotPath, wanted)
  return async (path) => texts.get(path)
}

function sheetsMediaRoots(wcId: number): string[] {
  const tab = sheetsTabs.get(wcId)
  const workbookDirs = tab ? [...tab.sessions.values()].map((s) => dirname(s.path)) : []
  return localMediaRoots(...workbookDirs, join(app.getPath('temp'), 'neuprose-pasted'))
}

function resolveTransferredEdits(
  entry: SheetsTabSession,
  request: WorkbookSaveRequest,
): WorkbookSaveRequest {
  if (request.editsTransferId === undefined) return request
  if (request.edits.length > 0) throw new Error('Save request mixes inline and transferred edits.')
  const edits = entry.saveTransfers.take(request.editsTransferId, request.sessionId)
  return { ...request, edits }
}

function dialogParent(event: IpcMainInvokeEvent): BrowserWindow | undefined {
  return hostWindowFor(event.sender)
}

async function openFileDialog(event: IpcMainInvokeEvent, options: OpenDialogOptions) {
  return showOpenDialogWithMemory(dialog, dialogParent(event), options)
}

async function saveFileDialog(event: IpcMainInvokeEvent, options: SaveDialogOptions) {

  return showSaveDialogWithMemory(dialog, dialogParent(event), options, () =>
    configuredDefaultSaveDir(app),
  )
}

const WORKBOOK_EXTS = new Set(['xlsx', 'xlsm', 'xls', 'csv', 'tsv', 'ods', 'ots'])
const WORKBOOK_FILTER_EXTENSIONS = [...WORKBOOK_EXTS]

const crashNotifiedClients = new WeakSet<XlsxSidecarClient>()

function broadcastSidecarCrash(client: XlsxSidecarClient): void {
  for (const entry of sheetsTabs.values()) {
    if (entry.client !== client) continue
    if (entry.webContents.isDestroyed()) continue
    entry.webContents.send(IPC_CHANNELS.sidecarCrashed)
  }
}

function registerSheetsSession(webContents: WebContents, client: XlsxSidecarClient): void {
  startPastedTempCleanup()
  if (!crashNotifiedClients.has(client)) {
    crashNotifiedClients.add(client)
    client.onProcessExit(() => broadcastSidecarCrash(client))
  }
  sheetsTabs.set(webContents.id, {
    webContents,
    client,
    sessions: new Map(),
    saveTransfers: new SaveEditsTransferStore(),
    currentPath: null,
  })
  activeSheetsWebContents = webContents
  webContents.once('destroyed', () => {
    const entry = sheetsTabs.get(webContents.id)
    sheetsTabs.delete(webContents.id)
    if (entry) {

      entry.saveTransfers.dispose()
      void closeAllSessions(entry)
    }
    if (activeSheetsWebContents === webContents) activeSheetsWebContents = null
  })
}

export function getSheetsWindow(): BrowserWindow | null {
  return mainWindow
}

export function getActiveSheetsWebContents(): WebContents | null {
  return activeSheetsWebContents
}

export function setActiveSheetsWebContents(wc: WebContents | null): void {
  activeSheetsWebContents = wc
}

export function sheetsFileRenamed(wc: WebContents, oldPath: string, newPath: string): void {

  const stem = (p: string) => basename(p).replace(/ \(\d+\)(?=\.[^.]+$)/, '')
  if (untitledWorkbookPaths.delete(oldPath) && stem(newPath) === stem(oldPath)) {
    untitledWorkbookPaths.add(newPath)
  }
  const entry = sheetsTabs.get(wc.id)
  if (!entry) return
  let matched = false
  for (const [id, session] of entry.sessions) {

    let renamed = sessionAfterRename(session, oldPath, newPath)
    if (renamed === null) continue

    if (session.unsavedNew && session.path === oldPath && session.suggestSaveAs !== undefined) {
      const suggested = join(dirname(session.suggestSaveAs), basename(newPath))
      if (
        suggested !== session.suggestSaveAs &&
        !existsSync(suggested) &&
        !sheetsSuggestedPathTaken(suggested) &&
        retargetUnsavedNewRecovery(session.suggestSaveAs, suggested)
      )
        renamed = { ...renamed, suggestSaveAs: suggested }
    }
    entry.sessions.set(id, renamed)
    matched = true
  }
  if (matched) wc.send(IPC_CHANNELS.workbookRenamed, basename(newPath))
}

const untitledWorkbookPaths = new Set<string>()
export function markSheetsUntitledPath(path: string): void {
  untitledWorkbookPaths.add(path)
}

const unsavedNewWorkbooks = new Map<string, { suggestSaveAs: string; tempDir: string }>()

export function sheetsSuggestedPathTaken(path: string): boolean {
  for (const pending of unsavedNewWorkbooks.values())
    if (pending.suggestSaveAs === path) return true
  for (const tab of sheetsTabs.values())
    for (const session of tab.sessions.values()) if (session.suggestSaveAs === path) return true
  return readUnsavedNewIndex().includes(path)
}

export function markSheetsUnsavedNew(
  openPath: string,
  suggestSaveAs: string,
  tempDir: string,
): void {
  unsavedNewWorkbooks.set(openPath, { suggestSaveAs, tempDir })
}

export function unmarkSheetsUnsavedNew(openPath: string): void {
  unsavedNewWorkbooks.delete(openPath)
}

const mcpWritablePaths = new Map<number, Set<string>>()

export function authorizeMcpSheetWrite(wcId: number, filePath: string): void {
  const set = mcpWritablePaths.get(wcId) ?? new Set<string>()
  set.add(filePath)
  mcpWritablePaths.set(wcId, set)
}

function canMcpSheetWrite(wcId: number, filePath: string): boolean {
  return mcpWritablePaths.get(wcId)?.has(filePath) === true
}

function sanitizeAutoRenameBase(raw: string): string | null {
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

let workbookOpenedHook: ((wc: WebContents, path: string) => void) | null = null
export function setSheetsWorkbookOpenedHook(
  fn: ((wc: WebContents, path: string) => void) | null,
): void {
  workbookOpenedHook = fn
}

export function sendSheetsMenuAction(
  action: 'open' | 'save' | 'save-as' | 'print' | 'export-pdf' | 'export-csv' | 'undo' | 'redo',
): void {
  activeSheetsWebContents?.send(IPC_CHANNELS.menuAction, action)
}

export function nudgeQueuedWorkbook(contents: WebContents): void {
  contents.send(IPC_CHANNELS.menuAction, 'open')
}

function userDataPath(...parts: string[]): string {
  return join(app.getPath('userData'), ...parts)
}
const APP_SETTINGS_PATH = () => join(app.getPath('userData'), 'app-settings.json')

const recoveryDir = () => userDataPath('sheets-autosave')
const recoveryPathFor = (filePath: string) =>
  join(recoveryDir(), `${createHash('sha1').update(filePath).digest('hex').slice(0, 16)}.xlsx`)

function clearWorkbookRecovery(filePath: string): void {
  try {
    unlinkSync(recoveryPathFor(filePath))
  } catch {

  }
}

const unsavedNewIndexPath = () => join(recoveryDir(), 'unsaved-new.json')

function readUnsavedNewIndex(): string[] {
  const list = readJson<unknown>(unsavedNewIndexPath(), [])
  return Array.isArray(list) ? list.filter((p): p is string => typeof p === 'string') : []
}

function writeUnsavedNewIndex(list: string[]): void {
  try {
    mkdirSync(recoveryDir(), { recursive: true })
    writeFileSync(unsavedNewIndexPath(), JSON.stringify(list))
  } catch (error) {
    console.warn('[sheets] unsaved-new index write failed:', error)
  }
}

function rememberUnsavedNewRecovery(suggestSaveAs: string): void {
  const list = readUnsavedNewIndex()
  if (!list.includes(suggestSaveAs)) writeUnsavedNewIndex([...list, suggestSaveAs])
}

function forgetUnsavedNewRecovery(suggestSaveAs: string): void {
  clearWorkbookRecovery(suggestSaveAs)
  const list = readUnsavedNewIndex()
  if (list.includes(suggestSaveAs)) writeUnsavedNewIndex(list.filter((p) => p !== suggestSaveAs))
}

export function pendingUnsavedNewRecoveries(): string[] {
  const live = readUnsavedNewIndex().filter((p) => existsSync(recoveryPathFor(p)))
  writeUnsavedNewIndex(live)
  return live
}

function retargetUnsavedNewRecovery(from: string, to: string): boolean {
  if (!pendingUnsavedNewRecoveryFor(from)) return true
  try {
    renameSync(recoveryPathFor(from), recoveryPathFor(to))
    rememberUnsavedNewRecovery(to)
    forgetUnsavedNewRecovery(from)
    return true
  } catch (err) {
    console.warn('[sheets] recovery copy rename failed:', err)
    return false
  }
}

function pendingUnsavedNewRecoveryFor(suggestSaveAs: string): string | null {
  const copy = recoveryPathFor(suggestSaveAs)
  return readUnsavedNewIndex().includes(suggestSaveAs) && existsSync(copy) ? copy : null
}

type RecoveryChoice = 'restore' | 'discard' | 'dismissed'

const recoveryPromptWaiters = new Map<number, (choice: RecoveryChoice) => void>()

function promptRecoveryRestore(
  contents: WebContents,
  filePath: string,
  recoveryPath: string,
  onDisk = true,
): Promise<RecoveryChoice> {
  return new Promise((resolve) => {
    let savedAtMs = Date.now()
    try {
      savedAtMs = statSync(recoveryPath).mtimeMs
    } catch {

    }
    const settle = (choice: RecoveryChoice): void => {
      recoveryPromptWaiters.delete(contents.id)
      contents.removeListener('destroyed', onDestroyed)
      resolve(choice)
    }
    const onDestroyed = (): void => settle('dismissed')
    recoveryPromptWaiters.set(contents.id, settle)
    contents.once('destroyed', onDestroyed)
    contents.send(IPC_CHANNELS.recoveryPrompt, {
      title: tm('autosaveFoundTitle'),
      body: recoveryPromptBody(filePath, recoveryPath, onDisk),
      restoreLabel: tm('autosaveRestore'),
      discardLabel: tm('autosaveDiscard'),
      fileName: basename(filePath),
      savedAtMs,
    })
  })
}

async function promptRecoveryRestoreNative(
  filePath: string,
  recoveryPath: string,
  parent?: BrowserWindow | undefined,
  onDisk = true,
): Promise<RecoveryChoice> {
  const options = {
    type: 'question' as const,
    buttons: [tm('autosaveRestore'), tm('autosaveDiscard')],
    defaultId: 0,
    cancelId: 1,
    message: tm('autosaveFoundTitle'),
    detail: recoveryPromptBody(filePath, recoveryPath, onDisk),
  }
  const answer = parent
    ? await dialog.showMessageBox(parent, options)
    : await dialog.showMessageBox(options)
  return answer.response === 0 ? 'restore' : 'discard'
}

function pendingRecoveryFor(filePath: string): string | null {
  const copy = recoveryPathFor(filePath)
  try {
    return existsSync(copy) ? copy : null
  } catch {
    return null
  }
}

function recoveryPromptBody(filePath: string, recoveryPath: string, onDisk: boolean): string {
  const body = tm('autosaveFoundBody')

  if (!onDisk) return body
  try {
    return recoveryCopyDiskNewer(statSync(recoveryPath).mtimeMs, statSync(filePath).mtimeMs)
      ? `${body}\n\n${tm('autosaveDiskNewer')}`
      : body
  } catch {
    return body
  }
}

function readJson<T>(path: string, fallback: T): T {
  try {
    if (existsSync(path)) return JSON.parse(readFileSync(path, 'utf-8')) as T
  } catch {

  }
  return fallback
}

const SETTINGS_PATH = () => userDataPath('ai-settings.json')

const debugPort = app.isPackaged ? undefined : process.env.XLSX_DEBUG_PORT
if (debugPort) app.commandLine.appendSwitch('remote-debugging-port', debugPort)
let forcedWorkbookPath = app.isPackaged ? undefined : process.env.XLSX_OPEN_PATH

const queuedWorkbookPaths = new Map<number, string>()

export function queueWorkbookForView(contents: WebContents, path: string): void {
  queuedWorkbookPaths.set(contents.id, path)
  contents.once('destroyed', () => {
    queuedWorkbookPaths.delete(contents.id)
  })
}

export function hasActiveQueuedWorkbook(): boolean {
  return activeSheetsWebContents !== null && queuedWorkbookPaths.has(activeSheetsWebContents.id)
}

let pendingNewBlank = false

export function setSheetsNewBlank(): void {
  pendingNewBlank = true
}

function startCaptureServer(): void {
  if (!debugPort) return
  const server = createServer((request, response) => {
    const url = new URL(request.url ?? '/', 'http://127.0.0.1')
    if (url.pathname === '/open') {
      forcedWorkbookPath = url.searchParams.get('path') ?? undefined
      response.writeHead(200)
      response.end('ok')
      return
    }

    if (url.pathname === '/menu') {
      const action = url.searchParams.get('action')
      if (
        action === 'open' ||
        action === 'save' ||
        action === 'save-as' ||
        action === 'print' ||
        action === 'export-pdf' ||
        action === 'export-csv' ||
        action === 'undo' ||
        action === 'redo'
      ) {
        sendSheetsMenuAction(action)
        response.writeHead(200)
        response.end('ok')
      } else {
        response.writeHead(400)
        response.end('unknown action')
      }
      return
    }
    const webContents = getActiveSheetsWebContents()
    if (url.pathname !== '/capture' || !webContents) {
      response.writeHead(404)
      response.end()
      return
    }
    webContents
      .capturePage()
      .then((image) => {
        response.writeHead(200, { 'Content-Type': 'image/png' })
        response.end(image.toPNG())
      })
      .catch((error: unknown) => {
        response.writeHead(500)
        response.end(String(error))
      })
  })
  server.listen(Number(debugPort) + 1, '127.0.0.1')
}

const sidecarOpenResultSchema = workbookFileSchema.omit({
  sha256: true,
  readOnly: true,
})

export async function createSheetsWindow(
  options: { includeAiHandlers?: boolean } = {},
): Promise<BrowserWindow> {
  await getSessionSnapshotDirectory()
  const client = sidecar ?? new XlsxSidecarClient(resolveSidecarPath())
  sidecar = client
  client.start()
  const window = new BrowserWindow({
    width: 1440,
    height: 900,
    minWidth: 720,
    minHeight: 550,
    show: false,
    title: 'Neuprose Sheets',

    ...(process.platform === 'darwin' ? { titleBarStyle: 'hiddenInset' as const } : {}),
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      backgroundThrottling: false,
    },
  })
  mainWindow = window
  registerSheetsIpc()
  if (options.includeAiHandlers ?? true) registerSheetsAiIpc()
  if (options.includeAiHandlers ?? true) registerProjectIpc()
  registerSheetsSession(window.webContents, client)
  window.webContents.setWindowOpenHandler(() => ({ action: 'deny' }))
  window.webContents.on('will-navigate', (event) => event.preventDefault())
  if (!app.isPackaged) {
    window.webContents.on('console-message', (details) => {
      process.stderr.write(`[renderer:${details.level}] ${details.message}\n`)
    })
  }
  window.once('ready-to-show', () => window.show())
  standaloneQuit ??= createQuitCoordinator(app)
  standaloneQuit(window, async () => sheetsPendingEditCount(window.webContents.id) === 0 ||
    await requestSheetsClose(window.webContents, window))
  window.on('closed', () => {
    mainWindow = null
  })

  const url = rendererUrl(runtime.rendererUrl, 'sheets')
  grantInlineCompletion(window.webContents, 'prompt', url)
  await window.loadURL(url)
  return window
}

const headlessExportTargets = new Map<number, string>()

const headlessExportWaiters = new Map<number, (result: HeadlessSheetsReport) => void>()

interface HeadlessSheetsReport {
  ok: boolean
  error?: string
}

function failHeadlessExport(wcId: number, message: string): void {
  const settle = headlessExportWaiters.get(wcId)
  if (!settle) return
  headlessExportWaiters.delete(wcId)
  settle({ ok: false, error: message })
}

export async function exportSheetsPdfHeadless(
  input: string,
  outPath: string,
  timeoutMs = 600_000,
): Promise<void> {
  const client = sidecar ?? new XlsxSidecarClient(resolveSidecarPath())
  sidecar = client
  client.start()
  const win = new BrowserWindow({
    show: false,
    width: 1440,
    height: 900,
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      backgroundThrottling: false,
    },
  })
  registerSheetsIpc()
  registerSheetsSession(win.webContents, client)
  win.webContents.setWindowOpenHandler(() => ({ action: 'deny' }))
  win.webContents.on('will-navigate', (event) => event.preventDefault())
  const wcId = win.webContents.id
  queueWorkbookForView(win.webContents, input)
  headlessExportTargets.set(wcId, outPath)
  let timer: ReturnType<typeof setTimeout> | undefined
  try {
    const report = await new Promise<HeadlessSheetsReport>((resolve) => {
      headlessExportWaiters.set(wcId, resolve)
      win.webContents.on('render-process-gone', (_event, details) =>
        resolve({ ok: false, error: `sheets renderer stopped (${details.reason})` }),
      )
      timer = setTimeout(
        () => resolve({ ok: false, error: `sheets export timed out after ${timeoutMs}ms` }),
        timeoutMs,
      )
      void win.webContents.loadURL(rendererUrl(runtime.rendererUrl, 'sheets'))
    })
    if (!report.ok) throw new Error(report.error ?? 'sheets export failed')
  } finally {
    if (timer) clearTimeout(timer)
    headlessExportWaiters.delete(wcId)
    headlessExportTargets.delete(wcId)
    if (!win.isDestroyed()) win.destroy()
  }
}

export function createSheetsView(
  options: { includeAiHandlers?: boolean; openingWorkbook?: boolean } = {},
): WebContentsView {
  const client = sidecar ?? new XlsxSidecarClient(resolveSidecarPath())
  sidecar = client
  client.start()
  const view = new WebContentsView({
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      backgroundThrottling: false,
    },
  })
  registerSheetsIpc()
  if (options.includeAiHandlers ?? true) registerSheetsAiIpc()
  registerSheetsSession(view.webContents, client)
  view.webContents.setWindowOpenHandler(() => ({ action: 'deny' }))
  view.webContents.on('will-navigate', (event) => event.preventDefault())
  if (!app.isPackaged) {
    view.webContents.on('console-message', (details) => {
      process.stderr.write(`[renderer:${details.level}] ${details.message}\n`)
    })
  }

  const url = rendererUrl(runtime.rendererUrl, 'sheets', {
    mode: 'tab',
    ...(options.openingWorkbook ? { openingWorkbook: '1' } : {}),
  })
  grantInlineCompletion(view.webContents, 'prompt', url)
  void view.webContents.loadURL(url)
  return view
}

const ATTACHMENT_MAX_BYTES = 50 * 1024 * 1024

const ATTACHMENT_TEXT_EXTS = new Set([
  'txt',
  'md',
  'markdown',
  'csv',
  'tsv',
  'json',
  'yaml',
  'yml',
  'xml',
  'html',
  'htm',
  'log',
  'js',
  'ts',
  'tsx',
  'jsx',
  'py',
  'java',
  'c',
  'h',
  'cpp',
  'go',
  'rs',
  'rb',
  'sh',
  'sql',
  'css',
])

const ATTACHMENT_EXTS = new Set([
  ...ATTACHMENT_TEXT_EXTS,
  'doc',
  'docx',
  'pdf',
  'pptx',
  'ppt',
  'xlsx',
  'xlsm',
  'xls',
  ...ATTACHMENT_IMAGE_EXTS,
])

const ATTACHMENT_IMAGE_MIME: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  webp: 'image/webp',
}

const ATTACHMENT_IMAGE_MAX_BYTES = 5 * 1024 * 1024

const attachmentTextCache = new Map<string, { stamp: string; text: string }>()

function statAttachment(filePath: string): { meta?: AttachmentMeta; error?: string } {
  const name = basename(filePath)
  const ext = name.split('.').pop()?.toLowerCase() ?? ''
  if (!ATTACHMENT_EXTS.has(ext)) return { error: `${name}: ${tm('errUnsupportedExt', { ext })}` }
  try {
    const stat = statSync(filePath)
    if (!stat.isFile()) return { error: `${name}: ${tm('errNotFile')}` }
    if (stat.size > ATTACHMENT_MAX_BYTES) {
      return {
        error: `${name}: ${tm('errTooLarge', { mb: Math.round(ATTACHMENT_MAX_BYTES / 1024 / 1024) })}`,
      }
    }
    if (ATTACHMENT_IMAGE_EXTS.has(ext) && stat.size > ATTACHMENT_IMAGE_MAX_BYTES) {
      return { error: `${name}: ${tm('errImageTooLarge')}` }
    }
    return { meta: { path: filePath, name, ext, sizeBytes: stat.size } }
  } catch {
    return { error: `${name}: ${tm('errUnreadable')}` }
  }
}

function collectAttachments(paths: string[]): AttachmentAddResult {
  const accepted: AttachmentMeta[] = []
  const rejected: string[] = []
  for (const p of paths) {
    const { meta, error } = statAttachment(p)
    if (meta) accepted.push(meta)
    else if (error) rejected.push(error)
  }
  return { accepted, rejected }
}

let pastedImageSeq = 0
function savePastedImage(data: unknown, ext: unknown): string | null {
  const cleanExt = typeof ext === 'string' ? ext.toLowerCase() : ''
  if (!ATTACHMENT_IMAGE_EXTS.has(cleanExt)) return null
  const bytes =
    data instanceof ArrayBuffer
      ? Buffer.from(data)
      : ArrayBuffer.isView(data)
        ? Buffer.from(data.buffer, data.byteOffset, data.byteLength)
        : null
  if (!bytes || bytes.byteLength === 0) return null
  const dir = join(app.getPath('temp'), 'neuprose-pasted')
  mkdirSync(dir, { recursive: true })
  const stamp = new Date().toISOString().slice(0, 19).replace(/[-:]/g, '').replace('T', '-')
  const filePath = join(dir, `pasted-${stamp}-${++pastedImageSeq}.${cleanExt}`)
  writeFileSync(filePath, bytes)
  return filePath
}

async function extractAttachmentText(filePath: string): Promise<string> {
  const stat = statSync(filePath)
  const stamp = `${stat.mtimeMs}:${stat.size}`
  const cached = attachmentTextCache.get(filePath)
  if (cached && cached.stamp === stamp) return cached.text
  if (stat.size > ATTACHMENT_MAX_BYTES) throw new Error(tm('errFileTooLarge'))
  const parsed = await parseFileToText(filePath)
  if (!parsed.ok || parsed.kind !== 'text' || parsed.text == null) {
    throw new Error(parsed.error ?? tm('errParseFailed'))
  }
  attachmentTextCache.set(filePath, { stamp, text: parsed.text })

  if (attachmentTextCache.size > 8) {
    const oldest = attachmentTextCache.keys().next().value
    if (oldest) attachmentTextCache.delete(oldest)
  }
  return parsed.text
}

const pendingEditCounts = new Map<number, number>()
let standaloneQuit: ReturnType<typeof createQuitCoordinator> | undefined
const closeSaveWaiters = new RendererSaveQueue()
const trackedEditSenders = new Set<number>()

export function sheetsPendingEditCount(webContentsId: number): number {
  return pendingEditCounts.get(webContentsId) ?? 0
}

const shutdownLatch = new ShutdownLatch()

export function markSheetsShuttingDown(): void {
  shutdownLatch.mark()
}

export function resetSheetsShuttingDown(): void {
  shutdownLatch.reset()
}

app.once('will-quit', markSheetsShuttingDown)
for (const signal of ['SIGTERM', 'SIGINT'] as const) {
  process.on(signal, () => {
    shutdownLatch.mark()
    app.quit()
  })
}

export async function requestSheetsClose(
  contents: WebContents,
  parent?: BrowserWindow | null,
): Promise<boolean> {
  if (!contents.isDestroyed()) await fenceAgentWorkspaceAuthority(contents)

  const autosavedNew = [...(sheetsTabs.get(contents.id)?.sessions.values() ?? [])].filter(
    (s) =>
      s.unsavedNew &&
      s.suggestSaveAs !== undefined &&
      pendingUnsavedNewRecoveryFor(s.suggestSaveAs),
  ).length
  const count = (pendingEditCounts.get(contents.id) ?? 0) + autosavedNew
  const decision = closeGuardDecision({
    pendingEdits: count,
    destroyed: contents.isDestroyed(),
    shuttingDown: shutdownLatch.active,
  })
  if (decision === 'proceed') return true
  const options = {

    type: 'warning' as const,
    message: tm('closeUnsavedMsg', { count }),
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
  if (response === 1) return true

  if (shutdownLatch.active || contents.isDestroyed()) return true
  return closeSaveWaiters.request(contents.id, 'save', () => contents.send(IPC_CHANNELS.closeSaveRequest))
}

let coreIpcRegistered = false

export function registerSheetsIpc(): void {
  registerAgentWorkspaceIpc()
  if (coreIpcRegistered) return
  coreIpcRegistered = true

  ipcMain.handle(IPC_CHANNELS.userDisplayName, (event): string => {
    sessionFor(event)
    return configuredAuthorName(app)
  })

  ipcMain.handle(
    IPC_CHANNELS.aiGenerateImage,
    (event, op: { prompt?: unknown; aspectRatio?: unknown }) =>
      generateImageTool(
        () => loadElectronAiSettings(SETTINGS_PATH()),
        {
          prompt: String(op?.prompt ?? ''),
          ...(op?.aspectRatio ? { aspectRatio: String(op.aspectRatio) } : {}),
        },
        { mediaRoots: sheetsMediaRoots(event.sender.id) },
      ),
  )

  ipcMain.on(IPC_CHANNELS.recoveryPromptReply, (event, restore: unknown) => {
    recoveryPromptWaiters.get(event.sender.id)?.(restore === true ? 'restore' : 'discard')
  })

  ipcMain.on(IPC_CHANNELS.pendingEditsChanged, (event, count: unknown) => {
    if (typeof count !== 'number' || !Number.isFinite(count) || count < 0) return
    const senderId = event.sender.id
    pendingEditCounts.set(senderId, Math.floor(count))
    if (!trackedEditSenders.has(senderId)) {
      trackedEditSenders.add(senderId)
      event.sender.once('destroyed', () => {
        trackedEditSenders.delete(senderId)
        pendingEditCounts.delete(senderId)
        closeSaveWaiters.cancel(senderId)
      })
    }
  })

  ipcMain.on(IPC_CHANNELS.closeSaveResult, (event, ok: unknown) => {
    closeSaveWaiters.ack(event.sender.id, ok === true)
  })

  ipcMain.removeHandler('app:get-language')
  ipcMain.handle('app:get-language', () => getUiLang())

  ipcMain.handle('sheets:consume-new-blank', () => {
    if (pendingNewBlank) {
      pendingNewBlank = false
      return true
    }
    return false
  })

  ipcMain.handle('sheets:has-queued-workbook', (event) => queuedWorkbookPaths.has(event.sender.id))

  ipcMain.handle('sheets:consume-headless-export', (event): string | null => {
    const target = headlessExportTargets.get(event.sender.id) ?? null
    headlessExportTargets.delete(event.sender.id)
    return target
  })

  ipcMain.on('sheets:headless-export-done', (event, result: unknown) => {
    const settle = headlessExportWaiters.get(event.sender.id)
    if (!settle) return
    headlessExportWaiters.delete(event.sender.id)
    const state = result as { ok?: unknown; error?: unknown } | null
    settle({
      ok: state?.ok === true,
      ...(typeof state?.error === 'string' ? { error: state.error } : {}),
    })
  })

  const openSelectedWorkbook = async (
    event: IpcMainInvokeEvent,
    explicitPath?: string,
    password?: string,
  ) => {
    const entry = sessionFor(event)
    let path = explicitPath ?? queuedWorkbookPaths.get(event.sender.id) ?? forcedWorkbookPath

    queuedWorkbookPaths.delete(event.sender.id)
    if (!path) {
      const selection = await openFileDialog(event, {
        properties: ['openFile'],
        filters: [{ name: tm('filterSpreadsheets'), extensions: WORKBOOK_FILTER_EXTENSIONS }],
      })
      if (selection.canceled || !selection.filePaths[0]) return null
      path = selection.filePaths[0]
    }

    if (await isCfbWorkbookFile(path)) {
      const bytes = await readFile(path)
      if (isEncryptedOoxml(bytes)) {
        if (password === undefined) return { passwordRequired: true as const, path }
        await decryptOoxml(bytes, password)
      }
    }

    const owner = event.sender.id

    const superseded = pendingImports.controllerFor(owner) !== undefined
    const importController = pendingImports.start(owner)
    if (superseded && !event.sender.isDestroyed())
      event.sender.send(IPC_CHANNELS.importProgress, null)

    let reported = false
    const reportProgress = (progress: CsvImportProgress | null): void => {
      if (event.sender.isDestroyed()) return

      if (pendingImports.controllerFor(owner) !== importController) return
      if (progress === null) {
        if (!reported) return
        reported = false
      } else {
        reported = true
      }
      event.sender.send(IPC_CHANNELS.importProgress, progress)
    }
    let prepared: Awaited<ReturnType<typeof prepareWorkbookForOpen>>
    try {
      prepared = await prepareWorkbookForOpen(
        entry.client,
        path,
        event.sender,
        dialogParent(event),
        {
          import: {
            onProgress: reportProgress,
            signal: importController.signal,
          },
        },
      )
    } catch (error) {

      if (pendingImports.wasCancelled(importController)) return null
      throw error
    } finally {

      reportProgress(null)
      pendingImports.finish(owner, importController)
    }

    if (!prepared) return null

    if (event.sender.isDestroyed()) {
      await discardPreparedOpen(prepared)
      return null
    }
    let result: WorkbookFile
    try {
      await requireAgentWorkspaceFence(event.sender)
      result = await openWorkbookSession(entry.client, prepared.openPath, entry.sessions, {
        suggestSaveAs: prepared.suggestSaveAs,
        csvImport: prepared.csvImport,
        csvSourcePath: prepared.csvSourcePath,
        expectedCsvSha: prepared.csvSourceSha,
        emptyCsv: prepared.emptyCsv,
        importTempDir: prepared.importTempDir,
        restoreTarget: prepared.restoreTarget,
        emptySource: prepared.emptySource,
        unsavedNew: prepared.unsavedNew,
        password,
      })
    } catch (error) {
      await discardPreparedOpen(prepared)
      const message = error instanceof Error ? error.message : String(error)
      if (message.includes('PASSWORD_REQUIRED') && password === undefined) {
        return { passwordRequired: true as const, path }
      }
      throw error
    }
    entry.currentPath = path

    if (event.sender.isDestroyed()) {
      const session = entry.sessions.get(result.sessionId)
      entry.sessions.delete(result.sessionId)
      if (session !== undefined) {
        await cleanupSessionResources({
          tempRoot: app.getPath('temp'),
          snapshotPath: session.snapshotPath,
          importTempDir: session.importTempDir,
          closeSidecar: () => entry.client.close(result.sessionId),
        })
      }
      return null
    }

    if (!prepared.unsavedNew) workbookOpenedHook?.(event.sender, path)
    return result
  }

  ipcMain.handle(IPC_CHANNELS.cancelImport, (event) => {
    pendingImports.cancel(event.sender.id)
  })

  ipcMain.handle(IPC_CHANNELS.selectWorkbook, async (event) => {
    try {
      const result = await openSelectedWorkbook(event)
      if (result !== null && 'passwordRequired' in result) {
        failHeadlessExport(event.sender.id, 'the input workbook is password-protected')
      }
      return result
    } catch (err) {

      failHeadlessExport(event.sender.id, `the input workbook did not open (${String(err)})`)
      throw err
    }
  })

  ipcMain.handle(IPC_CHANNELS.openEncryptedWorkbook, async (event, input: unknown) => {
    const { path, password } = z
      .object({ path: z.string().min(1), password: z.string().min(1) })
      .parse(input)
    if (!existsSync(path)) throw new Error('Workbook file not found.')
    return openSelectedWorkbook(event, path, password)
  })

  ipcMain.handle(IPC_CHANNELS.updateWorkbookPassword, async (event, input: unknown) => {
    const { sessionId, newPassword } = z
      .object({
        sessionId: z.string().uuid(),
        newPassword: z.string().min(1).max(1024),
      })
      .strict()
      .parse(input)
    const entry = sessionFor(event)
    const session = entry.sessions.get(sessionId)
    if (!session) throw new Error('Unknown workbook session.')
    if (session.committedNeedsReopen) throw new Error(session.committedNeedsReopen)
    if (session.password === undefined) {
      throw new Error('This workbook is not protected by an open password.')
    }
    const sourcePath = session.path
    const sourceFrame = event.sender.mainFrame

    const releasePasswordSave = reserveNativeDocumentSave(
      session.path,
      'native-sheets-password:' + event.sender.id,
    )
    try {
      const currentSha = await sha256File(session.path).catch(() => undefined)
      if (currentSha !== session.sha256) {
        throw new Error(tm('errDiskChanged'))
      }
      const assertPasswordSaveCurrent = () => {
        if (
          event.sender.isDestroyed() ||
          event.sender.mainFrame !== sourceFrame ||
          event.senderFrame !== sourceFrame ||
          sheetsTabs.get(event.sender.id) !== entry ||
          entry.sessions.get(sessionId) !== session ||
          entry.currentPath !== sourcePath
        )
          throw new Error('DOCUMENT_CLOSED: workbook password save no longer owns its session')
        const diskSha = existsSync(sourcePath)
          ? createHash('sha256').update(readFileSync(sourcePath)).digest('hex')
          : undefined
        if (diskSha !== currentSha) throw new Error(tm('errDiskChanged'))
      }
      assertPasswordSaveCurrent()
      const snapshotBytes = await readFile(session.snapshotPath)
      assertPasswordSaveCurrent()
      const encryptedBytes = encryptOoxml(snapshotBytes, newPassword)
      const commitIdentity = await prepareNativeSaveIdentity(event.sender, sourcePath)
      assertPasswordSaveCurrent()
      await atomicWriteFile(session.path, encryptedBytes, assertPasswordSaveCurrent)
      try {
        commitIdentity()
      } catch (error) {
        const message = 'SAVE_COMMITTED_REOPEN: ' + sourcePath + '\nThe new password was saved; reopen with it. (' + String(error) + ')'
        entry.sessions.set(sessionId, { ...session, password: newPassword, committedPath: sourcePath, committedNeedsReopen: message })
        throw new Error(message, { cause: error })
      }
      const sha256 = createHash('sha256').update(encryptedBytes).digest('hex')
      entry.sessions.set(sessionId, { ...session, password: newPassword, sha256 })
      clearWorkbookRecovery(session.path)
      return { sha256, fileBytes: encryptedBytes.byteLength, passwordProtected: true as const }
    } finally {
      releasePasswordSave()
    }
  })

  ipcMain.handle(IPC_CHANNELS.reopenWorkbook, async (event, path: unknown) => {
    const validated = z.string().min(1).parse(path)

    if (!existsSync(validated)) throw new Error('Workbook file not found.')
    const ext = validated.slice(validated.lastIndexOf('.') + 1).toLowerCase()
    if (!WORKBOOK_EXTS.has(ext)) throw new Error(`Unsupported workbook: ${ext}`)
    const nativeEntry = sessionFor(event)
    const priorSession = [...nativeEntry.sessions.values()].find(
      (session) => session.path === validated || session.restoreTarget === validated,
    )
    const committed = [...nativeEntry.sessions.values()].find((session) =>
      session.committedPath && sameCsvTarget(session.committedPath, validated))
    if (committed) return openSelectedWorkbook(event, validated, committed.password)
    if (priorSession) {

      const release = reserveNativeDocumentSave(
        validated,
        `native-sheets-recover:${event.sender.id}`,
      )
      try {
        const reopened = await openWorkbookSession(
          nativeEntry.client,
          priorSession.snapshotPath,
          nativeEntry.sessions,
        )
        const fresh = nativeEntry.sessions.get(reopened.sessionId)!
        nativeEntry.sessions.set(reopened.sessionId, {
          ...priorSession,
          snapshotPath: fresh.snapshotPath,
          sheetNames: fresh.sheetNames,
        })
        return {
          ...reopened,
          path: priorSession.restoreTarget ?? priorSession.path,
          name: basename(priorSession.restoreTarget ?? priorSession.path),
          passwordProtected: priorSession.password !== undefined,
          needsSaveAs: priorSession.suggestSaveAs !== undefined,
          ...(priorSession.unsavedNew ? { unsavedNew: true } : {}),
        }
      } finally {
        release()
      }
    }
    return openSelectedWorkbook(event, validated)
  })

  const openMergeSources = async (
    event: Electron.IpcMainInvokeEvent,
    paths: readonly string[],
  ): Promise<unknown[] | null> => {
    const entry = sessionFor(event)
    const opened: { sessionId: string }[] = []
    const closeOpened = async () => {
      for (const { sessionId } of opened) {
        const session = entry.sessions.get(sessionId)
        entry.sessions.delete(sessionId)
        if (session !== undefined) {
          await cleanupSessionResources({
            tempRoot: app.getPath('temp'),
            snapshotPath: session.snapshotPath,
            importTempDir: session.importTempDir,
            closeSidecar: () => entry.client.close(sessionId),
          })
        }
      }
    }
    try {
      for (const path of paths) {
        const prepared = await prepareWorkbookForOpen(
          entry.client,
          path,
          event.sender,
          dialogParent(event),
          { skipRecoveryPrompt: true },
        )

        if (!prepared) continue
        if (event.sender.isDestroyed()) {
          await discardPreparedOpen(prepared)
          break
        }
        const result = await openWorkbookSession(entry.client, prepared.openPath, entry.sessions, {
          suggestSaveAs: prepared.suggestSaveAs,
          csvImport: prepared.csvImport,
          csvSourcePath: prepared.csvSourcePath,
          expectedCsvSha: prepared.csvSourceSha,
          importTempDir: prepared.importTempDir,
          restoreTarget: prepared.restoreTarget,
          emptySource: prepared.emptySource,
          unsavedNew: prepared.unsavedNew,
        })
        opened.push(result as { sessionId: string })
        if (event.sender.isDestroyed()) break
      }
    } catch (error) {

      await closeOpened()
      throw error
    }
    if (event.sender.isDestroyed()) {
      await closeOpened()
      return null
    }
    return opened.length > 0 ? opened : null
  }

  ipcMain.handle(IPC_CHANNELS.selectWorkbooksForMerge, async (event) => {
    const selection = await openFileDialog(event, {
      properties: ['openFile', 'multiSelections'],
      filters: [{ name: tm('filterSpreadsheets'), extensions: WORKBOOK_FILTER_EXTENSIONS }],
    })
    if (selection.canceled || selection.filePaths.length === 0) return null
    return openMergeSources(event, selection.filePaths)
  })

  const MERGE_SOURCE_EXTS = WORKBOOK_EXTS
  ipcMain.handle(IPC_CHANNELS.openWorkbooksForMerge, async (event, input: unknown) => {
    const paths = z.array(z.string().min(1)).min(1).max(20).parse(input)
    for (const path of paths) {
      const ext = path.slice(path.lastIndexOf('.') + 1).toLowerCase()
      if (!MERGE_SOURCE_EXTS.has(ext)) throw new Error(`Unsupported merge source: ${ext}`)
      if (!existsSync(path)) throw new Error('Merge source not found.')
    }
    return openMergeSources(event, paths)
  })

  ipcMain.handle(IPC_CHANNELS.readWorkbookRange, async (event, input: unknown) => {
    const entry = sessionFor(event)
    const request = workbookRangeRequestSchema.parse(input)
    if (!entry.sessions.has(request.sessionId)) throw new Error('Unknown workbook session.')
    const result = await entry.client.readRange(request)
    return workbookRangeResultSchema.parse(result)
  })

  ipcMain.handle(IPC_CHANNELS.readWorkbookFormulas, async (event, input: unknown) => {
    const entry = sessionFor(event)
    const request = workbookFormulaCellsRequestSchema.parse(input)
    if (!entry.sessions.has(request.sessionId)) throw new Error('Unknown workbook session.')
    const result = await entry.client.readFormulaCells(request)
    return workbookFormulaCellsResultSchema.parse(result)
  })

  ipcMain.handle(IPC_CHANNELS.findWorkbookCells, async (event, input: unknown) => {
    const entry = sessionFor(event)
    const request = workbookFindCellsRequestSchema.parse(input)
    if (!entry.sessions.has(request.sessionId)) throw new Error('Unknown workbook session.')
    const result = await entry.client.findCells(request)
    return workbookFindCellsResultSchema.parse(result)
  })

  ipcMain.handle(IPC_CHANNELS.readWorkbookRowOutline, async (event, input: unknown) => {
    const entry = sessionFor(event)
    const request = workbookFormulaCellsRequestSchema.parse(input)
    if (!entry.sessions.has(request.sessionId)) throw new Error('Unknown workbook session.')
    const result = await entry.client.readRowOutline(request)
    return workbookRowOutlineResultSchema.parse(result)
  })

  const sidecarRecalcResultSchema = z
    .object({
      cells: z.array(
        z
          .object({
            sheet: z.string(),
            row: z.number().int().nonnegative(),
            column: z.number().int().nonnegative(),
            formatted: z.string(),
            number: z.number().optional(),
            isError: z.boolean().optional(),
            isFormula: z.boolean(),
          })
          .strict(),
      ),
      cached: z.boolean().optional(),
    })
    .strict()

  ipcMain.handle(IPC_CHANNELS.listExternalLinks, async (event, input: unknown) => {
    const entry = sessionFor(event)
    const request = externalLinksRequestSchema.parse(input)
    const session = entry.sessions.get(request.sessionId)
    if (!session) throw new Error('Unknown workbook session.')
    const result = await entry.client.listExternalLinks({ path: session.path })
    return externalLinksResultSchema.parse(result)
  })
  ipcMain.handle(IPC_CHANNELS.updateExternalLinks, async (event, input: unknown) => {
    const entry = sessionFor(event)
    const request = externalLinksRequestSchema.parse(input)
    const session = entry.sessions.get(request.sessionId)
    if (!session) throw new Error('Unknown workbook session.')

    const result = await entry.client.updateExternalLinks({ path: session.path })
    return externalLinksUpdateResultSchema.parse(result)
  })

  ipcMain.handle(IPC_CHANNELS.readExternalLinkUsage, async (event, input: unknown) => {
    const entry = sessionFor(event)
    const request = externalLinksRequestSchema.parse(input)
    const session = entry.sessions.get(request.sessionId)
    if (!session) throw new Error('Unknown workbook session.')
    return entry.client.readExternalLinkUsage({ path: session.path })
  })

  ipcMain.handle(IPC_CHANNELS.selectExternalLinkSource, async (event) => {
    const selection = await openFileDialog(event, {
      properties: ['openFile'],
      filters: [{ name: tm('filterSpreadsheets'), extensions: WORKBOOK_FILTER_EXTENSIONS }],
    })
    if (selection.canceled || selection.filePaths.length === 0) return null
    return selection.filePaths[0] ?? null
  })

  let pendingWorkbookPick: { pickId: string; sourceWcId: number; targetWcId: number } | null = null
  const broadcastPickCancelled = (pickId: string, exceptWcId: number): void => {
    for (const entry of sheetsTabs.values()) {
      if (entry.webContents.id === exceptWcId || entry.webContents.isDestroyed()) continue
      entry.webContents.send(IPC_CHANNELS.workbookPickCancelled, { pickId })
    }
  }
  ipcMain.handle(IPC_CHANNELS.listWorkbookTabs, (event) => ({
    tabs: [...sheetsTabs.values()]
      .filter(
        (entry) =>
          entry.webContents.id !== event.sender.id &&
          !entry.webContents.isDestroyed() &&
          entry.currentPath !== null,
      )
      .map((entry) => ({
        wcId: entry.webContents.id,
        name: basename(entry.currentPath!),
        path: entry.currentPath!,
      })),
  }))
  ipcMain.handle(IPC_CHANNELS.armWorkbookPick, (event, input: unknown) => {
    const { wcId } = z.object({ wcId: z.number().int() }).strict().parse(input)
    const pickId = 'pick-' + randomUUID()
    if (pendingWorkbookPick) broadcastPickCancelled(pendingWorkbookPick.pickId, event.sender.id)
    pendingWorkbookPick = { pickId, sourceWcId: event.sender.id, targetWcId: wcId }

    const target = sheetsTabs.get(wcId)
    if (target && wcId !== event.sender.id && !target.webContents.isDestroyed()) {
      target.webContents.send(IPC_CHANNELS.workbookPickArmed, { pickId })
    }
    return { pickId }
  })
  ipcMain.handle(IPC_CHANNELS.sendWorkbookPickSelection, (event, input: unknown) => {
    const selection = workbookPickSelectionSchema.parse(input)
    const pending = pendingWorkbookPick

    if (!pending || pending.pickId !== selection.pickId || event.sender.id !== pending.targetWcId)
      return
    pendingWorkbookPick = null
    const source = sheetsTabs.get(pending.sourceWcId)
    if (source && !source.webContents.isDestroyed()) {
      source.webContents.send(IPC_CHANNELS.workbookPickSelected, selection)
    }
    broadcastPickCancelled(pending.pickId, pending.sourceWcId)
    activateTabHook?.(pending.sourceWcId)
  })
  ipcMain.handle(IPC_CHANNELS.cancelWorkbookPick, (event, input: unknown) => {
    const { pickId } = z
      .object({ pickId: z.string().min(1) })
      .strict()
      .parse(input)
    if (!pendingWorkbookPick || pendingWorkbookPick.pickId !== pickId) return
    pendingWorkbookPick = null
    broadcastPickCancelled(pickId, event.sender.id)
  })

  ipcMain.on(IPC_CHANNELS.revealLinkSource, (event, input: unknown) => {
    void (async () => {
      const request = externalLinkRevealRequestSchema.safeParse(input)
      const entry = sheetsTabs.get(event.sender.id)
      if (!request.success || !entry) return
      const session = entry.sessions.get(request.data.sessionId)
      if (!session) return
      try {
        const listing = await entry.client.listExternalLinks({ path: session.path })
        const source = listing.links.find((link) => link.index === request.data.index)?.source

        if (source === null || source === undefined || !existsSync(source)) return
        shell.showItemInFolder(source)
      } catch {

      }
    })()
  })
  ipcMain.handle(IPC_CHANNELS.recalcWorkbook, async (event, input: unknown) => {
    const entry = sessionFor(event)
    const request = workbookRecalcRequestSchema.parse(input)
    const session = entry.sessions.get(request.sessionId)
    if (!session) throw new Error('Unknown workbook session.')
    const fileSheetName = (sheetId: string): string => {
      const name = session.sheetNames.get(sheetId)
      if (name === undefined) throw new Error(`Unknown sheet for recalculation: ${sheetId}`)
      return name
    }
    const result = sidecarRecalcResultSchema.parse(
      await entry.client.recalcCells({

        path: session.snapshotPath,
        edits: request.edits.map((edit) => ({
          sheet: fileSheetName(edit.sheetId),
          row: edit.row,
          column: edit.column,
          input: edit.input,
        })),
        reads: request.reads.map((read) => ({
          sheet: fileSheetName(read.sheetId),
          range: read.range,
        })),
      }),
    )
    const idsByName = new Map([...session.sheetNames].map(([id, name]) => [name, id]))
    return workbookRecalcResultSchema.parse({
      cells: result.cells.flatMap((cell) => {
        const sheetId = idsByName.get(cell.sheet)
        if (sheetId === undefined) return []
        return [
          {
            sheetId,
            row: cell.row,
            column: cell.column,
            formatted: cell.formatted,
            ...(cell.number === undefined ? {} : { number: cell.number }),
            ...(cell.isError ? { isError: true } : {}),
            isFormula: cell.isFormula,
          },
        ]
      }),
    })
  })

  ipcMain.handle(IPC_CHANNELS.readWorkbookMedia, async (event, input: unknown) => {
    const entry = sessionFor(event)
    const request = workbookMediaRequestSchema.parse(input)
    if (!entry.sessions.has(request.sessionId)) throw new Error('Unknown workbook session.')
    const result = await entry.client.readMedia(request)
    return workbookMediaResultSchema.parse(result)
  })

  function sniffImageType(bytes: Buffer): 'image/png' | 'image/jpeg' | 'image/gif' | null {
    if (
      bytes.length >= 8 &&
      bytes[0] === 0x89 &&
      bytes[1] === 0x50 &&
      bytes[2] === 0x4e &&
      bytes[3] === 0x47
    )
      return 'image/png'
    if (bytes.length >= 3 && bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) {
      return 'image/jpeg'
    }
    if (bytes.length >= 6 && bytes.subarray(0, 4).toString('latin1') === 'GIF8') return 'image/gif'
    return null
  }

  ipcMain.handle(IPC_CHANNELS.readLocalImage, async (event, input: unknown) => {
    sessionFor(event)
    const request = localImageRequestSchema.parse(input)
    const resolved = request.path.startsWith('~/')
      ? join(app.getPath('home'), request.path.slice(2))
      : request.path
    if (!isAbsolute(resolved)) throw new Error(tm('errImgAbsPath'))
    const info = await stat(resolved).catch(() => null)
    if (!info?.isFile()) throw new Error(tm('errImgNotFound', { path: request.path }))
    if (info.size > 20 * 1024 * 1024) throw new Error(tm('errImgTooLarge20'))
    const bytes = await readFile(resolved)
    const mediaType = sniffImageType(bytes)
    if (mediaType === null) {
      throw new Error(tm('errImgBadType'))
    }
    return localImageResultSchema.parse({ mediaType, base64: bytes.toString('base64') })
  })

  ipcMain.handle(IPC_CHANNELS.captureScreenSources, async (event) => {
    sessionFor(event)

    if (process.platform === 'darwin') {
      const status = systemPreferences.getMediaAccessStatus('screen')
      if (status !== 'granted' && status !== 'not-determined') {
        return screenSourcesResultSchema.parse({ status: 'denied', sources: [] })
      }
    }
    const sources = await desktopCapturer.getSources({
      types: ['screen', 'window'],
      thumbnailSize: { width: 320, height: 200 },
      fetchWindowIcons: false,
    })
    if (
      process.platform === 'darwin' &&
      systemPreferences.getMediaAccessStatus('screen') !== 'granted'
    ) {
      return screenSourcesResultSchema.parse({ status: 'denied', sources: [] })
    }
    const selfWindow = hostWindowFor(event.sender)
    const selfId = selfWindow?.getMediaSourceId()
    return screenSourcesResultSchema.parse({
      status: 'ok',
      sources: sources
        .filter((source) => source.id !== selfId)
        .map((source) => ({
          id: source.id,
          name: source.name,
          kind: source.id.startsWith('screen') ? 'screen' : 'window',
          thumbnail: source.thumbnail.isEmpty() ? '' : source.thumbnail.toDataURL(),
        })),
    })
  })

  ipcMain.handle(IPC_CHANNELS.captureScreenSource, async (event, input: unknown) => {
    sessionFor(event)
    const request = screenCaptureRequestSchema.parse(input)

    const displays = screen.getAllDisplays()
    const captureSize = {
      width: Math.min(
        4096,
        Math.max(1920, ...displays.map((d) => Math.ceil(d.size.width * d.scaleFactor))),
      ),
      height: Math.min(
        4096,
        Math.max(1080, ...displays.map((d) => Math.ceil(d.size.height * d.scaleFactor))),
      ),
    }
    const sources = await desktopCapturer.getSources({
      types: ['screen', 'window'],
      thumbnailSize: captureSize,
      fetchWindowIcons: false,
    })
    const source = sources.find((candidate) => candidate.id === request.id)
    if (!source || source.thumbnail.isEmpty()) return null
    let image = source.thumbnail
    let png = image.toPNG()
    if (png.length > 20 * 1024 * 1024) {
      image = image.resize({ width: Math.round(image.getSize().width / 2) })
      png = image.toPNG()
    }
    const { width, height } = image.getSize()
    return screenCaptureResultSchema.parse({
      mediaType: 'image/png',
      base64: png.toString('base64'),
      width,
      height,
    })
  })

  ipcMain.handle(IPC_CHANNELS.readPivotDefinition, async (event, input: unknown) => {
    const entry = sessionFor(event)
    const request = workbookPivotRequestSchema.parse(input)
    const session = entry.sessions.get(request.sessionId)
    if (!session) throw new Error('Unknown workbook session.')

    const [pivotXml, cacheXml] = await Promise.all([
      readArchiveEntryText(entry.client, session.snapshotPath, request.path),
      readArchiveEntryText(entry.client, session.snapshotPath, request.cachePath),
    ])
    return workbookPivotDefinitionSchema.parse(parsePivotDefinition(pivotXml, cacheXml))
  })

  ipcMain.handle(IPC_CHANNELS.readSlicerState, async (event, input: unknown) => {
    const entry = sessionFor(event)
    const request = workbookSlicerStateRequestSchema.parse(input)
    const session = entry.sessions.get(request.sessionId)
    if (!session) throw new Error('Unknown workbook session.')

    const manifest = manifestNamesSchema.parse(
      await entry.client.archiveManifest(session.snapshotPath),
    )
    const names = manifest.entries.map((archiveEntry) => archiveEntry.name)
    const hasSlicerParts = names.some((name) =>
      /^xl\/(?:slicers|timelines)\/[^/]+\.xml$/.test(name),
    )
    if (!hasSlicerParts) return []

    const wanted = names.filter(
      (name) =>
        name === 'xl/workbook.xml' ||
        name === 'xl/_rels/workbook.xml.rels' ||
        /^xl\/(?:slicers|timelines|slicerCaches|timelineCaches|pivotTables)\/[^/]+\.xml$/.test(
          name,
        ) ||
        /^xl\/pivotCache\/pivotCacheDefinition\d*\.xml$/.test(name) ||
        /^xl\/worksheets\/(?:_rels\/)?[^/]+\.xml(?:\.rels)?$/.test(name),
    )
    const texts = await readArchiveEntriesText(entry.client, session.snapshotPath, wanted)
    return workbookSlicerStateResultSchema.parse(
      await parseSlicerState({
        paths: async () => names,
        readText: async (path) => {
          const text = texts.get(path)
          if (text === undefined) throw new Error(`Workbook is missing ${path}.`)
          return text
        },
      }),
    )
  })

  ipcMain.handle(IPC_CHANNELS.listWorkbookConnections, async (event, input: unknown) => {
    const entry = sessionFor(event)
    const request = workbookConnectionsRequestSchema.parse(input)
    const session = entry.sessions.get(request.sessionId)
    if (!session) throw new Error('Unknown workbook session.')
    const read = await connectionPartReader(entry.client, session.snapshotPath)
    return workbookConnectionsResultSchema.parse({ connections: await refreshableQueriesOf(read) })
  })

  ipcMain.handle(IPC_CHANNELS.refreshWorkbookConnection, async (event, input: unknown) => {
    const entry = sessionFor(event)
    const request = workbookRefreshRequestSchema.parse(input)
    const session = entry.sessions.get(request.sessionId)
    if (!session) throw new Error('Unknown workbook session.')

    const connectionsXml = await readArchiveEntryText(
      entry.client,
      session.snapshotPath,
      'xl/connections.xml',
    ).catch(() => undefined)
    const read: PartReader = async (path) =>
      path === 'xl/connections.xml' ? connectionsXml : undefined
    const source = await connectionSourceOf(read, request.connectionId)
    if (!source) throw new Error('This workbook has no refreshable web query with that id.')
    const table = await fetchRemoteTable(source)
    if (!table) throw new Error('Could not read a table from that address.')
    return workbookRefreshResultSchema.parse({
      headers: [...table.headers],
      rows: table.rows.map((row) => [...row]),
    })
  })

  ipcMain.handle(IPC_CHANNELS.readWorkbookRedactions, async (event, input: unknown) => {
    const entry = sessionFor(event)
    const request = workbookRedactionsRequestSchema.parse(input)
    const session = entry.sessions.get(request.sessionId)
    if (!session) throw new Error('Unknown workbook session.')

    return workbookRedactionsResultSchema.parse(
      await readWorkbookRedactionPart(entry.client, session.snapshotPath),
    )
  })

  ipcMain.handle(IPC_CHANNELS.readWorkbookQueries, async (event, input: unknown) => {
    const entry = sessionFor(event)
    const request = workbookQueriesRequestSchema.parse(input)
    const session = entry.sessions.get(request.sessionId)
    if (!session) throw new Error('Unknown workbook session.')

    const manifest = z
      .object({ entries: z.array(z.object({ name: z.string() })) })
      .parse(await entry.client.archiveManifest(session.snapshotPath))
    const names = new Set(manifest.entries.map((e) => e.name))
    return workbookQueriesResultSchema.parse(
      await listWorkbookQueries((path) =>
        names.has(path)
          ? readArchiveEntryText(entry.client, session.snapshotPath, path)
          : Promise.resolve(undefined),
      ),
    )
  })

  ipcMain.handle(IPC_CHANNELS.renderAgentPdf, (event, input: unknown) => {
    sessionFor(event)
    if (event.senderFrame !== event.sender.mainFrame) throw new Error('Untrusted worksheet print frame')
    return renderAgentPdf(workbookExportPdfRequestSchema.parse(input))
  })
  ipcMain.handle(IPC_CHANNELS.exportPdf, async (event, input: unknown) => {
    sessionFor(event)
    const request = workbookExportPdfRequestSchema.parse(input)
    const result = await exportPdf(event, request)
    if (!result.canceled && result.path) openGeneratedFile(result.path)
    return result
  })

  ipcMain.handle(IPC_CHANNELS.printWorkbook, async (event, input: unknown) => {
    sessionFor(event)
    return printWorkbook(event, workbookExportPdfRequestSchema.parse(input))
  })

  ipcMain.handle(IPC_CHANNELS.listPrinters, async (event) => {
    sessionFor(event)
    const printers = await event.sender.getPrintersAsync()
    return printers.map((printer) =>
      printerInfoSchema.parse({
        name: printer.name,
        displayName: printer.displayName || printer.name,
      }),
    )
  })

  ipcMain.handle(IPC_CHANNELS.exportCsv, async (event, input: unknown) => {
    sessionFor(event)
    const request = workbookExportCsvRequestSchema.parse(input)
    const parent = dialogParent(event)
    if (request.hasFormulas) {

      const options = {
        type: 'warning' as const,
        message: tm('csvFormulaLossMsg'),
        detail: tm('csvFormulaLossDetail'),
        buttons: [tm('csvKeepXlsxBtn'), tm('csvContinueBtn'), tm('btnCancel')],
        defaultId: 0,
        cancelId: 2,
        noLink: true,
      }
      const { response } = parent
        ? await dialog.showMessageBox(parent, options)
        : await dialog.showMessageBox(options)
      if (response === 0) return { canceled: true, saveAsXlsxInstead: true }
      if (response === 2) return { canceled: true }
    }
    let pickedPath = request.targetPath
    if (pickedPath === undefined) {
      const selection = await saveFileDialog(event, {
        defaultPath: request.fileName,
        filters: [{ name: tm('filterCsv'), extensions: ['csv'] }],
        ...(request.activeSheetName
          ? {
              title: tm('csvActiveSheetOnlyNotice', { name: request.activeSheetName }),
              message: tm('csvActiveSheetOnlyNotice', { name: request.activeSheetName }),
            }
          : {}),
      })
      if (selection.canceled || !selection.filePath) return { canceled: true }
      pickedPath = selection.filePath
    }
    const targetPath = pickedPath.toLowerCase().endsWith('.csv') ? pickedPath : `${pickedPath}.csv`

    const csvBytes = Buffer.concat([
      Buffer.from([0xef, 0xbb, 0xbf]),
      Buffer.from(request.content, 'utf8'),
    ])
    // Export is deliberately a copy. Only the bound, version-checked Save path
    // may replace an open CSV, even when selected under an alternate spelling.
    const assertExportCopy = () => {
      for (const tab of sheetsTabs.values()) {
        for (const opened of tab.sessions.values()) {
          if (opened.csvSourcePath && sameCsvTarget(opened.csvSourcePath, targetPath))
            throw new Error(tm('csvSaveAsNotice'))
        }
      }
    }
    assertExportCopy()
    await atomicWriteFile(targetPath, csvBytes, assertExportCopy)
    return { canceled: false, path: targetPath }
  })

  ipcMain.handle(
    IPC_CHANNELS.createDocument,
    async (event, input: unknown): Promise<WorkbookCreateDocumentResult> => {
      sessionFor(event)
      const request = workbookCreateDocumentRequestSchema.parse(input)
      try {
        if (request.type === 'csv') {
          const filePath = uniquePathIn(
            configuredDefaultSaveDir(app),
            `${sanitizeGeneratedFileBase(request.title)}.csv`,
          )

          await atomicWriteFile(
            filePath,
            Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), Buffer.from(request.content, 'utf8')]),
          )
          openGeneratedFile(filePath)
          return { ok: true, path: filePath }
        }
        if (request.type === 'xlsx') {
          const buffer = await sheetCsvToXlsxBuffer(request.content, request.sheetName ?? 'Sheet1')
          const filePath = uniquePathIn(
            configuredDefaultSaveDir(app),
            `${sanitizeGeneratedFileBase(request.title)}.xlsx`,
          )
          await atomicWriteFile(filePath, buffer)
          openGeneratedFile(filePath)
          return { ok: true, path: filePath }
        }
        const create = runtime.createDocument
        if (!create) return { ok: false, error: 'Document creation is unavailable in this host.' }
        return await create({ type: request.type, title: request.title, content: request.content })
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(IPC_CHANNELS.csvSaveConfirm, async (event) => {
    sessionFor(event)
    const options = {
      type: 'warning' as const,
      message: tm('csvKeepFormatMsg'),
      detail: tm('csvKeepFormatDetail'),
      buttons: [tm('csvContinueBtn'), tm('csvKeepXlsxBtn'), tm('btnCancel')],
      defaultId: 0,
      cancelId: 2,
      noLink: true,
    }
    const parent = dialogParent(event)
    const { response } = parent
      ? await dialog.showMessageBox(parent, options)
      : await dialog.showMessageBox(options)
    return response === 0 ? 'csv' : response === 1 ? 'xlsx' : 'cancel'
  })

  ipcMain.handle(IPC_CHANNELS.saveWorkbook, async (event, input: unknown) => {
    const entry = sessionFor(event)
    const client = entry.client
    const request = resolveTransferredEdits(entry, workbookSaveRequestSchema.parse(input))
    const session = entry.sessions.get(request.sessionId)
    if (!session) throw new Error('Unknown workbook session.')
    if (session.committedNeedsReopen && request.mode !== 'save-as') throw new Error(session.committedNeedsReopen)
    const lockedSource = session.restoreTarget ?? session.csvSourcePath ?? session.path
    const releaseSource = reserveNativeDocumentSave(
      lockedSource,
      'native-sheets:' + event.sender.id,
    )
    let releaseTarget: (() => void) | undefined
    let publishedPath: string | undefined
    const ownerFrame = event.sender.mainFrame
    const ownerPath = entry.currentPath
    try {

      const csvInPlace = request.mode === 'save' && session.csvSourcePath !== undefined
      let targetPath = session.path
      const requiresNewPath = request.targetPath !== undefined && request.overwrite !== true
      const workbookExtension = /\.xlsm$/i.test(
        session.suggestSaveAs ?? session.restoreTarget ?? session.path,
      ) ? 'xlsm' : 'xlsx'

      if (request.targetPath !== undefined) {
        if (request.mode !== 'save-as') throw new Error('An explicit save path needs Save As.')
        if (!isAbsolute(request.targetPath)) throw new Error('Save path must be absolute.')
        const chosen = request.targetPath.match(/\.(xls[xm])$/i)?.[1]
        if (chosen && chosen.toLowerCase() !== workbookExtension)
          throw new Error('Save As must use the workbook’s native .' + workbookExtension + ' format.')
        targetPath = chosen ? request.targetPath : request.targetPath + '.' + workbookExtension

        if (!canMcpSheetWrite(event.sender.id, targetPath)) {
          throw new Error('save target was not authorized')
        }
        if (existsSync(targetPath) && request.overwrite !== true) {
          throw new Error(`file already exists: ${targetPath}`)
        }
      } else if (request.mode === 'save' && request.quiet && session.unsavedNew) {

        targetPath = session.path
      } else if (request.mode === 'save-as' || session.suggestSaveAs !== undefined) {

        const ext = workbookExtension
        const macroEnabled = ext === 'xlsm'

        const fallbackPath =
          session.suggestSaveAs ??
          session.csvSourcePath?.replace(/\.[^.]+$/, '.xlsx') ??
          session.restoreTarget ??
          session.path
        const proposed = request.defaultName ? sanitizeAutoRenameBase(request.defaultName) : null
        const selection = await saveFileDialog(event, {
          defaultPath: proposed ? join(dirname(fallbackPath), `${proposed}.${ext}`) : fallbackPath,
          filters: macroEnabled
            ? [{ name: tm('filterXlsm'), extensions: ['xlsm'] }]
            : [
                { name: tm('filterXlsx'), extensions: ['xlsx'] },
                { name: tm('filterCsv'), extensions: ['csv'] },
              ],

          ...(session.csvImport
            ? { title: tm('csvSaveAsNotice'), message: tm('csvSaveAsNotice') }
            : {}),
        })
        if (selection.canceled || !selection.filePath) return { canceled: true }

        if (!macroEnabled && selection.filePath.toLowerCase().endsWith('.csv')) {
          return { canceled: true, csvSaveAsPath: selection.filePath }
        }
        targetPath = selection.filePath.toLowerCase().endsWith(`.${ext}`)
          ? selection.filePath
          : `${selection.filePath}.${ext}`
      } else if (session.restoreTarget !== undefined) {

        const currentSha = await sha256File(session.restoreTarget).catch(() => undefined)
        if (currentSha !== undefined && currentSha !== session.restoreTargetSha) {
          throw new Error(tm('errDiskChanged'))
        }
        targetPath = session.restoreTarget
      } else {

        const currentSha = await sha256File(session.path).catch(() => undefined)
        if (currentSha !== undefined && currentSha !== session.sha256) {
          throw new Error(tm('errDiskChanged'))
        }
      }

      if (csvInPlace && session.csvSourcePath !== undefined) {
        const csvSha = await sha256File(session.csvSourcePath).catch(() => undefined)
        if (request.csvContent === undefined || !isBoundCsvSheet(session.sheetNames, request.csvSheetId, request.sheetOps)) {
          throw new Error(tm('csvSaveAsNotice'))
        }
        if (!csvSha || csvSha !== session.csvSourceSha) {
          throw new Error(tm('errDiskChanged'))
        }
      }

      if (session.committedNeedsReopen && [session.path, session.committedPath, session.restoreTarget, session.csvSourcePath]
        .some(path => path !== undefined && sameCsvTarget(path, targetPath)))
        throw new Error(session.committedNeedsReopen)
      if (!sameCsvTarget(targetPath, lockedSource))
        releaseTarget = reserveNativeDocumentSave(
          targetPath,
          'native-sheets-target:' + event.sender.id,
        )
      const assertCurrentSession = () => {
        if (event.sender.isDestroyed() || event.sender.mainFrame !== ownerFrame || event.senderFrame !== ownerFrame ||
            sheetsTabs.get(event.sender.id) !== entry || entry.sessions.get(request.sessionId) !== session ||
            entry.currentPath !== ownerPath)
          throw new Error('DOCUMENT_CLOSED: workbook save no longer owns its session')
      }
      let commitIdentity: (() => void) | undefined
      let beforeCommit: (() => void | Promise<void>) | undefined
      let exclusive = false
      const ordinarySamePath =
        request.mode === 'save' &&
        request.targetPath === undefined &&
        !csvInPlace &&
        !session.unsavedNew &&
        session.suggestSaveAs === undefined &&
        session.restoreTarget === undefined &&
        targetPath === session.path &&
        /\.xls[xm]$/i.test(targetPath)
      if (ordinarySamePath) {
        const sourceFrame = event.sender.mainFrame
        const expectedSourceSha = existsSync(targetPath)
          ? createHash('sha256').update(readFileSync(targetPath)).digest('hex')
          : undefined
        if (expectedSourceSha !== session.sha256)
          throw new Error(tm('errDiskChanged'))
        const assertSaveCurrent = () => {
          if (
            event.sender.isDestroyed() ||
            event.sender.mainFrame !== sourceFrame ||
            event.senderFrame !== sourceFrame ||
            sheetsTabs.get(event.sender.id) !== entry ||
            entry.sessions.get(request.sessionId) !== session ||
            entry.currentPath !== targetPath
          )
            throw new Error('DOCUMENT_CLOSED: workbook save no longer owns its session')
          const diskSha = existsSync(targetPath)
            ? createHash('sha256').update(readFileSync(targetPath)).digest('hex')
            : undefined
          if (diskSha !== expectedSourceSha) throw new Error(tm('errDiskChanged'))
        }
        beforeCommit = assertSaveCurrent
        assertSaveCurrent()
        commitIdentity = await prepareNativeSaveIdentity(event.sender, targetPath)
        assertSaveCurrent()
      } else if (!csvInPlace && (!session.unsavedNew || request.mode === 'save-as')) {
        // A Save As back onto the source is still an overwrite of the opened version.
        // For a distinct save-copy target, only the version the dialog selected may change.
        const known = sameCsvTarget(session.path, targetPath)
        const restoring = session.restoreTarget !== undefined && sameCsvTarget(session.restoreTarget, targetPath)
        const diskDigest = async () => {
          try { return await sha256File(targetPath) }
          catch (error) { if ((error as NodeJS.ErrnoException).code === 'ENOENT') return undefined; throw error }
        }
        // Explicit no-overwrite means the target must still not exist. Never
        // adopt a new file that appeared after the initial UI existence check.
        const expected = requiresNewPath ? undefined : known ? session.sha256 : restoring ? session.restoreTargetSha : await diskDigest()
        exclusive = expected === undefined
        beforeCommit = async () => {
          if (await diskDigest() !== expected) throw new Error(tm('errDiskChanged'))
          assertCurrentSession()
        }
        await beforeCommit()
      } else {
        beforeCommit = assertCurrentSession
        beforeCommit()
      }
      const mutation = await publishWorkbookSnapshot(client, session, request, targetPath, beforeCommit, exclusive)
      if (!csvInPlace) publishedPath = targetPath
      commitIdentity?.()

      let expectedCsvSha: string | undefined
      if (csvInPlace && session.csvSourcePath !== undefined && request.csvContent !== undefined) {

        const csvPath = session.csvSourcePath
        const csvBytes = Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), Buffer.from(request.csvContent, 'utf8')])
        try {
          await atomicWriteFile(
            csvPath,
            csvBytes,
            async () => {
              if (!session.csvSourceSha || (await sha256File(csvPath)) !== session.csvSourceSha)
                throw new Error(tm('errDiskChanged'))
              assertCurrentSession()
            },
          )
        } catch (error) {
          // The private backing XLSX was regenerated. Keep the old immutable
          // edit base, but recognize our backing generation if the user retries.
          if (entry.sessions.get(request.sessionId) === session)
            entry.sessions.set(request.sessionId, { ...session, sha256: mutation.sha256 })
          throw error
        }
        publishedPath = csvPath
        expectedCsvSha = createHash('sha256').update(csvBytes).digest('hex')
      }

      const quietUnsavedNew = targetPath === session.path && session.unsavedNew === true
      const pendingRebind = new Map<string, SessionInfo>()
      const file = await openWorkbookSession(client, targetPath, pendingRebind, {
        expectedSha: mutation.sha256,
        expectedCsvSha,
        ...(csvInPlace
          ? {
              csvImport: true,
              csvSourcePath: session.csvSourcePath,
              importTempDir: session.importTempDir,
            }
          : quietUnsavedNew
            ? {
                suggestSaveAs: session.suggestSaveAs,
                importTempDir: session.importTempDir,
                unsavedNew: true,
              }
            : {}),
        ...(session.password === undefined ? {} : { password: session.password }),
      })

      const replacement = pendingRebind.get(file.sessionId)
      if (!replacement) throw new Error('Saved workbook could not be rebound')
      // The renderer owns the swap and closes the previous session only after
      // opening the replacement. Leave older in-memory edits available for
      // Save As to another path; never replay the old journal onto this target.
      const savedPath = publishedPath ?? targetPath
      const message = 'SAVE_COMMITTED_REOPEN: ' + savedPath + '\nFile was saved; reopen it or save a separate copy of current edits.'
      const { importTempDir: _movedImport, ...previous } =
        csvInPlace || quietUnsavedNew ? session : { ...session, importTempDir: undefined }
      try {
        assertCurrentSession()
        entry.sessions.set(request.sessionId, {
          ...previous,
          ...(csvInPlace || quietUnsavedNew ? {} : { importTempDir: session.importTempDir }),
          committedNeedsReopen: message,
          committedPath: savedPath,
        })
        entry.sessions.set(file.sessionId, replacement)
        entry.currentPath = savedPath
        if (!quietUnsavedNew) workbookOpenedHook?.(event.sender, savedPath)
      } catch (error) {
        if (entry.sessions.get(file.sessionId) === replacement) {
          entry.sessions.delete(file.sessionId)
          entry.sessions.set(request.sessionId, session)
          entry.currentPath = ownerPath
        }
        await client.close(file.sessionId).catch(() => undefined)
        await rm(replacement.snapshotPath, { force: true }).catch(() => undefined)
        throw error
      }
      if (quietUnsavedNew && session.suggestSaveAs !== undefined) {

        try {
          await mkdir(recoveryDir(), { recursive: true })
          await copyFile(targetPath, recoveryPathFor(session.suggestSaveAs))
          rememberUnsavedNewRecovery(session.suggestSaveAs)
        } catch (error) {
          console.warn('[sheets] recovery copy of an unsaved new workbook failed:', error)
        }
        return { canceled: false, file, touchedEntries: mutation.touchedEntries }
      }

      clearWorkbookRecovery(targetPath)
      if (session.suggestSaveAs !== undefined) {
        if (session.unsavedNew) forgetUnsavedNewRecovery(session.suggestSaveAs)
        else clearWorkbookRecovery(session.suggestSaveAs)
      }

      if (session.restoreTarget !== undefined) clearWorkbookRecovery(session.restoreTarget)
      return { canceled: false, file, touchedEntries: mutation.touchedEntries }
    } catch (error) {
      if (!publishedPath) throw error
      const message = 'SAVE_COMMITTED_REOPEN: ' + publishedPath +
        '\nFile was saved. Reopen it before continuing; do not repeat this save. (' + String(error) + ')'
      const old = entry.sessions.get(request.sessionId)
      if (old) entry.sessions.set(request.sessionId, { ...old, committedNeedsReopen: message, committedPath: publishedPath })
      throw new Error(message, { cause: error })
    } finally {
      releaseTarget?.()
      releaseSource()
    }
  })

  ipcMain.handle(IPC_CHANNELS.saveEditsBegin, (event, input: unknown) => {
    const entry = sessionFor(event)
    const request = workbookSaveEditsBeginSchema.parse(input)
    if (!entry.sessions.has(request.sessionId)) throw new Error('Unknown workbook session.')
    entry.saveTransfers.begin(request)
  })

  ipcMain.handle(IPC_CHANNELS.saveEditsChunk, (event, input: unknown) => {
    const entry = sessionFor(event)
    const request = workbookSaveEditsChunkSchema.parse(input)

    entry.saveTransfers.addChunk({
      sessionId: request.sessionId,
      transferId: request.transferId,
      seq: request.seq,
      edits: saveEditsChunkArraySchema.parse(JSON.parse(request.editsJson)),
    })
  })

  ipcMain.handle(IPC_CHANNELS.saveEditsAbort, (event, input: unknown) => {
    const entry = sessionFor(event)
    const request = workbookSaveEditsAbortSchema.parse(input)
    entry.saveTransfers.discard(request.transferId, request.sessionId)
  })

  ipcMain.handle(IPC_CHANNELS.writeWorkbookRecovery, async (event, input: unknown) => {
    const entry = sessionFor(event)
    const request = resolveTransferredEdits(entry, workbookSaveRequestSchema.parse(input))
    const session = entry.sessions.get(request.sessionId)

    if (
      !session ||
      (session.suggestSaveAs !== undefined && !session.unsavedNew) ||
      session.csvSourcePath !== undefined ||
      (session.restoreTarget !== undefined && !session.emptySource)
    )
      return { ok: false }
    if (session.automaticRecoveryDisabled) return { ok: false }

    const recoveryKey = session.unsavedNew
      ? session.suggestSaveAs!
      : session.emptySource
        ? (session.restoreTarget ?? session.path)
        : session.path
    try {
      const assertCurrentRecovery = async () => {
        // A recovery serialization can outlive an ordinary Save. Never put
        // a snapshot of the previous, now committed session back on disk.
        const ownsSession = () =>
          !event.sender.isDestroyed() && sheetsTabs.get(event.sender.id) === entry &&
          entry.sessions.get(request.sessionId) === session
        if (!ownsSession()) throw new Error('DOCUMENT_CLOSED: stale workbook recovery')
        if (!session.unsavedNew && !session.committedNeedsReopen) {
          const expected = session.restoreTarget ? session.restoreTargetSha : session.sha256
          if (await sha256File(recoveryKey) !== expected || !ownsSession())
            throw new Error('SAVE_CONFLICT: workbook changed while writing recovery')
        }
      }
      await assertCurrentRecovery()
      await mkdir(recoveryDir(), { recursive: true })
      await publishWorkbookSnapshot(entry.client, session, request, recoveryPathFor(recoveryKey), assertCurrentRecovery)
      if (session.unsavedNew) rememberUnsavedNewRecovery(recoveryKey)
      return { ok: true }
    } catch (error) {
      console.warn('[sheets] recovery copy failed:', error)
      return { ok: false }
    }
  })

  ipcMain.handle(IPC_CHANNELS.closeWorkbook, async (event, sessionId: unknown) => {
    const entry = sessionFor(event)
    const validatedSessionId = z.string().uuid().parse(sessionId)
    entry.saveTransfers.discardSession(validatedSessionId)
    const session = entry.sessions.get(validatedSessionId)
    if (
      session && !session.committedNeedsReopen &&
      (session.path === entry.currentPath || session.restoreTarget === entry.currentPath)
    )
      await requireAgentWorkspaceFence(event.sender)
    if (!entry.sessions.delete(validatedSessionId)) return
    if (session === undefined) return
    if (session.unsavedNew && session.suggestSaveAs !== undefined)
      forgetUnsavedNewRecovery(session.suggestSaveAs)
    await cleanupSessionResources({
      tempRoot: app.getPath('temp'),
      snapshotPath: session.snapshotPath,
      importTempDir: session.importTempDir,
      closeSidecar: () => entry.client.close(validatedSessionId),
    })
  })

  ipcMain.handle(
    IPC_CHANNELS.autoRenameWorkbook,
    (event, sessionId: unknown, baseName: unknown) => {
      const entry = sessionFor(event)
      const validatedSessionId = z.string().uuid().parse(sessionId)
      const session = entry.sessions.get(validatedSessionId)
      if (!session || !untitledWorkbookPaths.has(session.path)) return { renamed: false }
      const base = sanitizeAutoRenameBase(z.string().min(1).max(100).parse(baseName))
      if (!base) return { renamed: false }

      if (session.suggestSaveAs !== undefined) {
        const suggestDir = dirname(session.suggestSaveAs)
        let suggested = join(suggestDir, `${base}.xlsx`)
        const taken = (p: string) =>
          p !== session.suggestSaveAs && (existsSync(p) || sheetsSuggestedPathTaken(p))
        for (let i = 2; taken(suggested) && i < 100; i++) {
          suggested = join(suggestDir, `${base}-${i}.xlsx`)
        }
        if (suggested === session.suggestSaveAs || taken(suggested)) return { renamed: false }

        if (session.unsavedNew && !retargetUnsavedNewRecovery(session.suggestSaveAs, suggested))
          return { renamed: false }
        entry.sessions.set(validatedSessionId, { ...session, suggestSaveAs: suggested })
        event.sender.send(IPC_CHANNELS.workbookRenamed, basename(suggested))
        return { renamed: true, name: basename(suggested) }
      }
      const dir = dirname(session.path)
      let target = join(dir, `${base}.xlsx`)
      for (let i = 2; existsSync(target) && i < 100; i++) target = join(dir, `${base}-${i}.xlsx`)
      if (existsSync(target) || target === session.path) return { renamed: false }
      try {
        renameSync(session.path, target)
      } catch (err) {
        console.warn('[sheets] auto-rename failed:', err)
        return { renamed: false }
      }
      untitledWorkbookPaths.delete(session.path)
      entry.sessions.set(validatedSessionId, { ...session, path: target })
      event.sender.send(IPC_CHANNELS.workbookRenamed, basename(target))

      workbookOpenedHook?.(event.sender, target)
      return { renamed: true, name: basename(target) }
    },
  )

  ipcMain.handle(IPC_CHANNELS.openExternal, async (event, url: unknown) => {
    sessionFor(event)
    const validatedUrl = safeExternalUrl(url)
    if (!validatedUrl) {
      throw new Error('Only http(s) links can be opened.')
    }
    await shell.openExternal(validatedUrl)
  })

  ipcMain.handle(IPC_CHANNELS.filesPick, async (event): Promise<AttachmentAddResult | null> => {
    sessionFor(event)
    const selection = await openFileDialog(event, {
      title: tm('dlgAddAttachment'),
      filters: [
        { name: tm('filterSupported'), extensions: [...ATTACHMENT_EXTS] },
        { name: tm('filterAll'), extensions: ['*'] },
      ],
      properties: ['openFile', 'multiSelections'],
    })
    if (selection.canceled || selection.filePaths.length === 0) return null
    return collectAttachments(selection.filePaths)
  })

  ipcMain.handle(IPC_CHANNELS.filesAdd, (event, paths: unknown): AttachmentAddResult => {
    sessionFor(event)
    return collectAttachments(z.array(z.string().min(1).max(1024)).max(50).parse(paths))
  })

  ipcMain.handle(
    IPC_CHANNELS.filesRead,
    async (
      event,
      filePath: unknown,
      offset: unknown,
      maxChars: unknown,
    ): Promise<AttachmentReadResult> => {
      sessionFor(event)
      const validatedPath = z.string().min(1).max(1024).parse(filePath)
      const name = basename(validatedPath)
      const ext = name.split('.').pop()?.toLowerCase() ?? ''
      if (!ATTACHMENT_EXTS.has(ext)) return { ok: false, error: tm('errUnsupportedExt', { ext }) }
      if (ATTACHMENT_IMAGE_EXTS.has(ext)) {
        return { ok: false, error: tm('errImageNoText') }
      }
      try {
        const text = await extractAttachmentText(validatedPath)
        const start = Math.max(0, Math.floor(Number(offset)) || 0)
        const size = Math.min(Math.max(1, Math.floor(Number(maxChars)) || 1), 48_000)
        return {
          ok: true,
          name,
          totalChars: text.length,
          offset: start,
          text: text.slice(start, start + size),
        }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(IPC_CHANNELS.filesReadImage, (event, filePath: unknown): AttachmentImageResult => {
    sessionFor(event)
    const validatedPath = z.string().min(1).max(1024).parse(filePath)
    const name = basename(validatedPath)
    const ext = name.split('.').pop()?.toLowerCase() ?? ''
    const mime = ATTACHMENT_IMAGE_MIME[ext]
    if (!mime) return { ok: false, error: `${name}: ${tm('errNotImage')}` }
    try {
      const stat = statSync(validatedPath)
      if (stat.size > ATTACHMENT_IMAGE_MAX_BYTES) {
        return { ok: false, error: `${name}: ${tm('errImageTooLarge')}` }
      }
      return { ok: true, base64: readFileSync(validatedPath).toString('base64'), mime }
    } catch {
      return { ok: false, error: `${name}: ${tm('errUnreadable')}` }
    }
  })

  ipcMain.handle(
    IPC_CHANNELS.filesAddPastedImage,
    (event, data: unknown, ext: unknown): AttachmentAddResult => {
      sessionFor(event)
      const filePath = savePastedImage(data, ext)
      return filePath
        ? collectAttachments([filePath])
        : { accepted: [], rejected: [tm('errNotImage')] }
    },
  )
}

let aiIpcRegistered = false

export function registerSheetsAiIpc(): void {
  if (aiIpcRegistered) return
  aiIpcRegistered = true
  app.once('will-quit', shutdownCodexAppServers)

  setRescueFetch((url, init) => net.fetch(url, init))
  setAiUserAgent(`Neuprose/${app.getVersion()}`)

  ipcMain.handle(IPC_CHANNELS.aiGetSettings, async (event): Promise<AiSettings> => {
    sessionFor(event)
    const settings = await loadElectronAiSettingsAsync(SETTINGS_PATH())

    settings.provider = activeProvider(settings)
    return settings
  })

  ipcMain.handle(IPC_CHANNELS.aiSetSettings, async (event, input: unknown) => {
    sessionFor(event)
    const settings = aiSettingsInputSchema.parse(input)
    await updateElectronAiSettings(SETTINGS_PATH(), () => settings)
    for (const wc of webContents.getAllWebContents())
      if (!wc.isDestroyed()) wc.send(IPC_CHANNELS.aiSettingsChanged)
  })

  registerRetiredAgentIpc(ipcMain)

  ipcMain.handle('ai:web-search', async (_event, query: unknown, maxResults?: unknown) => {
    try {
      return await webSearchTool(
        () => loadElectronAiSettings(SETTINGS_PATH()),
        z.string().parse(query),
        typeof maxResults === 'number' ? maxResults : 6,
      )
    } catch (err) {
      return { results: [], method: 'error', error: String(err) }
    }
  })
  ipcMain.handle('ai:image-search', async (_event, query: unknown, maxResults?: unknown) => {
    try {
      return await imageSearchTool(
        () => loadElectronAiSettings(SETTINGS_PATH()),
        z.string().parse(query),
        typeof maxResults === 'number' ? maxResults : 8,
      )
    } catch (err) {
      return { images: [], method: 'error', error: String(err) }
    }
  })

  ipcMain.handle(
    'ai:fetch-image',
    async (_event, url: unknown): Promise<{ base64: string; mime: string } | null> => {
      try {
        const resp = await fetchRemoteImage(z.string().parse(url))
        if (!resp || !resp.ok || !resp.body) return null
        const declared = Number(resp.headers.get('content-length') ?? 0)
        if (declared > MAX_REMOTE_IMAGE_BYTES) return null

        const reader = resp.body.getReader()
        const chunks: Buffer[] = []
        let received = 0
        for (;;) {
          const { done, value } = await reader.read()
          if (done) break
          received += value.byteLength
          if (received > MAX_REMOTE_IMAGE_BYTES) {
            await reader.cancel()
            return null
          }
          chunks.push(Buffer.from(value))
        }
        const buf = Buffer.concat(chunks)
        const ct = resp.headers.get('content-type') ?? ''
        const mime = ct.includes('png')
          ? 'image/png'
          : ct.includes('gif')
            ? 'image/gif'
            : 'image/jpeg'
        return { base64: buf.toString('base64'), mime }
      } catch {
        return null
      }
    },
  )
}

let sheetsProjectStore: ProjectStore | null = null
let sheetsProjectIpcRegistered = false

function getSheetsProjectStore(): ProjectStore {
  if (!sheetsProjectStore) sheetsProjectStore = new ProjectStore(app.getPath('userData'))
  return sheetsProjectStore
}

export function registerProjectIpc(): void {
  if (sheetsProjectIpcRegistered) return
  sheetsProjectIpcRegistered = true

  ipcMain.handle(
    'project:resolveChat',
    (event, args: { filePath: string | null; tempChatId?: string; sessionId?: string }) => {
      const store = getSheetsProjectStore()
      store.ensureDefaultProject()

      let resolvedPath = args.filePath
      if (!resolvedPath && args.sessionId) {
        const tabEntry = sheetsTabs.get(event.sender.id)
        if (tabEntry) {
          resolvedPath = tabEntry.sessions.get(args.sessionId)?.path ?? null
        }
      }

      if (!resolvedPath) {
        return { projectId: 'default', chatId: args.tempChatId ?? `unsaved-${Date.now()}` }
      }
      return store.resolveChatForFile(resolvedPath)
    },
  )

  ipcMain.handle('project:appendChat', rejectLegacyChatWrite)

  ipcMain.handle(
    'project:loadChat',
    (_event, args: { projectId: string; chatId: string; limit?: number }) => {
      return getSheetsProjectStore().loadChat(args.projectId, args.chatId, args.limit ?? 200)
    },
  )

  ipcMain.handle(
    'project:rebindChat',
    (
      event,
      args: {
        projectId: string
        tempChatId: string
        newChatId?: string
        newFilePath?: string
        sessionId?: string
      },
    ) => {
      const store = getSheetsProjectStore()
      let path = args.newFilePath ?? null
      if (!path && args.sessionId) {
        path = resolveSheetsSessionPath(event.sender.id, args.sessionId)
      }
      if (path) {
        return store.rebindChatToFile(args.projectId, args.tempChatId, path)
      }
      if (args.newChatId) store.rebindChat(args.projectId, args.tempChatId, args.newChatId)
      return { projectId: args.projectId, chatId: args.newChatId ?? args.tempChatId }
    },
  )
}

export function resolveSheetsSessionPath(senderId: number, sessionId: string): string | null {
  return sheetsTabs.get(senderId)?.sessions.get(sessionId)?.path ?? null
}

export async function prepareSheetsAgentSave(
  wc: WebContents,
  capture: AgentNativeSaveCapture,
  signal: AbortSignal,
): Promise<PreparedAgentNativeSave> {
  const entry = sheetsTabs.get(wc.id)
  const binding = agentWorkspaceBinding(wc)
  if (!entry || !binding || binding.kind !== 'sheets')
    throw new Error('DOCUMENT_CLOSED: no bound workbook authority')
  const request = workbookSaveRequestSchema.parse(structuredClone(capture.nativePayload))
  if (
    request.mode !== 'save' ||
    request.targetPath !== undefined ||
    request.editsTransferId !== undefined ||
    request.csvContent !== undefined
  )
    throw new Error(
      'CAPABILITY_DENIED: Agent saves accept only the current native workbook snapshot',
    )
  const nativeSession = entry.sessions.get(request.sessionId)
  if (nativeSession?.committedNeedsReopen) throw new Error(nativeSession.committedNeedsReopen)
  if (
    !nativeSession ||
    nativeSession.unsavedNew ||
    nativeSession.suggestSaveAs ||
    nativeSession.csvSourcePath
  )
    throw new Error('SAVE_NEEDS_PATH: choose a native workbook destination first')
  const targetPath = nativeSession.restoreTarget ?? nativeSession.path
  if (entry.currentPath !== targetPath || !/\.xls[xm]$/i.test(targetPath))
    throw new Error('CAPABILITY_DENIED: save snapshot belongs to a different workbook')
  const expectedFileSha256 = nativeSession.restoreTarget
    ? nativeSession.restoreTargetSha
    : nativeSession.sha256
  if (!expectedFileSha256)
    throw new Error('EXTERNAL_MODIFICATION: native open baseline is unavailable')
  const release = reserveNativeDocumentSave(targetPath, `agent-sheets:${capture.captureId}`)
  let tempDir: string | undefined
  const bindingKey = JSON.stringify(binding)
  const assertCurrent = () => {
    if (signal.aborted) throw new Error('WRITE_EPOCH_REVOKED: workbook save was cancelled')
    if (
      wc.isDestroyed() ||
      sheetsTabs.get(wc.id) !== entry ||
      entry.currentPath !== targetPath ||
      entry.sessions.get(request.sessionId) !== nativeSession ||
      JSON.stringify(agentWorkspaceBinding(wc)) !== bindingKey
    )
      throw new Error('DOCUMENT_CLOSED: native workbook binding changed during save')
  }
  const cleanup = async () => {
    release()
    if (tempDir) {
      const owned = tempDir
      tempDir = undefined
      await rm(owned, { recursive: true, force: true }).catch(() => undefined)
    }
  }
  try {
    assertCurrent()
    tempDir = await mkdtemp(join(app.getPath('temp'), 'neuprose-sheets-save-'))
    assertCurrent()
    const serializedPath = join(
      tempDir,
      /\.xlsm$/i.test(targetPath) ? 'snapshot.xlsm' : 'snapshot.xlsx',
    )
    await writeWorkbookAgentSnapshot(entry.client, nativeSession, request, serializedPath, tempDir)
    assertCurrent()
    const bytes = await readFile(serializedPath)
    assertCurrent()
    return {
      targetPath,
      bytes,
      expectedFileSha256,
      assertCurrent,
      async reopenStaged(path) {
        assertCurrent()
        const stagedSessions = new Map<string, SessionInfo>()
        let opened: WorkbookFile | undefined
        try {
          opened = await openWorkbookSession(entry.client, path, stagedSessions, {
            password: nativeSession.password,
          })
          assertCurrent()
          return {
            opened: true,
            format: 'xlsx',
            detail: {
              sheetCount: opened.sheets.length,
              fileBytes: opened.fileBytes,
              nativeReader: 'xlsx-sidecar',
              revision: capture.revision,
            },
          }
        } finally {
          if (opened) {
            const staged = stagedSessions.get(opened.sessionId)
            await entry.client.close(opened.sessionId).catch(() => undefined)
            if (staged) await rm(staged.snapshotPath, { force: true }).catch(() => undefined)
          }
        }
      },
      commitNative({ serializedSha256, validation }) {
        assertCurrent()
        if (validation.format !== 'xlsx' || validation.opened !== true)
          throw new Error('INVALID_SAVE_RECEIPT: workbook was not reopened')

        entry.sessions.set(
          request.sessionId,
          nativeSession.restoreTarget
            ? { ...nativeSession, restoreTargetSha: serializedSha256 }
            : { ...nativeSession, sha256: serializedSha256 },
        )
        return {
          kind: 'sheets-native-save',
          captureId: capture.captureId,
          revision: capture.revision,
          serializedSha256,
          snapshotBaseRetained: true,
        }
      },
      afterCommit() {
        clearWorkbookRecovery(targetPath)
      },
      discard: cleanup,
    }
  } catch (error) {
    await cleanup()
    throw error
  }
}

/** Only the final complete package may replace the destination. In particular the
 * phase-one package is never a user-visible commit. All renderer edits remain
 * pending if either serializer fails. */
async function publishWorkbookSnapshot(
  client: XlsxSidecarClient, session: SessionInfo, request: WorkbookSaveRequest,
  target: string, beforeCommit?: () => void | Promise<void>, exclusive = false,
): Promise<{ touchedEntries: readonly string[]; sha256: string }> {
  let touchedEntries: readonly string[] = []
  let sha256 = ''
  await atomicWriteVia(target, async (stage) => {
    touchedEntries = await writeWorkbookAgentSnapshot(client, session, request, stage)
    sha256 = await sha256File(stage)
  }, beforeCommit, { exclusive })
  return { touchedEntries, sha256 }
}

async function writeWorkbookAgentSnapshot(
  client: XlsxSidecarClient,
  session: SessionInfo,
  request: WorkbookSaveRequest,
  target: string,
  tempDir?: string,
): Promise<readonly string[]> {
  const hasShifts =
    request.structuralOps.length > 0 ||
    request.sheetOps.some((op) => op.kind !== 'set-sheet-tab-color')
  const heldTables = request.structuralOps.length ? request.tableAdditions : []
  const heldTableEdits = request.structuralOps.length
    ? (request.tableEdits ?? []).filter((edit) => edit.area !== undefined)
    : []
  const heldPivots = hasShifts ? request.pivotAdditions : []
  const heldNames = hasShifts ? request.definedNamesState : null
  const heldSlicers = hasShifts ? request.slicerState : null
  const split =
    heldTables.length ||
    heldTableEdits.length ||
    heldPivots.length ||
    heldNames != null ||
    heldSlicers != null
  if (!split) {
    return (await writeWorkbookTo(client, session, request, target)).touchedEntries
  }
  const scratch = tempDir ?? await mkdtemp(join(app.getPath('temp'), 'neuprose-sheets-phases-'))
  try {
    const phaseOne = join(scratch, 'phase-one.xlsx')
    const first = await writeWorkbookTo(
      client,
      session,
      {
        ...request,
        tableAdditions: heldTables.length ? [] : request.tableAdditions,
        tableEdits: (request.tableEdits ?? []).filter((edit) => !heldTableEdits.includes(edit)),
        pivotAdditions: heldPivots.length ? [] : request.pivotAdditions,
        definedNamesState: null,
        slicerState: null,
      },
      phaseOne,
    )
    const stagedSessions = new Map<string, SessionInfo>()
    const opened = await openWorkbookSession(client, phaseOne, stagedSessions, {
      password: session.password,
    })
    const next = stagedSessions.get(opened.sessionId)!
    try {
      // Some importers renumber worksheet IDs after reordering. Rebind held
      // operations by their post-rename names instead of trusting the old IDs.
      const finalNames = new Map(session.sheetNames)
      for (const op of request.sheetOps) {
        if (op.kind === 'add-sheet' || op.kind === 'duplicate-sheet') finalNames.set(op.sheetId, op.name)
        else if (op.kind === 'rename-sheet') finalNames.set(op.sheetId, op.newName)
        else if (op.kind === 'remove-sheet') finalNames.delete(op.sheetId)
      }
      const newIds = new Map([...next.sheetNames].map(([id, name]) => [name, id]))
      const rebound = (id: string) => {
        const name = finalNames.get(id)
        const fresh = name === undefined ? undefined : newIds.get(name)
        if (!fresh) throw new Error('Worksheet for pending table/pivot was removed; save was not applied.')
        return fresh
      }
      const second = await writeWorkbookTo(
        client,
        next,
        {
          ...request,
          sessionId: opened.sessionId,
          edits: [],
          bulkConstantFills: [],
          structuralOps: [],
          chartEdits: [],
          visualEdits: [],
          visualAdditions: [],
          cellImageAdditions: [],
          tableAdditions: heldTables.map(t => ({ ...t, sheetId: rebound(t.sheetId) })),
          tableEdits: heldTableEdits.map(t => ({ ...t, sheetId: rebound(t.sheetId) })),
          pivotAdditions: heldPivots.map(p => ({ ...p, sheetId: rebound(p.sheetId), sourceSheetId: rebound(p.sourceSheetId) })),
          sheetOps: [],
          sheetOrder: [],
          filterStates: [],
          hyperlinkEdits: [],
          cfStates: [],
          dvStates: [],
          pageSetupStates: [],
          noteStates: [],
          pivotCacheRefreshPaths: [],
          pivotRefreshUpdates: [],
          sheetProtections: [],
          sparklineAdditions: [],
          formulaValues: [],
          definedNamesState: heldNames,
          themeState: null,
          workbookProtectionState: null,
          protectedRangeStates: [],
          redactionStates: null,
          slicerState: heldSlicers == null ? null : {
            ...heldSlicers,
            slicers: heldSlicers.slicers.map(s => ({ ...s, sheetId: rebound(s.sheetId) })),
          },
          externalLinkOps: null,
        },
        target,
      )
      return [...new Set([...first.touchedEntries, ...second.touchedEntries])]
    } finally {
      await client.close(opened.sessionId).catch(() => undefined)
      await rm(next.snapshotPath, { force: true }).catch(() => undefined)
    }
  } finally {
    if (!tempDir) await rm(scratch, { recursive: true, force: true }).catch(() => undefined)
  }
}

async function writeWorkbookTo(
  client: XlsxSidecarClient,
  session: SessionInfo,
  request: WorkbookSaveRequest,
  targetPath: string,
): Promise<Awaited<ReturnType<typeof saveWorkbookViaSidecar>>> {

  const addedSheetNames = new Map<string, string>()

  const duplicateSources = new Map<string, string>()
  const renames: { sheetName: string; newName: string }[] = []
  const removals: string[] = []
  const hiddenChanges: { sheetName: string; hidden: boolean }[] = []
  const tabColorStates: { sheetName: string; color: string | null }[] = []
  let orderChanged = false
  for (const op of request.sheetOps) {
    if (op.kind === 'add-sheet') {
      addedSheetNames.set(op.sheetId, op.name)
      continue
    }
    if (op.kind === 'duplicate-sheet') {

      const sourceName = session.sheetNames.get(op.sourceSheetId)
      if (!sourceName) throw new Error(`Unknown duplicate source ${op.sourceSheetId}.`)
      addedSheetNames.set(op.sheetId, op.name)
      duplicateSources.set(op.sheetId, sourceName)
      continue
    }
    if (op.kind === 'reorder-sheets') {
      orderChanged = true
      continue
    }
    const sheetName = addedSheetNames.get(op.sheetId) ?? session.sheetNames.get(op.sheetId)
    if (!sheetName) throw new Error(`Unknown worksheet ${op.sheetId}.`)
    if (op.kind === 'rename-sheet') renames.push({ sheetName, newName: op.newName })
    else if (op.kind === 'set-sheet-hidden') {
      hiddenChanges.push({ sheetName, hidden: op.hidden })
    } else if (op.kind === 'set-sheet-tab-color') {
      tabColorStates.push({ sheetName, color: op.color })
    } else removals.push(sheetName)
  }
  const renameByOriginal = new Map(renames.map((rename) => [rename.sheetName, rename.newName]))
  const resolveSheetName = (sheetId: string): string => {
    const sheetName = addedSheetNames.get(sheetId) ?? session.sheetNames.get(sheetId)
    if (!sheetName) throw new Error(`Unknown worksheet ${sheetId}.`)
    return sheetName
  }
  let sheetPlan: SheetEditPlan | undefined
  if (request.sheetOps.some((op) => op.kind !== 'set-sheet-tab-color')) {
    sheetPlan = {
      renames,
      additions: [...addedSheetNames].map(([sheetId, name]) => ({
        name,
        sourceSheetName: duplicateSources.get(sheetId),
      })),
      removals,
      hiddenChanges,
      orderChanged,
      order: request.sheetOrder.map((sheetId) => {
        const original = resolveSheetName(sheetId)
        return addedSheetNames.has(sheetId)
          ? original
          : (renameByOriginal.get(original) ?? original)
      }),
    }
  }

  const edits: CellEdit[] = request.edits.map((edit) => ({
    sheetName: resolveSheetName(edit.sheetId),
    row: edit.row,
    column: edit.column,
    writeValue: edit.writeValue,
    cell: { value: edit.value, formula: edit.formula },
    style: edit.style,
    rich: edit.rich,
    styleReset: edit.styleReset,
  }))
  const bulkConstantFills = (request.bulkConstantFills ?? []).map(({ sheetId, ...fill }) => ({
    sheetName: resolveSheetName(sheetId),
    ...fill,
  }))
  const opsBySheet = new Map<string, SheetStructuralOps['ops'][number][]>()
  for (const op of request.structuralOps) {
    const sheetName = resolveSheetName(op.sheetId)
    const sheetOps = opsBySheet.get(sheetName) ?? []
    if ('range' in op) {
      sheetOps.push({ kind: op.kind, range: op.range })
    } else if ('size' in op) {
      sheetOps.push({ kind: op.kind, start: op.start, end: op.end, size: op.size })
    } else if ('level' in op) {
      sheetOps.push({
        kind: op.kind,
        start: op.start,
        end: op.end,
        level: op.level,
        ...(op.collapsed === undefined ? {} : { collapsed: op.collapsed }),
      })
    } else if ('summaryBelow' in op) {
      sheetOps.push({
        kind: op.kind,
        summaryBelow: op.summaryBelow,
        summaryRight: op.summaryRight,
      })
    } else if ('hidden' in op) {
      sheetOps.push({ kind: op.kind, start: op.start, end: op.end, hidden: op.hidden })
    } else if ('style' in op) {
      sheetOps.push({ kind: op.kind, start: op.start, end: op.end, style: op.style })
    } else if ('before' in op) {
      sheetOps.push({ kind: op.kind, index: op.index, count: op.count, before: op.before })
    } else {
      sheetOps.push({ kind: op.kind, index: op.index, count: op.count })
    }
    opsBySheet.set(sheetName, sheetOps)
  }
  const structuralOps: SheetStructuralOps[] = [...opsBySheet].map(([sheetName, ops]) => ({
    sheetName,
    ops,
  }))
  const filterStates = request.filterStates.map((state) => ({
    sheetName: resolveSheetName(state.sheetId),
    filter: state.filter,
    hiddenRows: state.hiddenRows,
    visibilityRange: state.visibilityRange,
  }))
  const linksBySheet = new Map<string, { row: number; column: number; target: string | null }[]>()
  for (const link of request.hyperlinkEdits) {
    const sheetName = resolveSheetName(link.sheetId)
    const sheetLinks = linksBySheet.get(sheetName) ?? []
    sheetLinks.push({ row: link.row, column: link.column, target: link.target })
    linksBySheet.set(sheetName, sheetLinks)
  }
  const hyperlinkEdits = [...linksBySheet].map(([sheetName, links]) => ({
    sheetName,
    edits: links,
  }))
  const cfStates = request.cfStates.map((state) => ({
    sheetName: resolveSheetName(state.sheetId),
    rules: state.rules,
  }))
  const dvStates = request.dvStates.map((state) => ({
    sheetName: resolveSheetName(state.sheetId),
    rules: state.rules,
  }))
  const sheetProtections = request.sheetProtections.map(({ sheetId, ...state }) => ({
    sheetName: resolveSheetName(sheetId),
    ...state,
  }))
  const protectedRangeStates = request.protectedRangeStates.map((state) => ({
    sheetName: resolveSheetName(state.sheetId),
    ranges: state.ranges,
  }))
  const pageSetupStates = request.pageSetupStates.map(({ sheetId, ...state }) => ({
    sheetName: resolveSheetName(sheetId),
    ...state,
  }))
  const noteStates = request.noteStates.map(({ sheetId, notes }) => ({
    sheetName: resolveSheetName(sheetId),
    notes,
  }))
  const visualAdditions = request.visualAdditions.map((addition) => ({
    sheetName: resolveSheetName(addition.sheetId),
    anchor: addition.anchor,
    chart: addition.chart,
    shape: addition.shape,
    image: addition.image,
  }))
  const cellImageAdditions = (request.cellImageAdditions ?? []).map(({ sheetId, ...addition }) => ({
    sheetName: resolveSheetName(sheetId),
    ...addition,
  }))
  const tableAdditions = request.tableAdditions.map((table) => ({
    sheetName: resolveSheetName(table.sheetId),
    area: table.area,
    name: table.name,
    columnNames: table.columnNames,
    style: table.style,
    bandedRows: table.bandedRows,
    options: {
      headerRow: table.headerRow,
      totalsRow: table.totalsRow,
      firstColumn: table.firstColumn,
      lastColumn: table.lastColumn,
      bandedColumns: table.bandedColumns,
      filterButton: table.filterButton,
    },
  }))
  const tableEdits = (request.tableEdits ?? []).map(({ sheetId, ...edit }) => ({
    ...edit,
    sheetName: resolveSheetName(sheetId),
  }))
  const pivotAdditions = request.pivotAdditions.map((pivot) => ({
    sheetName: resolveSheetName(pivot.sheetId),
    sourceSheetName: resolveSheetName(pivot.sourceSheetId),
    sourceArea: pivot.sourceArea,
    location: pivot.location,
    name: pivot.name,
    fieldNames: pivot.fieldNames,
    rowFieldIndices: pivot.rowFieldIndices,
    columnFieldIndex: pivot.columnFieldIndex,
    pageFieldIndices: pivot.pageFieldIndices,
    pageLevelItems: pivot.pageLevelItems,
    pageItems: pivot.pageItems,
    rowItems: pivot.rowItems,
    rowLevelItems: pivot.rowLevelItems,
    rowLines: pivot.rowLines,
    columnItems: pivot.columnItems,
    columnFieldIndices: pivot.columnFieldIndices,
    colLevelItems: pivot.colLevelItems,
    colLines: pivot.colLines,
    groupings: pivot.groupings,
    filters: pivot.filters,
    rowHiddenItems: pivot.rowHiddenItems,
    colHiddenItems: pivot.colHiddenItems,
    values: pivot.values,
  }))
  const sparklineAdditions = request.sparklineAdditions.map(({ sheetId, ...group }) => ({
    sheetName: resolveSheetName(sheetId),
    ...group,
  }))

  const slicerState =
    request.slicerState === null
      ? null
      : {
          slicers: request.slicerState.slicers.map(({ sheetId, ...control }) => ({
            ...control,
            sheetName: resolveSheetName(sheetId),
          })),
          removals: [...request.slicerState.removals],
        }

  const formulaValuesBySheet = new Map<
    string,
    { row: number; column: number; value: string | number | boolean | null | { error: string } }[]
  >()
  for (const cell of request.formulaValues) {
    const sheetName = resolveSheetName(cell.sheetId)
    const list = formulaValuesBySheet.get(sheetName) ?? []
    list.push({ row: cell.row, column: cell.column, value: cell.value })
    formulaValuesBySheet.set(sheetName, list)
  }
  const formulaValues = [...formulaValuesBySheet].map(([sheetName, cells]) => ({
    sheetName,
    cells,
  }))

  const redactionStates =
    (request.redactionStates ?? null)?.map((state) => ({
      sheetName: state.sheetName,
      marks: state.marks.map((mark) => ({
        startRow: mark.startRow,
        endRow: mark.endRow,
        startColumn: mark.startColumn,
        endColumn: mark.endColumn,
        label: mark.label,

        ...('previousFill' in mark ? { previousFill: mark.previousFill ?? null } : {}),
      })),
    })) ?? null
  const encryptedSaveTempDir = session.password
    ? await mkdtemp(join(app.getPath('temp'), 'neuprose-encrypted-save-'))
    : undefined
  const plainTargetPath = encryptedSaveTempDir
    ? join(encryptedSaveTempDir, 'workbook.xlsx')
    : targetPath
  let mutation: Awaited<ReturnType<typeof saveWorkbookViaSidecar>>
  try {
    mutation = await saveWorkbookViaSidecar({
      client,

      sourcePath: session.snapshotPath,
      targetPath: plainTargetPath,
      edits,
      bulkConstantFills,
      structuralOps,
      chartEdits: request.chartEdits,

      visualEdits: request.visualEdits,
      sheetPlan,
      filterStates,
      hyperlinkEdits,
      cfStates,
      dvStates,
      sheetProtections,
      tabColorStates,
      definedNamesState: request.definedNamesState,
      themeState: request.themeState,
      workbookProtectionState: request.workbookProtectionState,
      protectedRangeStates,
      visualAdditions,
      cellImageAdditions,
      pageSetupStates,
      noteStates,
      tableAdditions,
      tableEdits,
      pivotAdditions,
      sparklineAdditions,
      slicerState,
      formulaValues,
      pivotCacheRefreshPaths: request.pivotCacheRefreshPaths,

      pivotRefreshUpdates: request.pivotRefreshUpdates.map((update) => ({
        cachePath: update.cachePath,
        sheetName: resolveSheetName(update.sheetId),
        newOutputRef: update.newOutputRef,
        ...(update.relayout === undefined
          ? {}
          : {
              relayout: (({ sheetId: _sheetId, sourceSheetId, ...rest }) => ({
                ...rest,
                sourceSheetName: resolveSheetName(sourceSheetId),
              }))(update.relayout),
            }),
      })),
      redactionStates,
      externalLinkOps: request.externalLinkOps,
    })
    if (session.password) {
      const encryptedBytes = encryptOoxml(await readFile(plainTargetPath), session.password)
      await atomicWriteFile(targetPath, encryptedBytes)
    }
  } finally {
    if (encryptedSaveTempDir) {
      await rm(encryptedSaveTempDir, { recursive: true, force: true }).catch(() => undefined)
    }
  }
  return mutation
}

let sessionSnapshotDirectoryPromise: Promise<string> | undefined

async function createSessionSnapshotDirectory(): Promise<string> {
  const root = join(app.getPath('temp'), 'neuprose-sheets-sessions')
  await mkdir(root, { recursive: true, mode: 0o700 })
  const directory = join(root, `${process.pid}-${randomUUID()}`)
  await mkdir(directory, { mode: 0o700 })

  const previousDirectories = await readdir(root, { withFileTypes: true })
  await Promise.all(
    previousDirectories.map(async (entry) => {
      if (!entry.isDirectory() || entry.name === directory.slice(root.length + 1)) return
      const match = /^(\d+)-/.exec(entry.name)
      if (!match) return
      const pid = Number(match[1])
      if (pid !== process.pid) {
        try {
          process.kill(pid, 0)
          return
        } catch (error) {
          if ((error as NodeJS.ErrnoException).code !== 'ESRCH') return
        }
      }
      await rm(join(root, entry.name), { recursive: true, force: true }).catch(() => undefined)
    }),
  )
  return directory
}

async function getSessionSnapshotDirectory(): Promise<string> {
  if (!sessionSnapshotDirectoryPromise) {
    sessionSnapshotDirectoryPromise = createSessionSnapshotDirectory().catch((error: unknown) => {
      sessionSnapshotDirectoryPromise = undefined
      throw error
    })
  }
  return sessionSnapshotDirectoryPromise
}

async function isCfbWorkbookFile(path: string): Promise<boolean> {
  const handle = await open(path, 'r')
  try {
    const header = Buffer.alloc(8)
    const { bytesRead } = await handle.read(header, 0, header.length, 0)
    return isCfbFile(header.subarray(0, bytesRead))
  } finally {
    await handle.close()
  }
}

async function snapshotWorkbook(path: string, bytes?: Buffer): Promise<string> {
  const dir = await getSessionSnapshotDirectory()
  const snapshotPath = join(dir, `${randomUUID()}.xlsx`)
  if (bytes) await writeFile(snapshotPath, bytes, { mode: 0o600 })
  else await copyFile(path, snapshotPath)
  return snapshotPath
}

let cachedShortDate: string | undefined

function systemShortDate(): string {
  if (cachedShortDate === undefined) {
    cachedShortDate = shortDatePatternForSystemLocale(app.getSystemLocale())
    setSystemShortDate(cachedShortDate)
  }
  return cachedShortDate
}

async function discardPreparedOpen(prepared: {
  openPath: string
  importTempDir?: string | undefined
}): Promise<void> {
  unsavedNewWorkbooks.delete(prepared.openPath)
  if (prepared.importTempDir !== undefined)
    await cleanupImportTempDirectory(app.getPath('temp'), prepared.importTempDir)
}

async function openWorkbookSession(
  client: XlsxSidecarClient,
  path: string,
  sessions: Map<string, SessionInfo>,
  options?: {
    suggestSaveAs?: string | undefined
    csvImport?: boolean | undefined
    csvSourcePath?: string | undefined
    emptyCsv?: boolean | undefined
    importTempDir?: string | undefined
    restoreTarget?: string | undefined
    emptySource?: boolean | undefined
    unsavedNew?: boolean | undefined
    password?: string | undefined
    expectedSha?: string | undefined
    expectedCsvSha?: string | undefined
  },
): Promise<WorkbookFile> {
  const {
    suggestSaveAs,
    csvImport,
    csvSourcePath,
    emptyCsv,
    importTempDir,
    restoreTarget,
    emptySource,
    unsavedNew,
    password,
  } = options ?? {}

  const sourceBytes = (await isCfbWorkbookFile(path)) ? await readFile(path) : undefined
  const encryptedBytes = sourceBytes && isEncryptedOoxml(sourceBytes) ? sourceBytes : undefined
  const encrypted = encryptedBytes !== undefined
  if (encryptedBytes && password === undefined) {
    throw new Error('This workbook is password-protected. PASSWORD_REQUIRED')
  }
  const snapshotBytes = encryptedBytes ? await decryptOoxml(encryptedBytes, password!) : undefined

  const snapshotPath = await snapshotWorkbook(path, snapshotBytes)
  let openedSessionId: string | undefined
  try {
    const [rawOpened, digest, fileBytes, restoreTargetSha, csvSourceSha] = await Promise.all([
      client.open(snapshotPath, getUiLang(), systemShortDate()),
      sourceBytes
        ? createHash('sha256').update(sourceBytes).digest('hex')
        : sha256File(snapshotPath),
      sourceBytes ? sourceBytes.byteLength : stat(snapshotPath).then((s) => s.size),

      restoreTarget === undefined
        ? Promise.resolve(undefined)
        : sha256File(restoreTarget).catch(() => undefined),
      csvSourcePath === undefined
        ? Promise.resolve(undefined)
        : sha256File(csvSourcePath).catch(() => undefined),
    ])
    const opened = sidecarOpenResultSchema.parse(rawOpened)
    openedSessionId = opened.sessionId
    if ((options?.expectedSha !== undefined && digest !== options.expectedSha) ||
        (options?.expectedCsvSha !== undefined && csvSourceSha !== options.expectedCsvSha))
      throw new Error(tm('errDiskChanged'))
    sessions.set(opened.sessionId, {
      path,
      snapshotPath,
      sha256: digest,
      sheetNames: new Map(opened.sheets.map((sheet) => [sheet.id, sheet.name])),
      automaticRecoveryDisabled: !allowsAutomaticWorkbookRecovery(opened.sheets),
      ...(encrypted ? { password: password! } : {}),
      ...(suggestSaveAs === undefined ? {} : { suggestSaveAs }),
      ...(csvImport ? { csvImport } : {}),
      ...(csvSourcePath === undefined ? {} : { csvSourcePath }),
      ...(csvSourceSha === undefined ? {} : { csvSourceSha }),
      ...(importTempDir === undefined ? {} : { importTempDir }),
      ...(restoreTarget === undefined ? {} : { restoreTarget }),
      ...(restoreTargetSha === undefined ? {} : { restoreTargetSha }),
      ...(emptySource ? { emptySource } : {}),
      ...(unsavedNew ? { unsavedNew } : {}),
    })
    unsavedNewWorkbooks.delete(path)
    return workbookFileSchema.parse({
      ...opened,

      path: restoreTarget ?? path,
      sha256: digest,
      fileBytes,
      nativeSourceBytes: Uint8Array.from(snapshotBytes ?? (await readFile(snapshotPath))),
      readOnly: false,
      needsSaveAs: suggestSaveAs !== undefined,
      passwordProtected: encrypted,
      ...(unsavedNew ? { unsavedNew: true } : {}),
      ...(csvSourcePath === undefined ? {} : { csvPath: csvSourcePath }),
      ...(emptyCsv ? { emptyCsv: true } : {}),
      restoredFromRecovery: restoreTarget !== undefined,
      automaticRecoveryDisabled: !allowsAutomaticWorkbookRecovery(opened.sheets),
    })
  } catch (error) {
    if (openedSessionId) {
      sessions.delete(openedSessionId)
      await client.close(openedSessionId).catch(() => undefined)
    }
    await rm(snapshotPath, { force: true }).catch(() => undefined)
    unsavedNewWorkbooks.delete(path)
    if (importTempDir !== undefined) {
      await cleanupImportTempDirectory(app.getPath('temp'), importTempDir)
    }
    throw error
  }
}

async function openEmptyXlsx(path: string): Promise<{
  openPath: string
  importTempDir: string
  restoreTarget: string
  emptySource: true
}> {
  const directory = join(app.getPath('temp'), 'neuprose-imports', randomUUID())
  await mkdir(directory, { recursive: true })
  const openPath = join(directory, basename(path))
  try {
    await writeFile(openPath, (await csvToXlsxBufferForOpen('', 'Sheet1')).buffer)
  } catch (error) {
    await cleanupImportTempDirectory(app.getPath('temp'), directory)
    throw error
  }
  return { openPath, importTempDir: directory, restoreTarget: path, emptySource: true }
}

function legacyCsvCharset(): string | undefined {
  const byLang: Readonly<Record<string, string>> = {
    zh: 'gb18030',
    'zh-TW': 'big5',
    ja: 'shift_jis',
    ko: 'euc-kr',
  }
  const uiLocale = getUiLang()
  const systemLanguage = app.getPreferredSystemLanguages()[0]?.toLowerCase().split(/[-_]/)[0]
  return byLang[uiLocale] ?? (systemLanguage ? byLang[systemLanguage] : undefined)
}

async function promptOdsImport(
  parent: BrowserWindow | undefined,
  extension: string,
): Promise<boolean> {
  if (readLegacyImportSkip(APP_SETTINGS_PATH(), 'ods')) return true
  const options = {
    type: 'warning' as const,
    message: tm('odsImportMsg', { ext: extension }),
    detail: tm('odsImportDetail'),
    buttons: [tm('odsImportConvertBtn'), tm('btnCancel')],
    defaultId: 0,
    cancelId: 1,
    noLink: true,
    checkboxLabel: tm('importSkipConfirm'),
  }
  const { response, checkboxChecked } = parent
    ? await dialog.showMessageBox(parent, options)
    : await dialog.showMessageBox(options)
  if (response !== 0) return false
  if (checkboxChecked) {
    try {
      writeLegacyImportSkip(APP_SETTINGS_PATH(), 'ods', true)
    } catch {

    }
  }
  return true
}

async function prepareWorkbookForOpen(
  client: XlsxSidecarClient,
  path: string,
  contents?: WebContents | undefined,
  parent?: BrowserWindow | undefined,
  options?: {
    skipRecoveryPrompt?: boolean

    import?: {
      readonly onProgress?: (progress: CsvImportProgress) => void
      readonly signal?: AbortSignal
    }
  },
): Promise<{
  openPath: string
  suggestSaveAs?: string
  csvImport?: boolean
  csvSourcePath?: string
  csvSourceSha?: string
  emptyCsv?: boolean
  importTempDir?: string
  restoreTarget?: string
  emptySource?: boolean
  unsavedNew?: boolean
} | null> {

  const unsavedNew = unsavedNewWorkbooks.get(path)
  if (unsavedNew !== undefined) {
    const base = {
      suggestSaveAs: unsavedNew.suggestSaveAs,
      importTempDir: unsavedNew.tempDir,
      unsavedNew: true,
    }

    const recovery = pendingUnsavedNewRecoveryFor(unsavedNew.suggestSaveAs)
    if (recovery) {
      const choice =
        contents && !contents.isDestroyed()
          ? await promptRecoveryRestore(contents, unsavedNew.suggestSaveAs, recovery, false)
          : await promptRecoveryRestoreNative(unsavedNew.suggestSaveAs, recovery, parent, false)

      if (choice === 'restore') {
        try {
          await copyFile(recovery, path)
        } catch (error) {
          await discardPreparedOpen({ openPath: path, importTempDir: unsavedNew.tempDir })
          throw error
        }
      } else if (choice === 'discard') forgetUnsavedNewRecovery(unsavedNew.suggestSaveAs)
    }
    return { openPath: path, ...base }
  }
  const extension = path.slice(path.lastIndexOf('.') + 1).toLowerCase()

  const odfImport = extension === 'ods' || extension === 'ots'
  if (odfImport && !options?.skipRecoveryPrompt && !(await promptOdsImport(parent, extension))) {
    return null
  }
  if (!odfImport && extension !== 'csv' && extension !== 'tsv' && extension !== 'xls') {

    const recovery = options?.skipRecoveryPrompt ? undefined : pendingRecoveryFor(path)
    if (recovery) {
      const choice =
        contents && !contents.isDestroyed()
          ? await promptRecoveryRestore(contents, path, recovery)
          : await promptRecoveryRestoreNative(path, recovery, parent)
      if (choice === 'restore') return { openPath: recovery, restoreTarget: path }
      if (choice === 'discard') clearWorkbookRecovery(path)
    }
    if (extension === 'xlsx' && (await stat(path)).size === 0) return openEmptyXlsx(path)
    return { openPath: path }
  }
  const stem = basename(path).replace(/\.[^.]+$/, '')
  const directory = join(app.getPath('temp'), 'neuprose-imports', randomUUID())
  await mkdir(directory, { recursive: true })
  const openPath = join(directory, `${stem}.xlsx`)
  let emptyCsv = false
  let csvSourceSha: string | undefined
  try {
    if (extension === 'csv' || extension === 'tsv') {
      const csvStat = await stat(path)
      const limitBytes = delimitedImportLimit()
      if (csvStat.size > limitBytes) {
        const limitMb = Math.round(limitBytes / 1024 / 1024)
        const sizeMb = (csvStat.size / 1024 / 1024).toFixed(1)
        throw new Error(`${tm('errTooLarge', { mb: limitMb })} (${sizeMb} MB)`)
      }
      // Bind the baseline to the exact bytes being imported, not a later
      // read of the user file after the potentially long conversion.
      const sourceBytes = await readFile(path)
      csvSourceSha = createHash('sha256').update(sourceBytes).digest('hex')
      const converted = await csvToXlsxBufferForOpen(
        decodeCsvBuffer(sourceBytes, legacyCsvCharset()),
        'Sheet1',

        extension === 'tsv' ? '\t' : undefined,
        options?.import,
      )
      emptyCsv = converted.empty
      await writeFile(openPath, converted.buffer)
    } else {
      await client.convertWorkbook({ path, targetPath: openPath })
    }
  } catch (error) {
    await cleanupImportTempDirectory(app.getPath('temp'), directory)
    throw error
  }

  return extension === 'csv'
    ? {
        openPath,
        importTempDir: directory,
        csvImport: true,
        csvSourcePath: path,
        ...(csvSourceSha === undefined ? {} : { csvSourceSha }),
        ...(emptyCsv ? { emptyCsv: true } : {}),
      }
    : { openPath, importTempDir: directory, suggestSaveAs: path.replace(/\.[^.]+$/, '.xlsx') }
}

let extraFileMenuItems: MenuItemConstructorOptions[] = []

export function setSheetsExtraFileMenuItems(items: MenuItemConstructorOptions[]): void {
  extraFileMenuItems = items
}

let closeActiveTabHook: (() => void) | null = null
export function setSheetsCloseTabHook(fn: (() => void) | null): void {
  closeActiveTabHook = fn
}

function installApplicationMenu(): void {
  const sendMenuAction = sendSheetsMenuAction
  const labels = appMenuLabels(getUiLang())
  const appMenu = appMenuTemplate(process.platform, labels, {
    appLabel: app.name,
    extra: [settingsMenuItem(labels)],
  })
  Menu.setApplicationMenu(
    Menu.buildFromTemplate([
      ...(appMenu ? [appMenu] : []),
      {
        label: tm('menuFile'),
        submenu: [
          {
            label: tm('menuOpenWorkbook'),
            accelerator: 'CmdOrCtrl+O',
            click: () => sendMenuAction('open'),
          },
          ...(extraFileMenuItems.length > 0
            ? [{ type: 'separator' as const }, ...extraFileMenuItems]
            : []),
          { type: 'separator' },
          {
            label: tm('menuSave'),
            accelerator: 'CmdOrCtrl+S',
            click: () => sendMenuAction('save'),
          },
          {
            label: tm('menuSaveAs'),
            accelerator: 'Shift+CmdOrCtrl+S',
            click: () => sendMenuAction('save-as'),
          },
          { type: 'separator' },
          {
            label: tm('menuPrint'),
            accelerator: 'CmdOrCtrl+P',
            click: () => sendMenuAction('print'),
          },
          { type: 'separator' },
          {
            label: tm('menuExportPdf'),
            click: () => sendMenuAction('export-pdf'),
          },
          {
            label: tm('menuExportCsv'),
            click: () => sendMenuAction('export-csv'),
          },
          { type: 'separator' },
          closeActiveTabHook
            ? {
                label: process.platform === 'darwin' ? tm('menuClose') : tm('menuQuit'),
                accelerator: process.platform === 'darwin' ? 'CmdOrCtrl+W' : 'CmdOrCtrl+Q',
                click: () => closeActiveTabHook?.(),
              }
            : process.platform === 'darwin'
              ? { role: 'close' as const, label: tm('menuClose') }
              : { role: 'quit' as const, label: tm('menuQuit') },
          { type: 'separator' },
          settingsMenuItem(labels),
        ],
      },
      {
        label: tm('menuEdit'),
        submenu: [

          {
            label: tm('menuUndo'),
            accelerator: 'CmdOrCtrl+Z',
            click: () => sendMenuAction('undo'),
          },
          {
            label: tm('menuRedo'),
            accelerator: 'Shift+CmdOrCtrl+Z',
            click: () => sendMenuAction('redo'),
          },
          { type: 'separator' },
          { role: 'cut', label: labels.cut },
          { role: 'copy', label: labels.copy },
          { role: 'paste', label: labels.paste },
          { type: 'separator' },
          { role: 'selectAll', label: labels.selectAll },
        ],
      },

      viewMenuTemplate(labels, { devItems: !app.isPackaged, pageZoom: false }),
      windowMenuTemplate(process.platform, labels),
      helpMenuTemplate(labels),
    ]),
  )
}

export function stopSheetsSidecar(): void {
  sidecar?.stop()
  sidecar = null
}

export {
  installApplicationMenu as installSheetsMenu,
  startCaptureServer as startSheetsCaptureServer,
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
    if (m?.[1]) {
      await setDispatcher(`http://${m[1].trim()}`)
    } else {
      console.log('[proxy] system proxy = DIRECT, no dispatcher set')
    }
  } catch (e) {
    console.warn('[proxy] resolveProxy failed:', e)
  }
}

export function startSheetsStandalone(): void {
  registerRendererScheme()
  installNavigationGuard(app)
  installContextMenu(app, () => contextMenuLabels(getUiLang()))

  if (!app.isPackaged && process.env.NEUPROSE_USER_DATA) {
    app.setPath('userData', process.env.NEUPROSE_USER_DATA)
  }
  void applyMainProcessProxy()
  app.whenReady().then(() => {
    installRendererProtocol({ sheets: join(__dirname, '../renderer') })
    setUiLang(normalizeLang(process.env.NEUPROSE_LANG ?? app.getLocale()))
    app.setAccessibilitySupportEnabled(true)
    installApplicationMenu()
    startCaptureServer()
    return createSheetsWindow()
  })
  app.on('window-all-closed', () => {
    if (process.platform !== 'darwin') app.quit()
  })
  app.once('will-quit', () => {
    stopSheetsSidecar()
  })
  app.on('activate', () => {
    if (!mainWindow) void createSheetsWindow()
  })
}

function resolveSidecarPath(): string {
  const executable = process.platform === 'win32' ? 'xlsx-sidecar.exe' : 'xlsx-sidecar'
  if (runtime.sidecarPath) return runtime.sidecarPath
  if (process.env.XLSX_SIDECAR_PATH) return process.env.XLSX_SIDECAR_PATH
  if (app.isPackaged) return join(process.resourcesPath, 'native', executable)
  return join(app.getAppPath(), 'native', 'xlsx-engine', 'target', 'release', executable)
}

async function sha256File(path: string): Promise<string> {
  return new Promise((resolve, reject) => {
    const hash = createHash('sha256')
    const stream = createReadStream(path)
    stream.on('data', (chunk) => hash.update(chunk))
    stream.once('error', reject)
    stream.once('end', () => resolve(hash.digest('hex')))
  })
}

async function closeAllSessions(entry: {
  client: XlsxSidecarClient
  sessions: Map<string, SessionInfo>
}): Promise<void> {
  const sessions = [...entry.sessions.entries()]
  entry.sessions.clear()
  await Promise.allSettled(
    sessions.map(async ([sessionId, session]) => {
      await cleanupSessionResources({
        tempRoot: app.getPath('temp'),
        snapshotPath: session.snapshotPath,
        importTempDir: session.importTempDir,
        closeSidecar: () => entry.client.close(sessionId),
      })
    }),
  )
}
