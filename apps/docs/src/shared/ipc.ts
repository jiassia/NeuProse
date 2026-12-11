export interface OpenFileResult {
  path: string
  name: string

  dataUrl: string

  hash: string

  encrypted?: boolean

  recovered?: boolean
}

export interface OpenFileNeedsPassword {
  needsPassword: true
  path: string
  name: string
}

export type OpenDocxResult = OpenFileResult | OpenFileNeedsPassword | null

export type DecryptOpenResult =
  | { ok: true; result: OpenFileResult }
  | { ok: false; reason: 'wrong-password' | 'unsupported' | 'error'; error?: string }

export interface PickImageResult {

  base64: string
  mime: 'image/png' | 'image/jpeg' | 'image/gif'
  name: string
}

export interface MergeDataSource {

  path: string

  name: string

  fields: string[]

  records: Record<string, string>[]
}

export type MergeDataSourceResponse =
  { ok: true; source: MergeDataSource } | { ok: false; error: string } | null

export interface MergeOutputFile {

  name: string

  data: ArrayBuffer
}

export type MergeOutputMode = 'single' | 'perRecord' | 'labels' | 'envelopes'

export interface MergeOutputRequest {
  mode: MergeOutputMode
  files: MergeOutputFile[]
}

export interface MergeOutputResponse {
  ok: boolean

  path?: string

  folder?: string

  count?: number

  canceled?: boolean
  error?: string
}

import type {
  AiChatRequest,
  AiChatResponse,
  AiSettings,
  AiStreamChunk,
  AiStreamRequest,
} from '@neuprose/ai-provider'
import type { HeadlessExportTarget } from '@neuprose/electron-utils/headless-export'
import type { FaceVerticalMetrics } from '@neuprose/font-metrics'
import type { AiPanelPrefs } from '@neuprose/ui'

export type { FaceVerticalMetrics }

export type {
  AiChatRequest,
  AiChatResponse,
  AiProviderConfig,
  AiProviderId,
  AiProviderMeta,
  AiSettings,
  AiStreamChunk,
  AiStreamRequest,
} from '@neuprose/ai-provider'
export { AI_PROVIDERS } from '@neuprose/ai-provider/browser'

export type {
  AgentMessage,
  AgentToolCall,
  AgentToolDef,
  AgentToolResult,
} from '@neuprose/agent-core'

export interface PdfInternalLink {
  page: number
  x: number
  y: number
  w: number
  h: number
  toPage: number
  toY: number
}

export interface MarkdownImage {

  name: string

  src: string
}

export const MARKDOWN_MEDIA_DIR_TOKEN = '__neuprose_media__'

export const ATTACHMENT_IMAGE_EXTS = new Set(['png', 'jpg', 'jpeg', 'gif', 'webp'])

export interface AttachmentMeta {

  path: string
  name: string

  ext: string
  sizeBytes: number
}

export interface AttachmentAddResult {
  accepted: AttachmentMeta[]

  rejected: string[]
}

export interface AttachmentReadResult {
  ok: boolean
  error?: string
  name?: string

  totalChars?: number

  text?: string
  offset?: number
}

export interface AttachmentImageResult {
  ok: boolean

  base64?: string
  mime?: string
  error?: string
}

export interface DocsTabInfo {
  id: string
  title: string
  focused: boolean
}

export type MenuCommand =
  | 'new'
  | 'open'
  | 'open-path'
  | 'save'
  | 'save-as'
  | 'name-with-ai'
  | 'undo'
  | 'redo'
  | 'zoom-in'
  | 'zoom-out'
  | 'zoom-100'
  | 'zoom-set'
  | 'zoom-page-width'
  | 'zoom-whole-page'
  | 'zoom-multi-page'
  | 'toggle-ai'
  | 'toggle-dark'
  | 'insert-table'
  | 'insert-image'
  | 'insert-page-break'
  | 'insert-link'
  | 'insert-equation'
  | 'insert-comment'
  | 'font-dialog'
  | 'paragraph-dialog'
  | 'bold'
  | 'italic'
  | 'underline'
  | 'align-left'
  | 'align-center'
  | 'align-right'
  | 'align-justify'
  | 'page-setup'
  | 'find'
  | 'replace'
  | 'goto'
  | 'print'
  | 'export-pdf'
  | 'export-html'
  | 'export-markdown'
  | 'export-images'
  | 'word-count'
  | 'autocorrect-options'
  | 'preferences'
  | 'table-insert-cells'
  | 'table-insert-rows-above'
  | 'table-insert-rows-below'
  | 'table-insert-cols-left'
  | 'table-insert-cols-right'
  | 'table-delete-table'
  | 'table-delete-columns'
  | 'table-delete-rows'
  | 'table-delete-cells'
  | 'table-select-table'
  | 'table-select-column'
  | 'table-select-row'
  | 'table-select-cell'
  | 'table-merge-cells'
  | 'table-split-cells'
  | 'table-split-table'
  | 'table-autofit-contents'
  | 'table-autofit-window'
  | 'table-autofit-fixed'
  | 'table-distribute-rows'
  | 'table-distribute-columns'
  | 'table-repeat-header'
  | 'table-gridlines'
  | 'table-properties'
  | 'ai-proofread'
  | 'shortcuts'

export type UiTheme = 'light' | 'dark' | 'system'

export type DocTheme = 'follow' | 'light' | 'dark'

export interface AutoSaveDefault {
  on: boolean
  updatedAt: number
}

export type CreateDocumentType = 'docx' | 'pdf' | 'md' | 'html'

export interface CreateDocumentRequest {
  type: CreateDocumentType

  title: string

  content: string
}

export interface CreateDocumentResult {
  ok: boolean

  path?: string
  error?: string
}

export interface AiDocContent {
  title: string
  html: string
}

export type ZoteroCommand =
  'addEditCitation' | 'addEditBibliography' | 'refresh' | 'setDocPrefs' | 'removeCodes'

export type ZoteroCommandErrorCode =
  'connection-refused' | 'unsupported-command' | 'operation-failed'

export interface ZoteroCommandResult {
  ok: boolean
  errorCode?: ZoteroCommandErrorCode
  error?: string
}

export interface ZoteroRendererRequest {
  requestId: string
  command: string
  args: unknown[]
}

export interface ZoteroRendererResponse {
  requestId: string
  ok: boolean
  result?: unknown
  error?: string
}

export type McpEditorCommand =
  | 'insert_content'
  | 'replace_blocks'
  | 'apply_ops'
  | 'insert_picture'
  | 'read_document'
  | 'save_document'

export interface McpCommandMessage {
  requestId: string
  command: McpEditorCommand
  payload: unknown
}

export interface McpCommandResult {
  requestId: string
  ok: boolean
  result?: unknown
  error?: string
}

export interface McpSaveResult {
  ok: boolean
  committed?: true
  path?: string
  error?: string
  passwordIntentPending?: boolean
  dataUrl?: string
}

export interface ContextMenuRequest {
  seq: number
  misspelledWord: string
  suggestions: string[]
}

export interface SpellLanguages {
  active: string[]

  available: string[]
}

export type PrintDuplex = 'simplex' | 'longEdge' | 'shortEdge'

export interface PrintJobOptions {
  deviceName: string | null
  copies?: number
  collate?: boolean
  duplex?: PrintDuplex
}

export interface PrintPaper {
  widthTwips: number
  heightTwips: number
}

export interface PrinterInfo {
  name: string
  displayName: string
}

export interface DesktopApi {

  getLanguage(): Promise<'zh' | 'en' | 'ja' | 'ko' | 'fr' | 'de' | 'es' | 'th' | 'id' | 'ru' | 'ar'>

  getSystemLocale(): Promise<string>

  onLanguageChanged(
    handler: (
      lang: 'zh' | 'en' | 'ja' | 'ko' | 'fr' | 'de' | 'es' | 'th' | 'id' | 'ru' | 'ar',
    ) => void,
  ): () => void

  getTheme(): Promise<UiTheme>

  onThemeChanged(handler: (theme: UiTheme) => void): () => void

  getDocumentTheme(): Promise<DocTheme>

  onDocumentThemeChanged(handler: (theme: DocTheme) => void): () => void

  getAutoSaveDefault(): Promise<AutoSaveDefault>
  onAutoSaveDefaultChanged(handler: (value: AutoSaveDefault) => void): () => void

  getAuthorName(): Promise<string>
  onAuthorNameChanged(handler: (name: string) => void): () => void

  getAiPanelPrefs(): Promise<AiPanelPrefs>
  setAiPanelPrefs(patch: Partial<AiPanelPrefs>): Promise<AiPanelPrefs>
  onAiPanelPrefsChanged(handler: (prefs: AiPanelPrefs) => void): () => void

  onChromePressed(handler: () => void): () => void

  zoteroCommand(command: ZoteroCommand): Promise<ZoteroCommandResult>
  onZoteroRequest(handler: (request: ZoteroRendererRequest) => void): () => void
  respondToZotero(response: ZoteroRendererResponse): void
  openDocx(purpose?: 'compare'): Promise<OpenDocxResult>
  openDocxPath(path: string): Promise<OpenDocxResult>
  finishDocxOpen(dataUrl: string, accept: boolean): boolean
  confirmDocumentReplace(dataUrl?: string): Promise<boolean>
  bindBlankSaveContext(): boolean

  openDocxDecrypt(path: string, password: string): Promise<DecryptOpenResult>

  convertAltChunkHtml(html: string): Promise<Uint8Array | null>

  setDocPassword(filePath: string | null, password: string | null): Promise<{ ok: boolean }>

  docPasswordIntentRevision(): Promise<number>

  discardDocPasswordIntents(throughRevision: number): Promise<{ ok: boolean }>

  consumePendingOpenDocx(): Promise<OpenDocxResult>

  consumeNewBlankDoc(): Promise<boolean>

  consumeAiDocContent(): Promise<AiDocContent | null>

  consumeHeadlessExport(): Promise<HeadlessExportTarget | null>

  headlessExportDone(result: { ok: boolean; error?: string }): void

  createDocument(request: CreateDocumentRequest): Promise<CreateDocumentResult>

  onOpenDocx(handler: (result: Exclude<OpenDocxResult, null>) => void): () => void

  onRenamedDocx(handler: (paths: { oldPath: string; newPath: string }) => void): () => void

  saveDocx(
    path: string,
    data: ArrayBuffer,
    auto?: boolean,
  ): Promise<{
    ok: boolean
    committed?: true
    error?: string
    reason?: 'external-modified'
    path?: string

    passwordIntentPending?: boolean

    dataUrl?: string
  }>

  writeRecoveryCopy(path: string, data: ArrayBuffer): Promise<{ ok: boolean }>

  onTeardown(handler: () => void): () => void

  respellKick(): Promise<void>

  spellDiag(line: string): void

  armContextMenu(): void

  claimContextMenu(seq: number): void

  onContextMenuRequest(handler: (request: ContextMenuRequest) => void): () => void
  spellAddWord(word: string): Promise<boolean>

  spellIgnoreWord(word: string): Promise<boolean>

  spellReplace(word: string): Promise<void>
  spellLanguages(): Promise<SpellLanguages>
  spellSetLanguages(langs: string[]): Promise<SpellLanguages>

  saveDocxAs(
    defaultName: string,
    data: ArrayBuffer,
    sourcePath?: string | null,
  ): Promise<{
    ok: boolean
    committed?: true
    path?: string
    error?: string
    savedAsCopy?: true
    passwordIntentPending?: boolean
    dataUrl?: string
  }>

  saveDocxNew(
    defaultName: string,
    data: ArrayBuffer,
  ): Promise<{
    ok: boolean
    committed?: true
    path?: string
    error?: string
    passwordIntentPending?: boolean
    dataUrl?: string
  }>

  saveDocxTo(path: string, data: ArrayBuffer, overwrite: boolean): Promise<McpSaveResult>

  onMcpCommand(handler: (message: McpCommandMessage) => void): () => void

  reportMcpResult(result: McpCommandResult): void

  signalMcpReady(): void
  getRecentFiles(): Promise<string[]>
  pickImage(): Promise<PickImageResult | null>

  pickMergeDataSource(): Promise<MergeDataSourceResponse>

  writeMergeOutput(request: MergeOutputRequest): Promise<MergeOutputResponse>

  fontMetrics(family: string): Promise<FaceVerticalMetrics | null>

  fontAliases(names: readonly string[]): Promise<Record<string, readonly string[]>>
  getAiSettings(): Promise<AiSettings>
  setAiSettings(settings: AiSettings): Promise<void>

  onAiSettingsChanged(handler: () => void): () => void

  openAiModelSettings(): Promise<void>

  openSkillsSettings(): Promise<void>

  print(
    scale?: number,
    job?: PrintJobOptions,
    paper?: PrintPaper,
  ): Promise<{ ok: boolean; error?: string }>

  listPrinters(): Promise<PrinterInfo[]>

  exportPdf(
    defaultName: string,
    pageWidthTwips: number,
    pageHeightTwips: number,
    outPath?: string,
    scale?: number,
    links?: PdfInternalLink[],
  ): Promise<{ ok: boolean; path?: string; error?: string }>
  exportHtml(
    defaultName: string,
    html: string,
    outPath?: string,
  ): Promise<{ ok: boolean; path?: string; error?: string }>
  exportMarkdown(
    defaultName: string,
    markdown: string,
    images: MarkdownImage[],
    outPath?: string,
  ): Promise<{ ok: boolean; path?: string; error?: string; imagesDropped?: number }>

  printPdfBuffer(
    pageWidthTwips: number,
    pageHeightTwips: number,
    scale?: number,
  ): Promise<{ ok: boolean; base64?: string; error?: string }>

  // 将内存文档生成的独立 HTML 在隐藏沙盒窗口无头渲染为 PDF 字节（不弹出对话框、不改写磁盘文件）
  renderHtmlPdfBuffer(
    html: string,
    paper?: { widthTwips: number; heightTwips: number },
  ): Promise<{ ok: boolean; base64?: string; error?: string }>
  renderNativeWordPreview(bytes: ArrayBuffer): Promise<{ ok: boolean; base64?: string; error?: string }>

  saveMergedPdf(
    defaultName: string,
    base64Parts: string[],
    outPath?: string,
    links?: PdfInternalLink[],
  ): Promise<{ ok: boolean; path?: string; error?: string }>

  pickExportImagesTarget(): Promise<{ dir: string; pdfPath: string } | null>

  takeExportPdf(pdfPath: string): Promise<{ ok: boolean; base64?: string; error?: string }>

  writeExportImage(
    dir: string,
    fileName: string,
    pngBase64: string,
  ): Promise<{ ok: boolean; path?: string; error?: string }>

  saveImageAs(src: string): Promise<{ ok: boolean; path?: string; error?: string }>

  onViewImage(handler: (src: string) => void): () => void
  aiChat(request: AiChatRequest): Promise<AiChatResponse>

  aiStream(request: AiStreamRequest): Promise<void>
  aiStreamCancel(requestId: string): Promise<void>
  webSearch(
    query: string,
    maxResults?: number,
  ): Promise<{
    results: Array<{ title: string; url: string; snippet: string }>
    answer?: string
    method: string

    error?: string
  }>
  imageSearch(
    query: string,
    maxResults?: number,
  ): Promise<{
    images: Array<{
      title: string
      imageUrl: string
      sourceUrl: string
      source: string
      width?: number
      height?: number
    }>
    method: string

    error?: string
  }>

  analyzeMedia(op: {
    mediaUrls: string[]
    requirements: string
  }): Promise<{ text?: string; error?: string }>
  fetchImage(url: string): Promise<{ base64: string; mime: string } | null>

  aiGenerateImage(op: {
    prompt: string
    aspectRatio?: string
  }): Promise<{ url?: string; error?: string }>

  pickAttachments(): Promise<AttachmentAddResult | null>

  addAttachmentPaths(paths: string[]): Promise<AttachmentAddResult>

  addPastedImage(data: ArrayBuffer, ext: string): Promise<AttachmentAddResult>

  copyImageToClipboard(dataUrl: string, metaJson?: string): Promise<boolean>

  readAttachment(path: string, offset: number, maxChars: number): Promise<AttachmentReadResult>

  readAttachmentImage(path: string): Promise<AttachmentImageResult>

  kbList(): Promise<
    Array<{
      path: string
      folder: string
      folderPath: string
      name: string
      ext: string
      sizeBytes: number
    }>
  >

  kbSearch(query: {
    q: string
    limit?: number
  }): Promise<Array<{ path: string; name: string; ext: string; folder: string; snippet: string }>>

  kbRead(
    path: string,
    offset: number,
  ): Promise<{ text: string; totalChars: number; offset: number }>

  getPathForFile(file: File): string

  openNewTab(openPath?: string | null): Promise<void>

  openSourcePath(path: string): Promise<void>

  listDocsTabs(): Promise<DocsTabInfo[]>
  focusDocsTab(id: string): Promise<void>

  onAiStream(handler: (chunk: AiStreamChunk) => void): () => void

  onMenuCommand(handler: (command: MenuCommand, payload?: string) => void): () => void

  onCloseCheck(handler: () => void): () => void
  reportCloseCheck(state: { dirty: boolean; autoSave: boolean; filePath?: string | null }): void

  onCloseSaveRequest(handler: () => void): () => void
  reportCloseSaveResult(ok: boolean): void

  reportViewMenuState(state: { aiSidebar: boolean; darkCanvas: boolean }): void

  skillsList(): Promise<UserSkillEntry[]>

  skillText(name: string): Promise<string>
}

export interface UserSkillEntry {
  name: string
  description: string
  relevant: boolean
}

export const VIEW_IMAGE_CHANNEL = 'neuprose:view-image'
