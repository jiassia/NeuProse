import type { AiSettings } from '@neuprose/ai-provider/browser'
import type { AiPanelPrefs } from '@neuprose/ui'

export const LATEX_CHANNELS = {
  workspace: 'latex:workspace',
  openDirectory: 'latex:open-directory',
  listFiles: 'latex:list-files',
  createFile: 'latex:create-file',
  createDirectory: 'latex:create-directory',
  renameFile: 'latex:rename-file',
  deleteFile: 'latex:delete-file',
  importAsset: 'latex:import-asset',
  importZip: 'latex:import-zip',
  exportZip: 'latex:export-zip',
  readFile: 'latex:read-file',
  saveFile: 'latex:save-file',
  saveCopy: 'latex:save-copy',
  dirtyChanged: 'latex:dirty-changed',
  dirtyQuery: 'latex:dirty-query',
  dirtyQueryResult: 'latex:dirty-query-result',
  closeSaveRequest: 'latex:close-save-request',
  closeSaveResult: 'latex:close-save-result',
  saveRequest: 'latex:save-request',
  chat: 'latex:chat',
  cancelChat: 'latex:cancel-chat',
  completionStatus: 'latex:completion-status',
  completionRequest: 'latex:completion-request',
  completionProgress: 'latex:completion-progress',
  completionCancel: 'latex:completion-cancel',
  completionTest: 'latex:completion-test',
  compile: 'latex:compile',
  cancelCompile: 'latex:cancel-compile',
  exportPdf: 'latex:export-pdf',
  synctexForward: 'latex:synctex-forward',
  synctexInverse: 'latex:synctex-inverse',
  compilerStatus: 'latex:compiler-status',
  setupCompiler: 'latex:setup-compiler',
  discoverCompiler: 'latex:discover-compiler',
  prepareCompiler: 'latex:prepare-compiler',
  compilerStatusChanged: 'latex:compiler-status-changed',
} as const

export interface LatexChatMessage {
  role: 'user' | 'assistant'
  text: string
  quote?: string | undefined
}

export interface LatexChatRequest {
  requestId: string
  messages: LatexChatMessage[]
  diagnostics?: LatexDiagnostic[]
  projectContext?: { activeFile?: string; files?: string[]; labels?: string[]; bibKeys?: string[] }
  source?: { text: string; scope: 'selection' | 'document' }
}

export type LatexChatResult =
  { ok: true; content: string; edit?: { replacement: string } } | { ok: false; error: string }

export interface LatexCompletionRequest {
  requestId: string
  prefix: string
  suffix: string
  context?: string
  mode?: 'source' | 'prose'
  length?: 'short' | 'long'
}
export interface LatexCompletionStatus {
  enabled: boolean
  ready: boolean
  configKey: string
  message?: string
}
export type LatexCompletionResult =
  | { ok: true; text: string; configKey: string }
  | { ok: false; error: string }
export interface LatexCompletionProgress { requestId: string; configKey: string; text: string }

export interface LatexCompileRequest {
  rootFileId: string
  buffers: { fileId: string; revision: string; text: string }[]
  retainBuildId?: string
}

export interface LatexDiagnostic {
  severity: 'error' | 'warning' | 'info'
  message: string
  fileId?: string
  line?: number
  column?: number
}

export interface LatexCompileResult {
  buildId: string
  status:
    | 'success'
    | 'failed'
    | 'cancelled'
    | 'superseded'
    | 'timed_out'
    | 'stale'
    | 'unavailable'
    | 'capacity'
  diagnostics: LatexDiagnostic[]
  rawLog?: string
  logTruncated?: boolean
  durationMs?: number
  hasSynctex?: boolean
  pdf?: Uint8Array
  message?: string
}

export interface LatexSynctexForwardRequest {
  buildId: string
  fileId: string
  line: number
  column: number
  /** SHA-256 of the current editable text, normalized to LF and without a file BOM. */
  revision: string
}

export interface LatexSynctexInverseRequest {
  buildId: string
  page: number
  /** Unrotated, page-relative points measured from the top left. */
  x: number
  y: number
}

/** 正向同步高亮矩形（未旋转 PDF 页面左上角基准，单位 bp）。 */
export interface LatexSynctexBox {
  left: number
  top: number
  right: number
  bottom: number
}

type LatexSynctexFailure = { status: 'unavailable' | 'stale' | 'not-found' }

export type LatexSynctexForwardResult =
  | { status: 'ok'; page: number; x: number; y: number; box?: LatexSynctexBox }
  | LatexSynctexFailure

export type LatexSynctexInverseResult =
  | {
      status: 'ok'; fileId: string; line: number; column: number; revision: string
      /** 同行的结束列，按 UTF-16 代码单元计数，从 1 开始且不包含该列。 */
      endColumn?: number
    }
  | LatexSynctexFailure

export interface LatexCompilerStatus {
  available: boolean
  state: 'unsupported' | 'not-found' | 'ready-to-prepare' | 'preparing' | 'ready' | 'failed'
  message?: string
  generation?: string
  candidate?: string
}

export interface LatexFileEntry {
  id: string
  relativePath: string
  name: string
  kind: 'text' | 'resource'
  sizeBytes?: number
}

export interface LatexWorkspace {
  projectId: string
  mode: 'untitled' | 'file' | 'directory'
  name: string
  files: LatexFileEntry[]
  directories?: string[]
  activeFileId: string | null
}

export type LatexLineEnding = 'lf' | 'crlf' | 'cr' | 'none' | 'mixed'
export type LatexReadOnlyReason =
  'resource' | 'unsupported-encoding' | 'mixed-line-endings' | 'too-large' | null

export interface LatexFileContent {
  fileId: string
  text: string | null
  revision: string
  readOnlyReason: LatexReadOnlyReason
  lineEnding: LatexLineEnding
  hasBom: boolean
}

export interface LatexSaveRequest {
  fileId: string
  expectedRevision: string
  text: string
}

export type LatexSaveResult =
  | { ok: true; revision: string; workspace: LatexWorkspace }
  | { ok: false; reason: 'conflict' | 'read-only' | 'cancelled' }

export type LatexCreateFileResult =
  | { ok: true; workspace: LatexWorkspace; fileId: string }
  | { ok: false; reason: 'exists' | 'invalid-path' | 'unsupported-mode' | 'failed'; message?: string }

export type LatexMutationResult =
  | { ok: true; workspace: LatexWorkspace }
  | { ok: false; reason: 'exists' | 'not-found' | 'invalid-path' | 'unsupported-mode' | 'failed'; message?: string }

export type LatexImportAssetResult =
  | { ok: true; workspace: LatexWorkspace; fileId: string; relativePath: string }
  | { ok: false; reason: 'cancelled' | 'invalid-path' | 'unsupported-mode' | 'too-large' | 'exists' | 'failed'; message?: string }

export type LatexZipResult =
  | { ok: true; workspace?: LatexWorkspace }
  | { ok: false; reason: 'cancelled' | 'unsupported-mode' | 'rejected' | 'failed'; message?: string }

export interface LatexApi {
  createFile(relativePath: string, initialText?: string): Promise<LatexCreateFileResult>
  createDirectory(relativePath: string): Promise<LatexMutationResult>
  renameFile(fileId: string, newRelativePath: string): Promise<LatexMutationResult>
  deleteFile(fileId: string): Promise<LatexMutationResult>
  importAsset(targetSubdir?: string): Promise<LatexImportAssetResult>
  importZip(discardChanges?: boolean): Promise<LatexZipResult>
  exportZip(): Promise<LatexZipResult>
  chat(request: LatexChatRequest): Promise<LatexChatResult>
  cancelChat(requestId: string): Promise<void>
  getCompletionStatus(): Promise<LatexCompletionStatus>
  requestCompletion(request: LatexCompletionRequest): Promise<LatexCompletionResult>
  onCompletionProgress(handler: (event: LatexCompletionProgress) => void): () => void
  cancelCompletion(requestId: string): Promise<void>
  compile(request: LatexCompileRequest): Promise<LatexCompileResult>
  cancelCompile(): Promise<void>
  exportPdf(buildId: string): Promise<'saved' | 'cancelled' | 'unavailable'>
  synctexForward(request: LatexSynctexForwardRequest): Promise<LatexSynctexForwardResult>
  synctexInverse(request: LatexSynctexInverseRequest): Promise<LatexSynctexInverseResult>
  getCompilerStatus(): Promise<LatexCompilerStatus>
  discoverCompiler(): Promise<LatexCompilerStatus>
  prepareCompiler(): Promise<LatexCompilerStatus>
  setupCompiler(): Promise<LatexCompilerStatus>
  onCompilerStatusChanged(handler: (status: LatexCompilerStatus) => void): () => void
  getAiSettings(): Promise<AiSettings>
  setAiSettings(settings: AiSettings): Promise<void>
  onAiSettingsChanged(handler: () => void): () => void
  openAiModelSettings(): Promise<void>
  getAiPanelPrefs(): Promise<AiPanelPrefs>
  setAiPanelPrefs(patch: Partial<AiPanelPrefs>): Promise<AiPanelPrefs>
  onAiPanelPrefsChanged(handler: (prefs: AiPanelPrefs) => void): () => void
  openSourcePath(path: string): Promise<void>
  getWorkspace(): Promise<LatexWorkspace>
  openDirectory(discardChanges?: boolean): Promise<LatexWorkspace | null>
  listFiles(): Promise<LatexWorkspace>
  readFile(fileId: string): Promise<LatexFileContent>
  saveFile(request: LatexSaveRequest): Promise<LatexSaveResult>
  saveCopy(request: {
    fileId: string
    expectedRevision: string
    text: string
  }): Promise<'saved' | 'cancelled' | 'conflict'>
  setDirty(dirty: boolean): void
  onDirtyQuery(handler: () => boolean): () => void
  onCloseSaveRequest(handler: () => void): () => void
  sendCloseSaveResult(ok: boolean): void
  onSaveRequest(handler: () => void): () => void
  getLanguage(): Promise<string>
  onLanguageChanged(handler: (language: string) => void): () => void
  getTheme(): Promise<'light' | 'dark' | 'system'>
  onThemeChanged(handler: (theme: 'light' | 'dark' | 'system') => void): () => void
}
