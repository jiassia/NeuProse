import type { AiPanelPrefs } from '@neuprose/ui'
import type { Lang } from '@neuprose/i18n'
import type {
  AiSettings,
  AiStreamChunk,
  AiStreamRequest,
} from '@neuprose/ai-provider'
import type { ExportImageMime } from './export-image-mime'

export const MAX_PASTED_IMAGE_BYTES = 50 * 1024 * 1024

export const MARKDOWN_CHANNELS = {
  consumePending: 'markdown:consume-pending',
  readFile: 'markdown:read-file',
  resolveWikiLinks: 'markdown:resolve-wiki-links',

  rememberWikiFragment: 'markdown:remember-wiki-fragment',

  takeWikiFragment: 'markdown:take-wiki-fragment',

  listWikiNotes: 'markdown:list-wiki-notes',

  createWikiNote: 'markdown:create-wiki-note',

  wikiHeads: 'markdown:wiki-heads',

  wikiBacklinks: 'markdown:wiki-backlinks',
  wikiTags: 'markdown:wiki-tags',

  wikiGraph: 'markdown:wiki-graph',
  save: 'markdown:save',
  saveRequest: 'markdown:save-request',
  saveRequestAck: 'markdown:save-request-ack',
  readTextRequest: 'markdown:read-text-request',
  readTextResult: 'markdown:read-text-result',
  dirtyChanged: 'markdown:dirty-changed',
  closeSaveRequest: 'markdown:close-save-request',
  closeSaveResult: 'markdown:close-save-result',
  fileRenamed: 'markdown:file-renamed',
  fileChangedOnDisk: 'markdown:file-changed-on-disk',
  ackFileChangedOnDisk: 'markdown:ack-file-changed-on-disk',
  pickImage: 'markdown:pick-image',
  saveImage: 'markdown:save-image',
  readImage: 'markdown:read-image',
  checkResourcePaths: 'markdown:check-resource-paths',
  saveImageAs: 'markdown:save-image-as',
  getImageHost: 'markdown:get-image-host',
  setImageHost: 'markdown:set-image-host',
  getMarkdownTheme: 'markdown:get-theme',
  setMarkdownTheme: 'markdown:set-theme',
  uploadImage: 'markdown:upload-image',
  viewImage: 'neuprose:view-image',
  exportRequest: 'markdown:export-request',
  exportDocx: 'markdown:export-docx',
  exportPdf: 'markdown:export-pdf',
  prepareImageExport: 'markdown:prepare-image-export',
  // 无头静默将打印 HTML 渲染为 PDF 字节缓冲（不弹出保存对话框）
  renderPdfBuffer: 'markdown:render-pdf-buffer',
  writeExportImage: 'markdown:write-export-image',
  finishImageExport: 'markdown:finish-image-export',
  consumeHeadlessExport: 'markdown:consume-headless-export',
  headlessExportDone: 'markdown:headless-export-done',
  printRequest: 'markdown:print-request',
  aiGenerateImage: 'markdown:ai-generate-image',
  getLanguage: 'app:get-language',
  languageChanged: 'app:language-changed',
  getTheme: 'app:get-theme',
  themeChanged: 'app:theme-changed',
  getDocumentTheme: 'app:get-document-theme',
  documentThemeChanged: 'app:document-theme-changed',
  getAutoSaveDefault: 'app:get-auto-save-default',
  autoSaveDefaultChanged: 'app:auto-save-default-changed',
  getAiPanelPrefs: 'app:get-ai-panel-prefs',
  aiPanelPrefsChanged: 'app:ai-panel-prefs-changed',
} as const

export interface WikiLinkResolveRequest {

  fromPath: string
  targets: string[]
}
export interface WikiLinkResolved {

  path: string

  fragment: string
  found: boolean
}

export interface WikiNoteEntry {

  path: string

  file: string

  name: string

  relPath: string
}

export interface WikiCreateNoteRequest {

  target: string
}

export interface WikiHeadingEntry {
  kind: 'heading'

  text: string
  level: number
}

export interface WikiBlockIdEntry {
  kind: 'block'

  id: string

  text: string
}

export type WikiHeadEntry = WikiHeadingEntry | WikiBlockIdEntry

export interface WikiHeadsRequest {

  target: string

  fromPath: string
}

export type WikiCreateNoteResult =
  | {
      ok: true

      path: string

      target: string

      fragment: string

      created: boolean
    }
  | { ok: false }

export interface WikiBacklink {

  source: string

  target: string
}

export interface WikiGraphNode {

  path: string

  name: string

  relPath: string
}

export interface WikiGraphEdge {

  from: string

  to: string
}

export interface WikiGraph {
  nodes: WikiGraphNode[]
  edges: WikiGraphEdge[]

  truncated: boolean

  totalNotes: number
}

export type UiTheme = 'light' | 'dark' | 'system'

export type DocTheme = 'follow' | 'light' | 'dark'

export type ImageHostKind = 's3' | 'smms' | 'github'

export interface ImageHostConfig {
  kind: ImageHostKind

  token?: string

  endpoint?: string

  region?: string

  bucket?: string

  accessKeyId?: string

  secretAccessKey?: string

  prefix?: string

  publicBase?: string

  owner?: string

  repo?: string

  branch?: string

  dir?: string

  urlPrefix?: string
}

export interface ImageUploadResult {
  ok: boolean
  url?: string
  error?: string
}

export interface AutoSaveDefault {
  on: boolean
  updatedAt: number
}

export type SaveMode = 'save' | 'saveAs'

export interface SaveMarkdownRequest {

  text: string

  imageSources: string[]
  mode: SaveMode

  suggestedName?: string

  defaultName?: string

  overwrite?: boolean
  preserveOriginal?: boolean
}

export type SaveMarkdownResult =
  | {
      ok: true
      path: string

      imageRewrites?: Array<{ from: string; to: string }>

      writtenText?: string
    }
  | { ok: true; canceled: true }
  | { ok: false; error: string; conflict?: true }

export const AI_CHANNELS = {
  getSettings: 'ai:get-settings',
  setSettings: 'ai:set-settings',
  settingsChanged: 'ai:settings-changed',
  openModelSettings: 'ai:open-model-settings',
  stream: 'ai:stream',
  streamChunk: 'ai:stream-chunk',
  streamCancel: 'ai:stream-cancel',
  webSearch: 'ai:web-search',
  imageSearch: 'ai:image-search',
  fetchImage: 'ai:fetch-image',
} as const

export interface WebSearchResult {
  answer?: string
  results: Array<{ title: string; url: string; snippet: string }>
  method: string

  error?: string
}

export interface ImageSearchResult {
  images: Array<{ title?: string; imageUrl: string; width?: number; height?: number }>
  method: string

  error?: string
}

export type ExportFormat = 'pdf' | 'docx' | 'docs' | 'png'

export interface ExportDocxRequest {

  base64: string

  suggestedName: string

  mode: 'dialog' | 'openInDocs'
}

export interface ExportPdfRequest {

  html: string
  suggestedName: string

  outPath?: string
}

export type ImageExportPreparation =
  | { ok: true; id: string; pdfBase64: string }
  | { ok: true; canceled: true }
  | { ok: false; error: string }

export type ExportResult =
  { ok: true; path: string } | { ok: true; canceled: true } | { ok: false; error: string }

export interface ImageData {
  base64: string
  mime: ExportImageMime
}

import type { MarkdownTheme } from './markdown-theme'
export interface MarkdownApi {

  consumePending(): Promise<string | null>

  openSourcePath(path: string): Promise<void>

  resolveWikiLinks(request: WikiLinkResolveRequest): Promise<Record<string, WikiLinkResolved>>

  rememberWikiFragment(path: string, fragment: string): Promise<void>

  takeWikiFragment(path: string): Promise<string>

  listWikiNotes(): Promise<WikiNoteEntry[]>

  createWikiNote(request: WikiCreateNoteRequest): Promise<WikiCreateNoteResult>

  wikiHeads(request: WikiHeadsRequest): Promise<WikiHeadEntry[]>

  wikiBacklinks(path: string): Promise<WikiBacklink[]>
  wikiTags(): Promise<{ tag: string; files: string[] }[]>

  wikiGraph(): Promise<WikiGraph>

  consumeHeadlessExport(): Promise<string | null>

  headlessExportDone(result: { ok: boolean; error?: string }): void

  readFile(path: string, observeOnly?: boolean): Promise<string>

  save(request: SaveMarkdownRequest): Promise<SaveMarkdownResult>

  setDirty(dirty: boolean): void

  onSaveRequest(handler: (mode: SaveMode) => void): () => void

  sendSaveRequestAck(ok: boolean): void

  onReadTextRequest(handler: () => void): () => void
  sendReadTextResult(result: { text: string } | { error: string }): void

  onCloseSaveRequest(handler: () => void): () => void
  sendCloseSaveResult(ok: boolean): void

  onFileRenamed(handler: (newPath: string) => void): () => void

  onFileChangedOnDisk(handler: (path: string) => void): () => void

  ackFileChangedOnDisk(adopted?: { path: string; text: string }): void

  pickImage(): Promise<string | null>

  saveImage(data: { base64: string; ext: string }): Promise<string | null>

  getMarkdownTheme(): Promise<MarkdownTheme>
  setMarkdownTheme(theme: MarkdownTheme): Promise<MarkdownTheme>
  getImageHost(): Promise<ImageHostConfig | null>

  setImageHost(config: ImageHostConfig | null): Promise<ImageHostConfig | null>

  uploadImage(data: { base64: string; ext: string; name?: string }): Promise<{
    ok: boolean
    url?: string
    error?: string
  }>

  checkResourcePaths(paths: string[]): Promise<('present' | 'missing' | 'unchecked')[]>
  readImage(src: string): Promise<ImageData | null>

  saveImageAs(src: string): Promise<{ ok: boolean; path?: string; error?: string }>

  onViewImage(handler: (src: string) => void): () => void

  onExportRequest(handler: (format: ExportFormat) => void): () => void

  onPrintRequest(handler: () => void): () => void
  exportDocx(request: ExportDocxRequest): Promise<ExportResult>
  exportPdf(request: ExportPdfRequest): Promise<ExportResult>
  prepareImageExport(request: Omit<ExportPdfRequest, 'outPath'>): Promise<ImageExportPreparation>
  // 将 Markdown 实时打印 HTML 静默渲染为 Base64 PDF 数据
  renderPdfBuffer(html: string): Promise<{ ok: boolean; base64?: string; error?: string }>
  writeExportImage(
    id: string,
    page: number,
    pngBase64: string,
  ): Promise<{ ok: boolean; error?: string }>
  finishImageExport(id: string, success: boolean): Promise<ExportResult>
  getLanguage(): Promise<Lang>
  onLanguageChanged(handler: (lang: Lang) => void): () => void
  getTheme(): Promise<UiTheme>
  onThemeChanged(handler: (theme: UiTheme) => void): () => void
  getDocumentTheme(): Promise<DocTheme>
  onDocumentThemeChanged(handler: (theme: DocTheme) => void): () => void
  getAutoSaveDefault(): Promise<AutoSaveDefault>
  onAutoSaveDefaultChanged(handler: (value: AutoSaveDefault) => void): () => void

  getAiPanelPrefs(): Promise<AiPanelPrefs>
  setAiPanelPrefs(patch: Partial<AiPanelPrefs>): Promise<AiPanelPrefs>
  onAiPanelPrefsChanged(handler: (prefs: AiPanelPrefs) => void): () => void

  onChromePressed(handler: () => void): () => void
  getAiSettings(): Promise<AiSettings>
  setAiSettings(settings: AiSettings): Promise<void>

  onAiSettingsChanged(handler: () => void): () => void

  openAiModelSettings(): Promise<void>

  openSkillsSettings(): Promise<void>

  skillsList(): Promise<UserSkillEntry[]>

  skillText(name: string): Promise<string>
  aiStream(request: AiStreamRequest): Promise<void>
  aiStreamCancel(requestId: string): Promise<void>
  onAiStream(handler: (chunk: AiStreamChunk) => void): () => void

  webSearch(query: string, maxResults?: number): Promise<WebSearchResult>

  imageSearch(query: string, maxResults?: number): Promise<ImageSearchResult>

  fetchImage(url: string): Promise<{ base64: string; mime: string } | null>

  aiGenerateImage(op: { prompt: string; aspectRatio?: string }): Promise<{
    url?: string
    error?: string
  }>
}

export interface UserSkillEntry {
  name: string
  description: string
  relevant: boolean
}
