import type {
  AiChatResponse,
  AiCustomProtocol,
  AiMediaProviderConfig,
  AiMediaProviderId,
  AiMediaProviderMeta,
  AiProviderMeta,
  AiSearchProviderId,
  AiSearchProviderMeta,
  AiSettings,
  AiStreamChunk,
  AiStreamRequest,
  CodexModelCatalog,
} from '@neuprose/ai-provider'
import type {
  AttachmentInfo,
  CliContext,
  CliRunRequest,
  CliRunResult,
  KbFileInfo,
  KbReadPage,
  KbSearchHit,
} from '@neuprose/agent-core'
import type { AiPanelPrefs } from '@neuprose/ui/ai-panel-prefs'

export const PADDLE_OCR_TOKEN_URL = 'https://aistudio.baidu.com/account/accessToken'

export type AiSettingsPatchOperation = { path: string[]; value?: unknown; remove?: true }
export type AiSettingsPatchResult = { ok: true } | { ok: false; error: string }

export interface AttachmentAddResult {
  accepted: AttachmentInfo[]

  rejected: string[]
}

export interface AttachmentReadResult {
  ok: boolean
  error?: string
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

export type UiLanguage =
  | 'zh'
  | 'en'
  | 'ja'
  | 'ko'
  | 'fr'
  | 'de'
  | 'es'
  | 'th'
  | 'id'
  | 'ru'
  | 'ar'
  | 'pt'
  | 'it'
  | 'pl'
  | 'cs'
  | 'nl'
  | 'ms'
  | 'he'
  | 'hi'
  | 'zh-TW'
  | 'vi'
  | 'tr'

export type UiTheme = 'light' | 'dark' | 'system'

export type DocTheme = 'follow' | 'light' | 'dark'

export const AUTHOR_NAME_MAX = 120

export interface AuthorNameSetting {

  value: string

  fallback: string
}

export interface AutoSaveDefault {
  on: boolean
  updatedAt: number
}

export {
  CSV_IMPORT_DEFAULT_LIMIT_MB,
  CSV_IMPORT_LIMIT_CHOICES_MB,
} from '@neuprose/xlsx-gateway/gateway/csv-limits'

export const SUBAGENT_LIMIT_CHOICES = [1, 2, 3, 4, 6, 8] as const
export const SUBAGENT_LIMIT_DEFAULT = 4

export const COMMAND_MODES = ['ask', 'auto', 'full'] as const
export type CommandMode = (typeof COMMAND_MODES)[number]
export const COMMAND_MODE_DEFAULT: CommandMode = 'auto'

export interface RecentEntry {
  path: string
  name: string

  ext: string

  mtimeMs: number

  sizeBytes: number

  starred: boolean

  group?: string

  missing?: boolean
}

export interface RecentQuery {

  offset?: number

  limit?: number

  ext?: string

  group?: string
}

export interface RecentPage {
  entries: RecentEntry[]

  total: number

  totalAll: number
}

export interface FileSearchQuery {
  q: string

  ext?: string
  offset?: number
  limit?: number
}

export interface FileSearchSnippetPart {
  text: string
  hit: boolean
}

export interface FileSearchHit extends RecentEntry {

  snippet: FileSearchSnippetPart[] | null

  needles: string[]
}

export interface FileSearchPage {
  hits: FileSearchHit[]
  total: number
  index: {
    indexed: number
    pending: number
    scanning: boolean
  }
}

export interface DefaultAppStatus {
  state: 'unsupported' | 'unknown' | 'default' | 'other'
  others: string[]
  manualOnly: boolean
}

export interface UserSkillEntry {
  name: string
  description: string
  relevant: boolean
}

export type SettingsSection = 'aiModel' | 'general' | 'skills' | 'extensions' | 'zhihuKnowledge'

export interface HomeApi {

  recents(query?: RecentQuery): Promise<RecentPage>

  searchFiles(query: FileSearchQuery): Promise<FileSearchPage>

  starred(query?: RecentQuery): Promise<RecentPage>

  starredGroups(): Promise<string[]>

  setStarredGroup(paths: string[], group: string | null): Promise<void>

  statPaths(paths: string[]): Promise<RecentEntry[]>

  toggleStar(path: string): Promise<void>

  kbList(): Promise<KbFileInfo[]>

  skillsList(): Promise<UserSkillEntry[]>

  skillText(name: string): Promise<string>

  openSkillsSettings(): Promise<void>

  kbSearch(query: { q: string; limit?: number }): Promise<KbSearchHit[]>

  kbRead(path: string, offset: number): Promise<KbReadPage>

  kbCreateDocument(request: {
    title: string
    format: 'md' | 'docx'
    content: string
  }): Promise<{ path: string }>

  kbCliContext(sessionId: string): Promise<CliContext>

  kbRunCli(
    sessionId: string,
    request: CliRunRequest & { sources?: string[] },
  ): Promise<CliRunResult>

  pickAttachments(): Promise<AttachmentAddResult | null>
  addAttachmentPaths(paths: string[]): Promise<AttachmentAddResult>
  addPastedImage(data: ArrayBuffer, ext: string): Promise<AttachmentAddResult>
  readAttachment(path: string, offset: number, maxChars: number): Promise<AttachmentReadResult>
  readAttachmentImage(path: string): Promise<AttachmentImageResult>

  aiGetSettings(): Promise<AiSettings>

  aiStream(request: AiStreamRequest): Promise<void>
  aiStreamCancel(requestId: string): Promise<void>

  onAiStream(handler: (chunk: AiStreamChunk) => void): () => void

  formatCopy(input: import('./home-format-copy').HomeFormatCopy): Promise<import('./home-format-copy').HomeFormatReport>
  prepareDelivery(input: import('./home-delivery').HomeDeliveryInput): Promise<import('./home-delivery').HomeDeliveryResult>
  continuityCatalog(root?: string): Promise<import('./project-continuity').ContinuityCatalog>
  continuityExport(input: import('./project-continuity').ContinuityExport): Promise<string | null>
  continuityImport(target: import('./project-continuity').ContinuityTarget): Promise<import('./project-continuity').ContinuityImportResult | null>
  continuityOpen(projectWorkspaceId: string, conversationId: string): Promise<void>
  organizeMarkdown(input: import('./markdown-organizer').MarkdownOrganizerCommand): Promise<import('./markdown-organizer').MarkdownOrganizerResult>

  openPath(path: string): Promise<void>

  browse(): Promise<void>

  newDoc(opts?: NewFileOpts): Promise<void>

  newSheet(opts?: NewFileOpts): Promise<void>

  newSlide(opts?: NewFileOpts): Promise<void>

  newMarkdown(opts?: NewFileOpts): Promise<void>

  newLatex(opts?: NewFileOpts): Promise<void>

  newPdf(opts?: NewFileOpts): Promise<void>

  removeRecent(paths: string[]): Promise<void>

  unstarPaths(paths: string[]): Promise<void>

  revealPath(path: string): Promise<void>

  renameFile(path: string, newName: string): Promise<RenameResult>

  duplicateFile(path: string): Promise<void>

  deleteFiles(paths: string[]): Promise<void>

  openTrash(): Promise<void>

  folderRoots(): Promise<FolderRoot[]>

  addFolderRoot(): Promise<FolderRoot | null>

  dropFolderRoots(paths: string[], destination?: string): Promise<FolderRoot[]>

  removeFolderRoot(path: string): Promise<void>

  pathForFile(file: File): string

  listFolder(dir: string): Promise<FolderListing>

  createFolder(parent: string, name: string): Promise<RenameResult>

  renameFolder(dir: string, newName: string): Promise<RenameResult>

  movePaths(paths: string[], targetDir: string, onConflict: MoveConflictPolicy): Promise<MoveResult>

  deleteFolder(dir: string): Promise<void>

  onFolderChanged(handler: (dirs: string[]) => void): () => void

  onRecentsChanged?(handler: () => void): () => void

  getLanguage(): Promise<UiLanguage>

  setLanguage(lang: UiLanguage): Promise<void>

  onLanguageChanged(handler: (lang: UiLanguage) => void): () => void
  onOpenSettings(handler: (target: { section: SettingsSection }) => void): () => void
  closeSettingsOverlay(): void
  openPaddleOcrTokenPage(): Promise<void>

  getAppVersion(): Promise<string>

  onboardingSeen(): Promise<boolean>

  setOnboardingSeen(): Promise<boolean>

  getTheme(): Promise<UiTheme>

  setTheme(theme: UiTheme): Promise<void>

  getDocumentTheme(): Promise<DocTheme>

  setDocumentTheme(theme: DocTheme): Promise<void>

  getAutoSaveDefault(): Promise<AutoSaveDefault>

  setAutoSaveDefault(on: boolean): Promise<void>

  getCsvImportLimit(): Promise<number>

  setCsvImportLimit(mb: number): Promise<void>

  getSubagentLimit(): Promise<number>
  setSubagentLimit(count: number): Promise<void>

  getCommandMode(): Promise<CommandMode>
  setCommandMode(mode: CommandMode): Promise<void>

  getTabSleepEnabled(): Promise<boolean>
  setTabSleepEnabled(on: boolean): Promise<void>

  getRestoreLastSession(): Promise<boolean>
  setRestoreLastSession(on: boolean): Promise<void>

  getAuthorName(): Promise<AuthorNameSetting>
  getLegacyImportPrompt(): Promise<boolean>
  setLegacyImportPrompt(prompt: boolean): Promise<boolean>

  setAuthorName(value: string): Promise<AuthorNameSetting>

  getAiPanelPrefs(): Promise<AiPanelPrefs>

  setAiPanelPrefs(patch: Partial<AiPanelPrefs>): Promise<AiPanelPrefs>

  getDefaultSaveDir(): Promise<string>

  pickDefaultSaveDir(): Promise<string | null>

  getDefaultAppStatus(): Promise<DefaultAppStatus>

  setDefaultApp(): Promise<DefaultAppStatus>

  onThemeChanged(handler: (theme: UiTheme) => void): () => void

  onDocumentThemeChanged(handler: (theme: DocTheme) => void): () => void

  getAiSettings(): Promise<AiSettings>

  getModelLimits(input: { provider: string; model: string }): Promise<{
    contextWindow?: number
    maxOutputTokens?: number
    updatedAt?: number
  } | null>

  setAiSettings(settings: AiSettings): Promise<void>

  patchAiSettings(operations: AiSettingsPatchOperation[], sourceId?: string): Promise<void>

  patchAiSettingsSync(operations: AiSettingsPatchOperation[], sourceId?: string): AiSettingsPatchResult

  onAiSettingsChanged(handler: (event?: { sourceId?: string }) => void): () => void

  getAiProviders(): AiCatalogEntry[]

  deepSeekAccountState(): Promise<import('./deepseek-account').DeepSeekAccountState>
  deepSeekAccountStart(): Promise<import('./deepseek-account').DeepSeekAccountState>
  deepSeekAccountCancel(): Promise<import('./deepseek-account').DeepSeekAccountState>
  deepSeekAccountSignOut(): Promise<import('./deepseek-account').DeepSeekAccountState>
  deepSeekAccountModels(): Promise<Array<{ id: string; name: string }>>

  zhihuAccountStatus(): Promise<import('./zhihu-account').ZhihuAccountStatus>
  /** Starts browser sign-in; resolves when it succeeds, fails or is cancelled. */
  zhihuLogin(): Promise<import('./zhihu-account').ZhihuLoginResult>
  zhihuLoginCancel(): Promise<import('./zhihu-account').ZhihuAccountStatus>
  zhihuLogout(): Promise<import('./zhihu-account').ZhihuAccountStatus>
  zhihuFollowees(query: import('./zhihu-account').ZhihuListQuery): Promise<import('./zhihu-account').ZhihuListResult<import('./zhihu-account').ZhihuFollowee>>
  zhihuContents(query: import('./zhihu-account').ZhihuListQuery): Promise<import('./zhihu-account').ZhihuListResult<import('./zhihu-account').ZhihuCreation>>
  /** Opens a www.zhihu.com / zhuanlan.zhihu.com page in the system browser. */
  zhihuOpenExternal(url: string): Promise<boolean>
  onZhihuAccountChanged(handler: (status: import('./zhihu-account').ZhihuAccountStatus) => void): () => void

  updaterStatus(): Promise<import('./app-updater').UpdaterStatus>
  /** Checks now. A manual check ignores "skip" / "remind later" and always reports its result. */
  updaterCheck(manual: boolean): Promise<import('./app-updater').UpdaterStatus>
  /** Starts downloading the available update (differential when possible). */
  updaterDownload(): Promise<import('./app-updater').UpdaterStatus>
  updaterCancelDownload(): Promise<import('./app-updater').UpdaterStatus>
  /** Quits through the normal path, then runs the downloaded installer silently and relaunches. */
  updaterQuitAndInstall(): Promise<boolean>
  /** Snoozes the prompt for 24 h or until the next launch, whichever comes first. */
  updaterRemindLater(): Promise<import('./app-updater').UpdaterStatus>
  /** Never prompts again for this version; a newer one prompts again. */
  updaterSkipVersion(version: string): Promise<import('./app-updater').UpdaterStatus>
  updaterSetAutoCheck(enabled: boolean): Promise<import('./app-updater').UpdaterStatus>
  /** Opens the GitHub releases page (`latest` = the latest release) in the system browser. */
  updaterOpenReleases(which?: 'latest' | 'all'): Promise<void>
  /** Opens a github.com link from the release notes in the system browser. */
  updaterOpenLink(url: string): Promise<boolean>
  onUpdaterChanged(handler: (status: import('./app-updater').UpdaterStatus) => void): () => void
  getCodexModels(cliPath?: string): Promise<CodexModelCatalog>

  getCustomModels(
    baseUrl: string,
    apiKey?: string,
    api?: AiCustomProtocol,
  ): Promise<CodexModelCatalog>

  testAiSettings(settings: AiSettings): Promise<AiChatResponse>

  testCompletionSettings(settings: import('@neuprose/ai-provider').AiCompletionSettings): Promise<{
    ok: boolean; durationMs: number; error?: string
  }>

  testAiModelCapability(input: {
    settings: AiSettings
    capability: 'image' | 'analysis' | 'search'
    useConfiguredProvider?: boolean
  }): Promise<{ ok: boolean; error?: string }>

  getAiMediaProviders(): AiMediaProviderMeta[]

  testAiMediaSettings(input: {
    provider: AiMediaProviderId
    config: AiMediaProviderConfig
  }): Promise<{ ok: boolean; error?: string }>

  getAiSearchProviders(): AiSearchProviderMeta[]

  testAiSearchSettings(input: {
    provider: AiSearchProviderId
    apiKey: string
  }): Promise<{ ok: boolean; error?: string }>
}

export interface AiCatalogEntry extends AiProviderMeta {

  defaultBaseUrl: string
}

export interface RenameResult {
  ok: boolean

  path?: string
  error?: string
}

export interface NewFileOpts {

  dir?: string
}

export interface FolderRoot {
  path: string

  name: string

  usable: boolean

  readable: boolean

  removable: boolean
}

export interface FolderEntry {
  path: string
  name: string
  mtimeMs: number

  hasSubfolders: boolean
}

export interface FileEntry {
  path: string
  name: string

  ext: string
  mtimeMs: number
  sizeBytes: number
  starred: boolean

  missing?: boolean
}

export interface FolderListing {
  dir: string
  folders: FolderEntry[]

  files: FileEntry[]

  missing?: boolean
}

export type MoveConflictPolicy = 'ask' | 'replace' | 'keepBoth' | 'skip'

export interface MoveResult {

  moved: Array<{ from: string; to: string }>

  conflicts: string[]

  failed: Array<{ path: string; error: string }>
}

export const HOME_CHANNELS = {
  recents: 'home:recents',
  searchFiles: 'home:search-files',
  starred: 'home:starred',
  statPaths: 'home:stat-paths',
  toggleStar: 'home:toggle-star',
  unstarPaths: 'home:unstar-paths',
  starredGroups: 'home:starred-groups',
  setStarredGroup: 'home:set-starred-group',
  prepareDelivery: 'home:prepare-delivery',
  formatCopy: 'home:format-copy',
  continuityCatalog: 'home:continuity-catalog',
  continuityExport: 'home:continuity-export',
  continuityImport: 'home:continuity-import',
  continuityOpen: 'home:continuity-open',
  organizeMarkdown: 'home:organize-markdown',
  openPath: 'home:open-path',
  browse: 'home:browse',
  newDoc: 'home:new-doc',
  newSheet: 'home:new-sheet',
  newSlide: 'home:new-slide',
  newMarkdown: 'home:new-markdown',
  newLatex: 'home:new-latex',
  newPdf: 'home:new-pdf',
  removeRecent: 'home:remove-recent',
  revealPath: 'home:reveal-path',
  renameFile: 'home:rename-file',
  duplicateFile: 'home:duplicate-file',
  deleteFiles: 'home:delete-files',
  openTrash: 'home:open-trash',
  folderRoots: 'home:folder-roots',
  addFolderRoot: 'home:folder-root-add',
  dropFolderRoots: 'home:folder-root-drop',
  removeFolderRoot: 'home:folder-root-remove',
  listFolder: 'home:folder-list',
  createFolder: 'home:folder-create',
  renameFolder: 'home:folder-rename',
  movePaths: 'home:move-paths',
  deleteFolder: 'home:folder-delete',
  folderChanged: 'home:folder-changed',
  recentsChanged: 'home:recents-changed',
  getLanguage: 'home:get-language',
  setLanguage: 'home:set-language',
  openSettings: 'home:open-settings',
  closeSettingsOverlay: 'home:close-settings-overlay',
  openPaddleOcrTokenPage: 'home:open-paddle-ocr-token-page',
  getAppVersion: 'home:get-app-version',
  onboardingSeen: 'home:onboarding-seen',
  setOnboardingSeen: 'home:set-onboarding-seen',
  getTheme: 'home:get-theme',
  setTheme: 'home:set-theme',
  getDocumentTheme: 'home:get-document-theme',
  setDocumentTheme: 'home:set-document-theme',
  getAutoSaveDefault: 'home:get-auto-save-default',
  setAutoSaveDefault: 'home:set-auto-save-default',
  getCsvImportLimit: 'home:get-csv-import-limit',
  setCsvImportLimit: 'home:set-csv-import-limit',
  getSubagentLimit: 'home:get-subagent-limit',
  setSubagentLimit: 'home:set-subagent-limit',
  getCommandMode: 'home:get-command-mode',
  setCommandMode: 'home:set-command-mode',
  getTabSleepEnabled: 'home:get-tab-sleep-enabled',
  setTabSleepEnabled: 'home:set-tab-sleep-enabled',
  getRestoreLastSession: 'home:get-restore-last-session',
  setRestoreLastSession: 'home:set-restore-last-session',
  getAuthorName: 'home:get-author-name',
  getLegacyImportPrompt: 'home:get-legacy-import-prompt',
  setLegacyImportPrompt: 'home:set-legacy-import-prompt',
  setAuthorName: 'home:set-author-name',
  getAiPanelPrefs: 'home:get-ai-panel-prefs',
  setAiPanelPrefs: 'home:set-ai-panel-prefs',
  getDefaultSaveDir: 'home:get-default-save-dir',
  getDefaultAppStatus: 'home:get-default-app-status',
  setDefaultApp: 'home:set-default-app',
  pickDefaultSaveDir: 'home:pick-default-save-dir',
  zhihuAccountStatus: 'zhihu-account:status',
  zhihuLogin: 'zhihu-account:login',
  zhihuLoginCancel: 'zhihu-account:login-cancel',
  zhihuLogout: 'zhihu-account:logout',
  zhihuFollowees: 'zhihu-account:followees',
  zhihuContents: 'zhihu-account:contents',
  zhihuOpenExternal: 'zhihu-account:open-external',
  zhihuAccountChanged: 'zhihu-account:changed',
  updaterStatus: 'updater:status',
  updaterCheck: 'updater:check',
  updaterDownload: 'updater:download',
  updaterCancel: 'updater:cancel',
  updaterInstall: 'updater:install',
  updaterRemindLater: 'updater:remind-later',
  updaterSkip: 'updater:skip',
  updaterSetAutoCheck: 'updater:set-auto-check',
  updaterOpenReleases: 'updater:open-releases',
  updaterOpenLink: 'updater:open-link',
  updaterChanged: 'updater:changed',
} as const
