import type { AiPanelPrefs } from '@neuprose/ui'
import type { Lang } from '@neuprose/i18n'
import type { AiSettings, AiStreamChunk, AiStreamRequest } from '@neuprose/ai-provider'
import type { PrintDuplex, PrintJobOptions, PrinterInfo } from '@neuprose/electron-utils/print-job'
import type { PrinterOption } from '@neuprose/electron-utils/printer-options'
export type { PrintDuplex, PrintJobOptions, PrinterInfo }
export type { PrinterOption }

export const PDF_READ_CHUNK_BYTES = 8 * 1024 * 1024

export const PDF_CHANNELS = {
  consumePending: 'pdf:consume-pending',
  readFile: 'pdf:read-file',
  readFileChunk: 'pdf:read-file-chunk',
  decryptPdf: 'pdf:decrypt',
  save: 'pdf:save',
  releaseNativeSave: 'pdf:release-native-save',
  pickAttachmentFile: 'pdf:pick-attachment-file',
  exportAttachment: 'pdf:export-attachment',
  exportReviewedWorksheet: 'pdf:export-reviewed-worksheet',
  requestRedactionCopy: 'pdf:request-redaction-copy',
  autoRename: 'pdf:auto-rename',
  isUntitled: 'pdf:is-untitled',
  validateTextEdits: 'pdf:validate-text-edits',
  listEditFonts: 'pdf:list-edit-fonts',
  canDrawText: 'pdf:can-draw-text',
  listPageImages: 'pdf:list-page-images',
  listStaticFormFills: 'pdf:list-static-form-fills',
  pageImagePng: 'pdf:page-image-png',
  ocrPage: 'pdf:ocr-page',
  livePreviewBytes: 'pdf:live-preview-bytes',
  pagePreviewPng: 'pdf:page-preview-png',
  extractPages: 'pdf:extract-pages',
  insertPdf: 'pdf:insert-pdf',
  compareReadPdf: 'pdf:compare-read-pdf',
  ocrReview: 'pdf:ocr-review',
  compareReadOpen: 'pdf:compare-read-open',
  reduceFileSize: 'pdf:reduce-file-size',
  insertBlankPage: 'pdf:insert-blank-page',
  splitPdf: 'pdf:split-pdf',
  mergePdf: 'pdf:merge-pdf',
  mergePages: 'pdf:merge-pages',
  replacePages: 'pdf:replace-pages',
  setPageSize: 'pdf:set-page-size',
  splitPages: 'pdf:split-pages',
  cropPages: 'pdf:crop-pages',
  restoreFile: 'pdf:restore-file',
  exportImages: 'pdf:export-images',
  convertOffice: 'pdf:convert-office',
  createDocument: 'pdf:create-document',
  generateImage: 'pdf:generate-image',
  listSignatures: 'pdf:list-signatures',
  addSignature: 'pdf:add-signature',
  removeSignature: 'pdf:remove-signature',
  getUsername: 'pdf:get-username',
  dirtyChanged: 'pdf:dirty-changed',
  closeSaveRequest: 'pdf:close-save-request',
  closeSaveResult: 'pdf:close-save-result',
  saveAsRequest: 'pdf:save-as-request',
  saveAsResult: 'pdf:save-as-result',
  saveAsFlow: 'pdf:save-as-flow',
  printRequest: 'pdf:print-request',
  print: 'pdf:print',
  printFile: 'pdf:print-file',
  printerOptions: 'pdf:printer-options',
  printers: 'pdf:printers',
  fileRenamed: 'pdf:file-renamed',
  getLanguage: 'app:get-language',
  languageChanged: 'app:language-changed',
  getTheme: 'app:get-theme',
  themeChanged: 'app:theme-changed',
  getAiPanelPrefs: 'app:get-ai-panel-prefs',
  aiPanelPrefsChanged: 'app:ai-panel-prefs-changed',
  authorNameChanged: 'app:author-name-changed',
} as const

export const VISUAL_SIGNATURE_CONTENT_PREFIX = 'Neuprose visual signature field: '

export interface SignatureStrokes {
  paths: number[][]
  width: number
  height: number
}

export type SignatureData =
  | ({ kind: 'strokes' } & SignatureStrokes)
  | {
      kind: 'image'

      image: string
      width: number
      height: number
    }

export interface SavedSignature {
  id: string
  createdAt: number
  data: SignatureData
}

export type PdfConvertFormat = 'docx' | 'xlsx' | 'pptx' | 'md' | 'html'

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

export type UiTheme = 'light' | 'dark' | 'system'

export type MarkupType = 'highlight' | 'underline' | 'strikeout' | 'squiggly'

export interface MarkupInput {
  pageIndex: number
  type: MarkupType

  color: [number, number, number]
  quads: number[][]
}

export interface AnnotDeleteInput {
  pageIndex: number

  objNum: number
  subtype: MarkupType | 'note' | 'polygon'

  rect: [number, number, number, number]

  contents?: string
}

export interface NoteReplyTarget {
  objNum: number
  rect: [number, number, number, number]
  contents: string
}

export interface NoteEditInput {
  pageIndex: number
  objNum: number
  rect: [number, number, number, number]

  oldContents: string
  contents: string
}

interface DrawBase {
  pageIndex: number
  color: [number, number, number]
  width: number

  formFieldName?: string
}

export type DrawingInput =
  | (DrawBase & {
      kind: 'ink'

      paths: number[][]
    })
  | (DrawBase & { kind: 'rect'; rect: [number, number, number, number] })
  | (DrawBase & { kind: 'ellipse'; rect: [number, number, number, number] })
  | {

      kind: 'link'
      pageIndex: number

      rect: [number, number, number, number]

      url?: string

      destPage?: number
    }
  | (DrawBase & { kind: 'line'; from: [number, number]; to: [number, number] })
  | {

      kind: 'measure'
      pageIndex: number
      color: [number, number, number]
      width: number
      from: [number, number]
      to: [number, number]

      label: string
    }
  | (DrawBase & { kind: 'arrow'; from: [number, number]; to: [number, number] })
  | {

      kind: 'caret'
      pageIndex: number
      color: [number, number, number]

      point: [number, number]
    }
  | (DrawBase & {

      kind: 'polygon'

      vertices: [number, number][]
    })
  | {

      kind: 'image'
      pageIndex: number

      image: string

      rect: [number, number, number, number]

      formFieldName?: string
    }
  | {
      kind: 'note'
      pageIndex: number
      color: [number, number, number]
      at: [number, number]
      contents: string

      author?: string

      createdMs?: number

      localId?: string

      replyToSaved?: NoteReplyTarget

      replyToLocalId?: string
    }

export interface StampInput {
  pageIndex: number

  image: string

  rect: [number, number, number, number]
  opacity?: number
}

export interface MetadataInput {
  title?: string
  author?: string
  subject?: string
  keywords?: string
}

export interface TextEditInput {
  pageIndex: number

  rect: [number, number, number, number]

  oldText: string

  newText: string

  fontSize: number

  newFontSize?: number

  newColor?: [number, number, number]

  colorRuns?: { start: number; end: number; color: [number, number, number] }[]

  styleRuns?: {
    start: number
    end: number
    color?: [number, number, number]
    font?: string
    size?: number
    bold?: boolean
    italic?: boolean
  }[]

  newFont?: string

  origin?: [number, number]

  lineLeading?: number

  lineXOffsets?: number[]

  align?: 'left' | 'center' | 'right'

  blockSource?: string

  newBold?: boolean
  newItalic?: boolean

  translate?: [number, number]
}

export interface TextInsertInput {
  pageIndex: number

  origin: [number, number]

  text: string
  fontSize: number
  color: [number, number, number]
  font?: string
  bold?: boolean
  italic?: boolean
  lineLeading?: number
  lineXOffsets?: number[]
  align?: 'left' | 'center' | 'right'

  rotate?: number

  invisible?: boolean
}

export interface TextEditValidation {

  reason: string | null

  bounds?: [number, number, number, number]

  colorRuns?: { start: number; end: number; color: [number, number, number] }[]

  baseColor?: [number, number, number]
}

export const SYNTHETIC_BOLD_STROKE_EM = 0.035

export const EDIT_FONTS = [
  { id: 'arial', label: 'Arial', css: "Arial, 'Helvetica Neue', sans-serif" },
  { id: 'times', label: 'Times New Roman', css: "'Times New Roman', Times, serif" },
  { id: 'courier', label: 'Courier New', css: "'Courier New', monospace" },
] as const

export type ImageLayer = 'belowText' | 'aboveText'

export type ImageEditInput =
  | {
      kind: 'insertImage'
      pageIndex: number

      image: string

      rect: [number, number, number, number]
      layer: ImageLayer

      rotate?: number
    }
  | {
      kind: 'transformImage'
      pageIndex: number

      oldRect: [number, number, number, number]

      rect: [number, number, number, number]

      layer?: ImageLayer

      quarterTurns?: number
    }
  | {
      kind: 'replaceImage'
      pageIndex: number

      oldRect: [number, number, number, number]

      rect: [number, number, number, number]

      image: string
      layer?: ImageLayer
      quarterTurns?: number
    }
  | { kind: 'deleteImage'; pageIndex: number; oldRect: [number, number, number, number] }

export interface PageImageRef {
  pageIndex: number

  rect: [number, number, number, number]

  aboveText: boolean
}

export interface StaticFormFillRecord {
  id: string
  kind: 'text' | 'check' | 'cross'
  pageIndex: number
  rect: [number, number, number, number]
  text?: string
  fontSize?: number
  color?: string
  align?: 'left' | 'center' | 'right'
}

export interface RedactionInput {
  pageIndex: number
  rect: [number, number, number, number]
}

export interface PdfOcrLine {
  confidenceReliable?: boolean
  text: string
  confidence: number
  box: [number, number, number, number]
  chars?: { text: string; box: [number, number, number, number] }[]
}

export interface PagePreviewRequest {
  path: string
  sourceSha256?: string
  pageIndex: number

  excludeRects: [number, number, number, number][]

  excludeAnnots?: AnnotDeleteInput[]

  excludeText?: TextEditInput[]

  clip: { x: number; y: number; width: number; height: number }

  pxWidth: number

  rotate: number
}

export interface PagePreviewResult {

  png: string

  textErased: boolean[]
}

export interface ImageEditFailure {

  editIndex: number
  pageIndex: number
  reason: string
}

export interface FormValueInput {
  name: string
  kind: 'text' | 'checkbox' | 'radio' | 'choice'

  value?: string
  checked?: boolean
}

export interface BlankPageInput {
  pageIndex: number
  width: number
  height: number
}

export interface PdfPermissions {
  printing: boolean
  modifying: boolean
  annotating: boolean
  copying: boolean
}

export interface PdfEncryptionInput {
  userPassword: string

  ownerPassword: string
  permissions: PdfPermissions
}

export interface PdfAttachmentAdd {
  name: string
  bytesBase64: string
  description?: string
}

export interface PdfAttachmentOps {
  add?: PdfAttachmentAdd[]
  remove?: string[]
}

export interface SavePdfRequest {
  path: string

  sourceSha256?: string

  targetPath?: string

  encryption?: PdfEncryptionInput

  protectionDirty?: boolean

  decryption?: { userPassword: string }
  markups: MarkupInput[]

  annotationAuthor?: string

  annotDeletes?: AnnotDeleteInput[]
  drawings: DrawingInput[]

  noteEdits?: NoteEditInput[]
  formValues: FormValueInput[]
  stamps: StampInput[]

  textEdits?: TextEditInput[]

  textInserts?: TextInsertInput[]

  imageEdits?: ImageEditInput[]

  redactions?: RedactionInput[]

  staticFormFills?: StaticFormFillRecord[]

  blankPages?: BlankPageInput[]

  rotations?: { pageIndex: number; delta: number }[]

  deletedPages?: number[]

  pageOrder?: number[]
  metadata?: MetadataInput

  outline?: OutlineEntryInput[]

  attachments?: PdfAttachmentOps
}

export interface OutlineEntryInput {
  title: string

  pageIndex: number

  top?: number | null
  children?: OutlineEntryInput[]
}

export interface TextEditFailure {
  pageIndex: number
  oldText: string
  reason: string
}

export interface TextInsertFailure {
  editIndex: number
  pageIndex: number
  reason: string
}

export interface PdfAutoRenameResult {
  renamed: boolean
  path?: string
  name?: string
}

export type SavePdfResult =
  | {
      ok: true

      nativeSaveToken?: string
      skippedTextEdits?: TextEditFailure[]
      skippedTextInserts?: TextInsertFailure[]
      skippedImageEdits?: ImageEditFailure[]
    }
  | { ok: false; error: string }

export interface ValidateTextEditsRequest {
  path: string
  sourceSha256?: string
  edits: TextEditInput[]
}

export interface ExtractPagesRequest {
  path: string

  pages: number[]
  suggestedName: string
}

export type ExtractPagesResult = { ok: true; savedPath: string } | { ok: false; error: string }

export interface InsertPdfRequest {
  path: string

  afterPageIndex: number
}

export type InsertPdfResult =
  { ok: true; insertedCount: number } | { ok: true; canceled: true } | { ok: false; error: string }

export interface InsertBlankPageRequest {
  path: string

  afterPageIndex: number
}

export type InsertBlankPageResult = { ok: true } | { ok: false; error: string }

export interface SplitPdfRequest {
  path: string
  chunkSize: number

  baseName: string
}

export type SplitPdfResult =
  | { ok: true; savedDir: string; count: number }
  | { ok: true; canceled: true }
  | { ok: false; error: string }

export interface MergePdfRequest {
  path: string
  suggestedName: string
}

export type MergePdfResult =
  | { ok: true; savedPath: string; appendedCount: number }
  | { ok: true; canceled: true }
  | { ok: false; error: string }

export interface MergePagesRequest {
  path: string

  perSheet: number

  direction: 'horizontal' | 'vertical'

  separator: boolean
  suggestedName: string
}

export type MergePagesResult =
  { ok: true; savedPath: string } | { ok: true; canceled: true } | { ok: false; error: string }

export interface ReplacePagesRequest {
  path: string

  pages: number[]
}

export type ReplacePagesResult =
  | { ok: true; removed: number; inserted: number }
  | { ok: true; canceled: true }
  | { ok: false; error: string }

export interface RestoreFileRequest {
  path: string
  bytes: ArrayBuffer
}

export type RestoreFileResult = { ok: true } | { ok: false; error: string }

export interface SetPageSizeRequest {
  path: string
  width: number
  height: number
}

export type SetPageSizeResult = { ok: true } | { ok: false; error: string }

export interface SplitPagesRequest {
  path: string
  perPage: 2 | 4 | 9
  suggestedName: string
}

export type SplitPagesResult = { ok: true; savedPath: string } | { ok: false; error: string }

export interface CropPagesRequest {
  path: string

  pages: number[]

  rect: { l: number; t: number; r: number; b: number }
}

export type CropPagesResult = { ok: true } | { ok: false; error: string }

export interface ExportImagesRequest {

  images: string[]

  pageNumbers: number[]
  baseName: string

  format: 'png' | 'jpg'
}

export type ExportImagesResult =
  | { ok: true; savedDir: string; count: number }
  | { ok: true; canceled: true }
  | { ok: false; error: string }

export interface UserSkillEntry {
  name: string
  description: string
  relevant: boolean
}

export const AI_CHANNELS = {
  getSettings: 'ai:get-settings',
  setSettings: 'ai:set-settings',
  settingsChanged: 'ai:settings-changed',
  openModelSettings: 'ai:open-model-settings',
  openSkillsSettings: 'ai:open-skills-settings',
  skillsList: 'ai:skills-list',
  skillText: 'ai:skill-text',
  stream: 'ai:stream',
  streamChunk: 'ai:stream-chunk',
  streamCancel: 'ai:stream-cancel',
  imageSearch: 'ai:image-search',
  fetchImage: 'ai:fetch-image',
} as const

export interface ImageSearchResponse {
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
}

export interface PdfOcrReview {
  status: 'none' | 'stale' | 'confirmed'
  pages: Record<string, string>
  revision: string
  regions?: PdfReviewedRegion[]
}
export interface PdfReviewedRegion {
  id: string
  page: number
  rect: [number, number, number, number]
  text: string
  feedback?: {
    unreadable: boolean
    target: string
    status: 'pending' | 'modified' | 'responded' | 'retained'
  }
  recognition?: {
    status: 'recognized' | 'empty' | 'unavailable'
    lines: { text: string; rect: [number, number, number, number]; uncertain: boolean }[]
  }
}
export type PdfOcrReviewChange = { expectedRevision: string } & (
  { page: number; text: string | null } | { id: string; region: PdfReviewedRegion | null }
)

export interface PdfApi {
  ocrReview(path: string, sha: string, change?: PdfOcrReviewChange): Promise<PdfOcrReview>

  consumePending(): Promise<string | null>

  openSourcePath(path: string): Promise<void>

  readFile(path: string): Promise<ArrayBuffer>

  readFileChunk(
    path: string,
    start: number,
    end: number,
    nativeOpen?: boolean,
  ): Promise<{ data: Uint8Array; fileSize: number }>

  decryptPdf(
    bytes: Uint8Array,
    password: string,
  ): Promise<
    | {
        ok: true
        bytes: Uint8Array
        permissions: PdfPermissions
        neededPassword: boolean
        unlockedAs: 'user' | 'owner'
      }
    | { ok: false; reason: 'wrong-password' | string }
  >

  compareReadPdf(): Promise<
    | { ok: true; name: string; pageCount: number; pages: string[] }
    | { ok: false; canceled: true }
    | { ok: false; reason: string }
  >

  compareReadOpen(
    path: string,
    password?: string,
  ): Promise<
    { ok: true; name: string; pageCount: number; pages: string[] } | { ok: false; reason: string }
  >

  pickAttachmentFile(): Promise<
    | { ok: true; name: string; bytesBase64: string }
    | { ok: false; cancelled: true }
    | { ok: false; reason: string }
  >

  exportAttachment(
    path: string,
    name: string,
    bytesBase64: string,
  ): Promise<
    | { ok: true; targetPath: string }
    | { ok: false; cancelled: true }
    | { ok: false; reason: string }
  >

  exportReviewedWorksheet(path: string, rows: (string | number | null)[][]): Promise<
    { ok: true; targetPath: string; sheetName: string } | { ok: false; cancelled: true } | { ok: false; reason: string }
  >

  reduceFileSize(path: string): Promise<
    | {
        ok: true
        targetPath: string
        bytesBefore: number
        bytesAfter: number
        streamsRecompressed: number
        imagesDownsampled: number
      }
    | { ok: false; canceled: true }
    | { ok: false; reason: string }
  >

  save(request: SavePdfRequest): Promise<SavePdfResult>
  releaseNativeSave(token: string): Promise<void>

  requestRedactionCopy(path: string): Promise<boolean>

  autoRename(path: string, baseName: string): Promise<PdfAutoRenameResult>

  isUntitled(path: string): Promise<boolean>

  validateTextEdits(request: ValidateTextEditsRequest): Promise<TextEditValidation[]>

  listEditFonts(): Promise<string[]>

  canDrawText(text: string, font?: string, bold?: boolean, italic?: boolean): Promise<boolean>

  listPageImages(path: string, sourceSha256?: string): Promise<PageImageRef[]>

  listStaticFormFills(path: string, sourceSha256?: string): Promise<StaticFormFillRecord[]>

  ocrPage(png: string): Promise<PdfOcrLine[] | null>

  pageImagePng(request: {
    path: string
    sourceSha256?: string
    pageIndex: number
    rect: [number, number, number, number]

    scale?: number
  }): Promise<string | null>

  livePreviewBytes(request: SavePdfRequest): Promise<Uint8Array>
  pagePreviewPng(request: PagePreviewRequest): Promise<PagePreviewResult | null>
  extractPages(request: ExtractPagesRequest): Promise<ExtractPagesResult>
  insertPdf(request: InsertPdfRequest): Promise<InsertPdfResult>
  insertBlankPage(request: InsertBlankPageRequest): Promise<InsertBlankPageResult>
  splitPdf(request: SplitPdfRequest): Promise<SplitPdfResult>
  mergePdf(request: MergePdfRequest): Promise<MergePdfResult>
  mergePages(request: MergePagesRequest): Promise<MergePagesResult>
  replacePages(request: ReplacePagesRequest): Promise<ReplacePagesResult>
  setPageSize(request: SetPageSizeRequest): Promise<SetPageSizeResult>
  splitPages(request: SplitPagesRequest): Promise<SplitPagesResult>
  cropPages(request: CropPagesRequest): Promise<CropPagesResult>
  restoreFile(request: RestoreFileRequest): Promise<RestoreFileResult>
  exportImages(request: ExportImagesRequest): Promise<ExportImagesResult>

  convertOffice(format: PdfConvertFormat): Promise<void>

  createDocument(request: CreateDocumentRequest): Promise<CreateDocumentResult>

  imageSearch(query: string, maxResults?: number): Promise<ImageSearchResponse>

  fetchImage(url: string): Promise<{ base64: string; mime: string } | null>

  generateImage(op: { prompt: string; aspectRatio?: string }): Promise<{
    url?: string
    error?: string
  }>

  listSavedSignatures(): Promise<SavedSignature[]>

  addSavedSignature(data: SignatureData): Promise<SavedSignature[]>

  removeSavedSignature(id: string): Promise<SavedSignature[]>

  getUsername(): Promise<string>
  onUsernameChanged(handler: (name: string) => void): () => void

  setDirty(dirty: boolean): void

  onCloseSaveRequest(handler: (opts: { flushAll: boolean }) => void): () => void
  sendCloseSaveResult(ok: boolean): void

  onSaveAsRequest(handler: (targetPath: string) => void): () => void
  sendSaveAsResult(ok: boolean): void

  onSaveAsFlow(handler: (inFlight: boolean) => void): () => void

  onPrintRequest(handler: () => void): () => void

  print(job: PrintJobOptions): Promise<{ ok: boolean; error?: string }>

  printFile(
    job: PrintJobOptions & { path: string; pages?: number[] },
  ): Promise<{ ok: boolean; error?: string }>

  listPrinters(): Promise<PrinterInfo[]>

  printerOptions(queue: string): Promise<PrinterOption[]>

  onFileRenamed(handler: (newPath: string) => void): () => void
  getLanguage(): Promise<Lang>
  onLanguageChanged(handler: (lang: Lang) => void): () => void
  getTheme(): Promise<UiTheme>
  onThemeChanged(handler: (theme: UiTheme) => void): () => void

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
}
