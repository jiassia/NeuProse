import { createHash, randomUUID } from 'node:crypto'
import { tmpdir } from 'node:os'
import { appForPath } from './app-routing'
import { lstat, mkdir, mkdtemp, open, readFile, stat } from 'node:fs/promises'
import { basename, extname, join } from 'node:path'
import {
  boundedReadChosenSource,
  chosenDirectory,
  chosenFile,
  type ChosenSource,
} from './agent-context-directory'
import type { WebContents } from 'electron'
import { createI18n, getUiLang } from '@neuprose/i18n'
import type { ConversationIndex, ContextReferenceRecord } from '@neuprose/project-store'
import { parseFileBytes, pdfToTextPages } from '@neuprose/file-parse'
import {
  activeMediaConfig,
  analyzeMediaWithProvider,
  mediaAnalysisAvailable,
  mediaReuseError,
  getMediaProviderMeta,
  type AiSettings,
} from '@neuprose/ai-provider'
import {
  freezeSourceAsset,
  inspectSourceImage,
  type SourceAssetSnapshot,
} from '@neuprose/pipelines/slides'
import {
  RuntimeError,
  type ConversationScope,
  type ResolvedScope,
  type RuntimeToolContext,
  type RuntimeToolDefinition,
} from '../../../../packages/agent-runtime/src/types'
import {
  AGENT_ATTACHMENT_MAX_BYTES,
  isAgentAttachmentBatch,
  type AgentAttachmentFile,
} from '../../../../packages/agent-runtime/src/ui-contracts'

export const MAX_ATTACHMENT_BYTES = AGENT_ATTACHMENT_MAX_BYTES
const MAX_SOURCE_CHARS = 8_000_000
const attachmentMessage = createI18n({
  zh: {
    copy: '副本',
    pdf: '“{name}”已保留原件，但未提取到 PDF 正文，也未执行 OCR。请先识别文字再重新添加。',
    empty: '“{name}”已保留原件，但未提取到正文。请添加有文字的版本或直接粘贴正文。',
    unsupported: '“{name}”已保留原件，但暂不支持读取此格式。请转换格式后重新添加。',
    failed: '“{name}”已保留原件，但无法解析内容。请检查文件能否正常打开，或另存后重新添加。',
  },
  'zh-TW': {
    copy: '副本',
    pdf: '「{name}」已保留原檔，但未擷取到 PDF 內文，也未執行 OCR。請先辨識文字再重新加入。',
    empty: '「{name}」已保留原檔，但未擷取到內文。請加入有文字的版本或直接貼上內文。',
    unsupported: '「{name}」已保留原檔，但暫不支援讀取此格式。請轉換格式後重新加入。',
    failed: '「{name}」已保留原檔，但無法解析內容。請檢查檔案能否正常開啟，或另存後重新加入。',
  },
  en: {
    copy: 'copy',
    pdf: 'Kept “{name}”, but extracted no PDF text. OCR did not run. Run OCR before attaching it again.',
    empty: 'Kept “{name}”, but extracted no text. Attach a version with text or paste the content.',
    unsupported: 'Kept “{name}”, but this format is unsupported. Convert the file and attach it again.',
    failed: 'Kept “{name}”, but could not read its contents. Check that it opens or save a new copy and attach it again.',
  },
})

function hasAttachmentText(extension: string, text: string): boolean {
  const body = text.trim()
  if (!body) return false
  // file-parse emits structural headings and a diagnostic for image-only Office files.
  if (!['.pptx', '.xlsx', '.xlsm'].includes(extension)) return true
  if (body.startsWith('[No extractable text: none of the ')) return false
  return extension === '.pptx'
    ? !/^## Slide \d+(?:\n\n## Slide \d+)*$/.test(body)
    : !/^# [^\n]*(?:\n\n# [^\n]*)*$/.test(body)
}

const sha = (data: Uint8Array | string) => createHash('sha256').update(data).digest('hex')
const scopeKey = (scope: ConversationScope) =>
  JSON.stringify([scope.accountScope, scope.documentId, scope.conversationId, scope.workspaceId])
function fail(code: string, message: string): never {
  throw new RuntimeError(code, message)
}
async function persistPrivateFile(path: string, bytes: Uint8Array): Promise<void> {
  const handle = await open(path, 'wx', 0o600)
  try {
    await handle.writeFile(bytes)
    await handle.sync()
  } finally {
    await handle.close()
  }
}
export interface AttachmentNotice {
  code: string
  message: string
  name?: string
  referenceId?: string
}
export interface AttachedResourceMetadata {
  referenceId: string
  resourceId: string
  name: string
  kind: 'text' | 'image' | 'unsupported'
  parseStatus: 'ready' | 'no-text' | 'unsupported' | 'failed'
  sha256: string
  byteLength: number
  textLength: number
  mime?: string
  width?: number
  height?: number
}
interface ResourceRecord extends Omit<AttachedResourceMetadata, 'referenceId'> {
  firstRunId?: string
  version: 1
  scope: ConversationScope
  storageId: string
  extension: string
  textSha256?: string
  textBytes?: number
  createdAt: string
  notice?: AttachmentNotice
}
interface ContextResourceLedger {
  getControl<T>(collection: string, key: string): T | undefined
  putControl<T>(collection: string, key: string, value: T): void
}
export type AttachmentSelection = 'files' | 'directory'
export interface AgentContextResourcesOptions {
  userData: string
  index: Pick<
    ConversationIndex,
    'getDocument' | 'getConversation' | 'attachReference' | 'listReferences'
  >
  // Interactive clients stage files while a previous model turn may still be running.
  requireRunBinding?: boolean
  ledger: ContextResourceLedger

  pickFiles(
    wc: WebContents,
    selection?: AttachmentSelection,
  ): Promise<readonly string[] | { canceled: boolean; filePaths: string[] }>
  settings(): AiSettings
  authorizeRun(runId: string): boolean
  maxVisionCallsPerRun?: number
}
export interface AttachedResourcePage extends AttachedResourceMetadata {
  text: string
  unit: 'utf16'
  offset: number
  totalLength: number
  complete: boolean
  nextOffset?: number
  notice?: AttachmentNotice
}
export interface ResourceSearchOptions {
  referenceIds?: string[]
  caseSensitive?: boolean
  limit?: number
}
export interface ResourceSearchResult {
  scope: 'active-attachment-snapshots'
  query: string
  caseSensitive: boolean
  unit: 'utf16'
  matches: {
    referenceId: string
    resourceId: string
    name: string
    offset: number
    length: number
    snippet: string
    snippetOffset: number
  }[]
  scanned: { references: number; utf16Units: number }
  omitted: { references: number; utf16Units: number; matchesAtLeast: number }
  complete: boolean
}

export function createAgentContextResources(options: AgentContextResourcesOptions) {
  const root = join(options.userData, 'agent-context-resources')
  const maxVisionCalls = options.maxVisionCallsPerRun ?? 4
  if (!Number.isSafeInteger(maxVisionCalls) || maxVisionCalls < 1 || maxVisionCalls > 32)
    fail('INVALID_ARGUMENT', 'Image analysis budget must be 1 to 32 requests per run.')
  const authorizeScope = (scope: ConversationScope) => {
    const document = options.index.getDocument(scope.accountScope, scope.documentId)
    const conversation = options.index.getConversation(scope)
    if (
      document.workspaceId !== scope.workspaceId ||
      conversation.status === 'deleting' ||
      conversation.status === 'deleted'
    )
      fail('CAPABILITY_DENIED', 'Attachment scope is no longer available.')
    return document
  }
  const directory = (record: ResourceRecord) => {
    if (!/^[a-f0-9-]{36}$/.test(record.storageId) || !/^\.[a-z0-9]{1,12}$/.test(record.extension))
      fail('RESOURCE_CORRUPT', 'Attachment storage identity is invalid.')
    return join(root, record.storageId)
  }
  const publicMetadata = (
    record: ResourceRecord,
    referenceId: string,
  ): AttachedResourceMetadata => ({
    referenceId,
    resourceId: record.resourceId,
    name: record.name,
    kind: record.kind,
    parseStatus: record.parseStatus,
    sha256: record.sha256,
    byteLength: record.byteLength,
    textLength: record.textLength,
    ...(record.mime ? { mime: record.mime } : {}),
    ...(record.width ? { width: record.width } : {}),
    ...(record.height ? { height: record.height } : {}),
  })
  function isDraft(scope: ConversationScope, ref: ContextReferenceRecord) {
    return !!options.requireRunBinding && ref.purpose.startsWith('Attachment: ') &&
      !presentation(scope, ref)?.runId
  }
  const authorizedReference = (
    scope: ConversationScope,
    referenceId: string,
    access: 'model' | 'preview' = 'model',
  ): { reference: ContextReferenceRecord; record: ResourceRecord } => {
    authorizeScope(scope)
    const reference = options.index
      .listReferences(scope)
      .find((ref) => ref.referenceId === referenceId)
    if (
      !reference ||
      (access !== 'preview' && isDraft(scope, reference)) ||
      reference.status !== 'active' ||
      reference.providerDisclosure !== 'allowed-by-task-policy' ||
      !reference.canRead
    )
      fail(
        'REFERENCE_REVOKED',
        'The attachment reference is revoked, expired or outside this conversation.',
      )
    const record = options.ledger.getControl<ResourceRecord>(
      'attachment-resources',
      reference.source.resourceId,
    )
    if (
      !record ||
      record.version !== 1 ||
      record.resourceId !== reference.source.resourceId ||
      scopeKey(record.scope) !== scopeKey(scope) ||
      reference.source.contentHash !== record.sha256 ||
      reference.source.version !== `attachment-v1:${record.sha256}`
    )
      fail(
        'UNKNOWN_RESOURCE',
        'The referenced attachment is unavailable or has a different identity.',
      )
    directory(record)
    return { reference, record }
  }
  function checkRead(signal?: AbortSignal) {
    if (signal?.aborted) fail('TASK_STOPPING', 'Attachment read was cancelled.')
  }
  async function verifyOriginal(record: ResourceRecord, signal?: AbortSignal): Promise<Uint8Array> {
    try {
      const file = join(directory(record), `source${record.extension}`)
      const before = await stat(file)
      if (
        !before.isFile() ||
        before.size !== record.byteLength ||
        before.size > MAX_ATTACHMENT_BYTES
      )
        fail('RESOURCE_CORRUPT', 'The immutable attachment copy changed.')
      checkRead(signal)
      const original = await readFile(file)
      checkRead(signal)
      const bytes = new Uint8Array(original)
      if (bytes.byteLength !== record.byteLength || sha(bytes) !== record.sha256)
        fail('RESOURCE_CORRUPT', 'The immutable attachment hash changed.')
      return bytes
    } catch (error) {
      if (error instanceof RuntimeError) throw error
      fail('RESOURCE_UNAVAILABLE', 'The private attachment copy is unavailable.')
    }
  }
  async function extractedText(record: ResourceRecord, signal?: AbortSignal): Promise<string> {
    await verifyOriginal(record, signal)
    checkRead(signal)
    if (!record.textSha256) return ''
    try {
      const textPath = join(directory(record), 'content.utf8')
      const info = await stat(textPath)
      if (!info.isFile() || info.size !== record.textBytes || info.size > MAX_ATTACHMENT_BYTES * 4)
        fail('RESOURCE_CORRUPT', 'The extracted attachment text changed.')
      checkRead(signal)
      const bytes = await readFile(textPath)
      checkRead(signal)
      if (sha(bytes) !== record.textSha256)
        fail('RESOURCE_CORRUPT', 'The extracted attachment text hash changed.')
      const text = bytes.toString('utf8')
      if (text.length !== record.textLength)
        fail('RESOURCE_CORRUPT', 'The extracted attachment text length changed.')
      return text
    } catch (error) {
      if (error instanceof RuntimeError) throw error
      fail('RESOURCE_UNAVAILABLE', 'The private extracted text is unavailable.')
    }
  }
  const attachmentAsset = (scope: ConversationScope, record: ResourceRecord, bytes: Uint8Array) => {
    const document = authorizeScope(scope)
    if (document.kind === 'latex')
      fail('CAPABILITY_UNSUPPORTED', 'LaTeX is not a presentation source authority.')
    if (record.kind !== 'image' || !record.mime || !record.width || !record.height)
      fail('MODEL_CAPABILITY_MISSING', 'The attachment is not a supported original image.')
    return freezeSourceAsset(
      {
        resourceId: record.resourceId,
        sha256: record.sha256,
        byteLength: bytes.byteLength,
        bytesBase64: Buffer.from(bytes).toString('base64'),
        ...inspectSourceImage(bytes),
        semanticSource: {
          documentKind: document.kind,
          documentId: scope.documentId,
          revision: `attachment:${record.sha256}`,
          usage: 'picture',
          kind: 'unknown',
          label: record.name,
        },
        cropSource: {
          fit: 'preserve',
          framePt: { x: 0, y: 0, width: record.width * 0.75, height: record.height * 0.75 },
          rotationDegrees: 0,
          flipH: false,
          flipV: false,
        },
      },
      { maxBytes: MAX_ATTACHMENT_BYTES },
    )
  }
  async function pick(
    wc: WebContents,
    scope: ConversationScope,
    selection: AttachmentSelection = 'files',
  ): Promise<{ attached: AttachedResourceMetadata[]; notices: AttachmentNotice[] }> {
    authorizeScope(scope)
    if (wc.isDestroyed()) fail('DOCUMENT_CLOSED', 'The attachment target is closed.')
    if (selection !== 'files' && selection !== 'directory')
      fail('INVALID_ARGUMENT', 'Unsupported native attachment selection mode.')
    const picked =
      selection === 'files' ? await options.pickFiles(wc) : await options.pickFiles(wc, selection)
    if (wc.isDestroyed())
      fail('DOCUMENT_CLOSED', 'The attachment target closed during file selection.')
    const files = Array.isArray(picked)
      ? picked
      : (picked as { canceled: boolean; filePaths: string[] }).canceled
        ? []
        : (picked as { filePaths: string[] }).filePaths
    if (!Array.isArray(files) || files.some((file) => typeof file !== 'string'))
      fail('INVALID_ARGUMENT', 'Native picker returned an invalid file selection.')
    if (selection === 'directory' && files.length > 1)
      fail('ATTACHMENT_LIMIT', 'Select one directory per action.')
    const notices: AttachmentNotice[] = []
    let sources: (ChosenSource | string)[] = files
    if (selection === 'directory' && files.length) {
      try {
        const snapshot = await chosenDirectory(files[0])
        sources = snapshot.sources
        notices.push(...snapshot.notices)
      } catch (error) {
        return {
          attached: [],
          notices: [
            {
              code: error instanceof RuntimeError ? error.code : 'ATTACHMENT_FAILED',
              message:
                error instanceof RuntimeError
                  ? error.message
                  : 'The selected directory could not be scanned.',
              name: basename(files[0]),
            },
          ],
        }
      }
    }
    const inputs = sources.map(candidate => ({
      name: typeof candidate === 'string' ? basename(candidate).slice(0, 1024) : candidate.name,
      read: async (remaining: number) => boundedReadChosenSource(
        typeof candidate === 'string' ? await chosenFile(candidate) : candidate,
        remaining,
        MAX_ATTACHMENT_BYTES,
      ),
    }))
    return attach(wc, scope, inputs, selection, notices)
  }

  async function importFiles(wc: WebContents, scope: ConversationScope, files: AgentAttachmentFile[]) {
    authorizeScope(scope)
    if (wc.isDestroyed()) fail('DOCUMENT_CLOSED', 'The attachment target is closed.')
    if (!isAgentAttachmentBatch(files)) fail('INVALID_ARGUMENT', 'Invalid attachment batch.')
    // IPC already cloned the bytes. A renderer name never enters the native path reader.
    return attach(wc, scope, files.map(({ name, bytes }) => ({ name, read: () => bytes })), 'files', [])
  }

  async function attach(
    wc: WebContents,
    scope: ConversationScope,
    inputs: { name: string; read(remaining: number): Uint8Array | Promise<Uint8Array> }[],
    selection: AttachmentSelection,
    notices: AttachmentNotice[],
  ) {
    const attached: AttachedResourceMetadata[] = []
    let consumed = 0
    await mkdir(root, { recursive: true, mode: 0o700 })
    for (const { name, read } of inputs) {
      try {
        authorizeScope(scope)
        const bytes = await read(MAX_ATTACHMENT_BYTES - consumed)
        if (selection === 'directory') consumed += bytes.byteLength
        const storageId = randomUUID(),
          resourceId = `context-resource:${storageId}`
        const candidateExtension = extname(name).toLowerCase()
        const extension = /^\.[a-z0-9]{1,12}$/.test(candidateExtension)
          ? candidateExtension
          : '.bin'
        const target = join(root, storageId)
        await mkdir(target, { mode: 0o700 })
        const copy = join(target, `source${extension}`)
        await persistPrivateFile(copy, bytes)
        const hash = sha(bytes)
        const parsed = await parseFileBytes(copy, Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength))
        let image: ReturnType<typeof inspectSourceImage> | undefined
        try {
          image = inspectSourceImage(bytes)
        } catch {

        }
        const kind: ResourceRecord['kind'] = image
          ? 'image'
          : parsed.kind === 'image'
            ? 'unsupported'
            : parsed.kind
        const text = kind === 'text' && parsed.ok ? (parsed.text ?? '') : ''
        const parseStatus: ResourceRecord['parseStatus'] = image
          ? 'ready'
          : parsed.ok && parsed.kind === 'text'
            ? hasAttachmentText(extension, text)
              ? 'ready'
              : 'no-text'
            : parsed.kind === 'unsupported'
              ? 'unsupported'
              : 'failed'
        let notice: AttachmentNotice | undefined
        if (parseStatus !== 'ready') {
          const reason = parseStatus === 'no-text' ? (extension === '.pdf' ? 'pdf' : 'empty') : parseStatus
          notice = {
            code: reason === 'pdf' ? 'PDF_NO_TEXT_LAYER' :
              reason === 'empty' ? 'ATTACHMENT_NO_TEXT' : 'ATTACHMENT_PARSE_UNAVAILABLE',
            message: attachmentMessage(getUiLang(), reason, {
              name: name.replace(/[\u0000-\u001f\u007f-\u009f\u2028-\u202e\u2066-\u2069]/gu, ' '),
            }),
            name,
          }
        }
        const textBytes = Buffer.from(text, 'utf8')
        if (textBytes.byteLength > MAX_ATTACHMENT_BYTES * 4)
          fail('ATTACHMENT_LIMIT', 'Extracted text exceeds the private resource budget.')
        if (kind === 'text' && parsed.ok)
          await persistPrivateFile(join(target, 'content.utf8'), textBytes)
        const record: ResourceRecord = {
          version: 1,
          scope: { ...scope },
          resourceId,
          storageId,
          extension,
          name,
          kind,
          parseStatus,
          sha256: hash,
          byteLength: bytes.byteLength,
          textLength: text.length,
          createdAt: new Date().toISOString(),
          ...(kind === 'text' && parsed.ok
            ? { textSha256: sha(textBytes), textBytes: textBytes.byteLength }
            : {}),
          ...(image ? image : {}),
          ...(notice ? { notice } : {}),
        }
        if (wc.isDestroyed())
          fail('DOCUMENT_CLOSED', 'The attachment target closed during parsing.')
        authorizeScope(scope)

        options.ledger.putControl('attachment-resources', resourceId, record)
        const reference = options.index.attachReference(scope, {
          source: {
            kind: 'document-snapshot',
            resourceId,
            contentHash: record.sha256,
            version: `attachment-v1:${record.sha256}`,
          },
          purpose: `Attachment: ${name}`,
          scopeDescription:
            selection === 'directory'
              ? 'Read this imported immutable file snapshot in this conversation. This grant covers only this file, not the directory or future files.'
              : 'Read the explicitly selected immutable attachment in this conversation.',
          providerDisclosure: 'allowed-by-task-policy',
        })
        attached.push(publicMetadata(record, reference.referenceId))
        if (notice) notices.push({ ...notice, referenceId: reference.referenceId })
      } catch (error) {
        notices.push({
          code: error instanceof RuntimeError ? error.code : 'ATTACHMENT_FAILED',
          message:
            error instanceof RuntimeError
              ? error.message
              : 'The selected file could not be attached.',
          name,
        })
      }
    }
    return { attached, notices }
  }
  // An abandoned RPC can leave its host read running. Share two slots across
  // workers and both tools, and release only once the actual I/O has settled.
  let freeReads = 2
  const waitingReads = new Set<() => void>()
  async function readSnapshotText(scope: ConversationScope, referenceId: string, context?: RuntimeToolContext) {
    const signal = context?.signal
    checkRead(signal)
    if (freeReads > 0) freeReads--
    else await new Promise<void>((resolve, reject) => {
      const resume = () => {
        signal?.removeEventListener('abort', cancel)
        resolve()
      }
      const cancel = () => {
        waitingReads.delete(resume)
        reject(new RuntimeError('TASK_STOPPING', 'Attachment read was cancelled.'))
      }
      waitingReads.add(resume)
      signal?.addEventListener('abort', cancel, { once: true })
    })
    try {
      // A queued read may have lost either its run or its reference grant.
      if (context) authorizeCall(context, context)
      const { record } = authorizedReference(scope, referenceId)
      const text = await extractedText(record, signal)
      return { record, text }
    } finally {
      const next = waitingReads.values().next().value
      if (next) {
        waitingReads.delete(next)
        next()
      } else freeReads++
    }
  }
  async function readResource(
    scope: ConversationScope,
    referenceId: string,
    offset = 0,
    limit = 16000,
    context?: RuntimeToolContext,
  ): Promise<AttachedResourcePage> {
    if (
      typeof referenceId !== 'string' ||
      !referenceId ||
      !Number.isSafeInteger(offset) ||
      offset < 0 ||
      !Number.isSafeInteger(limit) ||
      limit < 1 ||
      limit > 32000
    )
      fail('INVALID_ARGUMENT', 'Attachment paging requires a valid reference and UTF-16 range.')
    const { record, text } = await readSnapshotText(scope, referenceId, context)
    if (
      offset > text.length ||
      (offset > 0 &&
        offset < text.length &&
        /[\uD800-\uDBFF]/.test(text[offset - 1]) &&
        /[\uDC00-\uDFFF]/.test(text[offset]))
    )
      fail('INVALID_ARGUMENT', 'Attachment offset is outside a valid UTF-16 boundary.')
    let end = Math.min(text.length, offset + limit)
    if (
      end < text.length &&
      /[\uD800-\uDBFF]/.test(text[end - 1] ?? '') &&
      /[\uDC00-\uDFFF]/.test(text[end] ?? '')
    )
      end--
    if (end === offset && end < text.length) end = Math.min(text.length, end + 2)
    authorizedReference(scope, referenceId)
    return {
      ...publicMetadata(record, referenceId),
      text: text.slice(offset, end),
      unit: 'utf16',
      offset,
      totalLength: text.length,
      complete: end === text.length,
      ...(end < text.length ? { nextOffset: end } : {}),
      ...(record.notice ? { notice: { ...record.notice, referenceId } } : {}),
    }
  }
  async function searchResources(
    scope: ConversationScope,
    query: string,
    search: ResourceSearchOptions = {},
    context?: RuntimeToolContext,
  ): Promise<ResourceSearchResult> {
    const limit = search.limit ?? 50
    if (
      typeof query !== 'string' ||
      !query.length ||
      query.length > 1000 ||
      (search.caseSensitive !== undefined && typeof search.caseSensitive !== 'boolean') ||
      !Number.isSafeInteger(limit) ||
      limit < 1 ||
      limit > 100 ||
      (search.referenceIds !== undefined &&
        (!Array.isArray(search.referenceIds) ||
          search.referenceIds.length > 32 ||
          search.referenceIds.some((ref) => typeof ref !== 'string' || !ref || ref.length > 512)))
    )
      fail(
        'INVALID_ARGUMENT',
        'Attachment search requires a literal query and bounded references and results.',
      )
    authorizeScope(scope)
    const ids =
      search.referenceIds === undefined
        ? options.index
            .listReferences(scope)
            .filter(
              (ref) =>
                ref.status === 'active' &&
                ref.canRead && !isDraft(scope, ref) &&
                ref.providerDisclosure === 'allowed-by-task-policy' &&
                ref.source.resourceId.startsWith('context-resource:'),
            )
            .map((ref) => ref.referenceId)
        : [...new Set(search.referenceIds)]

    const candidates = ids.map((referenceId) => ({
      referenceId,
      ...authorizedReference(scope, referenceId),
    }))
    const result: ResourceSearchResult = {
      scope: 'active-attachment-snapshots',
      query,
      caseSensitive: search.caseSensitive ?? true,
      unit: 'utf16',
      matches: [],
      scanned: { references: 0, utf16Units: 0 },
      omitted: { references: 0, utf16Units: 0, matchesAtLeast: 0 },
      complete: true,
    }

    const escaped = query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    const matcher = new RegExp(escaped, search.caseSensitive === false ? 'giu' : 'gu')
    const boundary = (text: string, position: number, direction: -1 | 1) =>
      position > 0 &&
      position < text.length &&
      /[\uD800-\uDBFF]/.test(text[position - 1]) &&
      /[\uDC00-\uDFFF]/.test(text[position])
        ? position + direction
        : position
    let stopped = false
    const used: string[] = []
    for (const { referenceId, record } of candidates) {
      if (
        stopped ||
        result.scanned.references >= 32 ||
        record.kind !== 'text' ||
        !record.textSha256
      ) {
        result.omitted.references++
        result.omitted.utf16Units += record.textLength
        continue
      }
      const { text } = await readSnapshotText(scope, referenceId, context)
      authorizedReference(scope, referenceId)
      const end = boundary(
        text,
        Math.min(text.length, MAX_SOURCE_CHARS - result.scanned.utf16Units),
        -1,
      )
      if (end <= 0 && text.length) {
        result.omitted.references++
        result.omitted.utf16Units += text.length
        stopped = true
        continue
      }
      result.scanned.references++
      used.push(referenceId)
      matcher.lastIndex = 0
      const portion = text.slice(0, end)
      let scannedEnd = end
      for (let match = matcher.exec(portion); match; match = matcher.exec(portion)) {
        if (result.matches.length >= limit) {
          result.omitted.matchesAtLeast++
          scannedEnd = match.index + match[0].length
          stopped = true
          break
        }
        const start = boundary(text, Math.max(0, match.index - 80), -1)
        const finish = boundary(text, Math.min(end, match.index + match[0].length + 80), 1)
        result.matches.push({
          referenceId,
          resourceId: record.resourceId,
          name: record.name,
          offset: match.index,
          length: match[0].length,
          snippet: text.slice(start, finish),
          snippetOffset: start,
        })
      }
      result.scanned.utf16Units += scannedEnd
      result.omitted.utf16Units += text.length - scannedEnd
      if (end < text.length) stopped = true
    }
    for (const referenceId of used) authorizedReference(scope, referenceId)
    authorizeScope(scope)
    result.complete =
      !stopped &&
      result.omitted.references === 0 &&
      result.omitted.utf16Units === 0 &&
      result.omitted.matchesAtLeast === 0
    return result
  }
  async function readAttachedSources(scope: ConversationScope): Promise<{
    text: string
    assets?: readonly SourceAssetSnapshot[]
    references: AttachedResourceMetadata[]
    notices: AttachmentNotice[]
  }> {
    authorizeScope(scope)
    const refs = options.index
      .listReferences(scope)
      .filter(
        (ref) =>
          ref.status === 'active' && !isDraft(scope, ref) &&
          ref.providerDisclosure === 'allowed-by-task-policy' &&
          ref.source.resourceId.startsWith('context-resource:'),
      )
    const chunks: string[] = [],
      assets: SourceAssetSnapshot[] = [],
      references: AttachedResourceMetadata[] = [],
      notices: AttachmentNotice[] = []
    let chars = 0
    for (const ref of refs) {
      const { record } = authorizedReference(scope, ref.referenceId)
      references.push(publicMetadata(record, ref.referenceId))
      if (record.kind === 'image')
        assets.push(attachmentAsset(scope, record, await verifyOriginal(record)))
      else {
        const text = await extractedText(record)
        const block = `Attachment ${record.name}\nReference: ${ref.referenceId}\nSHA-256: ${record.sha256}\n${text}`
        chars += block.length
        if (chars > MAX_SOURCE_CHARS)
          fail(
            'ATTACHMENT_SOURCE_LIMIT',
            'Attached text exceeds the inline source budget; read the complete files through resource_read pagination.',
          )
        chunks.push(block)
      }
      if (record.notice) notices.push({ ...record.notice, referenceId: ref.referenceId })
    }
    for (const ref of refs) authorizedReference(scope, ref.referenceId)
    return {
      text: chunks.join('\n\n'),
      ...(assets.length ? { assets: Object.freeze(assets) } : {}),
      references,
      notices,
    }
  }
  async function readTemplatePdf(scope: ConversationScope) {
    authorizeScope(scope)
    const eligible = options.index.listReferences(scope)
      .filter(ref => ref.status === 'active' && ref.providerDisclosure === 'allowed-by-task-policy' &&
        !isDraft(scope, ref) && ref.source.version.startsWith('attachment-v1:'))
      .map(ref => ({ id: ref.referenceId, record: authorizedReference(scope, ref.referenceId).record }))
      .filter(({ record }) => extname(record.name).toLowerCase() === '.pdf')
    if (!eligible.length) return undefined
    if (eligible.length !== 1) fail('INVALID_ARGUMENT', '此会话有多份 PDF。请在仅含目标 PDF 的会话中创建模板。')
    const { id, record } = eligible[0]!
    const pages = await pdfToTextPages(await verifyOriginal(record), 100)
    authorizedReference(scope, id)
    return { title: record.name.slice(0, 180), pages }
  }
  const authorizeCall = (context: RuntimeToolContext, target: ResolvedScope) => {
    if (context.signal.aborted || !options.authorizeRun(context.runId))
      fail('TASK_STOPPING', 'Attachment tool run is no longer authorized.')
    if (scopeKey(context.scope) !== scopeKey(target))
      fail('CAPABILITY_DENIED', 'Attachment tool is bound to a different conversation.')
    authorizeScope(context.scope)
  }

  async function importGeneratedImage(
    context: RuntimeToolContext,
    operationId: string,
    image: { bytes: Uint8Array; mime: string; name?: string },
  ): Promise<AttachedResourceMetadata> {
    authorizeCall(context, context)
    if (
      !/^[a-f0-9]{64}$/.test(operationId) ||
      !image.bytes.byteLength ||
      image.bytes.byteLength > MAX_ATTACHMENT_BYTES
    )
      fail('INVALID_ARGUMENT', 'Generated image identity or byte budget is invalid.')
    const detected = inspectSourceImage(image.bytes)
    if (detected.mime !== image.mime)
      fail('RESOURCE_CORRUPT', 'Generated image MIME does not match its bytes.')
    const contentHash = sha(image.bytes)
    const key = sha(JSON.stringify([scopeKey(context.scope), context.runId, operationId]))
    let record = options.ledger.getControl<ResourceRecord>('generated-image-resources', key)
    if (record) {
      if (scopeKey(record.scope) !== scopeKey(context.scope) || record.sha256 !== contentHash)
        fail('IDEMPOTENCY_MISMATCH', 'Generated image operation already identifies another image.')
      await verifyOriginal(record)
    } else {
      const storageId = randomUUID()
      const extension =
        detected.mime === 'image/png'
          ? '.png'
          : detected.mime === 'image/jpeg'
            ? '.jpg'
            : detected.mime === 'image/webp'
              ? '.webp'
              : '.bin'
      record = {
        version: 1,
        scope: { ...context.scope },
        resourceId: `context-resource:${storageId}`,
        storageId,
        extension,
        name: image.name?.slice(0, 1024) || `generated-image${extension}`,
        kind: 'image',
        parseStatus: 'ready',
        sha256: contentHash,
        byteLength: image.bytes.byteLength,
        textLength: 0,
        createdAt: new Date().toISOString(),
        ...detected,
      }
      const destination = directory(record)
      await mkdir(destination, { recursive: true, mode: 0o700 })
      await persistPrivateFile(join(destination, `source${extension}`), image.bytes)
      authorizeCall(context, context)
      options.ledger.putControl('attachment-resources', record.resourceId, record)
      options.ledger.putControl('generated-image-resources', key, record)
    }
    authorizeCall(context, context)
    const existing = options.index
      .listReferences(context.scope)
      .find((ref) => ref.source.resourceId === record.resourceId)
    if (
      existing &&
      (existing.status !== 'active' || existing.providerDisclosure !== 'allowed-by-task-policy')
    )
      fail('REFERENCE_REVOKED', 'The generated image reference was revoked.')
    const reference =
      existing ??
      options.index.attachReference(context.scope, {
        source: {
          kind: 'document-snapshot',
          resourceId: record.resourceId,
          contentHash: record.sha256,
          version: `attachment-v1:${record.sha256}`,
        },
        purpose: `Generated image: ${record.name}`,
        scopeDescription:
          'Read this generated original image in its owning conversation. Inserting it requires a separate native document operation.',
        providerDisclosure: 'allowed-by-task-policy',
      })
    return publicMetadata(record, reference.referenceId)
  }

  // Editors can auto-save. Only hand the shell a separate working copy, never the
  // private source, an original path, or a path supplied by a renderer.
  const workingCopies = new Map<string, string>()
  async function openAttachment(
    scope: ConversationScope, referenceId: string,
    openDocument?: (path: string, sourcePreview?: boolean) => boolean | Promise<boolean>,
  ) {
    const { record } = authorizedReference(scope, referenceId, 'preview')
    const title = record.name
    if (!openDocument || !appForPath(record.extension)) {
      const text = await extractedText(record)
      authorizedReference(scope, referenceId, 'preview')
      return { referenceId, title, text: text.slice(0, 100_000), truncated: text.length > 100_000 }
    }
    const bytes = await verifyOriginal(record)
    const cached = workingCopies.get(record.storageId)
    const unchanged = cached && await lstat(cached).then(async info =>
      info.isFile() && info.size === bytes.byteLength && sha(await readFile(cached)) === record.sha256,
    ).catch(() => false)
    let file = unchanged ? cached : undefined
    if (!file) {
      const dir = await mkdtemp(join(tmpdir(), 'NeuProse-'))
      const stem = basename(title).slice(0, -record.extension.length)
        .replace(/[<>:"/\\|?*\u0000-\u001f]/g, '_').slice(0, 64)
      file = join(dir, stem + ' (' + attachmentMessage(getUiLang(), 'copy') + ')' + record.extension)
      await persistPrivateFile(file, bytes)
      workingCopies.set(record.storageId, file)
    }
    authorizedReference(scope, referenceId, 'preview')
    if (!await openDocument(file, true)) fail('HOST_UNAVAILABLE', 'Could not open the attachment copy.')
    return undefined
  }

  async function readImage(scope: ConversationScope, referenceId: string, access: 'model' | 'preview' = 'model') {
    const { record } = authorizedReference(scope, referenceId, access)
    if (record.kind !== 'image' || !record.mime)
      fail('MODEL_CAPABILITY_MISSING', 'The resource is not a verified image.')
    const bytes = await verifyOriginal(record)
    authorizedReference(scope, referenceId, access)
    return { ...publicMetadata(record, referenceId), bytes, mime: record.mime }
  }
  function tools(target: ResolvedScope): RuntimeToolDefinition[] {
    return [
      {
        name: 'resource_search',
        description:
          'Search literal text only within active immutable attachment snapshots in this conversation. Returns verified references, UTF-16 match offsets, snippets and scan omissions. No live directory or filesystem path access; complete refers only to the indicated attachment search scope.',
        effect: 'read',
        inputSchema: {
          type: 'object',
          additionalProperties: false,
          required: ['query'],
          properties: {
            query: { type: 'string', minLength: 1, maxLength: 1000 },
            referenceIds: {
              type: 'array',
              maxItems: 32,
              items: { type: 'string', minLength: 1, maxLength: 512 },
            },
            caseSensitive: { type: 'boolean' },
            limit: { type: 'integer', minimum: 1, maximum: 100 },
          },
        },
        async execute(input, context) {
          if (
            !input ||
            Object.keys(input).some(
              (key) => !['query', 'referenceIds', 'caseSensitive', 'limit'].includes(key),
            )
          )
            fail('INVALID_ARGUMENT', 'Unexpected attachment search argument.')
          authorizeCall(context, target)
          const result = await searchResources(
            context.scope,
            input.query as string,
            input as ResourceSearchOptions,
            context,
          )
          authorizeCall(context, target)
          return result
        },
      },
      {
        name: 'resource_read',
        description:
          'Read complete text from an explicitly attached immutable file by reference. Follow nextOffset until complete; image attachments retain original pixels and require resource_describe_image for visual interpretation.',
        effect: 'read',
        inputSchema: {
          type: 'object',
          additionalProperties: false,
          required: ['referenceId'],
          properties: {
            referenceId: { type: 'string', minLength: 1, maxLength: 512 },
            offset: { type: 'integer', minimum: 0 },
            limit: { type: 'integer', minimum: 1, maximum: 32000 },
          },
        },
        async execute(input, context) {
          if (
            !input ||
            typeof input.referenceId !== 'string' ||
            Object.keys(input).some((key) => !['referenceId', 'offset', 'limit'].includes(key))
          )
            fail('INVALID_ARGUMENT', 'Unexpected attachment read argument.')
          authorizeCall(context, target)
          const result = await readResource(
            context.scope,
            input.referenceId,
            input.offset as number | undefined,
            input.limit as number | undefined,
            context,
          )
          authorizeCall(context, target)
          return result
        },
      },
      {
        name: 'resource_describe_image',
        description:
          'Interpret an explicitly attached original image through the configured image analysis provider. Requires vision configuration, a current read grant and a bounded per-run request budget.',
        effect: 'read',
        inputSchema: {
          type: 'object',
          additionalProperties: false,
          required: ['referenceId'],
          properties: {
            referenceId: { type: 'string', minLength: 1, maxLength: 512 },
            question: { type: 'string', maxLength: 4000 },
          },
        },
        async execute(input, context) {
          if (
            !input ||
            Object.keys(input).some((key) => !['referenceId', 'question'].includes(key)) ||
            typeof input.referenceId !== 'string' ||
            (input.question !== undefined &&
              (typeof input.question !== 'string' || input.question.length > 4000))
          )
            fail('INVALID_ARGUMENT', 'Unexpected image description argument.')
          authorizeCall(context, target)
          const { record } = authorizedReference(context.scope, input.referenceId)
          if (record.kind !== 'image')
            fail('MODEL_CAPABILITY_MISSING', 'The attachment is not a verified supported image.')
          const config = options.settings()
          if (!mediaAnalysisAvailable(config))
            fail(
              'MODEL_CAPABILITY_MISSING',
              mediaReuseError(config, 'analysis') ??
                'No usable image analysis provider is configured.',
            )
          const provider = activeMediaConfig(config, 'analysis')
          if (!provider)
            fail('MODEL_CAPABILITY_MISSING', 'No image analysis provider is configured.')
          const analysisModel =
            provider.config.analysisModel ||
            getMediaProviderMeta(provider.provider)?.defaultAnalysisModel
          if (!analysisModel)
            fail('MODEL_CAPABILITY_MISSING', 'The selected provider has no image analysis model.')
          const bytes = await verifyOriginal(record)
          const question =
            typeof input.question === 'string' && input.question.trim()
              ? input.question
              : 'Describe the supplied original image and visible text faithfully. Identify uncertainty and do not invent numerical data.'
          const operationId = sha(
            JSON.stringify([scopeKey(context.scope), context.runId, context.toolCallId]),
          )
          const digest = sha(
            JSON.stringify([
              record.resourceId,
              record.sha256,
              question,
              provider.provider,
              analysisModel,
              provider.config.baseUrl ?? null,
            ]),
          )
          const previous = options.ledger.getControl<{
            digest: string
            state: string
            descriptionHash?: string
            descriptionBytes?: number
          }>('attachment-image-requests', operationId)
          const analysisPath = join(directory(record), `analysis-${operationId}.utf8`)
          if (previous) {
            if (previous.digest !== digest)
              fail(
                'IDEMPOTENCY_MISMATCH',
                'Image analysis operation already identifies another request.',
              )
            if (previous.state !== 'completed')
              fail(
                'RECONCILIATION_REQUIRED',
                'The previous image analysis outcome is uncertain and will not be replayed.',
              )
            let output: Buffer
            try {
              const info = await stat(analysisPath)
              if (
                !info.isFile() ||
                info.size !== previous.descriptionBytes ||
                info.size > 4 * 1024 * 1024
              )
                fail('RESOURCE_CORRUPT', 'Stored image analysis evidence changed.')
              output = await readFile(analysisPath)
            } catch (error) {
              if (error instanceof RuntimeError) throw error
              fail('RESOURCE_UNAVAILABLE', 'The private image analysis evidence is unavailable.')
            }
            if (
              output.length !== previous.descriptionBytes ||
              sha(output) !== previous.descriptionHash
            )
              fail('RESOURCE_CORRUPT', 'Stored image analysis evidence changed.')
            authorizedReference(context.scope, input.referenceId)
            authorizeCall(context, target)
            return {
              referenceId: input.referenceId,
              resourceId: record.resourceId,
              description: output.toString('utf8'),
              provider: provider.provider,
              model: analysisModel,
              usageStatus: 'unknown',
              reused: true,
            }
          }
          const usage = options.ledger.getControl<{ attempts: number }>(
            'attachment-image-usage',
            context.runId,
          ) ?? { attempts: 0 }
          if (usage.attempts >= maxVisionCalls)
            fail('BUDGET_EXCEEDED', 'Image analysis reached the task request budget.')
          options.ledger.putControl('attachment-image-usage', context.runId, {
            attempts: usage.attempts + 1,
            usageStatus: 'unknown',
          })
          options.ledger.putControl('attachment-image-requests', operationId, {
            digest,
            state: 'pending',
            resourceId: record.resourceId,
          })
          try {
            authorizedReference(context.scope, input.referenceId)
            authorizeCall(context, target)
            const description = await analyzeMediaWithProvider(
              provider.provider,
              provider.config,
              { media: [{ bytes, mime: record.mime!, name: record.name }], requirements: question },
              context.signal,
            )
            authorizedReference(context.scope, input.referenceId)
            authorizeCall(context, target)
            const resultBytes = Buffer.from(description, 'utf8')
            if (resultBytes.length > 4 * 1024 * 1024)
              fail('PAYLOAD_LIMIT', 'Image analysis response exceeds the evidence budget.')
            await persistPrivateFile(analysisPath, resultBytes)
            authorizedReference(context.scope, input.referenceId)
            authorizeCall(context, target)
            options.ledger.putControl('attachment-image-requests', operationId, {
              digest,
              state: 'completed',
              resourceId: record.resourceId,
              descriptionHash: sha(resultBytes),
              descriptionBytes: resultBytes.length,
              usageStatus: 'unknown',
            })
            return {
              referenceId: input.referenceId,
              resourceId: record.resourceId,
              description,
              provider: provider.provider,
              model: analysisModel,
              usageStatus: 'unknown',
            }
          } catch (error) {
            options.ledger.putControl('attachment-image-requests', operationId, {
              digest,
              state: 'unknown',
              resourceId: record.resourceId,
              usageStatus: 'unknown',
            })
            if (error instanceof RuntimeError) throw error
            if (context.signal.aborted) fail('TASK_STOPPING', 'Image analysis was cancelled.')
            fail('VISION_FAILED', 'The configured image analysis request failed.')
          }
        },
      },
    ]
  }
  function presentation(scope: ConversationScope, ref: ContextReferenceRecord, runId?: string) {
    if (ref.status !== 'active' || !ref.canRead || !ref.purpose.startsWith('Attachment: ') ||
        ref.providerDisclosure !== 'allowed-by-task-policy') return
    const record = options.ledger.getControl<ResourceRecord>('attachment-resources', ref.source.resourceId)
    if (!record || scopeKey(record.scope) !== scopeKey(scope) || ref.source.version !== `attachment-v1:${record.sha256}` ||
        ref.source.contentHash !== record.sha256 || ref.source.resourceId !== record.resourceId) return
    if (runId && !record.firstRunId) {
      record.firstRunId = runId
      options.ledger.putControl('attachment-resources', record.resourceId, record)
    }
    return {
      name: record.name,
      size: record.byteLength,
      image: record.kind === 'image',
      parseStatus: record.parseStatus,
      ...(record.firstRunId ? { runId: record.firstRunId } : {}),
    }
  }
  return {
    presentation,
    openAttachment,
    isDraft,
    pick,
    importFiles,
    readResource,
    searchResources,
    readAttachedSources,
    readTemplatePdf,
    importGeneratedImage,
    readImage,
    tools,
  }
}
