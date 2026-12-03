import { existsSync, realpathSync, statSync } from 'node:fs'
import { basename, dirname, extname, join, resolve } from 'node:path'
import { randomUUID } from 'node:crypto'
import type { WebContents } from 'electron'
import {
  RuntimeError,
  type ConversationScope,
  type ResolvedScope,
  type RuntimeRun,
  type RuntimeToolContext,
  type RuntimeToolDefinition,
} from '../../../../packages/agent-runtime/src/types'
import type { AgentDocumentKind } from '../../../../packages/agent-runtime/src/ui-contracts'
import type { AgentWorkspaceGuard } from '../../../../packages/electron-utils/src/agent-workspace-wire'
import type { AccessPolicy, AccessRight } from './agent-access-policy'
import { atomicCopyFile } from './atomic-write'
import { renameStaysInApp } from './app-routing'
import { isInsideRoot } from './folder-tree'
import { pageRecentPaths } from './recent-files'
import { isValidRawRenameName } from './rename-validation'
import { duplicateDocumentFile } from './tab-duplicate'

const SUPPORTED_OPEN_EXTS = new Set([
  'docx',
  'doc',
  'dot',
  'odt',
  'ott',
  'hwpx',
  'hwp',
  'xlsx',
  'xlsm',
  'xls',
  'csv',
  'tsv',
  'ods',
  'ots',
  'pptx',
  'ppt',
  'odp',
  'otp',
  'pdf',
  'md',
  'markdown',
  'txt',
  'json',
])

const EXPORTABLE_PDF_KINDS = new Set<AgentDocumentKind>(['docs', 'sheets', 'slides', 'markdown'])

export interface QuickOpenDocumentInfo {
  id: string
  kind: string
  title: string
  filePath?: string
  active: boolean
  dirty: boolean
}

export interface AgentQuickToolsOptions {
  ledger: {
    getControl<T>(collection: string, key: string): T | undefined
    get(scope: ConversationScope, runId: string): RuntimeRun
  }
  readOnlySourceRun?(run: RuntimeRun): boolean

  policyFor?(scope: ConversationScope): AccessPolicy
  isAborted(context: RuntimeToolContext): boolean
  webContentsFor(scope: ConversationScope): WebContents
  describe(wc: WebContents):
    | {
        kind: ResolvedScope['documentKind']
        title: string
        filePath?: string
        stableCreationKey?: string
      }
    | undefined
  defaultSaveDirectory?: () => string
  snapshot(
    wc: WebContents,
    guard?: AgentWorkspaceGuard,
  ): Promise<{ revision: string; value: unknown }>
  executeWorkspaceTool?(
    context: RuntimeToolContext,
    toolName: string,
    input: Record<string, unknown>,
  ): Promise<unknown>
  authorizeHistory?(context: RuntimeToolContext, wc: WebContents): void
  refreshAfterHistory?(context: RuntimeToolContext, wc: WebContents): Promise<void>
  guardForRun?(runId: string): AgentWorkspaceGuard | undefined
  listOpenDocuments?(): Promise<readonly QuickOpenDocumentInfo[]>
  isDocumentDirty?(wc: WebContents): Promise<boolean> | boolean
  listRecentFiles?(): readonly string[]
  listStarredFiles?(): readonly string[]
  recordRecentFile?(path: string): void
  copySuffix?(): string
  openDocument?(path: string): Promise<boolean> | boolean
  revealInFolder?(path: string): void
  exportPdf?(sourcePath: string, outputPath: string, kind: AgentDocumentKind): Promise<void>
  undoRedo?(wc: WebContents, direction: 'undo' | 'redo', steps: number): Promise<void> | void
  setDisplayTitle?(wc: WebContents, title: string): void
}

function objectInput(input: Record<string, unknown>, allowed: string[]): void {
  if (
    !input ||
    typeof input !== 'object' ||
    Array.isArray(input) ||
    Object.keys(input).some((key) => !allowed.includes(key))
  ) {
    throw new RuntimeError('INVALID_ARGUMENT', 'Unexpected tool argument')
  }
}

function canonicalPathKey(path: string): string {
  const normalized = resolve(path)
  return process.platform === 'win32' ? normalized.toLowerCase() : normalized
}

function safeRealpath(path: string): string {
  try {
    return realpathSync.native(path)
  } catch {
    return resolve(path)
  }
}

function extractSummaryMetrics(snapshotValue: unknown, kind: string): Record<string, number> {
  if (!snapshotValue || typeof snapshotValue !== 'object') return {}
  const record = snapshotValue as Record<string, unknown>
  const metrics: Record<string, number> = {}
  if (typeof record.pageCount === 'number' && Number.isFinite(record.pageCount)) {
    metrics.pageCount = record.pageCount
    if (kind === 'slides') metrics.slideCount = record.pageCount
  }
  if (Array.isArray(record.sheets)) {
    metrics.sheetCount = record.sheets.length
  }
  if (Array.isArray(record.blocks)) {
    metrics.blockCount = record.blocks.length
  }
  if (typeof record.characterCount === 'number' && Number.isFinite(record.characterCount)) {
    metrics.characterCount = record.characterCount
  }
  return metrics
}

function nonClobberingTargetPath(dir: string, desiredName: string): string {
  const direct = join(dir, desiredName)
  if (!existsSync(direct)) return direct
  const ext = extname(desiredName)
  const stem = basename(desiredName, ext)
  for (let i = 2; ; i++) {
    const candidate = join(dir, `${stem} ${i}${ext}`)
    if (!existsSync(candidate)) return candidate
  }
}

export function createAgentQuickTools(options: AgentQuickToolsOptions) {
  function isDetachedRun(runId: string): boolean {
    return Boolean(options.ledger.getControl('detached-source-runs', runId))
  }

  function assertWritable(context: RuntimeToolContext, actionLabel: string): void {
    if (isDetachedRun(context.runId)) {
      throw new RuntimeError(
        'CAPABILITY_DENIED',
        `Source document is closed; read-only detached runs cannot ${actionLabel}.`,
      )
    }
    if (options.readOnlySourceRun?.(options.ledger.get(context.scope, context.runId)) === true) {
      throw new RuntimeError(
        'CAPABILITY_DENIED',
        `Current source document run is read-only and cannot ${actionLabel}.`,
      )
    }
    if (options.isAborted(context) || context.signal.aborted) {
      throw new RuntimeError('TASK_STOPPING', `Task is stopping; refused to ${actionLabel}.`)
    }
  }

  function assertNotAborted(context: RuntimeToolContext, actionLabel: string): void {
    if (options.isAborted(context) || context.signal.aborted) {
      throw new RuntimeError('TASK_STOPPING', `Task is stopping; refused to ${actionLabel}.`)
    }
  }

  function authorize(scope: ConversationScope, path: string, right: AccessRight): string {
    if (!options.policyFor) throw new RuntimeError('CAPABILITY_DENIED', 'No access policy is configured.')
    return options.policyFor(scope).check(path, right).path
  }

  function tools(target: ResolvedScope): RuntimeToolDefinition[] {
    return [
      {
        name: 'office_document_info',
        effect: 'read',
        description:
          'Read metadata and file-system status for the current document (disk path, file name, extension, document kind, file size, mtimeMs, dirty unsaved flag, and page/sheet/slide/block summary).',
        inputSchema: { type: 'object', additionalProperties: false, properties: {} },
        async execute(input, context) {
          objectInput(input, [])
          assertNotAborted(context, 'read document info')
          if (isDetachedRun(context.runId)) {
            return {
              operationId: `doc-info:${randomUUID()}`,
              documentId: target.documentId,
              workspaceId: target.workspaceId,
              kind: target.documentKind,
              sourceClosed: true,
              sourceReadOnly: true,
            }
          }
          const wc = options.webContentsFor(context.scope)
          const desc = options.describe(wc)
          const kind = desc?.kind ?? target.documentKind
          const filePath = desc?.filePath
          let sizeBytes: number | null = null
          let mtimeMs: number | null = null
          let savedOnDisk = false
          if (filePath && existsSync(filePath)) {
            try {
              const info = statSync(filePath)
              if (info.isFile()) {
                savedOnDisk = true
                sizeBytes = info.size
                mtimeMs = info.mtimeMs
              }
            } catch {
              savedOnDisk = false
            }
          }
          let dirty: boolean | null = null
          if (options.isDocumentDirty) {
            try {
              dirty = Boolean(await options.isDocumentDirty(wc))
            } catch {
              dirty = null
            }
          }
          let revision: string | undefined
          let metrics: Record<string, number> = {}
          try {
            const snap = await options.snapshot(wc, options.guardForRun?.(context.runId))
            revision = snap.revision
            metrics = extractSummaryMetrics(snap.value, kind)
          } catch {

          }
          return {
            operationId: `doc-info:${randomUUID()}`,
            documentId: target.documentId,
            workspaceId: target.workspaceId,
            kind,
            title: desc?.title ?? '',
            filePath: filePath ?? null,
            fileName: filePath ? basename(filePath) : null,
            extension: filePath ? extname(filePath).slice(1).toLowerCase() : null,
            savedOnDisk,
            sizeBytes,
            mtimeMs,
            dirty,
            ...metrics,
            ...(revision ? { revision } : {}),
          }
        },
      },
      {
        name: 'office_list_open_documents',
        effect: 'read',
        description:
          'List currently open editor tabs and detached windows (documentId, kind, title, filePath, active, dirty). Optionally filter by document kind.',
        inputSchema: {
          type: 'object',
          additionalProperties: false,
          properties: {
            kind: {
              type: 'string',
              enum: ['docs', 'sheets', 'slides', 'markdown', 'pdf', 'latex'],
              description: 'Optional document kind filter.',
            },
          },
        },
        async execute(input, context) {
          objectInput(input, ['kind'])
          assertNotAborted(context, 'list open documents')
          if (!options.listOpenDocuments) {
            throw new RuntimeError(
              'CAPABILITY_UNSUPPORTED',
              'Host does not expose open document listing.',
            )
          }
          const kind = input.kind
          if (
            kind !== undefined &&
            (typeof kind !== 'string' ||
              !['docs', 'sheets', 'slides', 'markdown', 'pdf', 'latex'].includes(kind))
          ) {
            throw new RuntimeError('INVALID_ARGUMENT', 'Invalid document kind filter.')
          }
          const items = await options.listOpenDocuments()
          const filtered = kind ? items.filter((item) => item.kind === kind) : items
          return {
            operationId: `list-open:${randomUUID()}`,
            count: filtered.length,
            documents: filtered.map((doc) => ({
              documentId: doc.id,
              tabId: doc.id,
              kind: doc.kind,
              title: doc.title,
              filePath: doc.filePath ?? null,
              active: doc.active,
              dirty: doc.dirty,
            })),
          }
        },
      },
      {
        name: 'office_list_recent_documents',
        effect: 'read',
        description:
          'List recent documents with pagination and optional extension or existence filtering, including file name, extension, exists, and starred status.',
        inputSchema: {
          type: 'object',
          additionalProperties: false,
          properties: {
            offset: { type: 'integer', minimum: 0 },
            limit: { type: 'integer', minimum: 1, maximum: 200 },
            ext: { type: 'string', maxLength: 32 },
            existingOnly: { type: 'boolean' },
          },
        },
        async execute(input, context) {
          objectInput(input, ['offset', 'limit', 'ext', 'existingOnly'])
          assertNotAborted(context, 'list recent documents')
          if (!options.listRecentFiles) {
            throw new RuntimeError(
              'CAPABILITY_UNSUPPORTED',
              'Host does not expose recent documents.',
            )
          }
          const offset = input.offset ?? 0
          const limit = input.limit ?? 50
          if (
            !Number.isSafeInteger(offset) ||
            (offset as number) < 0 ||
            !Number.isSafeInteger(limit) ||
            (limit as number) < 1 ||
            (limit as number) > 200
          ) {
            throw new RuntimeError('INVALID_ARGUMENT', 'Invalid recent documents pagination range.')
          }
          if (input.ext !== undefined && (typeof input.ext !== 'string' || input.ext.length > 32)) {
            throw new RuntimeError('INVALID_ARGUMENT', 'Invalid extension filter.')
          }
          if (input.existingOnly !== undefined && typeof input.existingOnly !== 'boolean') {
            throw new RuntimeError('INVALID_ARGUMENT', 'existingOnly must be a boolean.')
          }
          const allPaths = [...options.listRecentFiles()]
          const filteredPaths =
            input.existingOnly === true ? allPaths.filter((p) => existsSync(p)) : allPaths
          const starred = new Set(options.listStarredFiles?.() ?? [])
          const page = await pageRecentPaths(
            filteredPaths,
            { offset, limit, ...(input.ext !== undefined ? { ext: input.ext } : {}) },
            starred,
          )
          return {
            operationId: `list-recent:${randomUUID()}`,
            total: page.total,
            totalAll: page.totalAll,
            entries: page.entries.map((entry) => ({
              path: entry.path,
              name: entry.name,
              ext: entry.ext,
              sizeBytes: entry.sizeBytes,
              mtimeMs: entry.mtimeMs,
              starred: entry.starred,
              exists: !entry.missing,
            })),
          }
        },
      },
      {
        name: 'office_open_document',
        effect: 'write',
        description:
          'Open an existing supported document file that appears in the recent documents list or resides inside the current document directory (strictly rejects path traversal or arbitrary system directories).',
        inputSchema: {
          type: 'object',
          additionalProperties: false,
          required: ['path'],
          properties: {
            path: {
              type: 'string',
              minLength: 1,
              maxLength: 4096,
              description: 'Path to an existing supported document file.',
            },
          },
        },
        async execute(input, context) {
          objectInput(input, ['path'])
          assertWritable(context, 'open another document')
          if (!options.openDocument) {
            throw new RuntimeError(
              'CAPABILITY_UNSUPPORTED',
              'Host does not support opening documents.',
            )
          }
          if (typeof input.path !== 'string' || !input.path.trim() || input.path.length > 4096) {
            throw new RuntimeError('INVALID_ARGUMENT', 'path must be a non-empty string.')
          }
          const rawPath = input.path.trim()
          if (rawPath.includes('\0')) {
            throw new RuntimeError('INVALID_ARGUMENT', 'Invalid characters in file path.')
          }
          const resolved = resolve(rawPath)
          if (!existsSync(resolved)) {
            throw new RuntimeError('RESOURCE_UNAVAILABLE', `File does not exist: ${resolved}`)
          }
          let isFile: boolean
          try {
            isFile = statSync(resolved).isFile()
          } catch {
            isFile = false
          }
          if (!isFile) {
            throw new RuntimeError('INVALID_ARGUMENT', `Target path is not a file: ${resolved}`)
          }
          const realCandidate = safeRealpath(resolved)
          const ext = extname(realCandidate).slice(1).toLowerCase()
          if (!SUPPORTED_OPEN_EXTS.has(ext)) {
            throw new RuntimeError(
              'CAPABILITY_DENIED',
              `Unsupported or disallowed file extension: .${ext || '(none)'}`,
            )
          }
          const recentSet = new Set(
            (options.listRecentFiles?.() ?? [])
              .filter((p) => existsSync(p))
              .map((p) => canonicalPathKey(safeRealpath(p))),
          )
          const inRecent = recentSet.has(canonicalPathKey(realCandidate))
          if (!inRecent) authorize(context.scope, realCandidate, 'read')
          const opened = await options.openDocument(realCandidate)
          if (!opened) {
            throw new RuntimeError('HOST_UNAVAILABLE', `Failed to open document: ${realCandidate}`)
          }
          return {
            operationId: `open-doc:${randomUUID()}`,
            opened: true,
            path: realCandidate,
            fileName: basename(realCandidate),
          }
        },
      },
      {
        name: 'office_duplicate_document',
        effect: 'write',
        description:
          'Create a safe duplicate copy of the current saved document in the same directory without overwriting any existing file, record it in recent documents, and optionally open it.',
        inputSchema: {
          type: 'object',
          additionalProperties: false,
          properties: {
            targetName: {
              type: 'string',
              minLength: 1,
              maxLength: 255,
              description:
                'Optional target file name (no directory separators). Automatically disambiguated if it already exists.',
            },
            open: {
              type: 'boolean',
              description: 'Whether to open the duplicated copy in a tab after creation.',
            },
          },
        },
        async execute(input, context) {
          objectInput(input, ['targetName', 'open'])
          assertWritable(context, 'duplicate document')
          if (
            input.targetName !== undefined &&
            (typeof input.targetName !== 'string' || !isValidRawRenameName(input.targetName))
          ) {
            throw new RuntimeError(
              'INVALID_ARGUMENT',
              'targetName must be a valid file name without path separators.',
            )
          }
          if (input.open !== undefined && typeof input.open !== 'boolean') {
            throw new RuntimeError('INVALID_ARGUMENT', 'open must be a boolean.')
          }
          const wc = options.webContentsFor(context.scope)
          const desc = options.describe(wc)
          const sourcePath = desc?.filePath
          if (!sourcePath || !existsSync(sourcePath)) {
            throw new RuntimeError(
              'PRECONDITION_REQUIRED',
              'Current document must be saved on disk before duplicating.',
            )
          }
          let copyPath: string | undefined
          if (input.targetName !== undefined) {
            const origExt = extname(sourcePath)
            const trimmed = input.targetName.trim()
            const effectiveName = !extname(trimmed) && origExt ? `${trimmed}${origExt}` : trimmed
            if (!renameStaysInApp(sourcePath, effectiveName)) {
              throw new RuntimeError(
                'INVALID_ARGUMENT',
                'targetName extension must remain compatible with the current document type.',
              )
            }
            copyPath = authorize(context.scope, nonClobberingTargetPath(dirname(sourcePath), effectiveName), 'create')
            await atomicCopyFile(sourcePath, copyPath)
            options.recordRecentFile?.(copyPath)
          } else {
            authorize(context.scope, join(dirname(sourcePath), `.duplicate-check-${randomUUID()}`), 'create')
            let copyError: unknown
            copyPath = await duplicateDocumentFile(sourcePath, {
              copySuffix: options.copySuffix?.() || 'copy',
              recordRecentFile: (path) => options.recordRecentFile?.(path),
              onError: (err) => {
                copyError = err
              },
            })
            if (!copyPath) {
              throw new RuntimeError(
                'HOST_UNAVAILABLE',
                copyError instanceof Error ? copyError.message : 'Failed to duplicate document.',
              )
            }
          }
          const shouldOpen = input.open === true
          if (shouldOpen) {
            if (!options.openDocument) {
              throw new RuntimeError(
                'CAPABILITY_UNSUPPORTED',
                'Host cannot open duplicated document.',
              )
            }
            await options.openDocument(copyPath)
          }
          return {
            operationId: `duplicate:${randomUUID()}`,
            sourcePath,
            copyPath,
            fileName: basename(copyPath),
            opened: shouldOpen,
          }
        },
      },
      {
        name: 'office_reveal_in_folder',
        effect: 'read',
        description:
          'Reveal the current saved document file in the OS file manager. Fails with RESOURCE_UNAVAILABLE if the document is not saved on disk.',
        inputSchema: { type: 'object', additionalProperties: false, properties: {} },
        async execute(input, context) {
          objectInput(input, [])
          assertNotAborted(context, 'reveal document in folder')
          if (!options.revealInFolder) {
            throw new RuntimeError(
              'CAPABILITY_UNSUPPORTED',
              'Host does not support revealing files in folder.',
            )
          }
          if (isDetachedRun(context.runId)) {
            throw new RuntimeError(
              'RESOURCE_UNAVAILABLE',
              'Source document is closed; no live file is available to reveal.',
            )
          }
          const wc = options.webContentsFor(context.scope)
          const filePath = options.describe(wc)?.filePath
          if (!filePath || !existsSync(filePath)) {
            throw new RuntimeError(
              'RESOURCE_UNAVAILABLE',
              'Current document has not been saved to disk.',
            )
          }
          options.revealInFolder(filePath)
          return {
            operationId: `reveal:${randomUUID()}`,
            revealed: true,
            filePath,
          }
        },
      },
      {
        name: 'office_export_pdf',
        effect: 'write',
        description:
          'Export the current saved document (Docs, Sheets, Slides, or Markdown) to a PDF file using the host native export pipeline. Refuses to overwrite an existing file unless overwrite: true is specified.',
        inputSchema: {
          type: 'object',
          additionalProperties: false,
          properties: {
            targetPath: {
              type: 'string',
              minLength: 1,
              maxLength: 4096,
              description:
                'Optional output .pdf path inside the source directory or default save directory.',
            },
            fileName: {
              type: 'string',
              minLength: 1,
              maxLength: 255,
              description: 'Optional output PDF file name placed in the current document directory.',
            },
            overwrite: {
              type: 'boolean',
              description: 'Set true to overwrite an existing PDF at the destination path.',
            },
          },
        },
        async execute(input, context) {
          objectInput(input, ['targetPath', 'fileName', 'overwrite'])
          assertWritable(context, 'export document as PDF')
          if (!options.exportPdf) {
            throw new RuntimeError('CAPABILITY_UNSUPPORTED', 'Host does not support PDF export.')
          }
          if (input.targetPath !== undefined && input.fileName !== undefined) {
            throw new RuntimeError(
              'INVALID_ARGUMENT',
              'Specify either targetPath or fileName, not both.',
            )
          }
          if (input.overwrite !== undefined && typeof input.overwrite !== 'boolean') {
            throw new RuntimeError('INVALID_ARGUMENT', 'overwrite must be a boolean.')
          }
          const wc = options.webContentsFor(context.scope)
          const desc = options.describe(wc)
          const kind = desc?.kind ?? target.documentKind
          if (kind === 'workspace' || !EXPORTABLE_PDF_KINDS.has(kind)) {
            throw new RuntimeError(
              'CAPABILITY_UNSUPPORTED',
              `Cannot export ${kind} document to PDF via this tool.`,
            )
          }
          const sourcePath = desc?.filePath
          if (!sourcePath || !existsSync(sourcePath)) {
            throw new RuntimeError(
              'PRECONDITION_REQUIRED',
              'Current document must be saved on disk before exporting to PDF.',
            )
          }
          let outputPath: string
          if (input.targetPath !== undefined) {
            if (typeof input.targetPath !== 'string' || !input.targetPath.trim()) {
              throw new RuntimeError('INVALID_ARGUMENT', 'targetPath must be a non-empty string.')
            }
            const resolvedTarget = resolve(input.targetPath.trim())
            if (extname(resolvedTarget).toLowerCase() !== '.pdf') {
              throw new RuntimeError('INVALID_ARGUMENT', 'Export destination must end with .pdf.')
            }
            if (!existsSync(dirname(resolvedTarget))) {
              throw new RuntimeError(
                'RESOURCE_UNAVAILABLE',
                `Output directory does not exist: ${dirname(resolvedTarget)}`,
              )
            }
            outputPath = resolvedTarget
          } else if (input.fileName !== undefined) {
            if (typeof input.fileName !== 'string' || !isValidRawRenameName(input.fileName)) {
              throw new RuntimeError(
                'INVALID_ARGUMENT',
                'fileName must be a valid file name without directory separators.',
              )
            }
            const trimmed = input.fileName.trim()
            const pdfName = trimmed.toLowerCase().endsWith('.pdf') ? trimmed : `${trimmed}.pdf`
            outputPath = join(dirname(sourcePath), pdfName)
          } else {
            outputPath = join(
              dirname(sourcePath),
              `${basename(sourcePath, extname(sourcePath))}.pdf`,
            )
          }
          if (canonicalPathKey(outputPath) === canonicalPathKey(sourcePath)) {
            throw new RuntimeError('INVALID_ARGUMENT', 'Output path must differ from source file.')
          }
          outputPath = authorize(
            context.scope,
            outputPath,
            existsSync(outputPath) && input.overwrite === true ? 'replace' : 'create',
          )
          if (existsSync(outputPath)) {
            let isDir: boolean
            try {
              isDir = statSync(outputPath).isDirectory()
            } catch {
              isDir = false
            }
            if (isDir) {
              throw new RuntimeError(
                'INVALID_ARGUMENT',
                `Output path is a directory: ${outputPath}`,
              )
            }
            if (input.overwrite !== true) {
              throw new RuntimeError(
                'ALREADY_EXISTS',
                `Target PDF already exists: ${outputPath}. Pass overwrite: true to replace it.`,
              )
            }
          }
          await options.exportPdf(sourcePath, outputPath, kind)
          if (!existsSync(outputPath) || !statSync(outputPath).isFile()) {
            throw new RuntimeError(
              'HOST_UNAVAILABLE',
              `PDF export completed without creating ${outputPath}`,
            )
          }
          return {
            operationId: `export-pdf:${randomUUID()}`,
            sourcePath,
            outputPath,
            bytes: statSync(outputPath).size,
          }
        },
      },
      {
        name: 'office_undo',
        effect: 'write',
        description:
          'Trigger native undo in the current active editor (1 to 10 steps, default 1). Refused on read-only or detached source runs.',
        inputSchema: {
          type: 'object',
          additionalProperties: false,
          properties: {
            steps: { type: 'integer', minimum: 1, maximum: 10 },
          },
        },
        async execute(input, context) {
          objectInput(input, ['steps'])
          assertWritable(context, 'undo edits')
          if (!options.undoRedo) {
            throw new RuntimeError('CAPABILITY_UNSUPPORTED', 'Host does not support undo.')
          }
          const steps = input.steps ?? 1
          if (!Number.isSafeInteger(steps) || (steps as number) < 1 || (steps as number) > 10) {
            throw new RuntimeError('INVALID_ARGUMENT', 'steps must be an integer between 1 and 10.')
          }
          const wc = options.webContentsFor(context.scope)
          if (options.guardForRun && !options.guardForRun(context.runId)) throw new RuntimeError('CAPABILITY_DENIED','没有活动的编辑器授权。')
          options.authorizeHistory?.(context,wc)
          await options.undoRedo(wc, 'undo', steps as number)
          await options.refreshAfterHistory?.(context,wc)
          return {
            operationId: `undo:${randomUUID()}`,
            action: 'undo',
            steps,
          }
        },
      },
      {
        name: 'office_redo',
        effect: 'write',
        description:
          'Trigger native redo in the current active editor (1 to 10 steps, default 1). Refused on read-only or detached source runs.',
        inputSchema: {
          type: 'object',
          additionalProperties: false,
          properties: {
            steps: { type: 'integer', minimum: 1, maximum: 10 },
          },
        },
        async execute(input, context) {
          objectInput(input, ['steps'])
          assertWritable(context, 'redo edits')
          if (!options.undoRedo) {
            throw new RuntimeError('CAPABILITY_UNSUPPORTED', 'Host does not support redo.')
          }
          const steps = input.steps ?? 1
          if (!Number.isSafeInteger(steps) || (steps as number) < 1 || (steps as number) > 10) {
            throw new RuntimeError('INVALID_ARGUMENT', 'steps must be an integer between 1 and 10.')
          }
          const wc = options.webContentsFor(context.scope)
          if (options.guardForRun && !options.guardForRun(context.runId)) throw new RuntimeError('CAPABILITY_DENIED','没有活动的编辑器授权。')
          options.authorizeHistory?.(context,wc)
          await options.undoRedo(wc, 'redo', steps as number)
          await options.refreshAfterHistory?.(context,wc)
          return {
            operationId: `redo:${randomUUID()}`,
            action: 'redo',
            steps,
          }
        },
      },
      {
        name: 'office_set_document_title',
        effect: 'write',
        description:
          'Update the current document display title (for untitled tabs and detached windows) and synchronize underlying format metadata title when supported (e.g. PDF metadata).',
        inputSchema: {
          type: 'object',
          additionalProperties: false,
          required: ['title'],
          properties: {
            title: {
              type: 'string',
              minLength: 1,
              maxLength: 200,
              description: 'New document title (1 to 200 characters, no control characters).',
            },
          },
        },
        async execute(input, context) {
          objectInput(input, ['title'])
          assertWritable(context, 'update document title')
          if (typeof input.title !== 'string') {
            throw new RuntimeError('INVALID_ARGUMENT', 'title must be a string.')
          }
          const trimmed = input.title.trim()
          // eslint-disable-next-line no-control-regex -- Reject ASCII control characters from document titles.
          if (!trimmed || trimmed.length > 200 || /[\u0000-\u001f\u007f]/.test(trimmed)) {
            throw new RuntimeError(
              'INVALID_ARGUMENT',
              'title must be 1 to 200 characters without control characters.',
            )
          }
          const wc = options.webContentsFor(context.scope)
          const desc = options.describe(wc)
          let displayUpdated = false
          if (options.setDisplayTitle) {
            options.setDisplayTitle(wc, trimmed)
            displayUpdated = true
          }
          let metadataUpdated = false
          const kind = desc?.kind ?? target.documentKind
          if (kind === 'pdf' && options.executeWorkspaceTool) {
            await options.executeWorkspaceTool(context, 'pdf_apply_ops', {
              ops: [{ op: 'setMetadata', metadata: { title: trimmed } }],
            })
            metadataUpdated = true
          }
          return {
            operationId: `set-title:${randomUUID()}`,
            title: trimmed,
            displayUpdated,
            metadataUpdated,
          }
        },
      },
    ]
  }

  return { tools }
}
