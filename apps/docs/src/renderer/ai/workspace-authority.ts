import type { Node as PmNode } from '@tiptap/pm/model'
import type { Transaction } from '@tiptap/pm/state'
import { BLANK_BULLET_NUM_ID, BLANK_ORDERED_NUM_ID, resolveCtxOf } from '@neuprose/docx-engine'
import { prepareAgentSelectionQuote } from '@neuprose/agent-runtime/ui-contracts'
import { AI_REVIEW_KEY, type AiReviewCommand } from '@neuprose/ui/ai-review'
import { createLiveAuthorityHandler } from '../../../../../packages/electron-utils/src/agent-workspace-live'
import {
  AgentWorkspaceAuthorityError,
  type AgentWorkspaceRequest,
} from '../../../../../packages/electron-utils/src/agent-workspace-wire'
import { buildDocBytes, type FileActionContext } from '../file-actions'
import {
  isBlankDocument,
  getSelectionScope,
  serializeRangeToHtml,
  findNumId,
  type SelectionScope,
  type AiTrack,
} from './protocol'
import {
  AGENT_TOOLS,
  commitInsertPicture,
  executeSyncTool,
  markDocSeen,
  prepareDocsWriteTool,
  prepareInsertPicture,
  type AiCommentsAccess,
  type AiHeaderFooterAccess,
  type AiDocExtras,
  type PreparedPictureInsert,
  type ToolExecution,
} from './tools'
import {
  base64ToUint8Array,
  createDocsVisualHandler,
  type DocsVisualPdfRenderer,
  renderWordSnapshot,
} from './visual'
import { opSignatures } from './ops'
import type { AiPageSetupAccess } from './page-setup'
import { sectionIndexAtBlock } from './pending-sections'
import type { AiNotesAccess } from './note-ops'
import { docsSourceHeaderFooter, readDocsSourceAssets } from './source-assets'
import { docsSourceBody, sanitizeSourceValue } from './source-projection'
import { createDocsNativeCheckpoint, DOCS_AUTHOR_KEYS } from './native-checkpoint'
import { createDocsNativeSave } from './native-save'
import { withDocsSelectionFence } from './selection-fence'
import { projectedSelectionText } from './selection-quote'
import { DOCS_FORMAT_SAVE_REBASE, chatFormatNeedsWordPreview, createFormatNativeTools, formatInspectDefinition, formatApplyDefinition, trackFormatUndo, effectiveFormatParagraph, endFormatTask, clearFormatTask, type FormatSectionAccess } from './format-task'
import { lineNumberingXmlOf } from '@neuprose/docx-engine'

export interface DocsAuthorityDependencies {
  getContext(): FileActionContext
  generation(): number
  ready(): boolean
  canWrite(tool: string): boolean
  saveIntentRevision?(): number
  comments(): AiCommentsAccess
  headerFooter(): AiHeaderFooterAccess
  pageSetup(): AiPageSetupAccess
  formatSections?: FormatSectionAccess
  extras(): AiDocExtras
  notes(): AiNotesAccess
  track(): AiTrack | undefined
  commitSync<T>(action: () => T): T
  readAssets?(
    binding: AgentWorkspaceRequest['binding'],
    revision: string,
  ): Promise<{ assets: readonly unknown[]; assetCoverage: unknown }>
  // 视觉审阅打印与渲染依赖（默认走主进程沙盒无头打印与 pdfjs 离屏渲染，单测可注入 mock）
  visual?: {
    renderPdfBytes?: (
      html: string,
      paper?: { widthTwips: number; heightTwips: number },
    ) => Promise<Uint8Array>
    pdfRenderer?: DocsVisualPdfRenderer
  }
}
const READ_TOOLS = new Set([
  'get_document_context',
  'read_blocks',
  'docs_word_count',
  'docs_read_header_footer',
  'docs_get_pagination',
  'read_revisions',
  'read_comments',
  'read_notes',
  'list_styles',
])
const SELECTION_BODY_TOOLS = new Set([
  'insert_content',
  'replace_blocks',
  'replace_selection',
  'apply_ops',
  'docs_batch_replace',
  'docs_set_font',
  'docs_set_paragraph',
  'docs_set_heading',
  'docs_set_list',
  'docs_insert_table',
  'docs_delete_blocks',
])
const ASYNC_OR_UI_TOOLS = new Set([
  'write_document',
  'web_search',
  'image_search',
  'insert_image',
  'generate_image',
  'analyze_media',
  'create_document',
  'generate_mindmap',
])
function fail(code: string, message: string): never {
  throw new AgentWorkspaceAuthorityError(code, message, 'none')
}

// 将工具失败文本映射为带错误码与 revision 的权威无副作用异常
function throwToolFailure(output: string, rev: string): never {
  const lower = output.toLowerCase()
  let code = 'INVALID_ARGUMENT'
  if (lower.includes('edited by the user')) {
    code = 'REVISION_CONFLICT'
  } else if (
    lower.includes('read-only') ||
    lower.includes('enforces tracked changes') ||
    lower.includes('does not authorize') ||
    lower.includes('private placeholder') ||
    lower.includes('protected block')
  ) {
    code = 'CAPABILITY_DENIED'
  } else if (lower.includes('not available here') || lower.includes('picture watermark')) {
    code = 'CAPABILITY_UNSUPPORTED'
  } else if (lower.includes('document was closed')) {
    code = 'HOST_UNAVAILABLE'
  }
  const msg = output.includes(rev) ? output : `${output} (revision: ${rev})`
  throw new AgentWorkspaceAuthorityError(code, msg, 'none')
}

function isTextRewrite(tool: string, tr: Transaction): boolean {
  if (tool === 'apply_ops' || tool === 'docs_batch_replace') {
    const batch = tr.getMeta('docsOps') as { source: string; ops: string[] } | undefined
    if (batch?.source !== 'ai' || !batch.ops.includes('findReplace')) return false
  } else if (tool !== 'replace_selection' && tool !== 'replace_blocks') {
    return false
  }
  // A replacement can change only marks or aiChanged, even in a mixed batch.
  const text = (doc: PmNode) => doc.textBetween(0, doc.content.size, '\n', '\uFFFC')
  return text(tr.before) !== text(tr.doc)
}

// Saving can clear review flags and assign fresh DOCX indices to split paragraphs.
// Neither changes a PM position. Never exempt text, marks, or authored formatting.
export function isMetadataOnlySave(tr: Transaction, context: FileActionContext): boolean {
  if (tr.getMeta(DOCS_FORMAT_SAVE_REBASE) !== true || tr.before.childCount !== tr.doc.childCount ||
      !tr.before.sameMarkup(tr.doc)) return false
  for (let i = 0; i < tr.doc.childCount; i++) {
    const before = tr.before.child(i), after = tr.doc.child(i)
    if (before.eq(after)) continue
    if (!before.isTextblock || !before.content.eq(after.content)) return false
    const attrs = { ...after.attrs }
    if (before.attrs.aiChanged === true && attrs.aiChanged === false) attrs.aiChanged = true
    if (hasSingleSection(context) && before.type.name === 'docParagraph' && attrs.docxIndex === i)
      attrs.docxIndex = before.attrs.docxIndex
    if (!before.hasMarkup(after.type, attrs, after.marks)) return false
  }
  return true
}

function hasSingleSection(context: FileActionContext): boolean {
  return context.sections.length === 1 && !context.sections[0]!.pendingBreak
}

export function createDocsAgentAuthority(deps: DocsAuthorityDependencies) {
  const initialGeneration = deps.generation()
  const editor = deps.getContext().editor
  if (!editor || !deps.getContext().doc || !deps.ready())
    fail('HOST_UNAVAILABLE', 'The complete Word document is not ready')
  let sequence = 0,
    disposed = false,
    lastDoc: PmNode | undefined,
    lastSide = ''
  // Only the redacted body depends solely on the immutable ProseMirror document.
  let snapshotBody: { doc: PmNode; html: string } | undefined
  const identity = globalThis.crypto?.randomUUID?.() ?? `${Date.now()}-${Math.random()}`
  const scopes = new Map<
    string,
    { doc: PmNode; scope: SelectionScope; revision: string; generation: number; invalid?: boolean }
  >()
  const focusTokens = new Map<
    string,
    { doc: PmNode; scope: SelectionScope; revision: string; generation: number; expires: number; selectionOnly?: boolean }
  >()
  const referenceTokens = new Map<
    string,
    { doc: PmNode; scope: SelectionScope; revision: string; generation: number; expires: number; selectionOnly?: boolean }
  >()
  const runFocusTokens = new Map<string, string>()
  const runLimits = new Map<string, boolean>()
  const numberLocks = new Set<string>()
  const current = () => {
    const context = deps.getContext()
    if (
      disposed ||
      !deps.ready() ||
      context.editor !== editor ||
      editor.isDestroyed ||
      !context.doc ||
      deps.generation() !== initialGeneration
    )
      fail('DOCUMENT_CLOSED', 'The original Word document authority is no longer available')
    return context
  }
  const revision = () => {
    const context = current()
    const side = JSON.stringify({
      // The sole section ends at EOF. Its serialized index catches up on
      // autosave, after the body edit has already advanced the revision.
      values: DOCS_AUTHOR_KEYS.map((key) =>
        key === 'sections' && hasSingleSection(context)
          ? [{ ...context.sections[0], lastBlockIndex: undefined }]
          : context[key],
      ),
      locked: !deps.canWrite('apply_ops'),
    })
    if (editor.state.doc !== lastDoc || side !== lastSide) {
      sequence++
      lastDoc = editor.state.doc
      lastSide = side
    }
    return `docs:${identity}:${initialGeneration}:${sequence}`
  }
  const onTransaction = ({ transaction }: { transaction: Transaction }) => {
    trackFormatUndo(editor, transaction)
    if (!transaction.docChanged) return
    snapshotBody = undefined
    if (lastDoc === transaction.before && isMetadataOnlySave(transaction, deps.getContext())) {
      // Only save metadata changed. Positions are identical, including at
      // paragraph boundaries which a ReplaceAroundStep would otherwise remap.
      lastDoc = transaction.doc
      for (const tokens of [focusTokens, referenceTokens, scopes]) {
        for (const focus of tokens.values()) {
          if (focus.doc === transaction.before) focus.doc = transaction.doc
        }
      }
      return
    }
    sequence++
    for (const [scopeRunId, frozen] of scopes) {
      if (frozen.doc !== transaction.before) continue
      const own = transaction.getMeta('docsAgentRunId') === scopeRunId
      const mappedFrom = transaction.mapping.mapResult(frozen.scope.from ?? 0, own ? -1 : 1)
      const mappedTo = transaction.mapping.mapResult(
        frozen.scope.to ?? frozen.scope.from ?? 0,
        own ? 1 : -1,
      )
      if (
        !own &&
        frozen.scope.isRange &&
        ((mappedFrom.deleted && mappedTo.deleted) ||
          mappedFrom.deletedAcross ||
          mappedTo.deletedAcross ||
          mappedTo.pos <= mappedFrom.pos)
      )
        frozen.invalid = true
      const from = mappedFrom.pos
      const to = Math.max(from, mappedTo.pos)
      let first = -1,
        last = -1,
        index = 0
      transaction.doc.forEach((node, offset) => {
        if (offset + node.nodeSize > from && offset < Math.max(to, from + 1)) {
          if (first < 0) first = index
          last = index
        }
        index++
      })
      frozen.doc = transaction.doc
      frozen.scope = {
        ...frozen.scope,
        from,
        to,
        startIndex: Math.max(0, first),
        endIndex: Math.max(0, last),
      }
    }
  }
  editor.on('transaction', onTransaction)
  const captureFocus = (selectionOnly = false) => {
    current()
    const token = globalThis.crypto?.randomUUID?.() ?? `${identity}:${Date.now()}:${Math.random()}`
    for (const [id, focus] of focusTokens) if (focus.expires < Date.now()) focusTokens.delete(id)
    for (const [id, focus] of referenceTokens) if (focus.expires < Date.now()) referenceTokens.delete(id)
    if (focusTokens.size >= 256) fail('PAYLOAD_LIMIT', 'Too many pending Word focus tokens')
    if (referenceTokens.size >= 256) referenceTokens.delete(referenceTokens.keys().next().value!)
    const focus = {
      doc: editor.state.doc,
      scope: getSelectionScope(editor),
      selectionOnly,
      revision: revision(),
      generation: initialGeneration,
      expires: Date.now() + 15 * 60_000,
    }
    focusTokens.set(token, focus)
    referenceTokens.set(token, { ...focus, scope: { ...focus.scope } })
    return token
  }
  const bindFocus = (request: AgentWorkspaceRequest) => {
    const input = request.params.input as { focusToken?: unknown } | undefined
    if (input?.focusToken !== undefined) {
      if (typeof input.focusToken !== 'string' || !request.guard?.runId)
        fail('CAPABILITY_DENIED', 'A host-bound run and focus token are required')
      const focus = focusTokens.get(input.focusToken)
      if (!focus || focus.expires < Date.now() || focus.generation !== deps.generation())
        fail('HANDLE_STALE', 'The Word focus token expired or belongs to a replaced file')
      if (focus.doc !== editor.state.doc || focus.revision !== revision())
        fail(
          'REVISION_CONFLICT',
          'The Word document changed after the instruction captured its selection',
        )
      scopes.set(request.guard.runId, { ...focus })
      runFocusTokens.set(request.guard.runId, input.focusToken)
    } else if (request.guard?.runId && !scopes.has(request.guard.runId)) {

      scopes.set(request.guard.runId, {
        doc: editor.state.doc,
        scope: {
          startIndex: 0,
          endIndex: editor.state.doc.childCount - 1,
          isRange: false,
          from: 0,
          to: editor.state.doc.content.size,
        },
        revision: revision(),
        generation: initialGeneration,
      })
    }
    if (request.guard?.runId && !runLimits.has(request.guard.runId)) {
      const limit = (request.params.input as { limitToFocus?: unknown } | undefined)?.limitToFocus
      if (limit !== undefined && typeof limit !== 'boolean')
        fail('INVALID_ARGUMENT', 'limitToFocus requires a trusted boolean')
      if (limit === true && !scopes.get(request.guard.runId)?.scope.isRange)
        fail('FOCUS_REQUIRED', 'Limiting this Word run requires an exact selected range at Send')
      if ((request.params.input as { preserveNumbers?: boolean } | undefined)?.preserveNumbers === true)
        numberLocks.add(request.guard.runId)
      const token = runFocusTokens.get(request.guard.runId)
      runLimits.set(request.guard.runId, limit === true || (!!token && focusTokens.get(token)?.selectionOnly === true))
    }
  }
  const frozenScope = (request?: AgentWorkspaceRequest): SelectionScope => {
    const runId = request?.guard?.runId
    const frozen = runId ? scopes.get(runId) : undefined
    if (frozen?.invalid)
      fail('HANDLE_STALE', 'The original Word selection was replaced by another edit')
    if (frozen && (frozen.doc !== editor.state.doc || frozen.generation !== deps.generation()))
      fail(
        'REVISION_CONFLICT',
        'The Word proposal selection must be read again after document edits',
      )
    if (frozen?.scope.isRange && (frozen.scope.from ?? 0) >= (frozen.scope.to ?? 0))
      fail('HANDLE_STALE', 'The captured Word selection was removed by a document edit')
    return (
      frozen?.scope ?? {
        startIndex: 0,
        endIndex: editor.state.doc.childCount - 1,
        isRange: false,
        from: 0,
        to: editor.state.doc.content.size,
      }
    )
  }
  const execute = (
    name: string,
    input: unknown,
    request: AgentWorkspaceRequest,
    dryRun = false,
  ): ToolExecution => {
    current()
    if (!input || typeof input !== 'object' || Array.isArray(input))
      fail('INVALID_ARGUMENT', 'Expected Word tool arguments')
    const context = deps.getContext()
    const numIds = {
      bullet: context.doc!.isBlank
        ? BLANK_BULLET_NUM_ID
        : findNumId(context.doc!.parsed.blocks, 'bullet'),
      ordered: context.doc!.isBlank
        ? BLANK_ORDERED_NUM_ID
        : findNumId(context.doc!.parsed.blocks, 'ordered'),
    }
    const scope = frozenScope(request)
    const currentRev = revision()
    const extrasWithRev: AiDocExtras = {
      ...deps.extras(),
      revision: () => currentRev,
    }
    const call = {
      id: request.guard?.operationId ?? request.requestId,
      name,
      input: input as Record<string, unknown>,
    }
    const result = dryRun
      ? prepareDocsWriteTool(
          editor,
          call,
          numIds,
          deps.track(),
          scope,
          deps.comments(),
          deps.headerFooter(),
          deps.pageSetup(),
          extrasWithRev,
          deps.notes(),
          currentRev,
        )
      : executeSyncTool(
          editor,
          call,
          numIds,
          deps.track(),
          scope,
          deps.comments(),
          deps.headerFooter(),
          deps.pageSetup(),
          extrasWithRev,
          deps.notes(),
        )
    if (!dryRun && (name === 'get_document_context' || name === 'read_blocks' || result.mutated)) {
      markDocSeen(editor)
      if (request.guard?.runId && !result.isError) {
        const mapped = scopes.get(request.guard.runId)
        scopes.set(request.guard.runId, {
          doc: editor.state.doc,
          scope:
            mapped?.doc === editor.state.doc ? mapped.scope : scope,
          revision: revision(),
          generation: initialGeneration,
        })
      }
    }
    if (!dryRun && !result.isError && (name === 'get_document_context' || result.data)) {
      return {
        ...result,
        ...(name === 'get_document_context' ? { revision: currentRev } : {}),
        ...(result.data ?? {}),
      } as ToolExecution
    }
    return result
  }
  const allowed = AGENT_TOOLS.filter((definition) => !ASYNC_OR_UI_TOOLS.has(definition.name))
  const resolveFormatContext = () => {
    const parsed = current().doc!.parsed
    return resolveCtxOf({ ...parsed, styles: editor.storage.listNumbering?.styles ?? parsed.styles })
  }
  const format = createFormatNativeTools({
    editor, revision, resolveContext: resolveFormatContext,
    canWrite: () => deps.canWrite('apply_ops'),
    tracked: () => Boolean(deps.track()),
    sectionCount: () => deps.pageSetup().list().length,
    sectionAt: index => sectionIndexAtBlock(editor.state.doc, current().sections, index),
    lineNumbers: () => current().sections.map(s =>
      s.lineNumberingOverride === undefined ? lineNumberingXmlOf(s.sectPrXml) : s.lineNumberingOverride),
    sections: deps.formatSections,
    commitSync: deps.commitSync,
  })
  const nativeSave = createDocsNativeSave({
    getContext: deps.getContext,
    assertCurrent: current,
    revision,
    canSave: () => deps.canWrite('apply_ops'),
    saveIntentRevision: deps.saveIntentRevision,
    commitSync: deps.commitSync,
  })
  const handler = createLiveAuthorityHandler({
    kind: 'docs',
    currentRevision: revision,
    save: nativeSave.adapter,
    checkpoint: createDocsNativeCheckpoint({
      getContext: deps.getContext,
      assertCurrent: current,
      canRestore: () => deps.canWrite('apply_ops'),
      commitSync: deps.commitSync,
    }),
    snapshot: (binding, request) => {
      current()
      if (request) bindFocus(request)
      markDocSeen(editor)
      const doc = editor.state.doc
      if (snapshotBody?.doc !== doc) {
        snapshotBody = { doc, html: serializeRangeToHtml(editor, 0, doc.childCount - 1) }
      }
      return {
        title: deps.getContext().doc!.fileName,
        path: deps.getContext().doc!.filePath,
        generation: initialGeneration,
        context: snapshotBody.html,
        isBlank: isBlankDocument(editor),
        blockCount: doc.childCount,
        selection: frozenScope(request),
        nativeCapabilities: [
          'text',
          'formatting',
          'table',
          'chart',
          'comments',
          'notes',
          'header-footer',
          'page-setup',
          'styles',
        ],
        unsupportedTools: [...ASYNC_OR_UI_TOOLS],
      }
    },
    source: async (binding) => {
      const before = revision(),
        context = current()
      const side = {
        headerFooter: docsSourceHeaderFooter(context).map(({ id, value }) => ({
          id,
          content: sanitizeSourceValue(value),
        })),
        footnotes: deps
          .notes()
          .list('footnote')
          .map(({ id, text }) => ({ id, text })),
        endnotes: deps
          .notes()
          .list('endnote')
          .map(({ id, text }) => ({ id, text })),
        comments: deps
          .comments()
          .list()
          .map(({ id, text, author }) => ({ id, text, author })),
        sources: context.sources,
      }
      const assets = deps.readAssets
        ? await deps.readAssets(binding, before)
        : await readDocsSourceAssets(editor, context, binding, before)
      return {
        text: JSON.stringify({ body: docsSourceBody(editor), ...side }),
        complete: true,
        ...assets,
      }
    },
    readTools: [
      {
        definition: formatInspectDefinition,
        read: (input, request) => format.inspect(input, request.guard?.runId),
      },
      ...allowed
        .filter((tool) => READ_TOOLS.has(tool.name))
        .map((tool) => ({
          definition: {
            ...tool,
            effect: 'read' as const,
            capturesLiveState: true,
          },
          read: (input: unknown, request: AgentWorkspaceRequest) =>
            execute(tool.name, input, request),
        })),
      {
        definition: {
          name: 'docs_operation_guide',
          description: 'Read the actual native Word operation signatures used by apply_ops.',
          inputSchema: { type: 'object', additionalProperties: false, properties: {} },
          effect: 'read' as const,
          capturesLiveState: true,
        },
        read: () => ({ operations: opSignatures() }),
      },
    ],
    writeTools: [{
      definition: formatApplyDefinition,
      prepare: (input, request) => format.prepare(input, request.guard?.runId),
      commit: (input, request) => format.apply(input, request.guard?.runId),
    }, ...allowed
      .filter((tool) => !READ_TOOLS.has(tool.name))
      .map((tool) => ({
        definition: { ...tool, effect: 'write' as const },
        validate(input: unknown) {
          if (!deps.canWrite(tool.name))
            fail('CAPABILITY_DENIED', 'The Word document is not editable for this operation')
          if (
            tool.name === 'set_watermark' &&
            typeof (input as { image?: unknown }).image === 'string'
          )
            fail(
              'CAPABILITY_UNSUPPORTED',
              'Picture watermark preparation is unavailable; use a supported native text watermark',
            )
        },
        prepare: async (input: unknown, request: AgentWorkspaceRequest) => {
          const rev = revision()
          const scope =
            request.guard && runLimits.get(request.guard.runId) ? frozenScope(request) : null
          const preserveNumbers = !!request.guard && numberLocks.has(request.guard.runId)
          if (scope?.isRange || preserveNumbers) {
            if (!SELECTION_BODY_TOOLS.has(tool.name))
              fail(
                'CAPABILITY_DENIED',
                'The selected Word scope does not authorize global document side-store changes',
              )
            const pre = execute(tool.name, input, request, true)
            if (pre.isError) throwToolFailure(pre.output, rev)
            const fenced = withDocsSelectionFence(editor, scope, false, () =>
              execute(tool.name, input, request, false), preserveNumbers,
            )
            if (fenced.isError) throwToolFailure(fenced.output, rev)
            return input
          }
          if (tool.name === 'insert_picture') {
            const prep = await prepareInsertPicture(editor, input as Record<string, unknown>)
            if (!prep.ok) throwToolFailure(prep.result.output, rev)
            return prep
          }
          const pre = execute(tool.name, input, request, true)
          if (pre.isError) throwToolFailure(pre.output, rev)
          return input
        },
        commit: (input: unknown, request: AgentWorkspaceRequest) => {
          const before = revision()
          const result = deps.commitSync(() => {
            current()
            if (!deps.canWrite(tool.name))
              fail('CAPABILITY_DENIED', 'The Word document permission changed')
            const dispatch = editor.view.dispatch
            const runId = request.guard?.runId
            const operationId = request.guard?.operationId || request.requestId
            let captured = false
            editor.view.dispatch = (transaction) => {
              transaction.setMeta('docsAgentRunId', runId)
              // These tools commit one body transaction. Don't capture follow-up dispatches.
              if (!captured && transaction.docChanged) {
                captured = true
                transaction.setMeta('docsAgentOperationId', operationId)
                const insert = tool.name === 'insert_content'
                if (
                  !deps.track() &&
                  !editor.storage.trackChanges?.enabled &&
                  (insert ? !transaction.before.eq(transaction.doc) : isTextRewrite(tool.name, transaction))
                ) {
                  transaction.setMeta(AI_REVIEW_KEY, {
                    type: 'arm',
                    callId: operationId,
                    replace: !insert,
                    meta: { runId, operationId },
                  } satisfies AiReviewCommand)
                }
              }
              dispatch.call(editor.view, transaction)
            }
            try {
              if (tool.name === 'insert_picture') {
                const prep = input as { ok: true; prepared: PreparedPictureInsert }
                return commitInsertPicture(editor, prep.prepared)
              }
              return withDocsSelectionFence(
                editor,
                request.guard && runLimits.get(request.guard.runId) ? frozenScope(request) : null,
                true,
                () => execute(tool.name, input, request, false),
                !!request.guard && numberLocks.has(request.guard.runId),
              )
            } finally {
              editor.view.dispatch = dispatch
            }
          })
          const after = revision()
          if (result.isError && after === before) {
            throwToolFailure(result.output, after)
          }
          return after === before ? result : { ...result, mutated: true }
        },
      }))],
    visual: createDocsVisualHandler({
      getEditor: () => deps.getContext().editor,
      current,
      revision,
      title: () => deps.getContext().doc?.fileName ?? 'Document',
      useNativePdf: () => chatFormatNeedsWordPreview(editor) && /^win/i.test(navigator.platform),
      paginationHeadings: format.paginationHeadings,
      renderNativePdf: async () => {
        current()
        const bytes = await buildDocBytes(deps.getContext())
        if (!bytes) fail('HOST_UNAVAILABLE', '无法生成用于 Microsoft Word 复核的 DOCX 快照')
        return renderWordSnapshot(bytes)
      },
      firstSection: () => deps.pageSetup().list()[0],
      paragraphBreaks: () => {
        const ctx = resolveFormatContext()
        const rules = new Map<Element, string[]>()
        editor.state.doc.forEach((node, pos) => {
          if (!['docParagraph', 'docHeading'].includes(node.type.name) &&
              !(node.type.name === 'docProtected' && node.attrs.formatInlinePicture)) return
          const element = editor.view.nodeDOM(pos)
          if (!(element instanceof Element)) return
          const format = effectiveFormatParagraph(node, ctx)
          const declarations = []
          if (format.keepNext) declarations.push('break-after:avoid-page')
          if (format.keepLines) declarations.push('break-inside:avoid-page')
          if (format.pageBreakBefore) declarations.push('break-before:page')
          if (declarations.length) rules.set(element, declarations)
        })
        return rules
      },
      renderPdfBytes:
        deps.visual?.renderPdfBytes ??
        (async (html, paper) => {
          const res = await window.desktop?.renderHtmlPdfBuffer?.(html, paper)
          if (!res?.ok || !res.base64) {
            throw new AgentWorkspaceAuthorityError(
              'HOST_UNAVAILABLE',
              res?.error ?? 'Headless Word visual PDF rendering is unavailable',
              'none',
            )
          }
          return base64ToUint8Array(res.base64)
        }),
      pdfRenderer: deps.visual?.pdfRenderer,
    }),
  })
  const handleRequest = async (request: AgentWorkspaceRequest) => {
    const input = request.params.input
    if (request.method === 'snapshot' && input && typeof input === 'object' && !Array.isArray(input) && (input as { referenceOnly?: unknown }).referenceOnly === true) {
      if (request.guard || Object.keys(input).some((key) => key !== 'referenceOnly' && key !== 'focusToken'))
        fail('INVALID_ARGUMENT', 'A selection reference is a read-only request')
      if (request.binding.kind !== 'docs' || !request.binding.documentId || !request.binding.workspaceId || !Number.isSafeInteger(request.binding.hostEpoch) || request.binding.hostEpoch < 1)
        fail('CAPABILITY_DENIED', 'Invalid Word document binding')
      current()
      const token = (input as { focusToken?: unknown }).focusToken
      const focus = typeof token === 'string' ? referenceTokens.get(token) : undefined
      if (!focus || focus.expires < Date.now() || focus.generation !== deps.generation())
        fail('HANDLE_STALE', 'The Word selection reference has expired')
      const currentRev = revision()
      if (focus.doc !== editor.state.doc || focus.revision !== currentRev)
        fail('REVISION_CONFLICT', 'The Word document changed after selection')
      const { scope } = focus
      const quote = scope.isRange && scope.from !== undefined && scope.to !== undefined && scope.from < scope.to
        ? prepareAgentSelectionQuote({ label: '已选文本', excerpt: projectedSelectionText(editor, scope.from, scope.to, current().doc!.parsed.blocks) })
        : undefined
      return { revision: currentRev, value: quote ? { selectionQuote: quote } : {} }
    }
    const result = await handler(request)
    if (request.method === 'fence' && request.guard?.runId) {
      const runId = request.guard.runId,
        token = runFocusTokens.get(runId)
      endFormatTask(editor, runId)
      scopes.delete(runId)
      runLimits.delete(runId)
      numberLocks.delete(runId)
      runFocusTokens.delete(runId)
      if (token && ![...runFocusTokens.values()].includes(token)) focusTokens.delete(token)
    }
    return result
  }
  return {
    handler: handleRequest,
    captureFocus,
    revision,
    dispose() {
      disposed = true
      snapshotBody = undefined
      clearFormatTask(editor)
      handler.dispose()
      nativeSave.dispose()
      editor.off('transaction', onTransaction)
      scopes.clear()
      focusTokens.clear()
      referenceTokens.clear()
      runFocusTokens.clear()
      runLimits.clear()
      numberLocks.clear()
    },
  }
}
