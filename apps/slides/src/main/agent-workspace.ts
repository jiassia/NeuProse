import { readFileSync, statSync } from 'node:fs'
import { extname } from 'node:path'
import { createHash, randomUUID } from 'node:crypto'
import type { WebContents } from 'electron'
import {
  getSlideNotes, getSlideComments, listSlideLayouts, parseTheme,
  slideDurableId,
  elementDurableId,
  matchesElementRef,
  type OpenedPptx,
  type SlideElement,
} from '@neuprose/pptx-engine'
import { runTxn, listSlideAnimations } from '@neuprose/pptx-ops'
import { opGuide, opSignatureIndex } from '@neuprose/pptx-ops/op-docs'
import { bindAgentWorkspace } from '../../../../packages/electron-utils/src/agent-workspace-main'
import {
  AgentWorkspaceGate,
  AgentWorkspaceAuthorityError,
  handleNativeCheckpointRequest,
  type AgentNativeCheckpointAdapter,
  type AgentWorkspaceBinding,
  type AgentWorkspaceRequest,
  type AgentWorkspaceResult,
  type AgentWorkspaceTool,
} from '../../../../packages/electron-utils/src/agent-workspace-wire'
import {
  sessions, rebuildSlide,
  takeSnapshot,
  scheduleDeckBroadcast,
  type Session,
  type HistorySnapshot,
} from './session-state'
import { allocateUntitledSlidesSavePath, applySessionTxn, syncAttachedPaths } from './slides-main'
import type { ApplyTxnOp, ApplyTxnResult } from '../shared/ipc'
import { extractSlidesSourceAssets } from './agent-source-assets'
import { getSlidesFocusStore, type SlidesAttention, type SlidesFocusCapture } from './agent-focus'
import { assertSlidesAttentionConstraint } from './agent-attention-constraint'
import { createSlidesAgentNativeSave } from './agent-native-save'
import { handleNativeSaveRequest, type AgentNativeSaveCapture } from '../../../../packages/electron-utils/src/agent-workspace-save-wire'
import type { PreparedAgentNativeSave } from '../../../../packages/electron-utils/src/agent-native-save-main'
import { captureAnnotatedSlideViaWebContents } from './annotated-capture-host'
import { nativeSelectionQuote } from './agent-selection-quote'

export function readSlidesAgentAttention(session: Session, runId: string): SlidesAttention | undefined {
  const focus = getSlidesFocusStore(session, id => sessions.get(id))
  return focus.has(runId) ? focus.read(runId, true) : undefined
}

export function captureSlidesAgentFocus(wc: WebContents, senderFrame: unknown, payload: unknown): void {
  if (wc.isDestroyed() || senderFrame !== wc.mainFrame) throw new AgentWorkspaceAuthorityError('CAPABILITY_DENIED', 'Slides Send attention requires the exact live main frame')
  const session = sessions.get(wc.id)
  if (!session || sessionIdentityTransitions.has(session)) throw new AgentWorkspaceAuthorityError('HOST_EPOCH_STALE', 'The Slides Send view is replacing its presentation')
  getSlidesFocusStore(session, id => sessions.get(id)).capture(wc.id, payload as SlidesFocusCapture, slidesAuthorityRevision(session))
}

export function slidesAuthorityRevision(session: Session): string {
  const hash = createHash('sha256')
  hash.update(JSON.stringify({ generation: session.agentRevision ?? 0, deck: session.opened.deck }))
  for (const [path, bytes] of [...session.opened.archive.entries].sort(([a], [b]) =>
    a.localeCompare(b),
  )) {
    hash.update(`${path.length}:${path}:${bytes.byteLength}:`)
    hash.update(bytes)
  }
  return hash.digest('hex')
}

function projectForAgent(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(projectForAgent)
  if (!value || typeof value !== 'object') return value
  if (value instanceof Uint8Array) return { byteLength: value.byteLength }
  const object = value as Record<string, unknown>
  if (typeof object.redact === 'string' && object.redact) {
    return typeof object.type === 'string'
      ? { id: object.id, type: object.type, withheld: `{{${object.redact}}}` }
      : { text: `{{${object.redact}}}`, withheld: true }
  }
  const result: Record<string, unknown> = {}
  for (const [key, item] of Object.entries(object)) {
    if (key === 'hyperlink' && typeof item === 'string') {
      try { const url = new URL(item); if (['https:', 'http:'].includes(url.protocol) && !url.username && !url.password && !url.search && !url.hash) result[key] = url.href } catch { /* 不公开文件路径或非标准链接。 */ }
    }
    if (key === 'hyperlinkAction' && typeof item === 'string' && /^ppaction:\/\/(hlinksldjump|hlinkshowjump(?:\?jump=(?:nextslide|previousslide|firstslide|lastslide|endshow))?)$/i.test(item)) result[key] = item
    if (key === 'media' && item && typeof item === 'object') {
      const m = item as {kind?: unknown; external?: unknown}; result.media = {kind: m.kind, external: m.external === true}
    }
    if (
      key === 'dataUrl' || key === 'anchor' ||
      /xml$/i.test(key) ||
      ['media', 'mediaRef', 'hyperlink', 'hyperlinkRId', 'hyperlinkAction'].includes(key)
    )
      continue
    result[key] = projectForAgent(item)
  }
  return result
}

function protectedContent(opened: OpenedPptx): Map<string, string> {
  const records = new Map<string, string>()
  const visit = (elements: readonly SlideElement[], slideId: string) => {
    for (const element of elements) {
      const key = `${slideId}:${elementDurableId(element) ?? element.id}`
      if (element.redact) {
        const picture = element.type === 'picture' ? element : undefined
        const media = picture ? opened.archive.readBytes(picture.mediaRef) : undefined
        records.set(
          key,
          JSON.stringify({
            label: element.redact,
            mediaRef: picture?.mediaRef,
            media: picture?.media,
            hash: media ? createHash('sha256').update(media).digest('hex') : undefined,
          }),
        )
      }
      if (element.type === 'group') visit(element.children, slideId)
      if (element.type === 'text' || element.type === 'shape') {
        const hidden =
          element.text?.paragraphs.flatMap((paragraph) =>
            paragraph.runs
              .filter((run) => run.redact)
              .map((run) => ({ label: run.redact, text: run.text, rawXml: run.rawXml })),
          ) ?? []
        if (hidden.length) records.set(`${key}:runs`, JSON.stringify(hidden))
      }
      if (element.type === 'table') {
        const hidden = element.rows.flatMap((row, rowIndex) =>
          row.flatMap(
            (cell, columnIndex) =>
              cell.text?.paragraphs.flatMap((paragraph) =>
                paragraph.runs
                  .filter((run) => run.redact)
                  .map((run) => ({
                    row: rowIndex,
                    column: columnIndex,
                    label: run.redact,
                    text: run.text,
                    rawXml: run.rawXml,
                  })),
              ) ?? [],
          ),
        )
        if (hidden.length) records.set(`${key}:cells`, JSON.stringify(hidden))
      }
    }
  }
  for (const slide of opened.deck.slides) visit(slide.elements, slideDurableId(slide))
  return records
}

function guardProtectedContent(session: Session, ops: unknown[]): void {
  const before = protectedContent(session.opened)
  if (!before.size) return
  const archive = Object.assign(
    Object.create(Object.getPrototypeOf(session.opened.archive)),
    session.opened.archive,
    { entries: new Map(session.opened.archive.entries) },
  ) as OpenedPptx['archive']
  const isolated = { deck: structuredClone(session.opened.deck), archive }
  const result = runTxn(isolated, {
    ops: ops as Parameters<typeof runTxn>[1]['ops'],
    isolation: 'atomic',
  })
  if (!result.applied)
    throw new AgentWorkspaceAuthorityError(
      'DATA_INVALID',
      'Native transaction validation failed before application',
    )
  const after = protectedContent(isolated)
  for (const [key, fingerprint] of before)
    if (after.get(key) !== fingerprint)
      throw new AgentWorkspaceAuthorityError(
        'RANGE_DENIED',
        'This transaction would modify content withheld from the Agent',
      )
}

const slideTargetSchema = {
  oneOf: [
    { type: 'integer', minimum: 0 },
    { type: 'string', minLength: 1, maxLength: 128 },
  ],
  description: '0-based slide index or durable slideId (e.g. "s_1").',
}

const layoutTargetSchema = {
  oneOf: [
    { type: 'string', minLength: 1, maxLength: 200 },
    { type: 'integer', minimum: 0 },
  ],
  description: 'Layout name or 0-based layout index.',
}

const tools: AgentWorkspaceTool[] = [
  { name: 'slides_list_layouts', description: 'List native slide layouts by index, name and placeholder types.', effect: 'read', capturesLiveState: true, inputSchema: { type: 'object', properties: {}, additionalProperties: false } },
  {
    name: 'office_source_read',
    description:
      'Read the complete live presentation source as revision-bound UTF-16 continuation pages, including every native text, table, chart dataset and speaker note. Continue until complete.',
    effect: 'read',
    capturesLiveState: true,
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      properties: {
        cursor: { type: 'string', maxLength: 200 },
        limit: { type: 'integer', minimum: 1, maximum: 128000 },
      },
    },
  },
  {
    name: 'slides_read',
    capturesLiveState: true,
    description:
      'Read the unsaved presentation. Without start, a UI task reads its fixed Send slide; a whole-deck task starts at page 0. Explicit start/count paginate the complete native deck. Attention does not limit background reads.',
    effect: 'read',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      properties: {
        start: { type: 'integer', minimum: 0 },
        count: { type: 'integer', minimum: 1, maximum: 25 },
      },
    },
  },
  {
    name: 'slides_operation_guide',
    capturesLiveState: true,
    description:
      'Read the native transaction operation vocabulary or full guide for text, element, insert, table, slide or deck operations. Use before constructing transactions.',
    effect: 'read',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      properties: {
        group: { type: 'string', enum: ['text', 'element', 'insert', 'table', 'slide', 'deck'] },
      },
    },
  },
  {
    name: 'slides_apply_txn',
    description:
      'Apply one atomic native transaction to the current presentation. Operations use slides_operation_guide schemas. Top-level arguments accept only ops and optional dryRun (never pass top-level target or expectedRevision); each op object inside ops must carry its own target:{slide}. For small top-level object position or size adjustments, prefer slides_adjust_element_box, which uses slide percentages and preserves unspecified coordinates and rotation. Host checks the live revision and lease; content, OPC parts and undo remain native. Does not save a file.',
    effect: 'write',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['ops'],
      properties: {
        ops: { type: 'array', minItems: 1, maxItems: 50, items: { type: 'object' } },
        dryRun: { type: 'boolean' },
      },
    },
  },
  {
    name: 'slides_adjust_element_box',
    description:
      'Move or resize one top-level native element without converting EMU. Use slide and elementId from slides_read. box sets individual x/y/w/h fields as percentages of slide width/height; delta adds percentage points to the current fields (for example delta:{y:-3} moves it upward by 3% of slide height). Unspecified fields and rotation are preserved. This is an atomic native edit, not a save. Group children require slides_apply_txn.',
    effect: 'write',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['slide', 'elementId'],
      anyOf: [{ required: ['box'] }, { required: ['delta'] }],
      properties: {
        slide: slideTargetSchema,
        elementId: { type: 'string', minLength: 1, maxLength: 128 },
        box: {
          type: 'object',
          minProperties: 1,
          additionalProperties: false,
          properties: {
            x: { type: 'number', minimum: -100, maximum: 200 },
            y: { type: 'number', minimum: -100, maximum: 200 },
            w: { type: 'number', exclusiveMinimum: 0, maximum: 200 },
            h: { type: 'number', exclusiveMinimum: 0, maximum: 200 },
          },
        },
        delta: {
          type: 'object',
          minProperties: 1,
          additionalProperties: false,
          properties: {
            x: { type: 'number', minimum: -200, maximum: 200 },
            y: { type: 'number', minimum: -200, maximum: 200 },
            w: { type: 'number', minimum: -200, maximum: 200 },
            h: { type: 'number', minimum: -200, maximum: 200 },
          },
        },
        dryRun: { type: 'boolean' },
      },
    },
  },
  {
    name: 'slides_commit_receipt',
    capturesLiveState: true,
    description:
      'Query the current authority operation receipt before retrying an uncertain commit. This native receipt is memory-only; the host separately persists complete native checkpoints and reconciles them. A missing receipt means unknown, not proof that nothing applied.',
    effect: 'read',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['operationId'],
      properties: { operationId: { type: 'string', minLength: 1, maxLength: 128 } },
    },
  },
  {
    name: 'slides_add_slide',
    description:
      'Insert a new blank slide (or slide bound to a named/indexed layout) through native presentation transactions.',
    effect: 'write',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      properties: {
        afterSlide: slideTargetSchema,
        layout: layoutTargetSchema,
      },
    },
  },
  {
    name: 'slides_duplicate_slide',
    description:
      'Duplicate an existing slide right after itself through native presentation transactions. Set clearText: true to clear text placeholders as a template.',
    effect: 'write',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['slide'],
      properties: {
        slide: slideTargetSchema,
        clearText: { type: 'boolean' },
      },
    },
  },
  {
    name: 'slides_delete_slide',
    description:
      'Delete an existing slide by index or durable slideId through native presentation transactions (at least one slide must remain).',
    effect: 'write',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['slide'],
      properties: {
        slide: slideTargetSchema,
      },
    },
  },
  {
    name: 'slides_move_slide',
    description:
      'Move a slide to a new 0-based position in the presentation deck through native presentation transactions.',
    effect: 'write',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['slide', 'to'],
      properties: {
        slide: slideTargetSchema,
        to: { type: 'integer', minimum: 0 },
      },
    },
  },
  {
    name: 'slides_set_background',
    description:
      'Set or reset a slide background (solid, gradient, reset, or graphics) through native presentation transactions.',
    effect: 'write',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['slide', 'kind'],
      properties: {
        slide: slideTargetSchema,
        kind: { type: 'string', enum: ['solid', 'gradient', 'reset', 'graphics'] },
        color: { type: 'string', minLength: 1, maxLength: 32 },
        from: { type: 'string', minLength: 1, maxLength: 32 },
        to: { type: 'string', minLength: 1, maxLength: 32 },
        angleDeg: { type: 'number' },
        radial: { type: 'boolean' },
        hidden: { type: 'boolean' },
      },
    },
  },
  {
    name: 'slides_apply_layout',
    description:
      'Apply or re-snap a slide layout by name or index through native presentation transactions.',
    effect: 'write',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['slide'],
      properties: {
        slide: slideTargetSchema,
        layout: layoutTargetSchema,
      },
    },
  },
  {
    name: 'slides_add_text_box',
    description:
      'Add a text box to a slide. Lines in text become paragraphs. box is in percent of the slide (default x 10, y 10, w 80, h 20); fontSize in pt. Set color explicitly to a readable #RRGGBB against the actual surface, especially on dark backgrounds.',
    effect: 'write',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['slide', 'text'],
      properties: {
        slide: slideTargetSchema,
        text: { type: 'string', minLength: 1, maxLength: 20000 },
        box: {
          type: 'object',
          additionalProperties: false,
          description: 'Position and size in percent of the slide width/height (0-100).',
          properties: {
            x: { type: 'number', minimum: 0, maximum: 100 },
            y: { type: 'number', minimum: 0, maximum: 100 },
            w: { type: 'number', minimum: 1, maximum: 100 },
            h: { type: 'number', minimum: 1, maximum: 100 },
          },
        },
        fontSize: { type: 'number', minimum: 4, maximum: 400 },
        color: { type: 'string', pattern: '^#[0-9A-Fa-f]{6}$', description: 'Text color as #RRGGBB; choose sufficient contrast against the surface behind the text.' },
        bold: { type: 'boolean' },
        align: { type: 'string', enum: ['left', 'center', 'right', 'justify'] },
      },
    },
  },
  {
    name: 'slides_insert_picture',
    description:
      'Insert a picture from a local image file (png, jpg, gif, bmp, webp) onto a slide. box is in percent of the slide; when h is omitted the picture keeps its aspect ratio.',
    effect: 'write',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['slide', 'path'],
      properties: {
        slide: slideTargetSchema,
        path: { type: 'string', minLength: 1, maxLength: 4096 },
        box: {
          type: 'object',
          additionalProperties: false,
          description: 'Position and size in percent of the slide width/height (0-100).',
          properties: {
            x: { type: 'number', minimum: 0, maximum: 100 },
            y: { type: 'number', minimum: 0, maximum: 100 },
            w: { type: 'number', minimum: 1, maximum: 100 },
            h: { type: 'number', minimum: 1, maximum: 100 },
          },
        },
        description: { type: 'string', maxLength: 1000, description: 'Alternative text for accessibility.' },
      },
    },
  },
  {
    name: 'slides_set_notes',
    description: 'Replace the speaker notes of a slide with the given text.',
    effect: 'write',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['slide', 'text'],
      properties: { slide: slideTargetSchema, text: { type: 'string', maxLength: 50000 } },
    },
  },
  {
    name: 'slides_find_replace',
    description:
      'Find and replace plain text across the whole deck, or only on one slide index. Fails when the text is not found.',
    effect: 'write',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['find', 'replace'],
      properties: {
        find: { type: 'string', minLength: 1, maxLength: 2000 },
        replace: { type: 'string', maxLength: 2000 },
        matchCase: { type: 'boolean' },
        slideIndex: { type: 'integer', minimum: 0 },
      },
    },
  },
  {
    name: 'slides_set_transition',
    description: 'Set the transition of one slide, or of every slide when allSlides is true.',
    effect: 'write',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['kind'],
      properties: {
        slide: slideTargetSchema,
        allSlides: { type: 'boolean' },
        kind: {
          type: 'string',
          enum: ['none', 'morph', 'fade', 'push', 'wipe', 'split', 'circle', 'cover', 'pull', 'dissolve', 'zoom', 'random'],
        },
      },
    },
  },
  {
    name: 'slides_apply_theme',
    description:
      'Apply a theme to the deck: scheme colors as #RRGGBB (dk1, lt1, dk2, lt2, accent1-accent6, hlink, folHlink) and optional heading/body fonts.',
    effect: 'write',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['name', 'colors'],
      properties: {
        name: { type: 'string', minLength: 1, maxLength: 128 },
        colors: {
          type: 'object',
          additionalProperties: { type: 'string', pattern: '^#?[0-9A-Fa-f]{6}$' },
        },
        headingFont: { type: 'string', maxLength: 128 },
        bodyFont: { type: 'string', maxLength: 128 },
      },
    },
  },
]

function objectInput(input: unknown, allowed: string[]): Record<string, unknown> {
  if (!input || typeof input !== 'object' || Array.isArray(input))
    throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'expected an object')
  const value = input as Record<string, unknown>
  if (Object.keys(value).some((key) => !allowed.includes(key)))
    throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'unknown tool argument')
  return value
}

interface NativeReceipt {
  receiptId: string
  operationId: string
  runId: string
  previousRevision: string
  revision: string
  durability: 'memory-only'
  checkpoint: HistorySnapshot
  result: ApplyTxnResult
}

export function createSlidesAgentAuthority(
  currentSession: () => Session | undefined,
  apply: (session: Session, request: ApplyTxnOp) => ApplyTxnResult | null = applySessionTxn,
): (request: AgentWorkspaceRequest) => AgentWorkspaceResult {
  const session = () => {
    const live = currentSession()
    if (!live)
      throw new AgentWorkspaceAuthorityError('DOCUMENT_CLOSED', 'presentation is no longer open')
    return live
  }
  type NativeState = {
    deck: OpenedPptx['deck']; entries: Map<string, Uint8Array>; masterEdit: Session['masterEdit'];
    undoStack: HistorySnapshot[]; redoStack: HistorySnapshot[]; aiSnapshots: Session['aiSnapshots']; metaDirty: boolean; metaRev?: number
    presentationPublication?: Session['presentationPublication']
  }
  const authored = (value: unknown): unknown => {
    if (Array.isArray(value)) return value.map(authored)
    if (!value || typeof value !== 'object') return value
    return Object.fromEntries(Object.entries(value).filter(([key]) => key !== 'dirty' && key !== 'originalHash').map(([key, item]) => [key, authored(item)]))
  }
  const checkpoint: AgentNativeCheckpointAdapter = {
    adapterVersion: 'slides-native-v1',
    components: ['native-deck', 'complete-opc-entries', 'master-author-state', 'native-history'],
    capture: () => {
      const live = session()
      if (live.historyBatch || live.transformPreview) throw new AgentWorkspaceAuthorityError('REVISION_CONFLICT', 'Presentation native gesture or history transaction is still active')
      const state: NativeState = { deck: live.opened.deck, entries: live.opened.archive.entries, masterEdit: live.masterEdit, undoStack: live.undoStack, redoStack: live.redoStack, aiSnapshots: live.aiSnapshots, metaDirty: !!live.metaDirty, metaRev: live.metaRev, presentationPublication: live.presentationPublication }
      return { state: structuredClone(state), fingerprint: { deck: authored(state.deck), entries: structuredClone(state.entries), masterEdit: authored(state.masterEdit), presentationPublication: state.presentationPublication }, complete: true }
    },
    validate: value => {
      const state = value as NativeState
      if (!state || !state.deck || !Array.isArray(state.deck.slides) || !state.deck.size || !Number.isFinite(state.deck.size.cx) || !Number.isFinite(state.deck.size.cy) || !(state.entries instanceof Map) || !state.entries.has('[Content_Types].xml') || !Array.isArray(state.undoStack) || !Array.isArray(state.redoStack)) throw new AgentWorkspaceAuthorityError('CHECKPOINT_INVALID', 'Presentation checkpoint is incomplete')
      for (const [path, bytes] of state.entries) if (typeof path !== 'string' || !ArrayBuffer.isView(bytes) || Object.prototype.toString.call(bytes) !== '[object Uint8Array]') throw new AgentWorkspaceAuthorityError('CHECKPOINT_INVALID', 'Presentation checkpoint OPC entry is invalid')
      const publication = state.presentationPublication
      if (publication && (typeof publication.draftId !== 'string' || !publication.draftId || typeof publication.nativeRef !== 'string' || !publication.nativeRef || !Number.isSafeInteger(publication.draftRevision) || publication.draftRevision < 1 || !/^[a-f0-9]{64}$/i.test(publication.publicationRevision))) throw new AgentWorkspaceAuthorityError('CHECKPOINT_INVALID', 'Presentation publication provenance is invalid')
    },
    restore: value => {
      const live = session()
      if (live.historyBatch || live.transformPreview) throw new AgentWorkspaceAuthorityError('REVISION_CONFLICT', 'Presentation native gesture is still active')
      const state = structuredClone(value as NativeState)
      live.opened.deck = { ...state.deck, originalHash: live.opened.archive.originalHash }
      live.opened.archive.entries.clear()
      for (const [path, bytes] of state.entries) live.opened.archive.entries.set(path, bytes)
      live.masterEdit = state.masterEdit
      live.undoStack = state.undoStack
      live.redoStack = state.redoStack
      live.aiSnapshots = state.aiSnapshots
      live.metaDirty = true
      live.presentationPublication = state.presentationPublication
      live.metaRev = (live.metaRev ?? 0) + 1
      live.agentRevision = (live.agentRevision ?? 0) + 1
      scheduleDeckBroadcast(live, true)
    },
  }
  const gate = new AgentWorkspaceGate(() => slidesAuthorityRevision(session()), checkpoint)
  const receipts = new Map<string, NativeReceipt>()
  return (request) => {
    const live = session()
    const revision = slidesAuthorityRevision(live)
    const recovery = handleNativeCheckpointRequest(request, gate, checkpoint, () => slidesAuthorityRevision(session()))
    if (recovery) return recovery
    const focus = getSlidesFocusStore(live, id => sessions.get(id))
    if (request.method === 'fence') {
      const result = gate.fence(request)
      if (request.guard?.runId) focus.fence(request.guard.runId)
      return result
    }
    if (request.method === 'receipt') return gate.receipt(request.params.operationId ?? '')
    if (request.method === 'snapshot') {
      const input = request.params.input && typeof request.params.input === 'object' ? request.params.input as Record<string, unknown> : {}
      if (input.referenceOnly === true) {
        if (request.guard || typeof input.focusToken !== 'string' || input.limitToFocus !== undefined)
          throw new AgentWorkspaceAuthorityError('CAPABILITY_DENIED', 'Reference lookup requires a captured presentation focus')
        const captured = focus.reference(input.focusToken, revision)
        return { revision, value: { selectionQuote: nativeSelectionQuote(live.opened.deck.slides, captured.attention, captured.selectionText, captured.selectionExcerpt) } }
      }
      if (input.focusToken !== undefined && typeof input.focusToken !== 'string') throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'A trusted opaque Send token is required')
      if (input.limitToFocus !== undefined && typeof input.limitToFocus !== 'boolean') throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'The trusted write-scope flag must be boolean')
      const attention = request.guard?.runId ? focus.bind(undefined, request.guard.runId, input.focusToken as string | undefined, input.limitToFocus as boolean | undefined) : undefined
      return {
        revision,
        value: {
          title: live.path.split(/[\\/]/).at(-1) || 'Untitled presentation',
          path: live.path || null,
          kind: 'slides',
          pageCount: live.opened.deck.slides.length,
          canvas: { ...live.opened.deck.size },
          attention: attention ?? { kind: 'whole-deck', limitToFocus: false, selectionOnly: false, selectedIds: [], selectedRuntimeIds: [] },
          tools,
          checkpointSpec: { adapterVersion: checkpoint.adapterVersion, components: [...checkpoint.components], restorable: true },
        },
      }
    }
    if (request.method === 'read') {
      switch (request.params.tool) {
        case 'office_source_read': {
          const input = objectInput(request.params.input ?? {}, ['cursor', 'limit'])
          if (input.cursor !== undefined && typeof input.cursor !== 'string')
            throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'source cursor must be a string', 'none')
          const limit = input.limit ?? 32000
          if (!Number.isSafeInteger(limit) || (limit as number) < 1 || (limit as number) > 128000)
            throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'source page limit must be 1 to 128000', 'none')
          let offset = 0
          if (input.cursor) {
            const match = /^([a-f0-9]{64}):(0|[1-9][0-9]*)$/.exec(input.cursor as string)
            if (!match || match[1] !== revision)
              throw new AgentWorkspaceAuthorityError('REVISION_CONFLICT', `source changed between continuation pages; revision=${revision}; pageCount=${live.opened.deck.slides.length}`, 'none', revision)
            offset = Number(match[2])
          }

          const source = JSON.stringify({
            title: live.path.split(/[\\/]/).at(-1) || 'Untitled presentation',
            canvas: live.opened.deck.size,
            slides: live.opened.deck.slides.map((slide, index) => ({
              index,
              slideId: slideDurableId(slide),
              elements: projectForAgent(slide.elements),
              notes: getSlideNotes(live.opened.archive, slide.path),
              animations: listSlideAnimations(slide),
            })),
          })
          if (!Number.isSafeInteger(offset) || offset < 0 || offset > source.length)
            throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'source cursor is out of bounds', 'none')
          let end = Math.min(source.length, offset + (limit as number))
          if (
            end < source.length &&
            /[\uD800-\uDBFF]/.test(source[end - 1] ?? '') &&
            /[\uDC00-\uDFFF]/.test(source[end] ?? '')
          )
            end--
          if (end === offset && end < source.length) end = Math.min(source.length, end + 2)
          const complete = end === source.length
          const sourceAssets =
            offset === 0
              ? extractSlidesSourceAssets(live, {
                  documentId: request.binding.documentId,
                  revision,
                })
              : undefined
          return {
            revision,
            value: {
              text: source.slice(offset, end),
              offset,
              totalLength: source.length,
              unit: 'utf16',
              sourceKind: 'live-editor',
              complete,
              coverage: { complete, omitted: false },
              ...(sourceAssets ? sourceAssets : {}),
              ...(!complete ? { nextCursor: `${revision}:${end}` } : {}),
            },
          }
        }
        case 'slides_list_layouts': {
          objectInput(request.params.input ?? {}, [])
          return { revision, value: { revision, layouts: listSlideLayouts(live.opened.archive).map((layout, index) => ({ index, name: layout.name, type: layout.layoutType, path: layout.path })) } }
        }
        case 'slides_read': {
          const input = objectInput(request.params.input ?? {}, ['start', 'count'])
          const attention = request.guard?.runId ? readSlidesAgentAttention(live, request.guard.runId) : undefined
          if (input.start === undefined && attention?.unavailable) throw new AgentWorkspaceAuthorityError('HANDLE_STALE', 'The original Send attention is no longer available; an explicit native page selector is required')
          const implicitFocusedSlide = input.start === undefined && attention?.kind === 'slide'
          const start = input.start ?? attention?.slideIndex ?? 0
          const count = input.count ?? (implicitFocusedSlide ? 1 : 10)
          if (
            !Number.isSafeInteger(start) ||
            (start as number) < 0 || (start as number) >= live.opened.deck.slides.length ||
            !Number.isSafeInteger(count) ||
            (count as number) < 1 ||
            (count as number) > 25
          )
            throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', `invalid page range: start must be 0..${live.opened.deck.slides.length-1}; count must be 1..25; pageCount=${live.opened.deck.slides.length}`, 'none')
          const end = Math.min(
            live.opened.deck.slides.length,
            (start as number) + (count as number),
          )
          const pages = live.opened.deck.slides
            .slice(start as number, end)
            .map((slide, offset) => ({
              index: (start as number) + offset,
              slideId: slideDurableId(slide),
              path: slide.path,
              layout: slide.layoutPath ?? null,
              background: projectForAgent(slide.background ?? null),
              comments: { count: getSlideComments(live.opened.archive, slide.path).length },
              elements: projectForAgent(slide.elements),
              notes: getSlideNotes(live.opened.archive, slide.path),
              animations: listSlideAnimations(slide),
            }))
          const themePath = live.opened.archive.resolveSlideChain(live.opened.deck.slides[start as number]!.path).themePath
          const xml = themePath ? live.opened.archive.readText(themePath) : null
          const theme = xml ? parseTheme(xml) : undefined
          const value = {
            revision,
            deck: { theme: theme ? { colors: theme.colors, headingFont: theme.majorFont, bodyFont: theme.minorFont } : null },
            canvas: { ...live.opened.deck.size },
            pageCount: live.opened.deck.slides.length,
            pages,
            attention: attention ?? { kind: 'whole-deck', limitToFocus: false, selectionOnly: false, selectedIds: [], selectedRuntimeIds: [] },
            complete: end >= live.opened.deck.slides.length,
            ...(end < live.opened.deck.slides.length ? { nextStart: end } : {}),
          }
          if (JSON.stringify(value).length > 4 * 1024 * 1024)
            throw new AgentWorkspaceAuthorityError('PAYLOAD_LIMIT', 'request fewer presentation pages', 'none')
          return { revision, value }
        }
        case 'slides_operation_guide': {
          const input = objectInput(request.params.input ?? {}, ['group'])
          const guide =
            input.group === undefined
              ? opSignatureIndex()
              : typeof input.group === 'string'
                ? opGuide(input.group)
                : undefined
          if (!guide) throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'unknown operation guide', 'none')
          return { revision, value: { guide } }
        }
        case 'slides_commit_receipt': {
          const input = objectInput(request.params.input, ['operationId'])
          if (typeof input.operationId !== 'string')
            throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'operationId required', 'none')
          const receipt = receipts.get(input.operationId)
          if (receipt && receipt.runId !== request.guard?.runId)
            throw new AgentWorkspaceAuthorityError('CAPABILITY_DENIED', 'receipt belongs to another run', 'none')
          if (!receipt)
            return { revision, value: { outcome: 'unknown', durability: 'memory-only' } }
          const { checkpoint: _checkpoint, ...view } = receipt
          return { revision, value: projectForAgent({ outcome: 'committed', ...view }) }
        }
        default:
          throw new AgentWorkspaceAuthorityError('CAPABILITY_UNSUPPORTED', 'unknown presentation read tool', 'none')
      }
    }
    if (request.method !== 'apply')
      throw new AgentWorkspaceAuthorityError(
        'CAPABILITY_UNSUPPORTED',
        'unsupported presentation operation',
      )
    const prior = request.guard?.operationId ? gate.receipt(request.guard.operationId).value as {status?: string; reason?: string} : undefined
    if (prior?.status === 'committed' || (prior?.status === 'unknown' && !prior.reason))
      return gate.apply(request, () => { throw new AgentWorkspaceAuthorityError('INTERNAL_ERROR','Cached operation unexpectedly executed','none') })
    if (request.guard && request.guard.expectedRevision !== revision)
      throw new AgentWorkspaceAuthorityError('REVISION_CONFLICT', `Presentation changed; revision=${revision}; pageCount=${live.opened.deck.slides.length}`, 'none', revision)
    const executeSlideTxn = (ops: unknown[], dryRun: boolean) => {
      if (receipts.size >= 200 && !receipts.has(request.guard?.operationId ?? ''))
        throw new AgentWorkspaceAuthorityError('PAYLOAD_LIMIT', 'native checkpoint budget exhausted')
      const rehearsal = apply(live, {
        ops,
        isolation: 'atomic',
        dryRun: true,
      })
      if (!rehearsal || rehearsal.failures?.length)
        throw new AgentWorkspaceAuthorityError(
          'DATA_INVALID',
          rehearsal?.failures?.map((failure) => failure.error).join('; ') ||
            'Native transaction rejected',
        )
      guardProtectedContent(live, ops)
      const attention = request.guard?.runId
        ? readSlidesAgentAttention(live, request.guard.runId)
        : undefined
      assertSlidesAttentionConstraint(live, ops, attention)
      return gate.apply(request, () => {
        const previousRevision = slidesAuthorityRevision(live)
        const result = apply(live, {
          ops,
          isolation: 'atomic',
          ...(dryRun ? { dryRun: true } : {}),
        })
        if (!result || (!result.applied && !result.dryRun))
          throw new AgentWorkspaceAuthorityError('DATA_INVALID',
            `${result?.failures?.map((failure) => failure.error).join('; ') || 'Native transaction rejected'}`, 'may-have-occurred',
          )
        if (result.dryRun) return result
        scheduleDeckBroadcast(live, true)
        const receipt: NativeReceipt = {
          receiptId: randomUUID(),
          operationId: request.guard!.operationId,
          runId: request.guard!.runId,
          previousRevision,
          revision: slidesAuthorityRevision(live),
          durability: 'memory-only',
          checkpoint: takeSnapshot(live),
          result,
        }
        receipts.set(receipt.operationId, receipt)
        const { checkpoint: _checkpoint, ...view } = receipt
        return projectForAgent({ ...result, receipt: view })
      })
    }
    const assertSlideRef = (value: unknown, field = 'slide'): number | string => {
      if (typeof value === 'number' && Number.isSafeInteger(value) && value >= 0) return value
      if (typeof value === 'string' && value.trim().length > 0 && value.length <= 128) return value
      throw new AgentWorkspaceAuthorityError(
        'INVALID_ARGUMENT',
        `${field} must be a non-negative integer or durable slideId`,
      )
    }
    const assertLayoutRef = (value: unknown): string | number => {
      if (typeof value === 'number' && Number.isSafeInteger(value) && value >= 0) return value
      if (typeof value === 'string' && value.trim().length > 0 && value.length <= 200) return value
      throw new AgentWorkspaceAuthorityError(
        'INVALID_ARGUMENT',
        'layout must be a non-empty string or non-negative integer index',
      )
    }

    const percentBox = (value: unknown, fallback: { x: number; y: number; w: number; h: number }) => {
      const box = value === undefined ? {} : objectInput(value, ['x','y','w','h'])
      const read = (key: 'x' | 'y' | 'w' | 'h', min: number) => {
        const v = box[key]
        if (v === undefined) return fallback[key]
        if (typeof v !== 'number' || !Number.isFinite(v) || v < min || v > 100)
          throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', `box.${key} must be a percentage ${min}-100`)
        return v
      }
      const { cx, cy } = live.opened.deck.size
      return {
        x: Math.round((read('x', 0) / 100) * cx),
        y: Math.round((read('y', 0) / 100) * cy),
        cx: Math.round((read('w', 1) / 100) * cx),
        cy: Math.round((read('h', 1) / 100) * cy),
      }
    }
    switch (request.params.tool) {
      case 'slides_apply_txn': {
        const input = objectInput(request.params.input, ['ops', 'dryRun'])
        if (
          !Array.isArray(input.ops) ||
          input.ops.length < 1 ||
          input.ops.length > 50 ||
          (input.dryRun !== undefined && typeof input.dryRun !== 'boolean')
        )
          throw new AgentWorkspaceAuthorityError(
            'INVALID_ARGUMENT',
            'expected 1 to 50 native operations',
          )
        return executeSlideTxn(input.ops as unknown[], input.dryRun === true)
      }
      case 'slides_adjust_element_box': {

        const input = objectInput(request.params.input, ['slide', 'elementId', 'box', 'delta', 'dryRun'])
        const slideRef = assertSlideRef(input.slide)
        if (typeof input.elementId !== 'string' || !input.elementId.trim() || input.elementId.length > 128)
          throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'elementId must be a non-empty native element id')
        if (input.dryRun !== undefined && typeof input.dryRun !== 'boolean')
          throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'dryRun must be boolean')
        const slide = typeof slideRef === 'number'
          ? live.opened.deck.slides[slideRef]
          : live.opened.deck.slides.find((page) => slideDurableId(page) === slideRef)
        if (!slide) throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', `slide does not exist. Valid slideIds: ${live.opened.deck.slides.map(slideDurableId).join(', ')}`, 'none')
        const element = slide.elements.find((item) => matchesElementRef(item, input.elementId as string))
        if (!element)
          throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', `elementId must identify a top-level element on ${slideDurableId(slide)}. Available: ${JSON.stringify(slide.elements.map(e => ({ id: elementDurableId(e) ?? e.id, type: e.type, text: !e.redact && (e.type === 'text' || e.type === 'shape') ? e.text?.paragraphs.flatMap(p => p.runs.filter(r => !r.redact).map(r => r.text)).join(' ').slice(0,80) : undefined })))}`, 'none')
        if (input.box === undefined && input.delta === undefined)
          throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'provide box or delta with at least one coordinate')
        const keys = ['x', 'y', 'w', 'h'] as const
        const box = input.box === undefined ? {} : objectInput(input.box, [...keys])
        const delta = input.delta === undefined ? {} : objectInput(input.delta, [...keys])
        if (!Object.keys(box).length && !Object.keys(delta).length)
          throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'provide box or delta with at least one coordinate')
        if (Object.keys(box).some((key) => key in delta))
          throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'box and delta cannot both specify the same coordinate')
        const { cx: slideWidth, cy: slideHeight } = live.opened.deck.size
        const offset = element.transform.offset
        const current = { x: offset.x, y: offset.y, w: offset.cx, h: offset.cy }
        const result = { ...current }
        for (const key of keys) {
          const scale = key === 'x' || key === 'w' ? slideWidth : slideHeight
          const absolute = box[key]
          const change = delta[key]
          if (absolute !== undefined) {
            const minimum = key === 'w' || key === 'h' ? 0 : -100
            if (typeof absolute !== 'number' || !Number.isFinite(absolute) ||
                absolute < minimum || absolute > 200 || (minimum === 0 && absolute === 0))
              throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', `box.${key} must be a valid slide percentage`)
            result[key] = Math.round((absolute / 100) * scale)
          } else if (change !== undefined) {
            if (typeof change !== 'number' || !Number.isFinite(change) || change < -200 || change > 200)
              throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', `delta.${key} must be between -200 and 200 percentage points`)
            result[key] = current[key] + Math.round((change / 100) * scale)
          }
        }
        if (result.w <= 0 || result.h <= 0)
          throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'the resulting width and height must be positive')
        return executeSlideTxn([{
          op: 'setTransform',
          target: { slide: slideRef, el: input.elementId },
          box: { x: result.x, y: result.y, cx: result.w, cy: result.h },
          rotDeg: element.transform.rot / 60000,
          ...(element.type === 'table' && (box.w !== undefined || box.h !== undefined || delta.w !== undefined || delta.h !== undefined)
            ? { resizeTableGrid: true }
            : {}),
        }], input.dryRun === true)
      }
      case 'slides_add_slide': {
        const input = objectInput(request.params.input ?? {}, ['afterSlide', 'layout'])
        const afterSlide =
          input.afterSlide !== undefined ? assertSlideRef(input.afterSlide, 'afterSlide') : undefined
        if (input.layout !== undefined) {
          const layout = assertLayoutRef(input.layout)
          return executeSlideTxn(
            [
              {
                op: 'addSlideWithLayout',
                ...(afterSlide !== undefined ? { target: { slide: afterSlide } } : {}),
                layout,
              },
            ],
            false,
          )
        }
        const fallbackIndex = Math.max(0, live.opened.deck.slides.length - 1)
        return executeSlideTxn(
          [{ op: 'addBlankSlide', target: { slide: afterSlide ?? fallbackIndex } }],
          false,
        )
      }
      case 'slides_duplicate_slide': {
        const input = objectInput(request.params.input, ['slide', 'clearText'])
        const slide = assertSlideRef(input.slide)
        if (input.clearText !== undefined && typeof input.clearText !== 'boolean')
          throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'clearText must be boolean')
        return executeSlideTxn(
          [
            {
              op: 'duplicateSlide',
              target: { slide },
              ...(input.clearText !== undefined ? { clearText: input.clearText } : {}),
            },
          ],
          false,
        )
      }
      case 'slides_delete_slide': {
        const input = objectInput(request.params.input, ['slide'])
        const slide = assertSlideRef(input.slide)
        return executeSlideTxn([{ op: 'deleteSlide', target: { slide } }], false)
      }
      case 'slides_move_slide': {
        const input = objectInput(request.params.input, ['slide', 'to'])
        const slide = assertSlideRef(input.slide)
        if (typeof input.to !== 'number' || !Number.isSafeInteger(input.to) || input.to < 0)
          throw new AgentWorkspaceAuthorityError(
            'INVALID_ARGUMENT',
            'to must be a non-negative integer slide index',
          )
        return executeSlideTxn([{ op: 'moveSlide', target: { slide }, to: input.to }], false)
      }
      case 'slides_set_background': {
        const input = objectInput(request.params.input, [
          'slide',
          'kind',
          'color',
          'from',
          'to',
          'angleDeg',
          'radial',
          'hidden',
        ])
        const slide = assertSlideRef(input.slide)
        if (
          typeof input.kind !== 'string' ||
          !['solid', 'gradient', 'reset', 'graphics'].includes(input.kind)
        )
          throw new AgentWorkspaceAuthorityError(
            'INVALID_ARGUMENT',
            'kind must be one of solid, gradient, reset, graphics',
          )
        const op: Record<string, unknown> = {
          op: 'setBackground',
          target: { slide },
          kind: input.kind,
        }
        if (input.color !== undefined) op.color = input.color
        if (input.from !== undefined) op.from = input.from
        if (input.to !== undefined) op.to = input.to
        if (input.angleDeg !== undefined) op.angleDeg = input.angleDeg
        if (input.radial !== undefined) op.radial = input.radial
        if (input.hidden !== undefined) op.hidden = input.hidden
        return executeSlideTxn([op], false)
      }
      case 'slides_apply_layout': {
        const input = objectInput(request.params.input, ['slide', 'layout'])
        const slide = assertSlideRef(input.slide)
        const layout = input.layout !== undefined ? assertLayoutRef(input.layout) : undefined
        return executeSlideTxn(
          [
            {
              op: 'setSlideLayout',
              target: { slide },
              ...(layout !== undefined ? { layout } : {}),
            },
          ],
          false,
        )
      }
      case 'slides_add_text_box': {
        const input = objectInput(request.params.input, ['slide', 'text', 'box', 'fontSize', 'color', 'bold', 'align'])
        const slide = assertSlideRef(input.slide)
        if (typeof input.text !== 'string' || !input.text.trim())
          throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'text must be a non-empty string')
        if (input.fontSize !== undefined && (typeof input.fontSize !== 'number' || input.fontSize < 4 || input.fontSize > 400))
          throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'fontSize must be 4-400 pt')
        if (input.color !== undefined && (typeof input.color !== 'string' || !/^#[0-9a-f]{6}$/i.test(input.color)))
          throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'color must be #RRGGBB')
        if (input.bold !== undefined && typeof input.bold !== 'boolean')
          throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'bold must be boolean')
        if (input.align !== undefined && !['left', 'center', 'right', 'justify'].includes(String(input.align)))
          throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'align must be left, center, right or justify')

        let color = input.color as string | undefined
        const targetSlide = typeof slide === 'number'
          ? live.opened.deck.slides[slide]
          : live.opened.deck.slides.find((page) => slideDurableId(page) === slide)
        const offset = percentBox(input.box, { x: 10, y: 10, w: 80, h: 20 })
        if (!color && targetSlide) {
          const elements = [...(targetSlide.decorations ?? []), ...targetSlide.elements]
          let surface = elements.every((e) => e.type === 'text')
            ? targetSlide.background
            : undefined
          for (const e of elements) {
            const b = e.transform.offset
            if (e.type === 'text' && (!e.fill || e.fill.type === 'none')) continue
            if (
              offset.x >= b.x + b.cx ||
              offset.y >= b.y + b.cy ||
              offset.x + offset.cx <= b.x ||
              offset.y + offset.cy <= b.y
            )
              continue
            surface =
              (e.type === 'shape' || e.type === 'text') &&
              e.transform.rot === 0 &&
              offset.x >= b.x &&
              offset.y >= b.y &&
              offset.x + offset.cx <= b.x + b.cx &&
              offset.y + offset.cy <= b.y + b.cy
                ? e.fill
                : undefined
          }
          const colors =
            surface?.type === 'solid'
              ? [surface.color]
              : surface?.type === 'gradient'
                ? surface.stops.map((stop) => stop.color)
                : []
          const levels = colors
            .filter((c) => /^#[0-9a-f]{6}$/i.test(c))
            .map((c) =>
              [1, 3, 5]
                .map((i) => {
                  const v = parseInt(c.slice(i, i + 2), 16) / 255
                  return v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4
                })
                .reduce((sum, v, i) => sum + v * [0.2126, 0.7152, 0.0722][i]!, 0),
            )
          if (levels.length)
            color =
              1.05 / (Math.max(...levels) + 0.05) > (Math.min(...levels) + 0.05) / 0.05
                ? '#FFFFFF'
                : '#000000'
        }
        const paragraphs = input.text.split(/\r?\n/).map((line) => ({
          runs: [
            {
              text: line,
              ...(input.fontSize !== undefined ? { fontSize: input.fontSize } : {}),
              ...(color ? { color } : {}),
              ...(input.bold !== undefined ? { bold: input.bold } : {}),
            },
          ],
          ...(input.align !== undefined ? { align: input.align } : {}),
        }))
        return executeSlideTxn(
          [{ op: 'addElement', target: { slide }, kind: 'textbox', offset, paragraphs }],
          false,
        )
      }
      case 'slides_insert_picture': {
        const input = objectInput(request.params.input, ['slide', 'path', 'box', 'description'])
        const slide = assertSlideRef(input.slide)
        if (typeof input.path !== 'string' || !input.path.trim() || input.path.includes('\0'))
          throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'path must be a local image file path')
        const picture = readPictureFile(input.path.trim())
        const box = input.box && typeof input.box === 'object' ? (input.box as Record<string, unknown>) : {}
        const fallback = { x: 25, y: 20, w: 50, h: 50 }
        const offset = percentBox(box, fallback)
        if (box.h === undefined && picture.width && picture.height) {

          offset.cy = Math.round((offset.cx * picture.height) / picture.width)
        }
        return executeSlideTxn(
          [
            {
              op: 'addPicture',
              target: { slide },
              offset,
              bytes: picture.base64,
              ext: picture.ext,
              ...(typeof input.description === 'string' && input.description ? { descr: input.description } : {}),
            },
          ],
          false,
        )
      }
      case 'slides_set_notes': {
        const input = objectInput(request.params.input, ['slide', 'text'])
        const slide = assertSlideRef(input.slide)
        if (typeof input.text !== 'string')
          throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'text must be a string')
        return executeSlideTxn([{ op: 'setNotes', target: { slide }, text: input.text }], false)
      }
      case 'slides_find_replace': {
        const input = objectInput(request.params.input, ['find', 'replace', 'matchCase', 'slideIndex'])
        if (typeof input.find !== 'string' || !input.find || typeof input.replace !== 'string')
          throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'find must be non-empty and replace a string')
        if (input.slideIndex !== undefined && (!Number.isSafeInteger(input.slideIndex) || (input.slideIndex as number) < 0))
          throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'slideIndex must be a non-negative integer')
        return executeSlideTxn(
          [
            {
              op: 'findReplace',
              find: input.find,
              replace: input.replace,
              ...(input.matchCase !== undefined ? { matchCase: input.matchCase === true } : {}),
              ...(input.slideIndex !== undefined ? { slideIndex: input.slideIndex } : {}),
            },
          ],
          false,
        )
      }
      case 'slides_set_transition': {
        const input = objectInput(request.params.input, ['slide', 'allSlides', 'kind'])
        if (typeof input.kind !== 'string')
          throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'kind is required')
        const count = live.opened.deck.slides.length
        if (input.allSlides === true && count > 50)
          throw new AgentWorkspaceAuthorityError('PAYLOAD_LIMIT', 'allSlides supports decks of up to 50 slides')
        const targets = input.allSlides === true ? Array.from({ length: count }, (_, i) => i) : [assertSlideRef(input.slide)]
        return executeSlideTxn(
          targets.map((slide) => ({ op: 'setTransition', target: { slide }, kind: input.kind })),
          false,
        )
      }
      case 'slides_apply_theme': {
        const input = objectInput(request.params.input, ['name', 'colors', 'headingFont', 'bodyFont'])
        if (typeof input.name !== 'string' || !input.name.trim() || !input.colors || typeof input.colors !== 'object' || Array.isArray(input.colors))
          throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'name and colors are required')
        return executeSlideTxn(
          [
            {
              op: 'applyTheme',
              name: input.name,
              colors: input.colors,
              ...(typeof input.headingFont === 'string' && input.headingFont ? { majorFont: input.headingFont } : {}),
              ...(typeof input.bodyFont === 'string' && input.bodyFont ? { minorFont: input.bodyFont } : {}),
            },
          ],
          false,
        )
      }
      default:
        throw new AgentWorkspaceAuthorityError(
          'CAPABILITY_UNSUPPORTED',
          'unsupported presentation operation',
        )
    }
  }
}

export async function slidesVisual(
  live: Session,
  wc: WebContents,
  request: AgentWorkspaceRequest,
  assertBinding: () => void,
): Promise<AgentWorkspaceResult> {
  const revision = slidesAuthorityRevision(live),
    pageCount = live.opened.deck.slides.length
  const status = { documentKind: 'slides' as const, revision, pageCount }
  const retainedRun =
    request.guard && readSlidesAgentAttention(live, request.guard.runId)
      ? request.guard.runId
      : undefined
  const check = () => {
    assertBinding()
    if (retainedRun && !readSlidesAgentAttention(live, retainedRun))
      throw new AgentWorkspaceAuthorityError('WRITE_EPOCH_REVOKED', 'Run no longer active', 'none')
    if (request.guard && readSlidesAgentAttention(live, request.guard.runId)?.limitToFocus)
      throw new AgentWorkspaceAuthorityError(
        'CAPABILITY_DENIED',
        'Full-page visuals are unavailable for selection-only tasks',
        'none',
      )
    const current = slidesAuthorityRevision(live)
    if (current !== revision)
      throw new AgentWorkspaceAuthorityError(
        'REVISION_CONFLICT',
        `Presentation changed; revision=${current}; pageCount=${live.opened.deck.slides.length}`,
        'none',
        current,
      )
  }
  check()
  if (request.method === 'visual-status') return { revision, value: status }
  const input = request.params.visual ?? {},
    numbers = input.pages ?? [1],
    dpi = input.dpi ?? 144
  if (
    !Array.isArray(numbers) ||
    !numbers.length ||
    numbers.length > 4 ||
    numbers.some((n) => !Number.isSafeInteger(n) || n < 1 || n > pageCount) ||
    !Number.isFinite(dpi) ||
    dpi < 36 ||
    dpi > 300
  )
    throw new AgentWorkspaceAuthorityError(
      'INVALID_ARGUMENT',
      `Choose 1–4 pages from 1..${pageCount}, dpi 36..300`,
      'none',
    )
  const pages = []
  for (const pageNumber of numbers) {
    check()
    const raw = live.opened.deck.slides[pageNumber - 1]!
    if (hasProtectedNode(raw.elements) || hasProtectedNode(raw.decorations))
      throw new AgentWorkspaceAuthorityError(
        'CAPABILITY_DENIED',
        'Page contains withheld material',
        'none',
      )
    const slide = rebuildSlide(live, pageNumber - 1)
    if (!slide)
      throw new AgentWorkspaceAuthorityError(
        'RESOURCE_UNAVAILABLE',
        'Slide cannot be rendered',
        'none',
      )
    if (!wc || wc.isDestroyed() || sessions.get(wc.id) !== live)
      throw new AgentWorkspaceAuthorityError(
        'DOCUMENT_CLOSED',
        'Original presentation view is unavailable',
        'none',
      )
    try {
      const output = await captureAnnotatedSlideViaWebContents(wc, slide, {
        showBoxes: input.annotated === true,
        showGrid: input.annotated === true,
        pixelRatio: ((live.opened.deck.size.cx / 914400) * dpi) / Math.max(1, slide.widthPx),
      })
      check()
      pages.push({
        pageNumber,
        widthPx: output.widthPx,
        heightPx: output.heightPx,
        pngBase64: output.pngBase64,
        ...(input.annotated ? { annotations: output.annotations } : {}),
      })
    } catch (error) {
      if (error instanceof Error && error.message.startsWith('CAPABILITY_DENIED:'))
        throw new AgentWorkspaceAuthorityError(
          'CAPABILITY_DENIED',
          'Page contains withheld material',
          'none',
        )
      throw error
    }
  }
  return { revision, value: { ...status, pages } }
}
function hasProtectedNode(node: unknown): boolean {
  if (!node || typeof node !== 'object' || node instanceof Uint8Array) return false
  const obj = node as Record<string, unknown>
  return !!obj.redact || Object.values(obj).some(hasProtectedNode)
}

export function registerSlidesAgentWorkspace(
  wc: WebContents,
  binding: AgentWorkspaceBinding,
): void {
  if (binding.kind !== 'slides') throw new AgentWorkspaceAuthorityError('CAPABILITY_DENIED', 'expected a slides binding', 'none')
  const original = sessions.get(wc.id)
  if (!original) throw new AgentWorkspaceAuthorityError('DOCUMENT_CLOSED', 'presentation is not open', 'none')
  if (sessionIdentityTransitions.has(original)) throw new AgentWorkspaceAuthorityError('FENCE_PENDING', 'presentation copy identity is changing', 'none')
  let native = sessionAuthorities.get(original)
  if (!native) {
    const current = () =>
      [...sessions.values()].includes(original) ? original : undefined,
      nativeBinding = { ...binding, hostEpoch: ++sessionEpoch }
    const baseHandler = createSlidesAgentAuthority(current)
    const save = createSlidesAgentNativeSave({
      sessionCurrent: current,
      bindingCurrent: () => sessionAuthorities.get(original)?.binding,
      slidesAuthorityRevision,
      assertSlidesNativeIdentityCurrent,
      getBaseline: (session) => session.nativeDiskBaseline,
      setBaseline: (session, baseline) => { session.nativeDiskBaseline = baseline },
      firstSavePath: allocateUntitledSlidesSavePath,
      onFirstSave: syncAttachedPaths,
    })
    const assertBinding = (request: AgentWorkspaceRequest) => {
      const actual = sessionAuthorities.get(original)?.binding
      if (!current() || !actual || actual.documentId !== request.binding.documentId ||
        actual.workspaceId !== request.binding.workspaceId || actual.hostEpoch !== request.binding.hostEpoch ||
        actual.kind !== request.binding.kind)
        throw new AgentWorkspaceAuthorityError('HOST_EPOCH_STALE', 'Presentation save authority changed')
    }
    const handler: SlidesAgentHandler = (request) => {
      if (request.method.startsWith('save-')) {
        return handleNativeSaveRequest(request, save, () => slidesAuthorityRevision(original), () => assertBinding(request))
          .then(result => {
            if (!result) throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'Unknown native presentation save method')
            if (request.method === 'save-ack') scheduleDeckBroadcast(original, true)
            return result
          })
      }
      const result = baseHandler(request)
      if (request.method === 'fence') save.revoke?.(request.guard?.runId)
      return result
    }
    native = { handler, save, binding: nativeBinding }
    sessionAuthorities.set(original, native)
  }
  if (native.binding.documentId !== binding.documentId || native.binding.workspaceId !== binding.workspaceId)
    throw new AgentWorkspaceAuthorityError('CAPABILITY_DENIED', 'shared presentation Session identity changed', 'none')
  const bound = native
  bindAgentWorkspace(wc, bound.binding, request => {
    if (request.method === 'visual-capture' || request.method === 'visual-status') {
      return slidesVisual(original, wc, request, () => {
        if (wc.isDestroyed() || sessions.get(wc.id) !== original || sessionAuthorities.get(original) !== bound || request.binding.hostEpoch !== bound.binding.hostEpoch || request.binding.documentId !== bound.binding.documentId || request.binding.workspaceId !== bound.binding.workspaceId || request.binding.kind !== 'slides') throw new AgentWorkspaceAuthorityError('HOST_EPOCH_STALE','Presentation view or binding changed','none')
      })
    }
    return bound.handler(request)
  })
}

let sessionEpoch = Date.now()
type SlidesAgentHandler = (request: AgentWorkspaceRequest) => AgentWorkspaceResult | Promise<AgentWorkspaceResult>
const sessionAuthorities = new WeakMap<Session, { handler: SlidesAgentHandler; save: ReturnType<typeof createSlidesAgentNativeSave>; binding: AgentWorkspaceBinding }>()
const sessionIdentityTransitions = new WeakSet<Session>()
const sessionCreationKeys = new WeakMap<Session, string>()

export function prepareSlidesAgentSave(
  wc: WebContents,
  capture: AgentNativeSaveCapture,
  signal: AbortSignal,
): Promise<PreparedAgentNativeSave> {
  const session = sessions.get(wc.id),
    authority = session && sessionAuthorities.get(session)
  if (!session || !authority || wc.isDestroyed())
    throw new AgentWorkspaceAuthorityError('DOCUMENT_CLOSED', 'Presentation save authority is unavailable')
  return Promise.resolve(authority.save.prepare(capture, signal))
}

export function assertSlidesNativeIdentityCurrent(session: Session): void {
  if (session.nativeSaveNeedsReopen) throw new AgentWorkspaceAuthorityError('SAVE_CONFLICT', session.nativeSaveNeedsReopen)
  if (sessionIdentityTransitions.has(session))
    throw new AgentWorkspaceAuthorityError('FENCE_PENDING', 'Presentation copy identity is changing')
}

export function slidesAgentWorkspaceCreationKey(wc: WebContents): string | undefined {
  const session = sessions.get(wc.id)
  if (!session || session.path) return undefined
  let key = sessionCreationKeys.get(session)
  if (!key) { key = `slides-native-session:${randomUUID()}`; sessionCreationKeys.set(session, key) }
  return key
}

export function slidesAgentWorkspaceReady(wc: WebContents): boolean {
  return sessions.has(wc.id)
}

export function beginSlidesIdentityTransition(session: Session): { retire(): void; release(): void } {
  if (sessionIdentityTransitions.has(session)) throw new AgentWorkspaceAuthorityError('FENCE_PENDING', 'presentation identity transition is already active', 'none')
  sessionIdentityTransitions.add(session)
  return {
    retire() { sessionAuthorities.get(session)?.save.dispose?.(); getSlidesFocusStore(session).reset(); sessionAuthorities.delete(session); sessionIdentityTransitions.delete(session) },
    release() { sessionIdentityTransitions.delete(session) },
  }
}

const PICTURE_EXTS = new Set(['png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp'])
const MAX_PICTURE_BYTES = 25 * 1024 * 1024

function readPictureFile(path: string): { base64: string; ext: string; width?: number; height?: number } {
  const ext = extname(path).slice(1).toLowerCase()
  if (!PICTURE_EXTS.has(ext))
    throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'supported pictures: png, jpg, gif, bmp, webp')
  let bytes: Buffer
  try {
    if (statSync(path).size > MAX_PICTURE_BYTES)
      throw new AgentWorkspaceAuthorityError('PAYLOAD_LIMIT', 'picture is larger than 25 MB')
    bytes = readFileSync(path)
  } catch (error) {
    if (error instanceof AgentWorkspaceAuthorityError) throw error
    throw new AgentWorkspaceAuthorityError('RESOURCE_UNAVAILABLE', `cannot read picture: ${path}`)
  }
  return { base64: bytes.toString('base64'), ext: ext === 'jpeg' ? 'jpg' : ext, ...pictureSize(bytes) }
}

function pictureSize(bytes: Buffer): { width?: number; height?: number } {
  if (bytes.length > 24 && bytes.readUInt32BE(0) === 0x89504e47)
    return { width: bytes.readUInt32BE(16), height: bytes.readUInt32BE(20) }
  if (bytes.length > 10 && bytes.toString('ascii', 0, 3) === 'GIF')
    return { width: bytes.readUInt16LE(6), height: bytes.readUInt16LE(8) }
  if (bytes.length > 4 && bytes[0] === 0xff && bytes[1] === 0xd8) {
    let i = 2
    while (i + 9 < bytes.length) {
      if (bytes[i] !== 0xff) return {}
      const marker = bytes[i + 1]!
      const length = bytes.readUInt16BE(i + 2)
      if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc)
        return { height: bytes.readUInt16BE(i + 5), width: bytes.readUInt16BE(i + 7) }
      i += 2 + length
    }
  }
  return {}
}
