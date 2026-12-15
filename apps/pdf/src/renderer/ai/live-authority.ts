import type { PDFDocumentProxy } from 'pdfjs-dist'
import { includeReviewedRegions } from '../../shared/reviewed-reading'
import {
  createLiveAuthorityHandler,
  type LiveAuthoritySource,
  type LiveAuthorityWriteTool,
} from '../../../../../packages/electron-utils/src/agent-workspace-live'
import { AgentWorkspaceAuthorityError } from '../../../../../packages/electron-utils/src/agent-workspace-wire'
import type {
  AgentVisualCapturedPage,
  AgentWorkspaceRequest,
  AgentWorkspaceTool,
} from '../../../../../packages/electron-utils/src/agent-workspace-wire'
import type { TextEditInput, TextEditValidation } from '../../shared/ipc'
import { DEFAULT_HEADER_FOOTER, DEFAULT_WATERMARK } from '../stamps'
import { flattenThread } from '../note-threads'
import type { PdfAppDeps } from './tools'
import type { EditSnapshot } from '../edit-state'
import type { Op } from '../edit-ops'
import { widgetsFromAnnotations, type FormWidget } from '../form-catalog'
import { geomDispSize } from '../annotations'
import type { AgentNativeSaveAdapter } from '../../../../../packages/electron-utils/src/agent-workspace-save-wire'
import type { AgentNativeCheckpointAdapter } from '../../../../../packages/electron-utils/src/agent-workspace-checkpoint-wire'
import { createPdfLiveFocus, type PdfFocusSelection, type PdfFocusState } from './live-focus'
import { pdfSelectionQuote } from './selection-quote'
import { orderPdfTextItems } from '../../../../../packages/file-parse/src/pdf-reading-order'

export interface PdfLiveDependencies {
  api(): PdfAppDeps
  state(): EditSnapshot

  extraState?(): unknown
  editPagesCommitted?(pages: ReadonlySet<number>): void
  validateTextEdit?(input: TextEditInput): Promise<TextEditValidation>
  renderPages?(pages: number[], dpi: number, check: () => void): Promise<AgentVisualCapturedPage[]>
  hasPendingRedaction?(pageIndex: number): boolean
  save?(revision: () => string): AgentNativeSaveAdapter
  checkpoint?: AgentNativeCheckpointAdapter
  focus?(): PdfFocusState
}

function fail(code: string, message: string): never {
  throw new AgentWorkspaceAuthorityError(code, message, 'none')
}
const serial = (value: unknown) =>
  JSON.stringify(value, (_key, item) =>
    item instanceof Map ? [...item.entries()] : item instanceof Set ? [...item] : item,
  )
const object = (value: unknown) => value as Record<string, unknown>
const normalized = (value: string) => value.replace(/\s/g, '')
type TextItem = {
  str: string
  hasEOL?: boolean
  transform: number[]
  width: number
  height: number
}

type Rect = [number, number, number, number]
function layoutBlocks(items: TextItem[], edits: EditSnapshot['textEdits']) {
  return items.flatMap((item) => {
    const [a, b, c, d, x, y] = item.transform as [number, number, number, number, number, number]
    const w = Math.hypot(a, b),
      h = Math.hypot(c, d)
    if (!w || !h || !item.str) return []
    const dx = (a / w) * item.width,
      dy = (b / w) * item.width,
      ux = (c / h) * item.height,
      uy = (d / h) * item.height
    const xs = [x, x + dx, x + ux, x + dx + ux],
      ys = [y, y + dy, y + uy, y + dy + uy]
    const rect: Rect = [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)]
    // 未保存替换区域不能继续使用旧文字或旧字形坐标。
    if (
      !rect.every(Number.isFinite) ||
      edits.some(
        ({ input: { rect: r } }) =>
          r[0] < rect[2] && r[2] > rect[0] && r[1] < rect[3] && r[3] > rect[1],
      )
    )
      return []
    return [{ text: item.str, rect }]
  })
}

export function projectPdfText(items: TextItem[], edits: EditSnapshot['textEdits']) {
  let text = ''
  const spans = orderPdfTextItems(items).map((item) => {
    const start = text.length
    text += item.str + (item.hasEOL ? '\n' : ' ')
    return { start, end: text.length - 1, item }
  })
  const indexes: number[] = []
  let compact = ''
  for (let index = 0; index < text.length; index++) {
    if (/\s/.test(text[index]!)) continue
    compact += text[index]
    indexes.push(index)
  }
  const replacements: { start: number; end: number; value: string }[] = []
  const unavailableReasons: string[] = []
  for (const edit of edits) {
    const needle = normalized(edit.input.oldText)
    const candidates: { start: number; end: number }[] = []
    for (
      let at = needle ? compact.indexOf(needle) : -1;
      at >= 0;
      at = compact.indexOf(needle, at + 1)
    ) {
      const start = indexes[at]!,
        end = indexes[at + needle.length - 1]! + 1
      const [l, b, r, t] = edit.input.rect
      const matched = spans.filter((span) => span.end > start && span.start < end)
      if (
        matched.length &&
        matched.every(({ item }) => {
          const x = item.transform[4]!,
            y = item.transform[5]!
          return x <= r + 2 && x + item.width >= l - 2 && y <= t + 2 && y + item.height >= b - 2
        })
      )
        candidates.push({ start, end })
    }
    if (candidates.length !== 1) {
      unavailableReasons.push(
        `Pending text edit ${edit.id} cannot be uniquely mapped to the saved text layer`,
      )
      continue
    }
    const candidate = candidates[0]!
    if (replacements.some((other) => other.start < candidate.end && other.end > candidate.start)) {
      unavailableReasons.push(`Pending text edit ${edit.id} overlaps another source mapping`)
      continue
    }
    replacements.push({ ...candidate, value: edit.input.newText })
  }
  for (const replacement of replacements.sort((a, b) => b.start - a.start))
    text = text.slice(0, replacement.start) + replacement.value + text.slice(replacement.end)
  return { text: text.trim(), unavailableReasons }
}

export function createPdfLiveAuthority(deps: PdfLiveDependencies) {
  const focus = deps.focus ? createPdfLiveFocus(deps.focus) : undefined
  let disposed = false
  let lastDocument: PDFDocumentProxy | null = null,
    lastState = '',
    counter = 0
  const currentRevision = () => {
    const api = deps.api(),
      doc = api.doc()
    const state = serial({
      state: deps.state(),
      order: api.pageOrder(),
      masked: api.pageOrder().filter((i) => deps.hasPendingRedaction?.(i)),
      extra: deps.extraState?.(),
      readOnly: api.readOnly(),
      ocr: api.pageOrder().map((page) => [page, api.ocrText(page), api.confirmedReading?.(page), api.reviewedRegions?.(page)]),
    })
    if (doc !== lastDocument || state !== lastState) {
      lastDocument = doc
      lastState = state
      counter++
    }
    return `pdf-live-${counter}`
  }
  const ready = () => deps.api().doc() ?? fail('DOCUMENT_UNAVAILABLE', 'PDF is still loading')
  const details = () =>
    `geometryRevision=${currentRevision()}, pageCount=${deps.api().pageOrder().length}`
  const invalidPage = (message: string): never =>
    fail('INVALID_ARGUMENT', `${message}; ${details()}`)
  const assertMapping = (args: Record<string, unknown>, request: AgentWorkspaceRequest) => {
    if (typeof args.geometryRevision !== 'string' || !/^pdf-live-\d+$/.test(args.geometryRevision))
      fail('INVALID_ARGUMENT', `Use the geometryRevision from pdf_read_pages; ${details()}`)
    if (args.geometryRevision !== request.guard?.expectedRevision)
      throw new AgentWorkspaceAuthorityError(
        'REVISION_CONFLICT',
        `Stale page mapping; ${details()}`,
        'none',
        currentRevision(),
      )
  }
  const assertAvailable = (page: number) => {
    if (!deps.api().pageOrder().includes(page))
      invalidPage('Page is outside the current visible document')
    if (deps.hasPendingRedaction?.(page)) fail('CAPABILITY_DENIED', 'Page has unapplied redactions')
  }
  const widgets = async (pageIndex: number): Promise<readonly FormWidget[]> => {
    const api = deps.api(),
      known = api.formWidgets(pageIndex)
    if (known.length || pageIndex >= ready().numPages) return known
    return widgetsFromAnnotations(
      await (await ready().getPage(pageIndex + 1)).getAnnotations(),
      pageIndex,
    )
  }
  const geometry = async (pageIndex: number) => {
    const known = deps.api().pageGeom(pageIndex)
    const doc = ready()
    if (pageIndex >= doc.numPages) return { coordinateSystem: 'pdf-user-space', geometry: known }
    const page = await doc.getPage(pageIndex + 1)
    return {
      coordinateSystem: 'pdf-user-space',
      unit: 'PDF user unit',
      cropBox: page.view,
      userUnit: page.userUnit,
      rotation: known?.rot ?? page.rotate,
      geometry: known,
    }
  }
  const readPage = async (pageIndex: number, visiblePage: number, includeLayout = false) => {
    const api = deps.api(),
      doc = ready(),
      state = deps.state()
    if (deps.hasPendingRedaction?.(pageIndex)) {
      return {
        page: visiblePage,
        pageIndex,
        mappingRevision: currentRevision(),
        geometryRevision: currentRevision(),
        ...(includeLayout ? { blocks: [] } : {}),
        ...(await geometry(pageIndex)),
        text: '',
        textOrigin: 'pending-redaction',
        insertedText: [],
        fields: [],
        annotations: { threads: [], markups: [] },
        complete: false,
        unavailableReasons: [
          `Page ${visiblePage} has unapplied redactions; its source is unavailable until native redaction completes`,
        ],
      }
    }
    const blank = pageIndex >= doc.numPages
    const items = blank
      ? []
      : (await (await doc.getPage(pageIndex + 1)).getTextContent()).items.filter(
          (item) => 'str' in item,
        )
    const projected = projectPdfText(
      items,
      state.textEdits.filter((edit) => edit.input.pageIndex === pageIndex),
    )
    const ocr = api.ocrText(pageIndex)
    const confirmed = api.confirmedReading?.(pageIndex)
    const regions = api.reviewedRegions?.(pageIndex) ?? []
    const recovered = !projected.text && ocr
    const missing = [...projected.unavailableReasons]
    if (!blank && !projected.text && !ocr && !confirmed)
      missing.push(
        `Page ${visiblePage} has no text layer or completed OCR; its image content remains unread`,
      )
    const fields = (await widgets(pageIndex))
      .filter((field) => !field.password)
      .map((field) => ({
        ...field,
        ...(state.formEdits.get(field.fieldName) ?? {}),
      }))
    const annotations = await api.annotationsOn(pageIndex)
    const inserts = state.textInserts.filter((insert) => insert.input.pageIndex === pageIndex)
    return {
      page: visiblePage,
      pageIndex,
      mappingRevision: currentRevision(),
      geometryRevision: currentRevision(),
      ...(await geometry(pageIndex)),
      ...(includeLayout
        ? {
            blocks: layoutBlocks(
              items,
              state.textEdits.filter((e) => e.input.pageIndex === pageIndex),
            ),
          }
        : {}),
      text: includeReviewedRegions(confirmed ?? (recovered || projected.text), regions),
      textOrigin: confirmed !== undefined ? 'user-confirmed' : recovered ? 'completed-ocr' : blank ? 'native-blank' : 'pdf-text-layer',
      insertedText: inserts.map(({ id, input }) => ({ id, ...input })),
      fields,
      annotations,
      complete: missing.length === 0,
      unavailableReasons: missing,
    }
  }
  const pageIndexes = (input: unknown, request: AgentWorkspaceRequest) => {
    const frozen = focus?.resolve(request)
    const { start = 1, end = start } = object(input),
      order = frozen?.limitToFocus ? frozen.pageOrder : deps.api().pageOrder()
    if (
      !Number.isInteger(start) ||
      !Number.isInteger(end) ||
      Number(start) < 1 ||
      Number(end) < Number(start) ||
      Number(end) > order.length
    )
      invalidPage('Page range must address current visible pages, starting at 1')
    return order.slice(Number(start) - 1, Number(end)).map((pageIndex, index) => {
      if (!deps.api().pageOrder().includes(pageIndex))
        fail('REVISION_CONFLICT', 'A captured PDF page no longer exists in the live document')
      return { pageIndex, page: Number(start) + index }
    })
  }
  const source = async (): Promise<LiveAuthoritySource> => {
    const pages = []
    for (const [index, pageIndex] of deps.api().pageOrder().entries())
      pages.push(await readPage(pageIndex, index + 1))
    const unavailableReasons = pages.flatMap((page) => page.unavailableReasons)
    return {
      text: pages
        .map(
          (page) =>
            `[Page ${page.page}; original pageIndex ${page.pageIndex}]\n${page.text}\n` +
            page.insertedText
              .map(
                (insert) =>
                  `[Inserted text ${insert.id} at PDF ${insert.origin.join(',')}]\n${insert.text}`,
              )
              .join('\n') +
            `\n[Existing form fields]\n${serial(page.fields)}\n[Annotations]\n${serial(page.annotations)}`,
        )
        .join('\n\n'),
      complete: unavailableReasons.length === 0,
      unavailableReasons,
      assetCoverage: {
        complete: false,
        discovered: 0,
        captured: 0,
        totalOriginalBytes: 0,
        omissions: [
          {
            usage: 'picture',
            code: 'PDF_ORIGINAL_ASSETS_UNAVAILABLE',
            message:
              'Original PDF image enumeration and extraction are unavailable in this live source reader; image coverage is unknown',
          },
        ],
      },
    }
  }
  const definition = (
    name: string,
    description: string,
    effect: 'read' | 'write',
    inputSchema: Record<string, unknown>,
  ): AgentWorkspaceTool => ({
    name,
    description,
    effect,
    inputSchema,
    ...(effect === 'read' ? { capturesLiveState: true } : {}),
  })
  const rangeSchema = {
    type: 'object',
    additionalProperties: false,
    properties: {
      includeLayout: { type: 'boolean' },
      start: { type: 'integer', minimum: 1 },
      end: { type: 'integer', minimum: 1 },
    },
  }
  const allowedOps = [
    'rotatePages',
    'deletePage',
    'setPageOrder',
    'setMetadata',
    'setFormValue',
    'addTextInsert',
    'patchTextInsert',
    'removeTextInsert',
    'setNoteContents',
  ]
  interface PreparedOps {
    ops: Op[]
    fieldRects: { pageIndex: number; rect: [number, number, number, number] }[]
  }
  const assertOpsScope = (
    ops: Op[],
    request: AgentWorkspaceRequest,
    fieldRects: PreparedOps['fieldRects'],
  ) => {
    for (const op of ops) {
      if (op.op === 'setFormValue') continue
      if (op.op === 'setNoteContents') {
        const drawing = deps
          .state()
          .drawings.find((candidate) => candidate.id === op.id && candidate.input.kind === 'note')
        if (!drawing || drawing.input.kind !== 'note')
          fail(
            'INVALID_ARGUMENT',
            'The native pending note id does not exist; use pendingId from the page annotations',
          )
        assertAvailable(drawing.input.pageIndex)
        focus?.assertPoint(drawing.input.pageIndex, drawing.input.at, request)
      } else {
        focus?.requireWholeDocument(request)
      }
    }
    for (const field of fieldRects) {
      assertAvailable(field.pageIndex)
      focus?.assertRect(field.pageIndex, field.rect, request)
    }
  }
  const prepareOps = async (input: unknown, request: AgentWorkspaceRequest) => {
    const args = object(input),
      ops = args.ops as Op[],
      api = deps.api()
    const fieldRects: PreparedOps['fieldRects'] = []
    ready()
    if (
      ops.some((op) => ['rotatePages', 'setPageOrder', 'deletePage'].includes(op.op)) &&
      api.pageOrder().some((i) => deps.hasPendingRedaction?.(i))
    )
      fail('CAPABILITY_DENIED', 'Page structure is locked while redactions are pending')
    for (const op of ops) {
      if (op.op === 'rotatePages' && Array.isArray(op.pages))
        for (const i of op.pages) assertAvailable(i)
      if (op.op === 'deletePage') assertAvailable(Number(op.pageIndex))
      if (op.op === 'setPageOrder') for (const i of api.pageOrder()) assertAvailable(i)
      if (op.op === 'removeTextInsert') {
        const pending = deps.state().textInserts.find((t) => t.id === op.id)
        if (pending) assertAvailable(pending.input.pageIndex)
      }
      if (!allowedOps.includes(op.op))
        fail('CAPABILITY_UNSUPPORTED', `PDF operation ${op.op} is not exposed by this live adapter`)
      if (op.op === 'addTextInsert' || op.op === 'patchTextInsert') {
        assertMapping(args, request)
        const patch = object(op.input)
        const existing =
          op.op === 'patchTextInsert'
            ? deps.state().textInserts.find((insert) => insert.id === op.id)
            : undefined
        if (op.op === 'patchTextInsert' && !existing)
          fail('INVALID_ARGUMENT', 'Pending inserted-text id no longer exists')
        const text = { ...existing?.input, ...patch }
        if (
          typeof text.text !== 'string' ||
          typeof text.fontSize !== 'number' ||
          !Number.isFinite(text.fontSize) ||
          text.fontSize <= 0 ||
          text.fontSize > 1000 ||
          !Array.isArray(text.origin) ||
          text.origin.length !== 2 ||
          text.origin.some(
            (value) =>
              typeof value !== 'number' || !Number.isFinite(value) || Math.abs(value) > 14400,
          ) ||
          !Array.isArray(text.color) ||
          text.color.length !== 3 ||
          text.color.some(
            (value) =>
              typeof value !== 'number' || !Number.isFinite(value) || value < 0 || value > 1,
          )
        )
          fail(
            'INVALID_ARGUMENT',
            'Inserted text requires text, positive fontSize, PDF origin and RGB color in 0..1',
          )
        assertAvailable(Number(text.pageIndex))
        if (existing) assertAvailable(existing.input.pageIndex)
      }
      if (op.op === 'setFormValue') {
        const value = object(op.value)
        const fields: FormWidget[] = []
        for (const page of api.pageOrder()) fields.push(...(await widgets(page)))
        const matching = fields.filter((field) => field.fieldName === value.name)
        fieldRects.push(
          ...matching.map((field) => ({ pageIndex: field.pageIndex, rect: field.rect })),
        )
        if (
          !matching.length ||
          matching.some(
            (field) =>
              field.readOnly ||
              field.password ||
              field.kind !== value.kind ||
              field.kind === 'signature',
          )
        )
          fail(
            'CAPABILITY_DENIED',
            'Only writable existing non-password form fields can receive values',
          )
        if (
          value.kind === 'checkbox'
            ? typeof value.checked !== 'boolean'
            : typeof value.value !== 'string'
        )
          fail('INVALID_ARGUMENT', 'Form values must use a checked boolean or a string value')
        if (
          matching.some(
            (field) =>
              field.maxLen !== null &&
              typeof value.value === 'string' &&
              value.value.length > field.maxLen!,
          )
        )
          fail('INVALID_ARGUMENT', 'Form value exceeds the existing field length')
        if (
          value.kind === 'choice' &&
          value.value !== '' &&
          !matching.some((field) =>
            field.options.some((option) => option.exportValue === value.value),
          )
        )
          fail('INVALID_ARGUMENT', 'Value is not an existing choice option')
        if (
          value.kind === 'radio' &&
          value.value !== '' &&
          !matching.some((field) => field.buttonValue === value.value)
        )
          fail('INVALID_ARGUMENT', 'Value is not an existing radio option')
      }
      if (
        op.op === 'removeTextInsert' &&
        !deps.state().textInserts.some((insert) => insert.id === op.id)
      )
        fail('INVALID_ARGUMENT', 'The pending inserted-text id does not exist')
    }
    assertOpsScope(ops, request, fieldRects)
    const plan = api.applyOps(ops, { dryRun: true })
    if (plan.failures.length)
      fail('INVALID_ARGUMENT', plan.failures.map((failure) => failure.error).join('\n'))
    return { ops: plan.ops, fieldRects } satisfies PreparedOps
  }
  const apply = (ops: Op[], fieldRects: PreparedOps['fieldRects'] = []) => {
    const editedPages = new Set(fieldRects.map(({ pageIndex }) => pageIndex))
    if (deps.editPagesCommitted) {
      for (const op of ops) {
        if (op.op === 'addTextInsert' || op.op === 'patchTextInsert' || op.op === 'putTextEdit') {
          const page = (op.input as { pageIndex?: number } | undefined)?.pageIndex
          if (typeof page === 'number') editedPages.add(page)
        }
        if (op.op === 'patchTextInsert' || op.op === 'removeTextInsert') {
          const insert = deps.state().textInserts.find((item) => item.id === op.id)
          if (insert) editedPages.add(insert.input.pageIndex)
        }
      }
    }
    const result = deps.api().applyOps(ops)
    if (result.failures.length)
      fail('INVALID_ARGUMENT', result.failures.map((failure) => failure.error).join('\n'))
    if (editedPages.size) deps.editPagesCommitted?.(editedPages)
    return {
      records: result.records,
      pending: true,
      saved: false,
      geometryRevision: currentRevision(),
    }
  }
  const commitPreparedOps = (prepared: unknown) => {
    const { ops, fieldRects } = prepared as PreparedOps
    return apply(ops, fieldRects)
  }
  const planOps = (ops: Op[]) => {
    const plan = deps.api().applyOps(ops, { dryRun: true })
    if (plan.failures.length) fail('INVALID_ARGUMENT', plan.failures.map((f) => f.error).join('; '))
    return () => apply(plan.ops)
  }
  const pageIndexSchema = { type: 'integer', minimum: 0 }
  const textSchema = { type: 'string', minLength: 1 }
  const coords = (n: number) => ({
    type: 'array',
    minItems: n,
    maxItems: n,
    items: { type: 'number', minimum: -14400, maximum: 14400 },
  })
  function writer(
    name: string,
    description: string,
    props: Record<string, unknown>,
    required: string[],
    prepare: (
      args: Record<string, unknown>,
      request: AgentWorkspaceRequest,
    ) => Promise<() => unknown> | (() => unknown),
  ): LiveAuthorityWriteTool {
    return {
      definition: {
        ...definition(name, description, 'write', {
          type: 'object',
          additionalProperties: false,
          properties: props,
          required,
        }),
        effect: 'write',
      },
      prepare: (input, req) => prepare(object(input), req),
      commit: (prepared) => (prepared as () => unknown)(),
    }
  }
  async function findAnchor(
    pageIndex: number,
    anchor: unknown,
    request: AgentWorkspaceRequest,
    exact = false,
  ) {
    if (typeof anchor !== 'string' || !anchor.trim())
      fail('INVALID_ARGUMENT', 'anchorText must not be empty')
    const page = await readPage(pageIndex, deps.api().pageOrder().indexOf(pageIndex) + 1, true)
    assertAvailable(pageIndex)
    const matches: Rect[] = []
    for (const block of page.blocks ?? []) {
      if (exact ? block.text !== anchor : !block.text.includes(anchor)) continue
      if (block.text.indexOf(anchor) !== block.text.lastIndexOf(anchor))
        fail('INVALID_ARGUMENT', 'Ambiguous text anchor; use explicit geometry')
      matches.push(block.rect)
    }
    if (matches.length !== 1)
      fail(
        'INVALID_ARGUMENT',
        'No unique live text block matches anchorText; use explicit geometry',
      )
    focus?.assertRect(pageIndex, matches[0]!, request)
    return matches[0]!
  }
  const positioned = {
    pageIndex: pageIndexSchema,
    geometryRevision: textSchema,
    anchorText: textSchema,
  }
  const noteTools: LiveAuthorityWriteTool[] = [
    writer(
      'pdf_add_note',
      'Attach a pending note to a unique live text block (anchorText) or native PDF point (at).',
      { ...positioned, at: coords(2), contents: textSchema },
      ['pageIndex', 'contents', 'geometryRevision'],
      async (args, req) => {
        assertMapping(args, req)
        const pageIndex = Number(args.pageIndex)
        assertAvailable(pageIndex)
        if ((args.at === undefined) === (args.anchorText === undefined))
          fail('INVALID_ARGUMENT', 'Supply exactly one of at or anchorText')
        const at =
          (args.at as [number, number] | undefined) ??
          ((await findAnchor(pageIndex, args.anchorText, req)).slice(2) as [number, number])
        focus?.assertPoint(pageIndex, at, req)
        return planOps([
          {
            op: 'addDrawing',
            drawing: {
              kind: 'note',
              pageIndex,
              at,
              contents: args.contents,
              author: 'AI Assistant',
              color: [1, 0.87, 0.35],
              createdMs: Date.now(),
            },
          },
        ])
      },
    ),
    writer(
      'pdf_markup_text',
      'Mark a native PDF rectangle or the whole unique text block containing anchorText.',
      {
        ...positioned,
        rect: coords(4),
        type: { type: 'string', enum: ['highlight', 'underline', 'squiggly', 'strikeout'] },
      },
      ['pageIndex', 'geometryRevision', 'type'],
      async (args, req) => {
        assertMapping(args, req)
        const pageIndex = Number(args.pageIndex)
        assertAvailable(pageIndex)
        if ((args.rect === undefined) === (args.anchorText === undefined))
          fail('INVALID_ARGUMENT', 'Supply exactly one of rect or anchorText')
        const rect =
          (args.rect as Rect | undefined) ?? (await findAnchor(pageIndex, args.anchorText, req))
        const [l, b, r, t] = rect
        if (r <= l || t <= b) fail('INVALID_ARGUMENT', 'Markup rectangle must have positive area')
        focus?.assertRect(pageIndex, rect, req)
        return planOps([
          {
            op: 'addMarkup',
            markup: {
              pageIndex,
              type: args.type,
              color: [1, 0.8, 0],
              quads: [[l, t, r, t, l, b, r, b]],
            },
          },
        ])
      },
    ),
    ...(['reply', 'edit', 'delete'] as const).map((action) =>
      writer(
        `pdf_${action}_note`,
        `${action} a note by native pageIndex and noteId from pdf_read_pages. Delete and reply require a thread root.`,
        {
          pageIndex: pageIndexSchema,
          noteId: textSchema,
          ...(action === 'delete' ? {} : { contents: textSchema }),
        },
        ['pageIndex', 'noteId', ...(action === 'delete' ? [] : ['contents'])],
        async (args, req) => {
          const pageIndex = Number(args.pageIndex),
            api = deps.api()
          assertAvailable(pageIndex)
          const { threads } = await api.annotationsOn(pageIndex)
          const note = (
            action === 'edit'
              ? threads.flatMap((root) => flattenThread(root).map((n) => n.item))
              : threads
          ).find((n) => n.key === args.noteId)
          if (!note) fail('INVALID_ARGUMENT', 'Note ID not found on the requested page')
          for (const { item } of action === 'delete' ? flattenThread(note) : [{ item: note }]) {
            if (item.saved) focus?.assertRect(pageIndex, item.saved.rect, req)
            else focus?.assertPoint(pageIndex, item.at, req)
          }
          return () => {
            if (action === 'delete') api.deleteNoteThread(pageIndex, note)
            else if (action === 'reply') api.replyToThread(pageIndex, note, String(args.contents))
            else api.editNote(pageIndex, note, String(args.contents))
            return { geometryRevision: currentRevision(), pending: true, saved: false }
          }
        },
      ),
    ),
    ...(deps.validateTextEdit
      ? [
          writer(
            'pdf_edit_text',
            'Replace a uniquely matching complete live text block. Requires whole-document scope and native source validation.',
            { ...positioned, newText: { type: 'string' } },
            ['pageIndex', 'geometryRevision', 'anchorText', 'newText'],
            async (args, req) => {
              focus?.requireWholeDocument(req)
              assertMapping(args, req)
              const pageIndex = Number(args.pageIndex)
              assertAvailable(pageIndex)
              const rect = await findAnchor(pageIndex, args.anchorText, req, true)
              const input: TextEditInput = {
                pageIndex,
                rect,
                oldText: String(args.anchorText),
                newText: String(args.newText),
                fontSize: rect[3] - rect[1],
              }
              const checked = await deps.validateTextEdit!(input)
              if (checked.reason) fail('CAPABILITY_DENIED', checked.reason)
              return planOps([
                { op: 'putTextEdit', id: crypto.randomUUID(), input, cover: checked.bounds },
              ])
            },
          ),
        ]
      : []),
    writer(
      'pdf_set_watermark',
      'Set a pending watermark on all visible pages; empty text removes the pending watermark.',
      {
        text: { type: 'string' },
        opacity: { type: 'number', minimum: 0, maximum: 1 },
        angle: { type: 'number', minimum: -180, maximum: 180 },
      },
      ['text'],
      (args, req) => {
        focus?.requireWholeDocument(req)
        for (const i of deps.api().pageOrder()) assertAvailable(i)
        const prev = deps.state().stampCfg,
          text = String(args.text).trim()
        const wm = text
          ? {
              ...DEFAULT_WATERMARK,
              ...prev?.wm,
              text,
              opacity: Number(args.opacity ?? prev?.wm?.opacity ?? DEFAULT_WATERMARK.opacity),
              angle: Number(args.angle ?? prev?.wm?.angle ?? DEFAULT_WATERMARK.angle),
            }
          : null
        return planOps([
          { op: 'setStamps', cfg: wm || prev?.hf ? { wm, hf: prev?.hf ?? null } : null },
        ])
      },
    ),
    writer(
      'pdf_set_header_footer',
      'Replace pending header/footer slots on all pages. Set pageNumber to add numbering.',
      Object.fromEntries([
        ...[
          'headerLeft',
          'headerCenter',
          'headerRight',
          'footerLeft',
          'footerCenter',
          'footerRight',
        ].map((k) => [k, { type: 'string' }]),
        ['pageNumber', { type: 'boolean' }],
        ['startAt', { type: 'integer', minimum: 0, maximum: 100000 }],
      ]),
      [],
      (args, req) => {
        focus?.requireWholeDocument(req)
        for (const i of deps.api().pageOrder()) assertAvailable(i)
        if (!Object.keys(args).length)
          fail('INVALID_ARGUMENT', 'Provide header/footer text or pageNumber')
        const hf = { ...DEFAULT_HEADER_FOOTER, pageNumber: false, ...args },
          wm = deps.state().stampCfg?.wm ?? null
        const active =
          hf.pageNumber ||
          [
            hf.headerLeft,
            hf.headerCenter,
            hf.headerRight,
            hf.footerLeft,
            hf.footerCenter,
            hf.footerRight,
          ].some((t) => t.trim())
        return planOps([
          { op: 'setStamps', cfg: active || wm ? { wm, hf: active ? hf : null } : null },
        ])
      },
    ),
    writer(
      'pdf_goto_page',
      'Navigate to a 1-based visible PDF page.',
      { page: { type: 'integer', minimum: 1 } },
      ['page'],
      (args, req) => {
        const pageIndex = deps.api().pageOrder()[Number(args.page) - 1]
        if (pageIndex === undefined) invalidPage('Navigation page out of range')
        assertAvailable(pageIndex!)
        focus?.assertPage(pageIndex!, req)
        return () => ({
          navigated: deps.api().gotoPage(pageIndex! + 1),
          geometryRevision: currentRevision(),
        })
      },
    ),
  ]
  const handler = createLiveAuthorityHandler({
    kind: 'pdf',
    currentRevision,
    save: deps.save?.(currentRevision),
    checkpoint: deps.checkpoint,
    visual: deps.renderPages
      ? {
          status: () => ({
            documentKind: 'pdf',
            revision: currentRevision(),
            pageCount: deps.api().pageOrder().length,
          }),
          capturePages: async (input, request) => {
            focus?.requireWholeDocument(request)
            const revision = currentRevision(),
              order = [...deps.api().pageOrder()],
              numbers = [...new Set(input.pages ?? [1])]
            const check = () => {
              if (disposed) fail('DOCUMENT_CLOSED', 'Document closed during capture')
              for (const n of numbers) {
                if (order[n - 1] === undefined) invalidPage('Visual page out of range')
                assertAvailable(order[n - 1]!)
              }
              if (currentRevision() !== revision)
                fail('REVISION_CONFLICT', `PDF changed during capture; ${details()}`)
            }
            check()
            const pages = await deps.renderPages!(numbers, input.dpi ?? 144, check)
            check()
            return { documentKind: 'pdf', revision, pageCount: order.length, pages }
          },
        }
      : undefined,
    snapshot: (_binding, request) => {
      const frozen = focus?.resolve(request)
      const current = deps.focus?.()
      const safeFrozenSelection =
        frozen &&
        current &&
        frozen.documentKey === current.documentKey &&
        frozen.focusGeometryDigest === current.focusGeometryDigest &&
        pdfSelectionQuote(
          frozen.selection,
          frozen.pageOrder,
          (page) => !!deps.hasPendingRedaction?.(page),
        )
          ? frozen.selection
          : null
      const safeLiveSelection =
        current &&
        pdfSelectionQuote(
          current.selection,
          current.pageOrder,
          (page) => !!deps.hasPendingRedaction?.(page),
        )
          ? current.selection
          : null
      const livePages =
        safeLiveSelection?.pages.map((page) => deps.api().pageOrder().indexOf(page.pageIndex)) ?? []
      const extraState = deps.extraState?.() as { filePath?: unknown } | undefined
      return {
        title: deps.api().fileName(),
        ...(typeof extraState?.filePath === 'string' && extraState.filePath
          ? { path: extraState.filePath }
          : {}),
        geometryRevision: currentRevision(),
        pageCount: deps.api().pageOrder().length,
        currentPage: frozen
          ? frozen.pageOrder.indexOf(frozen.attentionPageIndex) + 1
          : deps
              .api()
              .pageOrder()
              .indexOf(deps.api().currentPage() - 1) + 1,
        selection: safeFrozenSelection,
        readOnly: deps.api().readOnly(),
        pageOrder: deps.api().pageOrder(),
        ...(frozen
          ? {
              focus: { ...frozen, selection: safeFrozenSelection },
              focusGeometryDigest: frozen.limitToFocus
                ? frozen.focusGeometryDigest
                : deps.focus?.().focusGeometryDigest,
              liveView: {
                currentPage:
                  deps
                    .api()
                    .pageOrder()
                    .indexOf(deps.api().currentPage() - 1) + 1,
                selection: safeLiveSelection
                  ? {
                      page: Math.min(...livePages) + 1,
                      lastPage: Math.max(...livePages) + 1,
                      text: safeLiveSelection.text,
                    }
                  : null,
              },
            }
          : {}),
        outline: deps.api().outline(),
        metadata: deps.api().metadata(),
        capabilities: {
          coordinates: 'pdf-user-space',
          operations: allowedOps,
          editsArePendingUntilNativeSave: true,
          selectionWriteOperations: [
            'pdf_add_note',
            'pdf_markup_text',
            'pdf_edit_note',
            'pdf_reply_note',
            'pdf_delete_note',
            'setNoteContents',
            'setFormValue',
          ],
          writeScope: frozen?.limitToFocus ? 'selection' : 'document',
        },
      }
    },
    source,
    readTools: [
      {
        definition: {
          ...definition(
            'pdf_read_pages',
            'Read current visible page range with full live text, inserted text, existing forms, notes and PDF geometry. Page numbers are 1-based; native pageIndex is 0-based and may change after structural edits are saved.',
            'read',
            rangeSchema,
          ),
          effect: 'read',
        },
        read: async (input, request) => {
          const pages = []
          for (const page of pageIndexes(input, request))
            pages.push(
              await readPage(page.pageIndex, page.page, object(input).includeLayout === true),
            )
          return { pages }
        },
      },
      {
        definition: {
          ...definition(
            'pdf_search_text',
            'Search the current live page text, including pending text inserts and edits.',
            'read',
            {
              type: 'object',
              additionalProperties: false,
              properties: {
                query: { type: 'string', minLength: 1 },
                pages: { type: 'array', minItems: 1, items: { type: 'integer', minimum: 1 } },
                maxResults: { type: 'integer', minimum: 1, maximum: 1000 },
              },
              required: ['query'],
            },
          ),
          effect: 'read',
        },
        read: async (input) => {
          const query = String(object(input).query).toLocaleLowerCase(),
            hits = [],
            incompletePages = []
          const order = deps.api().pageOrder(),
            requested = object(input).pages as number[] | undefined
          const numbers = [...new Set(requested ?? order.map((_, i) => i + 1))]
          if (numbers.some((n) => order[n - 1] === undefined))
            invalidPage('Search page out of range')
          for (const n of numbers) {
            const pageIndex = order[n - 1]!
            const page = await readPage(pageIndex, n),
              text = [page.text, ...page.insertedText.map((insert) => insert.text)].join('\n')
            if (!page.complete) incompletePages.push(page.page)
            for (
              let at = text.toLocaleLowerCase().indexOf(query);
              at >= 0;
              at = text.toLocaleLowerCase().indexOf(query, at + query.length)
            ) {
              if (hits.length >= Number(object(input).maxResults ?? Infinity))
                return { hits, complete: false, truncated: true, incompletePages }
              hits.push({
                page: page.page,
                pageIndex,
                offset: at,
                context: text.slice(Math.max(0, at - 80), at + query.length + 80),
              })
            }
          }
          return { hits, complete: !incompletePages.length, incompletePages }
        },
      },
    ],
    writeTools: [
      {
        definition: {
          ...definition(
            'pdf_insert_blank_page',
            'Insert an undoable blank page in the current visible page order. afterPage is 1-based; 0 inserts before the first page. The blank page takes the displayed size of the neighboring page and remains pending until native save. Read pages again after insertion or save because page mappings may change.',
            'write',
            {
              type: 'object',
              additionalProperties: false,
              properties: { afterPage: { type: 'integer', minimum: 0 } },
              required: ['afterPage'],
            },
          ),
          effect: 'write',
        },
        prepare: (input, request) => {
          focus?.requireWholeDocument(request)
          const api = deps.api(),
            order = api.pageOrder(),
            afterPage = object(input).afterPage
          if (
            !Number.isSafeInteger(afterPage) ||
            Number(afterPage) < 0 ||
            Number(afterPage) > order.length ||
            !order.length
          )
            invalidPage('afterPage must be a current visible page number or 0')
          const after = Number(afterPage) === 0 ? null : order[Number(afterPage) - 1]!
          const neighbor = after ?? order[0]!
          const geom = api.pageGeom(neighbor)
          if (!geom || !Number.isFinite(geom.rot))
            fail('DOCUMENT_NOT_READY', 'The neighboring PDF page geometry is unavailable')
          const size = geomDispSize(geom)
          if (
            ![size.width, size.height].every(
              (value) => Number.isFinite(value) && value > 0 && value <= 14400,
            )
          )
            fail(
              'INVALID_ARGUMENT',
              'Blank page dimensions must be positive and at most 14400 PDF points',
            )
          const pageIndex = api.pageCount()
          const plan = api.applyOps([{ op: 'insertBlankPage', after, pageIndex, ...size }], {
            dryRun: true,
          })
          if (plan.failures.length)
            fail('INVALID_ARGUMENT', plan.failures.map((failure) => failure.error).join('\n'))
          return { ops: plan.ops, page: Number(afterPage) + 1, pageIndex, ...size }
        },
        commit: (prepared) => {
          const { ops, ...page } = prepared as {
            ops: Op[]
            page: number
            pageIndex: number
            width: number
            height: number
          }
          return { ...apply(ops), ...page }
        },
      },
      {
        definition: {
          ...definition(
            'pdf_apply_ops',
            'Apply one atomic native undoable batch. Allowed ops use native 0-based pageIndex and PDF user coordinates: rotatePages {pages,dir:90|-90|180}; setPageOrder {order}; setMetadata {metadata}; setFormValue {value:{name,kind,value?|checked?}}; addTextInsert {input:{pageIndex,origin:[x,y],text,fontSize,color:[r,g,b]}}; patchTextInsert {id,input}; removeTextInsert {id}; setNoteContents {id,contents}. Positioned text requires the geometryRevision string (e.g. "pdf-live-N") returned by pdf_read_pages. Existing field layout cannot change. Edits remain pending until native save.',
            'write',
            {
              type: 'object',
              additionalProperties: false,
              properties: {
                ops: {
                  type: 'array',
                  minItems: 1,
                  maxItems: 128,
                  items: {
                    type: 'object',
                    properties: { op: { type: 'string', enum: allowedOps } },
                    required: ['op'],
                  },
                },
                geometryRevision: { type: 'string' },
              },
              required: ['ops'],
            },
          ),
          effect: 'write',
        },
        prepare: prepareOps,
        commit: commitPreparedOps,
      },
      {
        definition: {
          ...definition(
            'pdf_rotate_pages',
            'Rotate 1-based visible PDF pages by 90, -90, or 180 degrees via native apply_ops.',
            'write',
            {
              type: 'object',
              additionalProperties: false,
              required: ['pages', 'dir'],
              properties: {
                pages: {
                  type: 'array',
                  minItems: 1,
                  items: { type: 'integer', minimum: 1 },
                },
                dir: { type: 'integer', enum: [90, -90, 180] },
              },
            },
          ),
          effect: 'write',
        },
        prepare: (input, request) => {
          const args = object(input)
          const order = deps.api().pageOrder()
          const rawPages = Array.isArray(args.pages) ? args.pages : []
          if (rawPages.length === 0) {
            fail('INVALID_ARGUMENT', 'pages must list at least one 1-based visible page number')
          }
          const origPages = rawPages.map((p) => {
            if (typeof p !== 'number' || !Number.isInteger(p) || p < 1 || p > order.length) {
              invalidPage(`Page ${String(p)} is out of range (1..${order.length})`)
            }
            return order[p - 1]!
          })
          return prepareOps(
            { ops: [{ op: 'rotatePages', pages: origPages, dir: args.dir }] },
            request,
          )
        },
        commit: commitPreparedOps,
      },
      {
        definition: {
          ...definition(
            'pdf_delete_pages',
            'Delete 1-based visible PDF pages via native apply_ops (at least one page must remain).',
            'write',
            {
              type: 'object',
              additionalProperties: false,
              required: ['pages'],
              properties: {
                pages: {
                  type: 'array',
                  minItems: 1,
                  items: { type: 'integer', minimum: 1 },
                },
              },
            },
          ),
          effect: 'write',
        },
        prepare: (input, request) => {
          const args = object(input)
          const order = deps.api().pageOrder()
          const rawPages = Array.isArray(args.pages) ? args.pages : []
          if (rawPages.length === 0) {
            fail('INVALID_ARGUMENT', 'pages must list at least one 1-based visible page number')
          }
          const seen = new Set<number>()
          const ops = rawPages.map((p) => {
            if (typeof p !== 'number' || !Number.isInteger(p) || p < 1 || p > order.length) {
              invalidPage(`Page ${String(p)} is out of range (1..${order.length})`)
            }
            if (seen.has(p)) {
              fail('INVALID_ARGUMENT', `Duplicate page number ${p} in delete request`)
            }
            seen.add(p)
            return { op: 'deletePage', pageIndex: order[p - 1]! }
          })
          return prepareOps({ ops }, request)
        },
        commit: commitPreparedOps,
      },
      {
        definition: {
          ...definition(
            'pdf_reorder_pages',
            'Reorder 1-based visible PDF pages via native apply_ops, or pass order: null to reset.',
            'write',
            {
              type: 'object',
              additionalProperties: false,
              required: ['order'],
              properties: {
                order: {
                  oneOf: [
                    { type: 'null' },
                    { type: 'array', minItems: 1, items: { type: 'integer', minimum: 1 } },
                  ],
                },
              },
            },
          ),
          effect: 'write',
        },
        prepare: (input, request) => {
          const args = object(input)
          if (args.order === null) {
            return prepareOps({ ops: [{ op: 'setPageOrder', order: null }] }, request)
          }
          const currentOrder = deps.api().pageOrder()
          const rawOrder = Array.isArray(args.order) ? args.order : []
          const seen = new Set<number>()
          if (rawOrder.length !== currentOrder.length) {
            fail(
              'INVALID_ARGUMENT',
              `order must list every visible page 1..${currentOrder.length} exactly once`,
            )
          }
          const visible = rawOrder.map((p) => {
            if (
              typeof p !== 'number' ||
              !Number.isInteger(p) ||
              p < 1 ||
              p > currentOrder.length ||
              seen.has(p)
            ) {
              fail('INVALID_ARGUMENT', `order must be a permutation of 1..${currentOrder.length}`)
            }
            seen.add(p)
            return currentOrder[p - 1]!
          })
          const rest = Array.from({ length: deps.api().pageCount() }, (_, i) => i).filter(
            (idx) => !visible.includes(idx),
          )
          return prepareOps(
            { ops: [{ op: 'setPageOrder', order: [...visible, ...rest] }] },
            request,
          )
        },
        commit: commitPreparedOps,
      },
      {
        definition: {
          ...definition(
            'pdf_set_metadata',
            'Set PDF metadata fields (title, author, subject, keywords) via native apply_ops.',
            'write',
            {
              type: 'object',
              additionalProperties: false,
              properties: {
                title: { type: 'string' },
                author: { type: 'string' },
                subject: { type: 'string' },
                keywords: { type: 'string' },
              },
            },
          ),
          effect: 'write',
        },
        prepare: (input, request) => {
          const args = object(input)
          const fields = ['title', 'author', 'subject', 'keywords'] as const
          const nextMeta: Record<string, string> = { ...deps.api().metadata() }
          let hasField = false
          for (const key of fields) {
            if (args[key] !== undefined) {
              if (typeof args[key] !== 'string') {
                fail('INVALID_ARGUMENT', `${key} must be a string`)
              }
              nextMeta[key] = (args[key] as string).trim()
              hasField = true
            }
          }
          if (!hasField) {
            fail(
              'INVALID_ARGUMENT',
              'Provide at least one metadata field (title, author, subject, keywords)',
            )
          }
          return prepareOps({ ops: [{ op: 'setMetadata', metadata: nextMeta }] }, request)
        },
        commit: commitPreparedOps,
      },
      ...noteTools,
    ],
  })
  return Object.assign(
    async (request: AgentWorkspaceRequest) => {
      const input = request.params.input
      if (
        input &&
        typeof input === 'object' &&
        !Array.isArray(input) &&
        Object.hasOwn(input, 'referenceOnly')
      ) {
        const args = input as Record<string, unknown>
        if (disposed) fail('DOCUMENT_CLOSED', 'Live editor authority has been disposed')
        if (
          request.method !== 'snapshot' ||
          request.binding.kind !== 'pdf' ||
          request.guard ||
          args.referenceOnly !== true ||
          typeof args.focusToken !== 'string' ||
          Object.keys(args).some((key) => key !== 'referenceOnly' && key !== 'focusToken')
        )
          fail('INVALID_ARGUMENT', 'Invalid PDF selection reference request')
        if (!focus) fail('CAPABILITY_UNSUPPORTED', 'The PDF selection authority is unavailable')
        const revision = currentRevision()
        const captured = focus.reference(request, args.focusToken, revision)
        const selectionQuote = pdfSelectionQuote(
          captured.selection,
          captured.pageOrder,
          (page) => !!deps.hasPendingRedaction?.(page),
        )
        if (!selectionQuote) fail('FOCUS_REQUIRED', 'The PDF selection reference is unavailable')
        return { revision, value: { selectionQuote } }
      }
      if (
        request.method === 'apply' &&
        deps.api().readOnly() &&
        request.params.tool !== 'pdf_goto_page'
      )
        fail('CAPABILITY_DENIED', 'PDF document is read-only')
      let result
      try {
        result = await handler(request)
      } catch (error) {
        if (
          error instanceof AgentWorkspaceAuthorityError &&
          error.sideEffect === 'none' &&
          (error.code === 'REVISION_CONFLICT' || error.code === 'INVALID_ARGUMENT') &&
          !error.message.includes('geometryRevision=')
        )
          throw new AgentWorkspaceAuthorityError(
            error.code,
            `${error.message.slice(error.code.length + 2)}; ${details()}`,
            'none',
            currentRevision(),
          )
        throw error
      }
      if (request.method === 'fence') focus?.release(request)
      return result
    },
    {
      currentRevision,
      captureFocus: (selection?: PdfFocusSelection) => focus?.capture(currentRevision(), selection),
      dispose() {
        disposed = true
        handler.dispose()
        focus?.dispose()
      },
    },
  )
}
