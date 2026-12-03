import {
  AgentWorkspaceAuthorityError,
  type AgentWorkspaceRequest,
} from '../../../../../packages/electron-utils/src/agent-workspace-wire'

export const PDF_FOCUS_TTL_MS = 15 * 60_000

export type PdfFocusRect = readonly [number, number, number, number]
export interface PdfFocusSelection {
  text: string
  pages: readonly { pageIndex: number; rects: readonly PdfFocusRect[] }[]
}
export interface PdfFocusState {
  documentKey: string
  pageOrder: readonly number[]
  currentPageIndex: number

  focusGeometryDigest: string
  selection: PdfFocusSelection | null
}
export interface CapturedPdfFocus {
  kind: 'document' | 'selection'

  limitToFocus: boolean
  documentKey: string
  pageOrder: readonly number[]
  attentionPageIndex: number
  focusGeometryDigest: string
  selection: PdfFocusSelection | null
}
function fail(code: string, message: string): never {
  throw new AgentWorkspaceAuthorityError(code, message)
}
const bindingKey = (request: AgentWorkspaceRequest) =>
  JSON.stringify([
    request.binding.documentId,
    request.binding.workspaceId,
    request.binding.hostEpoch,
  ])
function validRect(rect: readonly number[]) {
  return (
    rect.length === 4 && rect.every(Number.isFinite) && rect[0]! < rect[2]! && rect[1]! < rect[3]!
  )
}
function freeze(state: PdfFocusState, limitToFocus = false): CapturedPdfFocus {
  if (
    !state.documentKey ||
    !state.focusGeometryDigest ||
    !state.pageOrder.length ||
    state.pageOrder.some((index) => !Number.isSafeInteger(index) || index < 0) ||
    new Set(state.pageOrder).size !== state.pageOrder.length
  )
    fail('DOCUMENT_NOT_READY', 'PDF focus has no stable native page mapping.')
  const candidate = state.selection
  const validSelection =
    !!candidate &&
    !!candidate.text.trim() &&
    candidate.pages.length > 0 &&
    !candidate.pages.some(
      (page) =>
        !state.pageOrder.includes(page.pageIndex) ||
        !page.rects.length ||
        page.rects.some((rect) => !validRect(rect)),
    ) &&
    new Set(candidate.pages.map((page) => page.pageIndex)).size === candidate.pages.length
  if (limitToFocus && !validSelection)
    fail(
      'FOCUS_REQUIRED',
      'A task limited to the PDF selection requires exact native selection geometry.',
    )

  const selection = candidate?.text.trim()
    ? validSelection
      ? candidate
      : { text: candidate.text, pages: [] }
    : null
  const frozen = selection
    ? Object.freeze({
        text: selection.text,
        pages: Object.freeze(
          selection.pages.map((page) =>
            Object.freeze({
              pageIndex: page.pageIndex,
              rects: Object.freeze(
                page.rects.map((rect) => Object.freeze([...rect]) as PdfFocusRect),
              ),
            }),
          ),
        ),
      })
    : null
  return Object.freeze({
    kind: frozen ? 'selection' : 'document',
    limitToFocus,
    documentKey: state.documentKey,
    pageOrder: Object.freeze([...state.pageOrder]),
    attentionPageIndex:
      frozen?.pages[0]?.pageIndex ??
      (state.pageOrder.includes(state.currentPageIndex)
        ? state.currentPageIndex
        : state.pageOrder[0]!),
    focusGeometryDigest: state.focusGeometryDigest,
    selection: frozen,
  })
}

export function createPdfLiveFocus(read: () => PdfFocusState, now: () => number = Date.now) {
  let binding: string | undefined
  const tokens = new Map<
    string,
    { binding: string; focus: CapturedPdfFocus; expires: number; revision?: string; runId?: string }
  >()
  const runs = new Map<string, { binding: string; focus: CapturedPdfFocus }>()
  function observe(request: AgentWorkspaceRequest) {
    const next = bindingKey(request)
    if (binding && binding !== next) {
      tokens.clear()
      runs.clear()
    }
    binding = next
    return next
  }
  function capture(revision?: string, selection?: PdfFocusSelection): string {
    if (!binding) fail('DOCUMENT_NOT_READY', 'Read the live PDF context before sending a task.')
    for (const [token, record] of tokens)
      if (!record.runId && record.expires <= now()) tokens.delete(token)
    if (tokens.size >= 64) fail('BUDGET_EXCEEDED', 'Too many unconsumed PDF focus captures.')
    const token = crypto.randomUUID()
    const current = read()
    tokens.set(token, { binding, focus: freeze(selection ? { ...current, selection } : current), expires: now() + PDF_FOCUS_TTL_MS, revision })
    return token
  }

  function reference(
    request: AgentWorkspaceRequest,
    token: string,
    revision: string,
  ): CapturedPdfFocus {
    const currentBinding = bindingKey(request)
    if (!binding || binding !== currentBinding)
      fail('HOST_EPOCH_STALE', 'The PDF selection belongs to another document binding.')
    const captured = tokens.get(token)
    if (!captured || captured.expires <= now())
      fail('FOCUS_TOKEN_EXPIRED', 'The PDF selection capture expired; send the task again.')
    const current = read()
    if (captured.binding !== currentBinding || captured.focus.documentKey !== current.documentKey)
      fail('CAPABILITY_DENIED', 'PDF selection capture belongs to another document.')
    if (
      captured.revision !== revision ||
      captured.focus.focusGeometryDigest !== current.focusGeometryDigest
    )
      fail('REVISION_CONFLICT', 'The PDF changed after the selection was captured.')
    return captured.focus
  }
  function resolve(request: AgentWorkspaceRequest): CapturedPdfFocus {
    const currentBinding = observe(request),
      runId = request.guard?.runId
    const input = request.params.input as
      { focusToken?: unknown; limitToFocus?: unknown } | undefined
    const token = request.method === 'snapshot' ? input?.focusToken : undefined
    const requestedLimit = request.method === 'snapshot' ? input?.limitToFocus : undefined
    if (requestedLimit !== undefined && (typeof requestedLimit !== 'boolean' || !runId))
      fail(
        'CAPABILITY_DENIED',
        'Only a host-bound first PDF run snapshot can set its selection write boundary.',
      )
    if (token !== undefined && (typeof token !== 'string' || !runId))
      fail('CAPABILITY_DENIED', 'A captured PDF focus requires a host-bound run.')
    const current = read()
    const existing = runId ? runs.get(runId) : undefined
    if (existing) {
      if (existing.binding !== currentBinding || existing.focus.documentKey !== current.documentKey)
        fail('CAPABILITY_DENIED', 'PDF run focus belongs to an old document binding.')
      if (typeof token === 'string' && tokens.get(token)?.runId !== runId)
        fail('CAPABILITY_DENIED', 'A running task cannot replace its captured PDF scope.')
      if (requestedLimit !== undefined && requestedLimit !== existing.focus.limitToFocus)
        fail(
          'CAPABILITY_DENIED',
          'A running PDF task cannot replace its initial selection write boundary.',
        )
      return existing.focus
    }
    let focus: CapturedPdfFocus
    if (typeof token === 'string') {
      const captured = tokens.get(token)
      if (!captured || captured.expires <= now())
        fail('FOCUS_TOKEN_EXPIRED', 'The PDF selection capture expired; send the task again.')
      if (
        captured.binding !== currentBinding ||
        captured.focus.documentKey !== current.documentKey ||
        (captured.runId && captured.runId !== runId)
      )
        fail('CAPABILITY_DENIED', 'PDF selection capture belongs to another document or run.')
      focus = freeze(
        {
          ...captured.focus,
          currentPageIndex: captured.focus.attentionPageIndex,
        },
        requestedLimit === true,
      )
      if (requestedLimit === true && captured.focus.focusGeometryDigest !== current.focusGeometryDigest)
        fail('REVISION_CONFLICT', 'PDF page geometry changed after the Send selection capture.')
      captured.runId = runId!
    } else {
      focus = freeze(
        runId && requestedLimit !== true ? { ...current, selection: null } : current,
        requestedLimit === true,
      )
    }
    if (runId) {
      if (runs.size >= 128) fail('BUDGET_EXCEEDED', 'Too many active PDF task scopes.')
      runs.set(runId, { binding: currentBinding, focus })
    }
    return focus
  }
  function selectedGeometry(request: AgentWorkspaceRequest) {
    const focus = resolve(request)
    if (focus.limitToFocus && focus.focusGeometryDigest !== read().focusGeometryDigest)
      fail(
        'REVISION_CONFLICT',
        'The selected PDF geometry changed; the old scope cannot be remapped automatically.',
      )
    return focus
  }
  function assertPage(pageIndex: number, request: AgentWorkspaceRequest) {
    const focus = selectedGeometry(request)
    if (!Number.isSafeInteger(pageIndex) || !read().pageOrder.includes(pageIndex))
      fail('INVALID_ARGUMENT', 'The stable PDF page no longer exists.')
    if (
      focus.limitToFocus &&
      focus.selection &&
      !focus.selection.pages.some((page) => page.pageIndex === pageIndex)
    )
      fail(
        'CAPABILITY_DENIED',
        'The proposed PDF write addresses another page outside the Send selection.',
      )
  }
  function assertPoint(
    pageIndex: number,
    point: readonly [number, number],
    request: AgentWorkspaceRequest,
  ) {
    assertPage(pageIndex, request)
    if (point.length !== 2 || !point.every(Number.isFinite))
      fail('INVALID_ARGUMENT', 'PDF write requires a finite native PDF point.')
    const focus = selectedGeometry(request)
    if (
      focus.limitToFocus &&
      focus.selection &&
      !focus.selection.pages
        .find((page) => page.pageIndex === pageIndex)
        ?.rects.some(
          (rect) =>
            point[0] >= rect[0] &&
            point[0] <= rect[2] &&
            point[1] >= rect[1] &&
            point[1] <= rect[3],
        )
    )
      fail('CAPABILITY_DENIED', 'The PDF write anchor lies outside the Send selection geometry.')
  }
  function assertRect(pageIndex: number, rect: PdfFocusRect, request: AgentWorkspaceRequest) {
    assertPage(pageIndex, request)
    if (!validRect(rect))
      fail('INVALID_ARGUMENT', 'PDF write requires a finite native PDF rectangle.')
    const focus = selectedGeometry(request)
    if (
      focus.limitToFocus &&
      focus.selection &&
      !focus.selection.pages
        .find((page) => page.pageIndex === pageIndex)
        ?.rects.some(
          (allowed) =>
            rect[0] >= allowed[0] &&
            rect[1] >= allowed[1] &&
            rect[2] <= allowed[2] &&
            rect[3] <= allowed[3],
        )
    )
      fail(
        'CAPABILITY_DENIED',
        'The proposed PDF write extends outside the Send selection geometry.',
      )
  }
  function requireWholeDocument(request: AgentWorkspaceRequest) {
    if (resolve(request).limitToFocus)
      fail(
        'CAPABILITY_DENIED',
        'This PDF operation changes content outside the selected text. A whole-document task is required.',
      )
  }
  function release(request: AgentWorkspaceRequest) {
    const runId = request.guard?.runId
    if (!runId) return
    runs.delete(runId)
    for (const [token, record] of tokens) if (record.runId === runId) tokens.delete(token)
  }
  return {
    capture,
    reference,
    resolve,
    assertPage,
    assertPoint,
    assertRect,
    requireWholeDocument,
    release,
    dispose() {
      tokens.clear()
      runs.clear()
      binding = undefined
    },
  }
}
