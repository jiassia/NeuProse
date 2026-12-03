import {
  AgentWorkspaceAuthorityError,
  type AgentWorkspaceRequest,
} from '@neuprose/electron-utils/agent-workspace-wire'

export interface SheetsFocusRange {
  sheetId: string
  rowStart: number
  rowEnd: number
  columnStart: number
  columnEnd: number
}
export interface SheetsFocusState {
  workbookId: string
  structureRevision: string
  attentionSheetId: string

  selection: SheetsFocusRange | null
  selectionLabel?: string | undefined
  selectionExcerpt?: string | undefined
}
export interface CapturedSheetsFocus {
  kind: 'workbook' | 'range'

  limitToFocus: boolean
  workbookId: string
  structureRevision: string
  attentionSheetId: string
  range: SheetsFocusRange | null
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
function freeze(state: SheetsFocusState): CapturedSheetsFocus {
  if (!state.workbookId || !state.structureRevision || !state.attentionSheetId)
    fail('DOCUMENT_NOT_READY', 'Workbook focus is not available.')
  const range = state.selection
  if (
    range &&
    (!range.sheetId ||
      ![range.rowStart, range.rowEnd, range.columnStart, range.columnEnd].every(
        Number.isSafeInteger,
      ) ||
      range.rowStart < 0 ||
      range.columnStart < 0 ||
      range.rowEnd <= range.rowStart ||
      range.columnEnd <= range.columnStart ||
      range.rowEnd > 1048576 ||
      range.columnEnd > 16384)
  )
    fail('INVALID_ARGUMENT', 'Workbook selection cannot identify a stable native range.')
  return Object.freeze({
    kind: range ? 'range' : 'workbook',
    limitToFocus: false,
    workbookId: state.workbookId,
    structureRevision: state.structureRevision,
    attentionSheetId: range?.sheetId ?? state.attentionSheetId,
    range: range ? Object.freeze({ ...range }) : null,
  })
}

export function createSheetsLiveFocus(
  read: () => SheetsFocusState,
  now: () => number = Date.now,
  revision?: () => string,
) {
  let binding: string | undefined
  const tokens = new Map<
    string,
    { binding?: string | undefined; focus: CapturedSheetsFocus; expires: number; revision?: string | undefined; label?: string | undefined; excerpt?: string | undefined; runId?: string }
  >()
  const runs = new Map<string, { binding: string; focus: CapturedSheetsFocus }>()
  function observe(request: AgentWorkspaceRequest) {
    const next = bindingKey(request)
    if (binding && binding !== next) {
      tokens.clear()
      runs.clear()
    }
    binding = next
    return next
  }
  function capture(explicit?: Pick<SheetsFocusState, 'selection' | 'selectionLabel' | 'selectionExcerpt'>): string {
    for (const [token, record] of tokens)
      if (!record.runId && record.expires <= now()) tokens.delete(token)
    if (tokens.size >= 64) fail('BUDGET_EXCEEDED', 'Too many unconsumed workbook focus captures.')
    const token = crypto.randomUUID()
    const state = { ...read(), ...explicit }
    tokens.set(token, { binding, focus: freeze(state), expires: now() + 15 * 60_000, revision: revision?.(), label: state.selectionLabel, excerpt: state.selectionExcerpt })
    return token
  }
  function reference(request: AgentWorkspaceRequest): { focus: CapturedSheetsFocus; label?: string | undefined; excerpt?: string | undefined } {
    const currentBinding = observe(request)
    const input = request.params.input as { focusToken?: unknown } | undefined
    if (typeof input?.focusToken !== 'string')
      fail('INVALID_ARGUMENT', 'A captured workbook focus token is required.')
    const captured = tokens.get(input.focusToken)
    if (!captured || captured.expires <= now())
      fail('FOCUS_TOKEN_EXPIRED', 'The workbook selection capture expired.')
    const current = read()
    if ((captured.binding && captured.binding !== currentBinding) || captured.focus.workbookId !== current.workbookId)
      fail('CAPABILITY_DENIED', 'Workbook selection belongs to another document binding.')
    if (captured.focus.structureRevision !== current.structureRevision || (revision && captured.revision !== revision()))
      fail('REVISION_CONFLICT', 'Workbook changed after the selection was captured.')
    captured.binding = currentBinding
    return { focus: captured.focus, label: captured.label, excerpt: captured.excerpt }
  }
  function resolve(request: AgentWorkspaceRequest): CapturedSheetsFocus {
    const currentBinding = observe(request),
      runId = request.guard?.runId
    const input = request.params.input as
      | { focusToken?: unknown; limitToFocus?: unknown }
      | undefined
    const token = request.method === 'snapshot' ? input?.focusToken : undefined
    if (token !== undefined && (typeof token !== 'string' || !runId))
      fail('CAPABILITY_DENIED', 'A captured workbook focus requires a host-bound run.')
    const limitToFocus = request.method === 'snapshot' && input?.limitToFocus === true
    if (
      request.method === 'snapshot' &&
      input?.limitToFocus !== undefined &&
      (typeof input.limitToFocus !== 'boolean' || !runId)
    )
      fail('CAPABILITY_DENIED', 'A workbook write constraint requires a host-bound run.')
    const current = read()
    const existing = runId ? runs.get(runId) : undefined
    if (existing) {
      if (existing.binding !== currentBinding || existing.focus.workbookId !== current.workbookId)
        fail('CAPABILITY_DENIED', 'Workbook run focus belongs to an old document binding.')
      if (typeof token === 'string' && tokens.get(token)?.runId !== runId)
        fail('CAPABILITY_DENIED', 'A running task cannot replace its captured workbook scope.')
      return existing.focus
    }
    let focus: CapturedSheetsFocus
    if (typeof token === 'string') {
      const captured = tokens.get(token)
      if (!captured || captured.expires <= now())
        fail('FOCUS_TOKEN_EXPIRED', 'The workbook selection capture expired; send the task again.')
      if (
        (captured.binding && captured.binding !== currentBinding) ||
        captured.focus.workbookId !== current.workbookId ||
        (captured.runId && captured.runId !== runId)
      )
        fail('CAPABILITY_DENIED', 'Workbook selection capture belongs to another document or run.')
      captured.binding = currentBinding
      if (limitToFocus && captured.focus.structureRevision !== current.structureRevision)
        fail('REVISION_CONFLICT', 'Worksheet structure changed after the Send selection capture.')
      focus = captured.focus
    } else {

      focus = freeze(runId ? { ...current, selection: null } : current)
    }
    if (limitToFocus && !focus.range)
      fail('FOCUS_REQUIRED', 'A selection-only workbook task requires a captured native range.')
    focus = Object.freeze({ ...focus, limitToFocus })
    if (runId) {
      if (runs.size >= 128) fail('BUDGET_EXCEEDED', 'Too many active workbook task scopes.')
      runs.set(runId, { binding: currentBinding, focus })
      if (typeof token === 'string') tokens.get(token)!.runId = runId
    }
    return focus
  }
  function assertWrite(
    range: SheetsFocusRange & { structureRevision: string },
    request: AgentWorkspaceRequest,
  ) {
    const focus = resolve(request),
      current = read()
    if (!focus.limitToFocus) return
    if (
      focus.structureRevision !== current.structureRevision ||
      range.structureRevision !== focus.structureRevision
    )
      fail('REVISION_CONFLICT', `The captured worksheet range no longer has the same structure; current structureRevision=${current.structureRevision}. Capture a new Send selection before writing.`)
    const allowed = focus.range!
    if (
      range.sheetId !== allowed.sheetId ||
      range.rowStart < allowed.rowStart ||
      range.rowEnd > allowed.rowEnd ||
      range.columnStart < allowed.columnStart ||
      range.columnEnd > allowed.columnEnd
    )
      fail('CAPABILITY_DENIED', 'The proposed cells extend outside the Send selection scope.')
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
    assertWrite,
    release,
    dispose() {
      tokens.clear()
      runs.clear()
      binding = undefined
    },
  }
}
