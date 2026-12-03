import {
  elementCNvPrId,
  elementDurableId,
  groupChildDurableId,
  slideDurableId,
  type Slide,
  type SlideElement,
} from '@neuprose/pptx-engine'
import type { Session } from './session-state'
import { AgentWorkspaceAuthorityError } from '../../../../packages/electron-utils/src/agent-workspace-wire'

export interface SlidesFocusCapture {
  token: string
  partPath: string
  selectedIds: string[]
  selectionOnly?: boolean
  selectionText?: string
  selectionExcerpt?: string
}
export interface SlidesAttention {
  readonly kind: 'whole-deck' | 'slide'
  readonly limitToFocus: boolean
  readonly selectionOnly: boolean
  readonly selectedIds: readonly string[]
  readonly selectedRuntimeIds: readonly string[]
  readonly slideIndex?: number
  readonly slideId?: string
  readonly partPath?: string

  readonly unavailable?: true
}
type ViewSessionResolver = (wcId: number) => Session | undefined
type Focus = {
  token: string
  owner: number
  ownerReleased: boolean
  session: Session
  slideId: string
  partPath: string
  selectedIds: readonly string[]
  selectionOnly: boolean
  selectionText?: string | undefined
  selectionExcerpt?: string | undefined
  revision?: string | undefined
  expires: number
}
type Binding = { session: Session; focus?: Focus; limitToFocus: boolean }
const LIMIT = 128,
  TTL = 5 * 60_000
const UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[1-8][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i
function fail(code: string, message: string): never {
  throw new AgentWorkspaceAuthorityError(code, message)
}
function viewId(value: number): void {
  if (!Number.isSafeInteger(value) || value < 1)
    fail('INVALID_ARGUMENT', 'A trusted Slides view identity is required')
}
function runId(value: string): void {
  if (typeof value !== 'string' || !value || value.length > 512)
    fail('INVALID_ARGUMENT', 'A bounded trusted Slides run identity is required')
}
function nativeElements(slide: Slide): Array<{ element: SlideElement; durableId: string | null }> {
  const found: Array<{ element: SlideElement; durableId: string | null }> = []
  const visit = (elements: readonly SlideElement[], parent?: SlideElement) => {
    for (const element of elements) {
      found.push({
        element,
        durableId: parent ? groupChildDurableId(parent, element) : elementDurableId(element),
      })
      if (element.type === 'group') visit(element.children, element)
    }
  }
  visit(slide.elements)
  return found
}

export function createSlidesFocusStore(
  currentSession: () => Session | undefined,
  resolveViewSession?: ViewSessionResolver,
) {
  const tokens = new Map<string, Focus>(),
    runs = new Map<string, Binding>(),
    knownViews = new Map<number, Session>()
  const session = () =>
    currentSession() ?? fail('HANDLE_STALE', 'The original presentation Session is unavailable')
  const hasRun = (focus: Focus) => [...runs.values()].some((binding) => binding.focus === focus)
  const prune = () => {
    for (const [token, focus] of tokens)
      if (focus.expires <= Date.now() && !hasRun(focus)) tokens.delete(token)
  }
  const assertView = (wcId: number | undefined, live: Session) => {
    if (wcId === undefined) return
    viewId(wcId)
    if ((resolveViewSession ? resolveViewSession(wcId) : knownViews.get(wcId)) !== live)
      fail('CAPABILITY_DENIED', 'The Slides view does not belong to this presentation Session')
  }
  const readBinding = (binding: Binding, allowUnavailable = false): SlidesAttention => {
    const live = session()
    if (binding.session !== live)
      fail('HANDLE_STALE', 'Send attention belongs to a replaced presentation Session')
    const focus = binding.focus
    if (!focus)
      return Object.freeze({
        kind: 'whole-deck',
        limitToFocus: false,
        selectionOnly: false,
        selectedIds: Object.freeze([]),
        selectedRuntimeIds: Object.freeze([]),
      })
    const slides = live.opened.deck.slides
    const unavailable = (): SlidesAttention =>
      Object.freeze({
        kind: 'slide',
        limitToFocus: false,
        selectionOnly: false,
        slideId: focus.slideId,
        partPath: focus.partPath,
        selectedIds: Object.freeze([...focus.selectedIds]),
        selectedRuntimeIds: Object.freeze([]),
        unavailable: true,
      })
    const matches = slides.filter(
      (slide) => slideDurableId(slide) === focus.slideId && slide.path === focus.partPath,
    )
    if (matches.length !== 1 && allowUnavailable && !binding.limitToFocus) return unavailable()
    if (matches.length !== 1)
      fail('HANDLE_STALE', 'The original Send slide was deleted or has ambiguous native identity')
    const slide = matches[0]!,
      elements = nativeElements(slide),
      runtimeIds: string[] = []
    for (const selectedId of focus.selectedIds) {
      const found = elements.filter(
        (item) => item.durableId === selectedId || elementCNvPrId(item.element) === selectedId,
      )
      if (found.length !== 1 && allowUnavailable && !binding.limitToFocus) return unavailable()
      if (found.length !== 1)
        fail(
          'HANDLE_STALE',
          'An originally selected element was deleted or has ambiguous native identity',
        )
      runtimeIds.push(found[0]!.element.id)
    }
    return Object.freeze({
      kind: 'slide',
      limitToFocus: binding.limitToFocus,
      selectionOnly: binding.limitToFocus,
      slideIndex: slides.indexOf(slide),
      slideId: focus.slideId,
      partPath: slide.path,
      selectedIds: Object.freeze([...focus.selectedIds]),
      selectedRuntimeIds: Object.freeze(runtimeIds),
    })
  }
  const read = (id: string, allowUnavailable = false): SlidesAttention => {
    runId(id)
    return readBinding(runs.get(id) ?? fail('HANDLE_STALE', 'The Slides run has no retained Send attention'), allowUnavailable)
  }
  const reset = () => {
    tokens.clear()
    runs.clear()
    knownViews.clear()
  }
  return {
    capture(wcId: number, payload: SlidesFocusCapture, revision?: string): string {
      viewId(wcId)
      const live = session()
      if (resolveViewSession && resolveViewSession(wcId) !== live)
        fail('CAPABILITY_DENIED', 'The Slides sender belongs to another Session')
      if (
        !payload ||
        typeof payload !== 'object' ||
        Object.keys(payload).some(
          (key) => !['token', 'partPath', 'selectedIds', 'selectionOnly', 'selectionText', 'selectionExcerpt'].includes(key),
        ) ||
        typeof payload.token !== 'string' ||
        payload.token.length > 128 ||
        !UUID.test(payload.token) ||
        typeof payload.partPath !== 'string' ||
        !payload.partPath ||
        payload.partPath.length > 1024 ||
        !Array.isArray(payload.selectedIds) ||
        payload.selectedIds.length > LIMIT ||
        payload.selectedIds.some((id) => typeof id !== 'string' || !id || id.length > 512) ||
        new Set(payload.selectedIds).size !== payload.selectedIds.length ||
        (payload.selectionOnly !== undefined && typeof payload.selectionOnly !== 'boolean') ||
        (payload.selectionText !== undefined && (typeof payload.selectionText !== 'string' || payload.selectionText.length > 32100 || payload.selectedIds.length !== 1)) ||
        (payload.selectionExcerpt !== undefined && (typeof payload.selectionExcerpt !== 'string' || payload.selectionExcerpt.length > 32100 || !payload.selectedIds.length))
      )
        fail('INVALID_ARGUMENT', 'Invalid Slides Send focus payload')
      const slides = live.opened.deck.slides.filter((slide) => slide.path === payload.partPath)
      if (slides.length !== 1)
        fail('CAPABILITY_DENIED', 'Send focus must identify an actual native presentation slide')
      const slide = slides[0]!,
        elements = nativeElements(slide),
        selectedIds: string[] = []
      for (const id of payload.selectedIds) {
        const matches = elements.filter((item) => item.element.id === id)
        if (matches.length !== 1)
          fail(
            'CAPABILITY_DENIED',
            'A selected runtime element does not belong to the captured slide',
          )
        const durableId = matches[0]!.durableId
        if (!durableId)
          fail('CAPABILITY_UNSUPPORTED', 'A selected native element has no durable identity')
        if (selectedIds.includes(durableId))
          fail('CAPABILITY_DENIED', 'Selected native elements have ambiguous durable identities')
        selectedIds.push(durableId)
      }
      prune()
      if (tokens.has(payload.token))
        fail('CAPABILITY_DENIED', 'A Send focus token cannot be redirected or reused')
      if (tokens.size >= LIMIT) fail('PAYLOAD_LIMIT', 'Too many retained Slides Send focus tokens')
      knownViews.set(wcId, live)
      tokens.set(payload.token, {
        token: payload.token,
        owner: wcId,
        ownerReleased: false,
        session: live,
        slideId: slideDurableId(slide),
        partPath: slide.path,
        selectedIds: Object.freeze(selectedIds),
        selectionOnly: payload.selectionOnly === true,
        selectionText: payload.selectionText,
        selectionExcerpt: payload.selectionExcerpt,
        revision,
        expires: Date.now() + TTL,
      })
      return payload.token
    },
    reference(token: string, revision: string): { attention: SlidesAttention; selectionText?: string | undefined; selectionExcerpt?: string | undefined } {
      const live = session()
      if (typeof token !== 'string' || !UUID.test(token))
        fail('INVALID_ARGUMENT', 'A valid Send focus token is required')
      const focus = tokens.get(token)
      if (!focus || focus.session !== live || focus.expires <= Date.now() || focus.ownerReleased)
        fail('HANDLE_STALE', 'Send focus expired, its view closed, or its presentation Session changed')
      assertView(focus.owner, live)
      if (!focus.revision || focus.revision !== revision)
        fail('REVISION_CONFLICT', 'Presentation changed after the selection was captured')
      return { attention: readBinding({ session: live, focus, limitToFocus: false }), selectionText: focus.selectionText, selectionExcerpt: focus.selectionExcerpt }
    },
    bind(
      wcId: number | undefined,
      id: string,
      token?: string,
      limitToFocus?: boolean,
    ): SlidesAttention {
      runId(id)
      const live = session()
      assertView(wcId, live)
      const existing = runs.get(id)
      if (existing) {
        if (token !== undefined && token !== existing.focus?.token)
          fail('CAPABILITY_DENIED', 'A Slides run cannot redirect its original Send attention')
        return read(id)
      }
      if (runs.size >= LIMIT) fail('PAYLOAD_LIMIT', 'Too many active Slides attention bindings')
      if (limitToFocus !== undefined && typeof limitToFocus !== 'boolean')
        fail('INVALID_ARGUMENT', 'limitToFocus requires a trusted boolean')
      let focus: Focus | undefined
      if (token !== undefined) {
        if (typeof token !== 'string' || !UUID.test(token))
          fail('INVALID_ARGUMENT', 'A valid Send focus token is required')
        focus = tokens.get(token)
        if (!focus || focus.session !== live || focus.expires <= Date.now() || focus.ownerReleased)
          fail(
            'HANDLE_STALE',
            'Send focus expired, its view closed, or its presentation Session changed',
          )
      }
      if (limitToFocus && !focus?.selectedIds.length)
        fail(
          'FOCUS_REQUIRED',
          'Limiting this Slides run requires explicitly selected native elements at Send',
        )
      runs.set(id, { session: live, focus, limitToFocus: limitToFocus === true })
      try {
        return read(id)
      } catch (error) {
        runs.delete(id)
        throw error
      }
    },
    read,
    has: (id: string) => runs.has(id),
    fence(id: string) {
      runId(id)
      const focus = runs.get(id)?.focus
      runs.delete(id)
      if (focus && !hasRun(focus)) tokens.delete(focus.token)
    },
    releaseView(wcId: number) {
      viewId(wcId)
      knownViews.delete(wcId)
      for (const [token, focus] of tokens)
        if (focus.owner === wcId) {
          focus.ownerReleased = true
          if (!hasRun(focus)) tokens.delete(token)
        }
    },
    reset,
    clear: reset,
    configureViews(resolver: ViewSessionResolver) {
      resolveViewSession = resolver
    },
  }
}
export type SlidesFocusStore = ReturnType<typeof createSlidesFocusStore>
const shared = new WeakMap<Session, SlidesFocusStore>()

export function getSlidesFocusStore(
  session: Session,
  resolveViewSession?: ViewSessionResolver,
): SlidesFocusStore {
  let store = shared.get(session)
  if (!store) {
    store = createSlidesFocusStore(() => session, resolveViewSession)
    shared.set(session, store)
  } else if (resolveViewSession) store.configureViews(resolveViewSession)
  return store
}
