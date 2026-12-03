import { ChangeSet, type TokenEncoder } from '@tiptap/pm/changeset'
import { DOMSerializer, type Mark, type Node as PmNode, type Slice } from '@tiptap/pm/model'
import { StepMap } from '@tiptap/pm/transform'
import { Plugin, PluginKey, type EditorState, type Transaction } from '@tiptap/pm/state'
import { Decoration, DecorationSet, type EditorView } from '@tiptap/pm/view'

export interface AiReviewRange {
  readonly from: number
  readonly to: number
}

export interface AiReviewChange {
  readonly from: number
  readonly to: number

  readonly before: Slice
}

export type AiReviewPhase = 'idle' | 'armed' | 'review' | 'settling'
export type AiReviewReason = 'keep' | 'edit' | 'revert' | 'superseded' | 'abandoned'

export interface AiReviewArmMeta {
  readonly runId?: string | undefined
  readonly operationId?: string | undefined
  readonly summary?: string | undefined
}

export interface AiReviewState {
  readonly phase: AiReviewPhase
  readonly reviewId?: string | undefined
  readonly callId?: string | undefined
  readonly runId?: string | undefined
  readonly operationId?: string | undefined
  readonly summary?: string | undefined
  readonly replace: boolean
  readonly replaceRange?: AiReviewRange | undefined
  readonly committedAt: number
  readonly changes: readonly AiReviewChange[]
  /** 不可变的编辑前快照，仅用于当前审阅的对比与精确恢复。 */
  readonly originalDoc?: PmNode | undefined
  readonly comparing: boolean
  readonly highlightEnabled: boolean
  readonly runActive: boolean
  readonly reason?: AiReviewReason | undefined
}

export type AiReviewCommand =
  | {
      readonly type: 'arm'
      readonly callId: string
      readonly replace: boolean
      readonly replaceRange?: AiReviewRange | undefined
      readonly meta?: AiReviewArmMeta | undefined
    }
  | { readonly type: 'disarm' }
  | { readonly type: 'keep' }
  | { readonly type: 'revert' }
  | { readonly type: 'compare'; readonly on: boolean }
  | { readonly type: 'set-highlight'; readonly enabled: boolean }
  | { readonly type: 'set-run-active'; readonly active: boolean }
  | { readonly type: 'settled' }

export interface AiChangeEventDetail {
  readonly phase: AiReviewPhase | 'stream-start' | 'stream-progress' | 'stream-end'
  readonly reviewId?: string | undefined
  readonly callId?: string | undefined
  readonly runId?: string | undefined
  readonly operationId?: string | undefined
  readonly summary?: string | undefined
  readonly reason?: AiReviewReason | undefined
  readonly ranges?: readonly AiReviewRange[] | undefined
  readonly replace?: boolean | undefined
  readonly chars?: number | undefined
  readonly at: number
}

export interface AiReviewHighlightChangeDetail {
  readonly enabled: boolean
  readonly at: number
}

export const AI_REVIEW_KEY = new PluginKey<AiReviewState>('neuprose-ai-review')
export const AI_CHANGE_EVENT = 'neuprose:ai-change'
export const AI_REVIEW_HIGHLIGHT_STORAGE_KEY = 'neuprose:show-ai-changes'
export const AI_REVIEW_HIGHLIGHT_EVENT = 'neuprose:ai-review-highlight-change'

export const AI_REVIEW_COMMIT_WINDOW_MS = 1500
export const AI_REVIEW_SETTLE_MS = 600
export const AI_REVIEW_VISIBLE_MS = 1300

let memoryHighlightEnabled = true
let reviewSequence = 0
const fallbackHighlightListeners = new Set<(enabled: boolean) => void>()

function parseStoredHighlightFlag(raw: string | null): boolean {
  if (raw === null) return true
  if (raw === 'false' || raw === '0') return false
  if (raw === 'true' || raw === '1') return true
  return true
}

function syncDocumentHighlightAttr(enabled: boolean): void {
  if (typeof document !== 'undefined' && document.documentElement) {
    document.documentElement.dataset.aiReviewHighlight = enabled ? 'on' : 'off'
  }
}

export function getAiReviewHighlightEnabled(): boolean {
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      return parseStoredHighlightFlag(
        window.localStorage.getItem(AI_REVIEW_HIGHLIGHT_STORAGE_KEY),
      )
    }
  } catch {
    return memoryHighlightEnabled
  }
  return memoryHighlightEnabled
}

export function setAiReviewHighlightEnabled(enabled: boolean): void {
  const next = Boolean(enabled)
  const prev = getAiReviewHighlightEnabled()
  memoryHighlightEnabled = next
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      window.localStorage.setItem(AI_REVIEW_HIGHLIGHT_STORAGE_KEY, next ? 'true' : 'false')
    }
  } catch {

  }
  syncDocumentHighlightAttr(next)
  if (prev === next) return
  const detail: AiReviewHighlightChangeDetail = { enabled: next, at: Date.now() }
  if (typeof window !== 'undefined' && typeof CustomEvent !== 'undefined') {
    window.dispatchEvent(
      new CustomEvent<AiReviewHighlightChangeDetail>(AI_REVIEW_HIGHLIGHT_EVENT, { detail }),
    )
  } else {
    for (const listener of fallbackHighlightListeners) listener(next)
  }
}

export function subscribeAiReviewHighlightEnabled(
  listener: (enabled: boolean) => void,
): () => void {
  if (typeof window === 'undefined') {
    fallbackHighlightListeners.add(listener)
    return () => {
      fallbackHighlightListeners.delete(listener)
    }
  }
  const onCustom = (event: Event) => {
    const detail = (event as CustomEvent<AiReviewHighlightChangeDetail>).detail
    listener(detail ? Boolean(detail.enabled) : getAiReviewHighlightEnabled())
  }
  const onStorage = (event: StorageEvent) => {
    if (event.key !== null && event.key !== AI_REVIEW_HIGHLIGHT_STORAGE_KEY) return
    const next = getAiReviewHighlightEnabled()
    syncDocumentHighlightAttr(next)
    listener(next)
  }
  window.addEventListener(AI_REVIEW_HIGHLIGHT_EVENT, onCustom)
  window.addEventListener('storage', onStorage)
  return () => {
    window.removeEventListener(AI_REVIEW_HIGHLIGHT_EVENT, onCustom)
    window.removeEventListener('storage', onStorage)
  }
}

function makeIdleState(highlightEnabled = getAiReviewHighlightEnabled(), runActive = false): AiReviewState {
  return {
    phase: 'idle',
    replace: false,
    committedAt: 0,
    changes: [],
    comparing: false,
    highlightEnabled,
    runActive,
  }
}

export function emitAiChange(detail: Omit<AiChangeEventDetail, 'at'>): void {
  if (typeof window === 'undefined' || typeof CustomEvent === 'undefined') return
  window.dispatchEvent(
    new CustomEvent<AiChangeEventDetail>(AI_CHANGE_EVENT, {
      detail: { ...detail, at: Date.now() },
    }),
  )
}

export function diffRange(
  before: PmNode,
  after: PmNode,
): { oldFrom: number; oldTo: number; newFrom: number; newTo: number } | null {
  const start = before.content.findDiffStart(after.content)
  if (start === null || start === undefined) return null
  const end = before.content.findDiffEnd(after.content)
  if (!end) return null
  let endA = end.a
  let endB = end.b

  if (endA < start && endB < start) return null
  if (endA < start) {
    endB += start - endA
    endA = start
  }
  if (endB < start) {
    endA += start - endB
    endB = start
  }
  return { oldFrom: start, oldTo: endA, newFrom: start, newTo: endB }
}

function resolveCapturedRange(
  tr: Transaction,
  oldDoc: PmNode,
  newDoc: PmNode,
  replace: boolean,
  replaceRange?: AiReviewRange,
): { oldFrom: number; oldTo: number; newFrom: number; newTo: number } | null {
  const d = diffRange(oldDoc, newDoc)
  if (!d) return null
  if (!replace) return d

  const oldSize = oldDoc.content.size
  const newSize = newDoc.content.size

  if (replaceRange) {
    let rFrom = Math.max(0, Math.min(oldSize, replaceRange.from))
    let rTo = Math.max(rFrom, Math.min(oldSize, replaceRange.to))
    if (rFrom < rTo && rFrom <= d.oldFrom && d.oldTo <= rTo) {
      let nFrom = rFrom
      let nTo = Math.max(nFrom, Math.min(newSize, d.newTo + (rTo - d.oldTo)))

      const oldNode = oldDoc.nodeAt(rFrom)
      const newNode = newDoc.nodeAt(nFrom)
      if (
        oldNode &&
        newNode &&
        oldNode.isTextblock &&
        newNode.isTextblock &&
        oldNode.type === newNode.type &&
        rFrom + oldNode.nodeSize === rTo &&
        nFrom + newNode.nodeSize === nTo &&
        oldNode.content.size > 0
      ) {
        rFrom += 1
        rTo -= 1
        nFrom += 1
        nTo -= 1
      }
      if (rFrom < rTo) {
        return { oldFrom: rFrom, oldTo: rTo, newFrom: nFrom, newTo: nTo }
      }
    }
  }

  if (d.oldFrom < d.oldTo) return d

  let stepOldFrom = Number.POSITIVE_INFINITY
  let stepOldTo = -1
  let stepNewFrom = Number.POSITIVE_INFINITY
  let stepNewTo = -1
  tr.steps.forEach((step, idx) => {
    const before = tr.docs[idx]
    const toInitial = tr.mapping.slice(0, idx).invert()
    const toFinal = tr.mapping.slice(idx + 1)
    step.getMap().forEach((oldStart, oldEnd, newStart, newEnd) => {
      if (oldEnd > oldStart && before) {
        stepOldFrom = Math.min(stepOldFrom, toInitial.map(oldStart, -1))
        stepOldTo = Math.max(stepOldTo, toInitial.map(oldEnd, 1))
        stepNewFrom = Math.min(stepNewFrom, toFinal.map(newStart, -1))
        stepNewTo = Math.max(stepNewTo, toFinal.map(newEnd, 1))
      }
    })
  })
  if (stepOldTo > stepOldFrom && stepNewTo >= stepNewFrom) {
    return {
      oldFrom: Math.max(0, Math.min(oldSize, stepOldFrom)),
      oldTo: Math.max(0, Math.min(oldSize, stepOldTo)),
      newFrom: Math.max(0, Math.min(newSize, stepNewFrom)),
      newTo: Math.max(0, Math.min(newSize, stepNewTo)),
    }
  }

  return d
}

function reduce(
  state: AiReviewState,
  tr: Transaction,
  oldState: EditorState,
  newState: EditorState,
): AiReviewState {
  let current = state
  const command = tr.getMeta(AI_REVIEW_KEY) as AiReviewCommand | undefined
  if (command) {
    switch (command.type) {
      case 'arm':
        current = {
          ...makeIdleState(state.highlightEnabled, state.runActive),
          phase: 'armed',
          callId: command.callId,
          runId: command.meta?.runId ?? state.runId,
          operationId: command.meta?.operationId ?? state.operationId,
          summary: command.meta?.summary ?? state.summary,
          replace: command.replace,
          replaceRange: command.replaceRange,
        }
        break
      case 'disarm':
        return state.phase === 'armed'
          ? { ...makeIdleState(state.highlightEnabled, state.runActive), reason: 'abandoned' }
          : state
      case 'keep':
        if (state.phase !== 'review') return state
        return state.highlightEnabled
          ? { ...state, phase: 'settling', comparing: false, reason: 'keep' }
          : {
              ...makeIdleState(false, state.runActive),
              reviewId: state.reviewId,
              callId: state.callId,
              runId: state.runId,
              operationId: state.operationId,
              summary: state.summary,
              replace: state.replace,
              reason: 'keep',
            }
      case 'revert':
        return {
          ...makeIdleState(state.highlightEnabled, state.runActive),
          reviewId: state.reviewId,
          callId: state.callId,
          runId: state.runId,
          operationId: state.operationId,
          summary: state.summary,
          replace: state.replace,
          reason: 'revert',
        }
      case 'compare':
        return state.phase === 'review' ? { ...state, comparing: command.on } : state
      case 'set-run-active':
        return state.runActive === command.active ? state : { ...state, runActive: command.active }
      case 'set-highlight': {
        if (state.highlightEnabled === command.enabled) return state
        if (!command.enabled && state.phase === 'settling') {
          return {
            ...makeIdleState(false, state.runActive),
            reviewId: state.reviewId,
            callId: state.callId,
            runId: state.runId,
            operationId: state.operationId,
            summary: state.summary,
            replace: state.replace,
            reason: state.reason,
          }
        }
        return {
          ...state,
          highlightEnabled: command.enabled,
          comparing: command.enabled ? state.comparing : false,
        }
      }
      case 'settled':
        return state.phase === 'settling'
          ? {
              ...makeIdleState(state.highlightEnabled, state.runActive),
              reviewId: state.reviewId,
              callId: state.callId,
              runId: state.runId,
              operationId: state.operationId,
              summary: state.summary,
              replace: state.replace,
              reason: state.reason,
            }
          : state
    }
  }
  if (!tr.docChanged) return current
  if (current.phase === 'armed') {
    const d = resolveCapturedRange(
      tr,
      oldState.doc,
      newState.doc,
      current.replace,
      current.replaceRange,
    )
    if (!d) return current
    return {
      ...current,
      phase: 'review',
      reviewId: `rev-${++reviewSequence}`,
      originalDoc: oldState.doc,
      committedAt: Date.now(),
      comparing: false,
      changes: [{ from: d.newFrom, to: d.newTo, before: oldState.doc.slice(d.oldFrom, d.oldTo) }],
    }
  }
  if (current.phase !== 'review' && current.phase !== 'settling') return current
  const mapped = current.changes
    .map((c) => ({ ...c, from: tr.mapping.map(c.from, 1), to: tr.mapping.map(c.to, -1) }))
    .filter((c) => c.to > c.from || c.before.size > 0)
  if (
    current.phase === 'review' &&
    Date.now() - current.committedAt < AI_REVIEW_COMMIT_WINDOW_MS
  ) {
    const d = diffRange(oldState.doc, newState.doc)
    if (d) {
      const inside = mapped.some((c) => d.newFrom >= c.from && d.newTo <= c.to)
      if (!inside)
        mapped.push({
          from: d.newFrom,
          to: d.newTo,
          before: oldState.doc.slice(d.oldFrom, d.oldTo),
        })
    }
    return { ...current, changes: mapped }
  }

  if (!mapped.length || !current.highlightEnabled) {
    return {
      ...makeIdleState(current.highlightEnabled, current.runActive),
      callId: current.callId,
      reason: current.reason ?? 'edit',
    }
  }
  return {
    ...current,
    changes: mapped,
    originalDoc: undefined,
    phase: 'settling',
    comparing: false,
    reason: current.reason ?? 'edit',
  }
}

function textEnd(doc: PmNode, from: number, to: number): number {
  for (let pos = Math.min(to, doc.content.size); pos > from; pos--) {
    const $pos = doc.resolve(pos)
    if ($pos.parent.inlineContent) return pos
  }
  return Math.min(to, doc.content.size)
}

export function keepAiReview(view: EditorView): void {
  view.dispatch(
    view.state.tr
      .setMeta(AI_REVIEW_KEY, { type: 'keep' } satisfies AiReviewCommand)
      .setMeta('addToHistory', false),
  )
}

export function setAiReviewRunActive(view: EditorView, active: boolean): void {
  const state = AI_REVIEW_KEY.getState(view.state)
  if (!state || state.runActive === active) return
  view.dispatch(view.state.tr.setMeta(AI_REVIEW_KEY, { type: 'set-run-active', active } satisfies AiReviewCommand).setMeta('addToHistory', false))
}

export function revertAiReview(view: EditorView): boolean {
  const state = AI_REVIEW_KEY.getState(view.state)
  if (!state || (state.phase !== 'review' && state.phase !== 'settling') || !state.changes.length)
    return false
  const tr = view.state.tr
  if (state.originalDoc) {
    const original = state.originalDoc
    const d = diffRange(tr.doc, original)
    if (d) tr.replace(d.oldFrom, d.oldTo, original.slice(d.newFrom, d.newTo))
    // 开放切片未必能恢复块属性；此时以完整的结构化快照为准。
    if (!tr.doc.eq(original)) tr.replaceWith(0, tr.doc.content.size, original.content)
  } else {
    for (const change of [...state.changes].sort((a, b) => b.from - a.from))
      tr.replace(change.from, change.to, change.before)
  }
  tr.setMeta(AI_REVIEW_KEY, { type: 'revert' } satisfies AiReviewCommand)
  view.dispatch(tr)
  return true
}

export function toggleAiReviewCompare(view: EditorView): void {
  const state = AI_REVIEW_KEY.getState(view.state)
  if (!state || state.phase !== 'review') return
  view.dispatch(
    view.state.tr
      .setMeta(AI_REVIEW_KEY, { type: 'compare', on: !state.comparing } satisfies AiReviewCommand)
      .setMeta('addToHistory', false),
  )
}

export function armAiReview(
  view: EditorView,
  callId: string,
  replace: boolean,
  replaceRange?: AiReviewRange,
  meta?: AiReviewArmMeta,
): void {
  const state = AI_REVIEW_KEY.getState(view.state)
  if (!state) return
  const sameRange =
    state.replaceRange?.from === replaceRange?.from && state.replaceRange?.to === replaceRange?.to
  const sameMeta =
    (!meta?.runId || state.runId === meta.runId) &&
    (!meta?.operationId || state.operationId === meta.operationId) &&
    (!meta?.summary || state.summary === meta.summary)
  if (
    state.phase === 'armed' &&
    state.callId === callId &&
    state.replace === replace &&
    sameRange &&
    sameMeta
  ) {
    return
  }
  view.dispatch(
    view.state.tr
      .setMeta(AI_REVIEW_KEY, {
        type: 'arm',
        callId,
        replace,
        replaceRange,
        meta,
      } satisfies AiReviewCommand)
      .setMeta('addToHistory', false),
  )
}

export function disarmAiReview(view: EditorView): void {
  if (AI_REVIEW_KEY.getState(view.state)?.phase !== 'armed') return
  view.dispatch(
    view.state.tr
      .setMeta(AI_REVIEW_KEY, { type: 'disarm' } satisfies AiReviewCommand)
      .setMeta('addToHistory', false),
  )
}

function capsule(view: EditorView, state: AiReviewState, blockAnchor = false): HTMLElement {
  const anchor = document.createElement('span')
  anchor.className = blockAnchor ? 'ai-review-anchor is-block-anchor' : 'ai-review-anchor'
  anchor.contentEditable = 'false'
  const bar = document.createElement('span')
  bar.className = state.phase === 'settling' ? 'ai-review-capsule is-settling' : 'ai-review-capsule'
  bar.setAttribute('role', 'toolbar')
  bar.setAttribute('aria-label', 'AI 改动')
  const buttons: [string, string, () => void][] = [
    ['keep', '保留', () => keepAiReview(view)],
    ['compare', state.comparing ? '退出对比' : '对比', () => toggleAiReviewCompare(view)],
    ['revert', '撤销', () => void revertAiReview(view)],
  ]
  for (const [action, label, run] of buttons) {
    const button = document.createElement('button')
    button.type = 'button'
    button.className = `ai-review-btn is-${action}${action === 'compare' && state.comparing ? ' is-pressed' : ''}`
    button.dataset.action = action
    button.textContent = label
    if (action === 'compare') button.setAttribute('aria-pressed', String(state.comparing))

    button.addEventListener('mousedown', (event) => event.preventDefault())
    button.addEventListener('click', (event) => {
      event.preventDefault()
      event.stopPropagation()
      run()
    })
    bar.appendChild(button)
  }
  anchor.appendChild(bar)
  return anchor
}

// 差异比较保留格式和节点属性，避免把换图或修改链接误认成未改动。
const markKeys = new WeakMap<readonly Mark[], string>()
function markKey(marks: readonly Mark[]): string {
  if (!marks.length) return ''
  let key = markKeys.get(marks)
  if (key === undefined) {
    key = JSON.stringify(marks.map((mark) => mark.toJSON()))
    markKeys.set(marks, key)
  }
  return key
}
const reviewEncoder: TokenEncoder<string | number> = {
  encodeCharacter: (code, marks) => marks.length ? `${code}:${markKey(marks)}` : code,
  encodeNodeStart: (node) => `+${node.type.name}:${JSON.stringify(node.attrs)}:${markKey(node.marks)}`,
  encodeNodeEnd: (node) => `-${node.type.name}`,
  compareTokens: (a, b) => a === b,
}

function comparisonDecorations(original: PmNode, doc: PmNode, decos: Decoration[]): void {
  const d = diffRange(original, doc)
  if (!d) return
  const map = new StepMap([d.oldFrom, d.oldTo - d.oldFrom, d.newTo - d.newFrom])
  const changes = ChangeSet.create(original, undefined, reviewEncoder).addSteps(doc, [map], true).changes
  for (const { fromA, toA, fromB, toB } of changes) {
    if (fromA < toA) {
      const before = original.slice(fromA, toA)
      let visible = false
      before.content.descendants((node) => { if (node.isText || node.isAtom) visible = true })
      if (visible) decos.push(Decoration.widget(fromB, (view) => {
        const owner = view.dom.ownerDocument
        const holder = owner.createElement(doc.resolve(fromB).parent.inlineContent ? 'span' : 'div')
        holder.className = 'ai-original-text'
        holder.setAttribute('contenteditable', 'false')
        holder.setAttribute('inert', '')
        const base = DOMSerializer.fromSchema(doc.type.schema)
        const serializers = { ...base.nodes }
        // 某些自定义节点只提供 NodeView，不提供 HTML 序列化器；仍需保留可辨识的只读占位。
        before.content.descendants((node) => {
          if (!serializers[node.type.name]) serializers[node.type.name] = (n) => n.isLeaf
            ? ['span', String(n.attrs.alt || n.attrs.label || n.type.name)]
            : [n.isInline ? 'span' : 'div', 0]
        })
        const serializer = new DOMSerializer(serializers, base.marks)
        holder.appendChild(serializer.serializeFragment(before.content, { document: owner }))
        return holder
      }, { side: -1, ignoreSelection: true, stopEvent: () => true }))
    }
    if (fromB < toB) doc.nodesBetween(fromB, toB, (node, pos) => {
      if (node.isText) {
        decos.push(Decoration.inline(Math.max(pos, fromB), Math.min(pos + node.nodeSize, toB), { class: 'ai-compare-added' }))
      } else if (node.isAtom && pos >= fromB && pos + node.nodeSize <= toB) {
        decos.push(Decoration.node(pos, pos + node.nodeSize, { class: 'ai-compare-added is-node' }))
        return false
      }
      return true
    })
  }
}

function decorations(editorState: EditorState): DecorationSet {
  const state = AI_REVIEW_KEY.getState(editorState)
  if (
    !state ||
    !state.highlightEnabled ||
    (state.phase !== 'review' && state.phase !== 'settling') ||
    !state.changes.length
  )
    return DecorationSet.empty
  const doc = editorState.doc
  const decos: Decoration[] = []
  const settling = state.phase === 'settling'
  if (state.comparing && state.originalDoc) {
    comparisonDecorations(state.originalDoc, doc, decos)
  } else {
    for (const change of state.changes) {
      const from = Math.max(0, Math.min(doc.content.size, change.from))
      const to = Math.max(from, Math.min(doc.content.size, change.to))
      if (to > from) decos.push(Decoration.inline(from, to, {
        class: settling ? 'ai-new-text is-settling' : 'ai-new-text',
      }))
    }
  }
  {
    const last = state.changes.reduce((a, b) => (b.to > a.to ? b : a))
    const pos = textEnd(doc, last.from, Math.min(doc.content.size, last.to))
    const blockAnchor = !doc.resolve(pos).parent.inlineContent
    decos.push(
      Decoration.widget(
        pos,
        (v) => capsule(v, AI_REVIEW_KEY.getState(v.state) ?? state, blockAnchor),
        {
          side: 1,
          key: `ai-review-capsule-${state.phase}-${state.comparing ? 1 : 0}-${blockAnchor ? 1 : 0}-${state.changes.length}`,
          stopEvent: () => true,
          ignoreSelection: true,
        },
      ),
    )
  }
  return DecorationSet.create(doc, decos)
}

function settleDelay(): number {
  const reduced =
    typeof window !== 'undefined' &&
    typeof window.matchMedia === 'function' &&
    window.matchMedia('(prefers-reduced-motion: reduce)').matches
  return reduced ? 60 : AI_REVIEW_SETTLE_MS
}

export function highlightTextRuns(root: Node): void {
  if (!getAiReviewHighlightEnabled()) return
  const doc = root.ownerDocument ?? (typeof document !== 'undefined' ? document : null)
  if (!doc) return
  const walker = doc.createTreeWalker(root, 4  )
  const texts: Text[] = []
  while (walker.nextNode()) texts.push(walker.currentNode as Text)
  for (const text of texts) {
    if (!text.nodeValue || !text.parentNode) continue
    if (text.parentElement?.closest('.ai-new-text, .ai-stream-caret, .katex, .ai-stream-diagram')) continue
    const span = doc.createElement('span')
    span.className = 'ai-new-text'
    text.parentNode.replaceChild(span, text)
    span.appendChild(text)
  }
}

export function clearHighlightTextRuns(root: ParentNode): void {
  const spans = root.querySelectorAll('.ai-new-text')
  for (const span of spans) {
    const parent = span.parentNode
    if (!parent) continue
    while (span.firstChild) parent.insertBefore(span.firstChild, span)
    parent.removeChild(span)
  }
}

export function createAiReviewPlugin(): Plugin<AiReviewState> {
  return new Plugin<AiReviewState>({
    key: AI_REVIEW_KEY,
    state: {
      init: () => makeIdleState(),
      apply: (tr, value, oldState, newState) => reduce(value, tr, oldState, newState),
    },
    props: {
      decorations: (state) => decorations(state),
    },
    view: (editorView) => {
      let timer: ReturnType<typeof setTimeout> | undefined
      let reviewTimer: ReturnType<typeof setTimeout> | undefined
      let destroyed = false
      const syncHighlight = (enabled: boolean) => {
        if (destroyed) return
        syncDocumentHighlightAttr(enabled)
        const current = AI_REVIEW_KEY.getState(editorView.state)
        if (!current || current.highlightEnabled === enabled) return
        editorView.dispatch(
          editorView.state.tr
            .setMeta(AI_REVIEW_KEY, {
              type: 'set-highlight',
              enabled,
            } satisfies AiReviewCommand)
            .setMeta('addToHistory', false),
        )
      }
      syncDocumentHighlightAttr(getAiReviewHighlightEnabled())
      const unsubscribeHighlight = subscribeAiReviewHighlightEnabled(syncHighlight)

      return {
        update(v, prevState) {
          const next = AI_REVIEW_KEY.getState(v.state)
          const prev = AI_REVIEW_KEY.getState(prevState)
          if (!next || next === prev) return
          if (next.phase !== prev?.phase)
            emitAiChange({
              phase: next.phase,
              reviewId: next.reviewId,
              callId: next.callId,
              runId: next.runId,
              operationId: next.operationId,
              summary: next.summary,
              reason: next.reason,
              replace: next.replace,
              ranges: next.changes.map((c) => ({ from: c.from, to: c.to })),
            })
          if (next.phase !== 'settling' && timer) {
            clearTimeout(timer)
            timer = undefined
          }
          if ((next.phase !== 'review' || next.comparing || next.runActive || next.reviewId !== prev?.reviewId) && reviewTimer) {
            clearTimeout(reviewTimer)
            reviewTimer = undefined
          }
          if (next.phase === 'review' && !next.comparing && !next.runActive && !reviewTimer) {
            const reviewId = next.reviewId
            const startSettling = () => {
              reviewTimer = undefined
              const current = AI_REVIEW_KEY.getState(v.state)
              if (destroyed || current?.phase !== 'review' || current.reviewId !== reviewId || current.comparing || current.runActive) return
              if (v.dom.querySelector('.ai-review-capsule:hover, .ai-review-capsule:focus-within')) {
                reviewTimer = setTimeout(startSettling, 500)
                return
              }
              keepAiReview(v)
            }
            reviewTimer = setTimeout(startSettling, AI_REVIEW_VISIBLE_MS)
          }
          if (next.phase === 'settling' && !timer) {
            timer = setTimeout(() => {
              timer = undefined
              if (!destroyed && AI_REVIEW_KEY.getState(v.state)?.phase === 'settling')
                v.dispatch(
                  v.state.tr
                    .setMeta(AI_REVIEW_KEY, { type: 'settled' } satisfies AiReviewCommand)
                    .setMeta('addToHistory', false),
                )
            }, settleDelay())
          }
        },
        destroy() {
          destroyed = true
          unsubscribeHighlight()
          if (timer) clearTimeout(timer)
          if (reviewTimer) clearTimeout(reviewTimer)
        },
      }
    },
  })
}
