import type {
  Fragment as PmFragment,
  Mark,
  Node as PmNode,
  ResolvedPos,
  Schema,
} from '@tiptap/pm/model'
import { Fragment } from '@tiptap/pm/model'
import type { EditorState, SelectionBookmark, Transaction } from '@tiptap/pm/state'
import type { Step } from '@tiptap/pm/transform'
import { PARA_FORMAT_ATTRS } from './caret-marks'
import { isForeignPasteHtml } from './paste-web-html'
import { TRACK_IGNORE } from './revisions'

export type PasteMode = 'source' | 'merge' | 'text'

const MODE_KEY = 'aidocs.pasteFromOtherApps'

export function defaultPasteMode(): PasteMode {
  const stored = localStorage.getItem(MODE_KEY)
  return stored === 'merge' || stored === 'text' ? stored : 'source'
}

export function setDefaultPasteMode(mode: PasteMode): void {
  localStorage.setItem(MODE_KEY, mode)
}

let pendingMode: PasteMode | null = null
let overrideMode: PasteMode | null = null
let consumedMode: PasteMode | null = null
let rerouteToText = false

export function forceNextPasteMode(mode: PasteMode): void {
  overrideMode = mode
}

export function beginForeignPaste(html: string): boolean {
  consumedMode = null
  rerouteToText = false
  if (!html || !isForeignPasteHtml(html)) {
    pendingMode = null
    overrideMode = null
    return false
  }
  pendingMode = overrideMode ?? defaultPasteMode()
  overrideMode = null
  return true
}

export function consumeForeignPaste(): PasteMode | null {
  const mode = pendingMode
  pendingMode = null
  consumedMode = mode
  if (mode === 'text') rerouteToText = true
  return mode
}

export function lastForeignPasteMode(): PasteMode | null {
  return consumedMode
}

export function takeTextReroute(): boolean {
  const flag = rerouteToText
  rerouteToText = false
  return flag
}

export function caretStyleMark(marks: readonly Mark[], schema: Schema): Mark | null {
  const type = schema.marks.docTextStyle
  return type ? (marks.find((mark) => mark.type === type) ?? null) : null
}

export function caretParaFormat($pos: ResolvedPos, schema: Schema): Record<string, unknown> | null {
  const paragraph = schema.nodes.docParagraph
  if (!paragraph) return null
  for (let depth = $pos.depth; depth >= 1; depth--) {
    const node = $pos.node(depth)
    if (node.type === paragraph) {
      const picked: Record<string, unknown> = {}
      for (const key of PARA_FORMAT_ATTRS) if (key in node.attrs) picked[key] = node.attrs[key]
      return picked
    }
  }
  return null
}

export function mergeFormattingFragment(
  fragment: PmFragment,
  schema: Schema,
  style: Mark | null,
  paraAttrs: Record<string, unknown> | null,
): PmFragment {
  const styleType = schema.marks.docTextStyle
  const paragraph = schema.nodes.docParagraph
  const mapped: PmNode[] = []
  fragment.forEach((node) => {
    if (node.type.spec.tableRole === 'table') {
      mapped.push(node)
      return
    }
    if (node.isText) {
      let marks = styleType ? node.marks.filter((mark) => mark.type !== styleType) : node.marks
      if (style) marks = style.addToSet(marks)
      mapped.push(node.mark(marks))
      return
    }
    const content = mergeFormattingFragment(node.content, schema, style, paraAttrs)
    if (node.type === paragraph && paraAttrs) {
      mapped.push(node.type.create({ ...node.attrs, ...paraAttrs }, content, node.marks))
    } else {
      mapped.push(node.copy(content))
    }
  })
  return Fragment.from(mapped)
}

export type PastePayload = { html: string; text: string; mode: PasteMode }

let chipPayload: PastePayload | null = null

export function stashPastePayload(payload: PastePayload | null): void {
  if (payload) {
    try {
      const body = new window.DOMParser().parseFromString(payload.html, 'text/html').body
      if (!(body.textContent ?? '').trim()) payload = null
    } catch {
      payload = null
    }
  }
  chipPayload = payload
}

export function takePastePayload(): PastePayload | null {
  const payload = chipPayload
  chipPayload = null
  return payload
}

export type PasteRestore = {

  steps: Step[]
  selection: SelectionBookmark
  storedMarks: readonly Mark[] | null
}

export function capturePasteRestore(
  before: EditorState,
  transactions: readonly Transaction[],
): PasteRestore | null {
  if (transactions[0]?.before !== before.doc) return null
  const steps: Step[] = []
  for (const tr of transactions) {
    tr.steps.forEach((step, index) => steps.push(step.invert(tr.docs[index]!)))
  }
  steps.reverse()
  return { steps, selection: before.selection.getBookmark(), storedMarks: before.storedMarks }
}

export function revertPaste(state: EditorState, restore: PasteRestore): Transaction | null {
  const tr = state.tr
  try {
    for (const step of restore.steps) if (tr.maybeStep(step).failed) return null

    return tr
      .setSelection(restore.selection.resolve(tr.doc))
      .setStoredMarks(restore.storedMarks)
      .setMeta(TRACK_IGNORE, true)
  } catch {
    return null
  }
}
