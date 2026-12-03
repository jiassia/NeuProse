import { Extension } from '@tiptap/core'
import type { Mark, Node as PmNode } from '@tiptap/pm/model'
import { Plugin, PluginKey } from '@tiptap/pm/state'

export const FORMAT_MARKS = new Set(['bold', 'italic', 'underline', 'strike', 'docTextStyle'])

export const serializeMarks = (marks: readonly Mark[]): string | null => {
  const kept = marks
    .filter((mark) => FORMAT_MARKS.has(mark.type.name))
    .map((mark) => ({ type: mark.type.name, attrs: mark.attrs }))
  return kept.length > 0 ? JSON.stringify(kept) : null
}

export const firstTextMarksIn = (doc: PmNode, from: number, to: number): readonly Mark[] | null => {
  let marks: readonly Mark[] | null = null
  doc.nodesBetween(from, to, (node) => {
    if (marks) return false
    if (node.isText) {
      marks = node.marks
      return false
    }
    return true
  })
  return marks
}

export const PARA_FORMAT_ATTRS = [
  'styleId',
  'align',
  'lineSpacing',
  'lineRule',
  'lineRawTwips',
  'snapToGrid',
  'indentLeft',
  'indentRight',
  'indentFirstLine',
  'indentFirstLineChars',
  'spaceBefore',
  'spaceAfter',
  'spaceBeforeAuto',
  'spaceAfterAuto',
  'contextualSpacing',
  'bidi',
  'autoSpace',
  'wordWrap',
  'overflowPunct',
  'eaLang',
  'shadingFill',
  'shadingDisplay',
  'borders',
  'borderLines',
  'borderReset',
  'borderPad',
  'tabStops',
  'emptyRunSize',
  'emptyRunFont',
] as const

export const firstParaFormatIn = (
  doc: PmNode,
  from: number,
  to: number,
): Record<string, unknown> | null => {
  let found: Record<string, unknown> | null = null
  doc.nodesBetween(from, to, (node) => {
    if (found) return false
    if (node.isTextblock) {
      const picked: Record<string, unknown> = {}
      for (const key of PARA_FORMAT_ATTRS) if (key in node.attrs) picked[key] = node.attrs[key]
      found = picked
      return false
    }
    return true
  })
  return found
}

export const paraFormatIsDefault = (node: PmNode): boolean =>
  PARA_FORMAT_ATTRS.every((key) => {
    const spec = node.type.spec.attrs?.[key]
    return !spec || node.attrs[key] === spec.default
  })

export const CaretMarksMemory = Extension.create({
  name: 'caretMarksMemory',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: new PluginKey('caretMarksMemory'),
        appendTransaction: (transactions, oldState, newState) => {
          const { selection, storedMarks, schema } = newState
          if (!selection.empty) return null
          const $from = selection.$from
          const block = $from.parent
          if (!block.isTextblock || block.content.size > 0) return null
          if (!('caretMarks' in block.attrs)) return null
          const blockPos = $from.before($from.depth)
          if (storedMarks !== null) {

            const snapshot = serializeMarks(storedMarks)
            if (snapshot === block.attrs.caretMarks) return null
            return newState.tr
              .setNodeMarkup(blockPos, undefined, { ...block.attrs, caretMarks: snapshot })
              .setStoredMarks(storedMarks)
              .setMeta('addToHistory', false)
          }

          const stamped = block.attrs.caretMarks as string | null
          if (!stamped) {

            if (!transactions.some((tr) => tr.docChanged) || oldState.selection.empty) return null
            const { from, to } = oldState.selection
            const kept = (firstTextMarksIn(oldState.doc, from, to) ?? []).filter((mark) =>
              FORMAT_MARKS.has(mark.type.name),
            )

            const paraFormat = paraFormatIsDefault(block)
              ? firstParaFormatIn(oldState.doc, from, to)
              : null
            const restoresPara =
              paraFormat !== null &&
              PARA_FORMAT_ATTRS.some(
                (key) => key in block.attrs && paraFormat[key] !== block.attrs[key],
              )
            if (kept.length === 0 && !restoresPara) return null
            const tr = newState.tr
              .setNodeMarkup(blockPos, undefined, {
                ...block.attrs,
                ...(restoresPara ? paraFormat : null),
                caretMarks: serializeMarks(kept),
              })
              .setMeta('addToHistory', false)

            if (kept.length > 0) tr.setStoredMarks(kept)
            return tr
          }
          try {
            const parsed = JSON.parse(stamped) as { type: string; attrs: Record<string, unknown> }[]
            const marks = parsed.flatMap((entry) => {
              const type = schema.marks[entry.type]
              return type && FORMAT_MARKS.has(entry.type) ? [type.create(entry.attrs)] : []
            })
            if (marks.length === 0) return null
            return newState.tr.setStoredMarks(marks)
          } catch {
            return null
          }
        },
      }),
    ]
  },
})
