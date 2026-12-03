import type { Editor } from '@tiptap/core'
import type { Lang } from '@neuprose/i18n'
import { Extension } from '@tiptap/core'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { Mapping } from '@tiptap/pm/transform'
import type { ParaFormat, Run } from '@neuprose/docx-engine'

const DIR_BLOCKS = new Set(['docParagraph', 'docHeading', 'docListItem'])

const RTL_CHAR =
  /[\p{Script=Hebrew}\p{Script=Arabic}\p{Script=Syriac}\p{Script=Thaana}\p{Script=Nko}\p{Script=Samaritan}\p{Script=Mandaic}]/u
const LETTER = /\p{L}/u

export function firstStrongDir(text: string): 'ltr' | 'rtl' | null {
  for (const ch of text) {
    if (!LETTER.test(ch)) continue
    return RTL_CHAR.test(ch) ? 'rtl' : 'ltr'
  }
  return null
}

export function inferredBidi(format: ParaFormat | undefined, runs: Run[] | undefined): boolean {
  if (format?.bidi || !runs?.length) return false
  const strong = firstStrongDir(runs.map((r) => r.text).join(''))
  if (strong) return strong === 'rtl'
  return runs.some((r) => r.rtl)
}

export function effectiveBidi(attrs: Record<string, unknown>): boolean {
  return attrs.bidi === true || attrs.bidiInferred === true
}

export function isRtlUiLang(lang: Lang): boolean {
  return lang === 'ar' || lang === 'he'
}

export function selectionHasBidi(editor: Editor): boolean {
  const { from, to } = editor.state.selection
  let found = false
  editor.state.doc.nodesBetween(from, to, (node) => {
    if (DIR_BLOCKS.has(node.type.name) && effectiveBidi(node.attrs)) found = true
    return !found
  })
  return found
}

export function activeBidi(editor: Editor): boolean {
  for (const name of ['docHeading', 'docListItem', 'docParagraph']) {
    if (editor.isActive(name)) return effectiveBidi(editor.getAttributes(name))
  }
  return false
}

export function alignAttrFor(
  align: 'left' | 'center' | 'right' | 'justify',
  bidi: boolean,
): string | null {
  if (align === 'left') return bidi ? 'left' : null
  if (align === 'right') return bidi ? null : 'right'
  return align
}

function dirFlipAttrs(attrs: Record<string, unknown>, bidi: boolean): Record<string, unknown> {
  let align = attrs.align as string | null
  if (align === 'left') align = 'right'
  else if (align === 'right') align = 'left'

  return { ...attrs, bidi, align, bidiInherited: false, bidiInferred: false }
}

export function setSelectionAlign(
  editor: Editor,
  align: 'left' | 'center' | 'right' | 'justify',
): boolean {
  return editor
    .chain()
    .focus()
    .command(({ state, tr, dispatch }) => {
      const { from, to } = state.selection
      let changed = false
      state.doc.nodesBetween(from, to, (node, pos) => {
        if (DIR_BLOCKS.has(node.type.name)) {
          const value = alignAttrFor(align, effectiveBidi(node.attrs))
          tr.setNodeMarkup(pos, undefined, { ...node.attrs, align: value })
          changed = true
        } else if (node.type.name === 'docProtected') {

          tr.setNodeMarkup(pos, undefined, {
            ...node.attrs,
            imageAlign: alignAttrFor(align, false),
          })
          changed = true
        }
      })
      if (changed && dispatch) dispatch(tr)
      return changed
    })
    .run()
}

export function setParagraphDirection(editor: Editor, dir: 'ltr' | 'rtl'): boolean {
  const bidi = dir === 'rtl'
  return editor
    .chain()
    .focus()
    .command(({ state, tr, dispatch }) => {
      const { from, to } = state.selection
      let changed = false
      state.doc.nodesBetween(from, to, (node, pos) => {
        if (!DIR_BLOCKS.has(node.type.name)) return
        if (node.attrs.bidi === undefined || effectiveBidi(node.attrs) === bidi) return
        tr.setNodeMarkup(pos, undefined, dirFlipAttrs(node.attrs, bidi))
        changed = true
      })
      if (changed && dispatch) dispatch(tr)
      return changed
    })
    .run()
}

export const AutoDirectionExtension = Extension.create({
  name: 'autoDirection',

  addProseMirrorPlugins() {
    const editor = this.editor
    return [
      new Plugin({
        key: new PluginKey('autoDirection'),
        appendTransaction(transactions, oldState, newState) {
          if (!transactions.some((tr) => tr.docChanged)) return null

          if (editor.view?.composing) return null

          let textInserted = false
          for (const tr of transactions) {
            for (const step of tr.steps) {
              const slice = (step as { slice?: { content?: import('@tiptap/pm/model').Fragment } })
                .slice
              if (!slice?.content || slice.content.childCount === 0) continue
              let onlyText = true
              slice.content.forEach((child) => {
                if (!child.isText) onlyText = false
              })
              if (onlyText) textInserted = true
              else return null
            }
          }
          if (!textInserted) return null

          const $head = newState.selection.$head
          let depth = 0
          for (let d = $head.depth; d > 0; d -= 1) {
            if (DIR_BLOCKS.has($head.node(d).type.name)) {
              depth = d
              break
            }
          }
          if (depth === 0) return null
          const para = $head.node(depth)
          if (para.attrs.bidi === undefined) return null
          const dir = firstStrongDir(para.textContent)
          if (!dir) return null
          const bidi = dir === 'rtl'
          if (effectiveBidi(para.attrs) === bidi) return null

          const mapping = new Mapping()
          for (const tr of transactions) mapping.appendMapping(tr.mapping)
          const oldPos = Math.min(
            mapping.invert().map(newState.selection.head),
            oldState.doc.content.size,
          )
          const $old = oldState.doc.resolve(oldPos)
          for (let d = $old.depth; d > 0; d -= 1) {
            if (!DIR_BLOCKS.has($old.node(d).type.name)) continue
            if (firstStrongDir($old.node(d).textContent)) return null
            break
          }

          return newState.tr.setNodeMarkup(
            $head.before(depth),
            undefined,
            dirFlipAttrs(para.attrs, bidi),
          )
        },
      }),
    ]
  },
})
