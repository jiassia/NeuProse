import { Extension } from '@tiptap/core'
import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import { WORD_AUTO_SPACING_PT } from '../line-metrics'

const key = new PluginKey<DecorationSet>('floatTableSpacing')

export const AFTER_FLOAT_TABLE_CLASS = 'doc-after-tblp'

function spacingPt(node: ProseMirrorNode, side: 'Before' | 'After'): number | null {
  if (node.type.name !== 'docParagraph') return null
  if (node.attrs[`space${side}Auto`]) return WORD_AUTO_SPACING_PT
  const v = node.attrs[`space${side}`]
  return v == null ? null : Number(v) / 20
}

export function floatTableSpacingDecorations(doc: ProseMirrorNode): DecorationSet {
  const decos: Decoration[] = []
  let pos = 0
  let prev: ProseMirrorNode | null = null
  let prevTable: ProseMirrorNode | null = null
  doc.forEach((node) => {
    if (
      prevTable &&
      prev &&
      node.type.name === 'docParagraph' &&
      (node.attrs.spaceBefore != null || node.attrs.spaceBeforeAuto)
    ) {
      const after = spacingPt(prev, 'After')
      if (after) {
        const sum = (spacingPt(node, 'Before') ?? 0) + after
        decos.push(
          Decoration.node(pos, pos + node.nodeSize, {
            class: AFTER_FLOAT_TABLE_CLASS,
            style: `--tblp-sp-before:${sum.toFixed(1)}pt`,
          }),
        )
      }
    }
    const floated =
      node.type.name === 'docTable' &&
      !node.attrs.tblFloatSuppressed &&
      (node.attrs.tblFloat === 'left' || node.attrs.tblFloat === 'right')
    if (floated) prevTable = node
    else {
      prevTable = null
      prev = node
    }
    pos += node.nodeSize
  })
  return DecorationSet.create(doc, decos)
}

export const FloatTableSpacingExtension = Extension.create({
  name: 'floatTableSpacing',
  addProseMirrorPlugins() {
    return [
      new Plugin<DecorationSet>({
        key,
        state: {
          init: (_, state) => floatTableSpacingDecorations(state.doc),
          apply(tr, set) {
            return tr.docChanged ? floatTableSpacingDecorations(tr.doc) : set
          },
        },
        props: {
          decorations(state) {
            return key.getState(state)
          },
        },
      }),
    ]
  },
})
