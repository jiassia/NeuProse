import { Extension } from '@tiptap/core'
import { Plugin, PluginKey, type EditorState } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import { collectHeadings, type HeadingRef } from './headings'
import { headingAtPos, headingKey } from './nav-outline'

declare module '@tiptap/core' {
  interface Commands<ReturnType> {
    docsOutlineView: {

      setOutlineViewActive: (active: boolean) => ReturnType
    }
  }
}

export interface OutlineViewState {
  active: boolean

  collapsed: ReadonlySet<string>
  decorations: DecorationSet
}

export const outlineViewKey = new PluginKey<OutlineViewState>('docsOutlineView')

interface OutlineViewMeta {

  active?: boolean

  toggle?: string
}

export function hiddenOutlineHeadings(
  headings: ReadonlyArray<Pick<HeadingRef, 'level' | 'text'>>,
  collapsed: ReadonlySet<string>,
): Set<number> {
  const hidden = new Set<number>()
  const stack: Array<Pick<HeadingRef, 'level' | 'text'>> = []
  headings.forEach((ref, index) => {
    while (stack.length && stack[stack.length - 1].level >= ref.level) stack.pop()
    for (const ancestor of stack) {
      if (collapsed.has(headingKey(ancestor))) {
        hidden.add(index)
        break
      }
    }
    stack.push(ref)
  })
  return hidden
}

export function outlineHasChildren(
  headings: ReadonlyArray<Pick<HeadingRef, 'level'>>,
  index: number,
): boolean {

  const next = headings[index + 1]
  return next != null && next.level > headings[index].level
}

function handleDom(leaf: boolean, collapsed: boolean): HTMLElement {
  const span = document.createElement('span')
  span.className = `outline-handle${leaf ? ' is-leaf' : ''}`

  span.textContent = collapsed ? '⊕' : '⊖'
  span.contentEditable = 'false'
  return span
}

function buildOutlineDecorations(
  doc: ProseMirrorNode,
  collapsed: ReadonlySet<string>,
): DecorationSet {

  const headings = collectHeadings(doc, undefined, true)
  if (headings.length === 0) return DecorationSet.empty
  const hidden = hiddenOutlineHeadings(headings, collapsed)
  const decos: Decoration[] = []
  headings.forEach((ref, index) => {
    const node = doc.nodeAt(ref.pos)
    if (!node) return
    if (hidden.has(index)) {
      decos.push(Decoration.node(ref.pos, ref.pos + node.nodeSize, { class: 'outline-collapsed' }))
      return
    }
    const leaf = !outlineHasChildren(headings, index)
    const isCollapsed = collapsed.has(headingKey(ref))

    decos.push(
      Decoration.widget(ref.pos + 1, () => handleDom(leaf, isCollapsed), {
        key: `outline-handle:${leaf ? 'leaf' : isCollapsed ? 'folded' : 'open'}`,
      }),
    )
  })
  return DecorationSet.create(doc, decos)
}

export const OutlineViewExtension = Extension.create({
  name: 'docsOutlineView',

  addCommands() {
    return {
      setOutlineViewActive:
        (active: boolean) =>
        ({ state, dispatch }) => {
          if (outlineViewKey.getState(state)?.active === active) return true
          if (dispatch)
            dispatch(state.tr.setMeta(outlineViewKey, { active } satisfies OutlineViewMeta))
          return true
        },
    }
  },

  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: outlineViewKey,
        state: {
          init: () => ({
            active: false,
            collapsed: new Set<string>(),
            decorations: DecorationSet.empty,
          }),
          apply(tr, value) {
            const meta = tr.getMeta(outlineViewKey) as OutlineViewMeta | undefined
            let { active, collapsed } = value
            if (meta?.toggle) {
              collapsed = new Set(collapsed)
              if (collapsed.has(meta.toggle)) collapsed.delete(meta.toggle)
              else collapsed.add(meta.toggle)
            }
            if (meta?.active != null && meta.active !== active) {
              active = meta.active
              if (!active) collapsed = new Set()
            }

            if (active === value.active && collapsed === value.collapsed && !tr.docChanged)
              return value
            return {
              active,
              collapsed,
              decorations: active
                ? buildOutlineDecorations(tr.doc, collapsed)
                : DecorationSet.empty,
            }
          },
        },
        props: {
          decorations: (state: EditorState) =>
            outlineViewKey.getState(state)?.decorations ?? DecorationSet.empty,
          handleDOMEvents: {
            mousedown(view, event) {
              const target = event.target
              if (!(target instanceof Element)) return false
              if (!target.classList.contains('outline-handle')) return false

              event.preventDefault()
              if (target.classList.contains('is-leaf')) return true
              const plugin = outlineViewKey.getState(view.state)
              if (!plugin?.active) return true
              const pos = view.posAtDOM(target, 0)
              const headings = collectHeadings(view.state.doc, undefined, true)
              const index = headingAtPos(headings, pos)
              if (index < 0) return true
              view.dispatch(
                view.state.tr.setMeta(outlineViewKey, {
                  toggle: headingKey(headings[index]),
                } satisfies OutlineViewMeta),
              )
              return true
            },
          },
        },
      }),
    ]
  },
})
