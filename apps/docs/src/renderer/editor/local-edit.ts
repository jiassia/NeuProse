import type { Node as PmNode } from '@tiptap/pm/model'
import { Plugin, PluginKey, type Transaction } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import { touchedTopLevelBlocks } from './touched-blocks'

export function localEditBlocks(tr: Transaction): Set<number> | null {
  if (tr.before.childCount !== tr.doc.childCount) return null
  return touchedTopLevelBlocks(tr)
}

export function touchedNeedsRecompute(
  tr: Transaction,
  touched: Set<number>,
  mapped: DecorationSet,
  needsRecompute: (node: PmNode) => boolean,
  changed?: (before: PmNode, after: PmNode) => boolean,
): boolean {
  for (const offset of touched) {
    const child = tr.doc.childAfter(offset)
    if (!child.node) return true
    const before = tr.before.maybeChild(child.index)
    if (before && changed) {
      if (changed(before, child.node)) return true
    } else if (needsRecompute(child.node) || (before && needsRecompute(before))) return true
    if (mapped.find(offset, offset + child.node.nodeSize).length > 0) return true
  }
  return false
}

export function containsNode(node: PmNode, pred: (n: PmNode) => boolean): boolean {
  if (pred(node)) return true
  let found = false
  node.descendants((n) => {
    if (found) return false
    if (pred(n)) found = true
    return !found
  })
  return found
}

interface BlockDecorationState {
  set: DecorationSet
  sig: string
}

export interface BlockDecorationSpec {
  key: PluginKey<BlockDecorationState>

  build: (doc: PmNode) => Decoration[]

  needsRecompute: (node: PmNode) => boolean

  changed?: (before: PmNode, after: PmNode) => boolean

  signature?: () => string
}

export function blockDecorationPlugin(spec: BlockDecorationSpec): Plugin<BlockDecorationState> {
  const compute = (doc: PmNode): BlockDecorationState => {
    const decos = spec.build(doc)
    return {
      set: decos.length > 0 ? DecorationSet.create(doc, decos) : DecorationSet.empty,
      sig: spec.signature?.() ?? '',
    }
  }
  return new Plugin<BlockDecorationState>({
    key: spec.key,
    state: {
      init: (_config, state) => compute(state.doc),
      apply(tr, old) {
        const sig = spec.signature?.() ?? ''
        if (sig !== old.sig) return compute(tr.doc)
        if (!tr.docChanged) return old
        const touched = localEditBlocks(tr)
        if (!touched) return compute(tr.doc)
        const mapped = old.set.map(tr.mapping, tr.doc)
        if (touchedNeedsRecompute(tr, touched, mapped, spec.needsRecompute, spec.changed))
          return compute(tr.doc)
        return { set: mapped, sig }
      },
    },
    props: {
      decorations(state) {
        return spec.key.getState(state)?.set ?? null
      },
    },
  })
}
