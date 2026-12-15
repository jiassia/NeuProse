import { ChangeSet, type TokenEncoder } from '@tiptap/pm/changeset'
import type { Mark, Node as PmNode } from '@tiptap/pm/model'
import { StepMap } from '@tiptap/pm/transform'
import { Decoration } from '@tiptap/pm/view'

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

type Difference = { oldFrom: number; oldTo: number; newFrom: number; newTo: number }

// Word runs may carry different font/provenance marks after a rewrite.
// A changed run is not necessarily changed text.
const textEncoder: TokenEncoder<string | number> = {
  ...reviewEncoder, encodeCharacter: code => code,
}

export function inlineComparison(before: PmNode, after: PmNode, d: Difference,
  base: number, decos: Decoration[]): void {
  const map = new StepMap([d.oldFrom, d.oldTo - d.oldFrom, d.newTo - d.newFrom])
  const encoder = before.textContent === after.textContent ? reviewEncoder : textEncoder
  const changes = ChangeSet.create(before, undefined, encoder).addSteps(after, [map], true).changes
  // A rewritten sentence should read as a pair, not a puzzle of short,
  // accidentally matching characters. Keep distant edits independent.
  const ranges: { fromA: number; toA: number; fromB: number; toB: number }[] = []
  for (const { fromA, toA, fromB, toB } of changes) {
    const last = ranges.at(-1)
    if (before.isTextblock && last && fromA - last.toA <= 8 &&
        !/[。！？!?\n]/.test(before.textBetween(last.toA, fromA))) {
      last.toA = toA
      last.toB = toB
    } else ranges.push({ fromA, toA, fromB, toB })
  }
  const only = ranges.length === 1 ? ranges[0] : undefined
  if (only && before.isTextblock && before.content.size >= 12 &&
      only.toA - only.fromA >= before.content.size * .75 && only.toB - only.fromB >= after.content.size * .75) {
    only.fromA = only.fromB = 0
    only.toA = before.content.size
    only.toB = after.content.size
  }
  for (const { fromA, toA, fromB, toB } of ranges) {
    if (fromA < toA) {
      const text = before.textBetween(fromA, toA, '\n', n => String(n.attrs.alt || n.attrs.label || n.type.name))
      if (text) decos.push(Decoration.widget(base + fromB, view => {
        const old = view.dom.ownerDocument.createElement('span')
        old.className = 'ai-original-text'
        old.setAttribute('contenteditable', 'false')
        old.inert = true
        old.textContent = before.isTextblock ? text : text.replace(/^\n|\n$/g, '')
        return old
      }, { side: -1, ignoreSelection: true, stopEvent: () => true }))
    }
    if (fromB < toB) after.nodesBetween(fromB, toB, (node, pos) => {
      if (node.isText) {
        decos.push(Decoration.inline(base + Math.max(pos, fromB), base + Math.min(pos + node.nodeSize, toB),
          { class: 'ai-compare-added' }))
      } else if (node.isAtom && pos >= fromB && pos + node.nodeSize <= toB) {
        decos.push(Decoration.node(base + pos, base + pos + node.nodeSize, { class: 'ai-compare-added is-node' }))
        return false
      }
      return true
    })
  }
}
