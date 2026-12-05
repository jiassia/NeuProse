import type { Node as PmNode } from '@tiptap/pm/model'
import { parseDocText } from './docText'
import type { SourceMap } from './sourceSplice'

type Range = { from: number; to: number }

/** Map selection endpoints in literal text. Raw syntax with no visual counterpart stays in the source view's bookmark. */
export function mapViewSelection(doc: PmNode, map: SourceMap | null, source: string, range: Range, origin: 'visual' | 'source'): Range | undefined {
  if (!map) return
  const envelope = parseDocText(source)
  if (map.units.map(unit => unit.core + unit.glue).join('') !== envelope.body) return
  let raw = Number(envelope.bom) + envelope.frontmatter.length
  const offsets: number[] = []
  doc.forEach((_node, pos) => offsets.push(pos))
  let from: number | undefined, to: number | undefined
  for (const unit of map.units) {
    let searchFrom = 0
    for (let index = unit.first; index < unit.first + unit.count && index < doc.childCount; index++) {
      doc.child(index).descendants((node, pos) => {
        if (!node.isText || !node.text) return
        const start = unit.core.indexOf(node.text, searchFrom)
        if (start < 0) return
        searchFrom = start + node.text.length
        // For repeated literals or markup destinations there is no unique mapping.
        if (unit.core.indexOf(node.text) !== unit.core.lastIndexOf(node.text)) return
        const visual = offsets[index]! + 1 + pos
        const a = origin === 'visual' ? visual : raw + start
        const b = origin === 'visual' ? raw + start : visual
        if (from === undefined && range.from >= a && range.from <= a + node.text.length) from = b + range.from - a
        if (to === undefined && range.to >= a && range.to <= a + node.text.length) to = b + range.to - a
      })
    }
    if (from !== undefined && to !== undefined) return { from, to }
    raw += unit.core.length + unit.glue.length
  }
}
