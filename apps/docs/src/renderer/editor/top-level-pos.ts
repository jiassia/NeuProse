import type { Node as PmNode } from '@tiptap/pm/model'
import type { EditorView } from '@tiptap/pm/view'

interface ChildDesc {
  dom: Node
  size: number
}

export class TopLevelPositions {
  private map: Map<Node, { from: number; to: number }> | null = null
  private doc: PmNode | null = null

  constructor(private readonly view: EditorView) {}

  invalidate(): void {
    this.map = null
    this.doc = null
  }

  of(el: Element): { from: number; to: number } | null {
    let top: Element | null = el
    while (top && top.parentElement !== this.view.dom) top = top.parentElement
    if (!top) return null
    const cur = this.view.state.doc
    if (!this.map || this.doc !== cur) {
      this.map = new Map()
      const { children } = (this.view as unknown as { docView: { children: ChildDesc[] } }).docView
      let pos = 0
      for (const child of children) {
        if (child.size > 0) this.map.set(child.dom, { from: pos, to: pos + child.size })
        pos += child.size
      }
      this.doc = cur
    }
    const hit = this.map.get(top)
    if (hit) return hit
    try {
      const $inside = cur.resolve(this.view.posAtDOM(top, 0))
      if ($inside.depth < 1) return null
      const from = $inside.before(1)
      const to = $inside.after(1)
      if (this.view.nodeDOM(from) !== top) return null
      return { from, to }
    } catch {
      return null
    }
  }
}
