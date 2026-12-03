import type { Editor } from '@tiptap/core'

export interface OutlineItem {

  level: number

  text: string

  pos: number
}

export function collectOutline(editor: Editor): OutlineItem[] {
  const items: OutlineItem[] = []
  editor.state.doc.descendants((node, pos) => {
    if (node.type.name !== 'heading') return
    const text = node.textContent.replace(/\s+/g, ' ').trim()
    if (!text) return
    const level = node.attrs.level
    items.push({
      level: typeof level === 'number' ? Math.min(Math.max(Math.round(level), 1), 6) : 1,
      text,
      pos,
    })
  })
  return items
}
