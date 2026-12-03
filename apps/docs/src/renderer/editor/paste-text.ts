import type { ResolvedPos } from '@tiptap/pm/model'
import { Fragment, Slice } from '@tiptap/pm/model'
import type { EditorView } from '@tiptap/pm/view'
import { PARA_FORMAT_ATTRS } from './caret-marks'

export function singleCellPasteText(html: string): string | null {
  if (!/<table/i.test(html)) return null
  try {
    const doc = new window.DOMParser().parseFromString(html, 'text/html')
    const body = doc.body
    const tables = body.querySelectorAll('table')
    if (tables.length !== 1) return null
    const table = tables[0]!

    if ((body.textContent ?? '').trim() !== (table.textContent ?? '').trim()) return null
    if (
      [...body.querySelectorAll('img,svg,video,hr')].some((element) => !table.contains(element))
    ) {
      return null
    }

    if (table.querySelector('table')) return null
    const rows = [...table.querySelectorAll('tr')]
    if (rows.length === 0) return null
    const lines: string[] = []
    for (const row of rows) {
      const cells = row.querySelectorAll('td,th')

      if (cells.length !== 1) return null

      let text = ''
      for (const node of cells[0]!.childNodes) {
        if (node.nodeType === 3  ) text += node.textContent ?? ''
        else if (node.nodeName === 'BR') text += '\n'
        else return null
      }
      lines.push(text)
    }
    const text = lines.join('\n')
    return text.trim() ? text : null
  } catch {
    return null
  }
}

export function pasteTextSlice(text: string, $context: ResolvedPos, view: EditorView): Slice {

  const marks = view.state.storedMarks ?? $context.marks()
  const schema = view.state.schema
  const paragraph = schema.nodes.docParagraph

  let attrs: Record<string, unknown> | null = null
  for (let depth = $context.depth; depth >= 1; depth--) {
    const node = $context.node(depth)
    if (node.type === paragraph) {
      const picked: Record<string, unknown> = {}
      for (const key of PARA_FORMAT_ATTRS) if (key in node.attrs) picked[key] = node.attrs[key]
      attrs = picked
      break
    }
  }

  const blocks = text
    .split(/(?:\r\n?|\n)+/)
    .map((line) => paragraph.create(attrs, line ? schema.text(line, marks) : null))

  return new Slice(Fragment.from(blocks), 1, 1)
}
