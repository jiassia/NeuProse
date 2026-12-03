import { placeholderSource } from './redact'
import type { GlyphRun, RenderNode, ShapeRenderNode, TextLine } from '@neuprose/pptx-render'

export function runTextForModel(run: GlyphRun, forDisplay = false): string {
  if (!forDisplay && run.redact) return placeholderSource(run.redact)
  return run.text
}

export function lineTextForModel(line: TextLine, forDisplay = false): string {
  return line.runs.map((r) => runTextForModel(r, forDisplay)).join('')
}

const isTextNode = (n: RenderNode): n is ShapeRenderNode => n.type === 'shape' || n.type === 'text'

function linesOf(node: { text?: { lines?: TextLine[] } }): TextLine[] {
  return node.text?.lines ?? []
}

export function textForModel(node: RenderNode, forDisplay = false): string {
  if (node.type === 'picture') {

    return !forDisplay && node.redact ? placeholderSource(node.redact) : ''
  }
  if (isTextNode(node)) {
    return linesOf(node)
      .map((line) => lineTextForModel(line, forDisplay))
      .join('\n')
  }
  if (node.type === 'table') {

    const byRow = new Map<number, string[]>()
    for (const cell of node.cells) {
      const text = linesOf(cell)
        .map((line) => lineTextForModel(line, forDisplay))
        .join(' ')
      const row = byRow.get(cell.y) ?? []
      row.push(text)
      byRow.set(cell.y, row)
    }
    return [...byRow.entries()]
      .sort((a, b) => a[0] - b[0])
      .map(([, r]) => r.join('\t'))
      .join('\n')
  }
  return ''
}

export function mediaLineForModel(node: RenderNode): string | null {
  if (node.type !== 'picture') return null
  return node.redact ? placeholderSource(node.redact) : null
}

export function redactLabelsOf(slide: { nodes: RenderNode[] }): string[] {
  const seen = new Set<string>()
  const visit = (nodes: RenderNode[]) => {
    for (const n of nodes) {
      if (n.type === 'group') {
        visit(n.children)
        continue
      }
      if (n.type === 'picture' && n.redact) {
        seen.add(n.redact)
        continue
      }
      if (!isTextNode(n)) continue
      for (const line of linesOf(n)) {
        for (const r of line.runs) if (r.redact) seen.add(r.redact)
      }
    }
  }
  visit(slide.nodes)
  return [...seen]
}

export function redactionCount(slide: { nodes: RenderNode[] }): number {
  return redactLabelsOf(slide).length
}
