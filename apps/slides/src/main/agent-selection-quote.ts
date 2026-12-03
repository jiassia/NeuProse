import type { Slide, SlideElement } from '@neuprose/pptx-engine'
import type { SlidesAttention } from './agent-focus'
import { chartSelectionDescription, pictureSelectionDescription } from '../renderer/ai/selection-media'
import { compactSelectionText, selectedGroupHeading, selectedPlaceholderText, selectedShapeText, selectedTableText, withheldSelectionText } from '../shared/selection-object'

const marker = (label: string) => `{{${label}}}`
const label = (index: number, count: number) => `第 ${index + 1} 页 · 选中 ${count} 个对象`

function bodyText(body: { paragraphs: Array<{ runs: Array<{ text: string; redact?: string }> }> } | undefined): string {
  return (body?.paragraphs ?? []).map((p) => p.runs.map((r) => r.redact ? marker(r.redact) : r.text).join('')).join('\n')
}

function nodeParts(node: SlideElement, hidden?: string): string[][] {
  const mark = hidden ?? node.redact
  if (mark) return [[withheldSelectionText(mark)]]
  if (node.type === 'shape' || node.type === 'text') return [[selectedShapeText(node.type, node.presetGeometry, bodyText(node.text).trim())]]
  if (node.type === 'table') {
    const content = node.rows.map((row) => row.filter((cell) => !cell.merged).map((cell) => bodyText(cell.text)).join('\t')).join('\n').trim()
    return [[selectedTableText(content)]]
  }
  const children = node.type === 'group' ? node.children : node.type === 'passthrough' ? node.previewShapes : undefined
  if (children?.length) {
    const parts = [[selectedGroupHeading(node.type === 'passthrough' && node.kind === 'smartart')]]
    for (const child of children) {
      if (child.type === 'passthrough' && child.noChip && !child.previewShapes?.length && !child.previewPicture) continue
      parts.push(['\n'], ...nodeParts(child))
    }
    return parts
  }
  if (node.type === 'group') return [[selectedGroupHeading(false)]]
  if (node.type === 'picture') return [[pictureSelectionDescription(node.media?.kind ?? 'picture', node.name, node.descr)]]
  if (node.type === 'chart') return [[chartSelectionDescription(node.chart.title, node.chart.catAxis?.title, node.chart.valAxis?.title), '图表']]
  if (node.type === 'passthrough' && node.previewPicture) return nodeParts(node.previewPicture)
  return [[selectedPlaceholderText(node.type === 'passthrough' ? node.kind : 'unknown')]]
}

function matchesParts(parts: string[][], candidate: string, limited: boolean): boolean {
  let positions = new Set([0])
  for (const part of parts) {
    const next = new Set<number>()
    for (const position of positions) {
      if (limited && position === candidate.length) return true
      for (const choice of part) {
        const text = compactSelectionText(choice)
        if (candidate.startsWith(text, position)) next.add(position + text.length)
        else if (limited && text.startsWith(candidate.slice(position))) return true
      }
    }
    if (!next.size) return false
    positions = next
  }
  return positions.has(candidate.length)
}

function findNode(nodes: readonly SlideElement[], id: string, hidden?: string): { node: SlideElement; hidden?: string | undefined } | null {
  for (const node of nodes) {
    const mark = hidden ?? node.redact
    if (node.id === id) return { node, hidden: mark }
    if (node.type === 'group') {
      const hit = findNode(node.children, id, mark)
      if (hit) return hit
    }
  }
  return null
}

export function nativeSelectionQuote(slides: readonly Slide[], attention: SlidesAttention, selectedText?: string, excerpt?: string): { label: string; excerpt?: string } | null {
  const index = attention.slideIndex
  const slide = index === undefined ? undefined : slides[index]
  if (!slide || !attention.selectedRuntimeIds.length) return null
  const nodes = attention.selectedRuntimeIds.map((id) => findNode(slide.elements, id))
  if (nodes.some((item) => !item)) return null
  const parts = nodes.flatMap((item, i) => [...(i ? [['\n']] : []), ...nodeParts(item!.node, item!.hidden)])
  if (excerpt === undefined) return { label: label(index!, nodes.length) }

  const notice = '\n（引用内容仅包含前 16,000 个字符）'
  const limited = excerpt.endsWith(notice) && Array.from(excerpt.slice(0, -notice.length)).length === 16000
  const candidate = compactSelectionText(limited ? excerpt.slice(0, -notice.length) : excerpt)
  const source = compactSelectionText(parts.map((part) => part[0]).join(''))
  const valid = selectedText !== undefined
    ? selectedText === excerpt && !!candidate && source.includes(candidate)
    : matchesParts(parts, candidate, limited)
  return valid ? { label: label(index!, nodes.length), ...(excerpt ? { excerpt } : {}) } : { label: label(index!, nodes.length) }
}
