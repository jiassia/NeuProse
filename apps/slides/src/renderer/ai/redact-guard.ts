import { placeholderSource } from './redact'
import type { RenderNode, RenderSlide } from '@neuprose/pptx-render'

const CONTENT_OPS = new Set([
  'setText',
  'deleteElement',
  'setTableCell',
  'tableMerge',
  'tableStructure',
  'ungroupElement',
  'replacePicture',
  'addMedia',
  'insertEquation',
  'pasteElements',
  'setShapeCustomGeometry',
])

const PAGE_DELETE_OPS = new Set(['deleteSlide'])

function labelOf(node: RenderNode): string | null {
  if (node.type === 'picture') return node.redact ?? null
  if (node.type === 'group') {
    for (const child of node.children) {
      const hit = labelOf(child)
      if (hit) return hit
    }
    return null
  }
  if (node.type !== 'shape' && node.type !== 'text') return null
  for (const line of node.text?.lines ?? []) {
    for (const run of line.runs) if (run.redact) return run.redact
  }
  return null
}

function targetOf(op: Record<string, unknown>, slide: RenderSlide | undefined): RenderNode | null {
  const id = op.elementId ?? (op.target as { el?: unknown } | undefined)?.el
  if (typeof id !== 'string' || !slide) return null
  const walk = (nodes: RenderNode[]): RenderNode | null => {
    for (const n of nodes) {
      if (n.id === id || n.sourceId === id) return n
      if (n.type === 'group') {
        const hit = walk(n.children)
        if (hit) return hit
      }
    }
    return null
  }
  return walk(slide.nodes)
}

function withheldOnSlide(slide: RenderSlide | undefined): string | null {
  if (!slide) return null
  const walk = (nodes: RenderNode[]): string | null => {
    for (const n of nodes) {
      if (n.type === 'group') {
        const hit = walk(n.children)
        if (hit) return hit
        continue
      }
      const label = labelOf(n)
      if (label) return label
    }
    return null
  }
  return walk(slide.nodes)
}

function pageOf(slideIndex: unknown, slides: RenderSlide[]): RenderSlide | undefined {
  if (typeof slideIndex === 'number') return slides[slideIndex]
  return undefined
}

export function redactGuardFor(
  op: Record<string, unknown>,
  slides: RenderSlide[],
  find = typeof op.find === 'string' ? op.find : undefined,
): { reason: string; label: string } | null {
  const name = String(op.op ?? '')
  if (!name) return null

  if (name === 'findReplace') {
    if (!find) return null

    const caseSensitive = op.matchCase === true
    const needle = caseSensitive ? find : find.toLowerCase()

    const walk = (nodes: RenderNode[]): string | null => {
      for (const n of nodes) {
        if (n.type === 'group') {
          const hit = walk(n.children)
          if (hit) return hit
          continue
        }
        if (n.type === 'picture' && n.redact) return n.redact
        if (n.type !== 'shape' && n.type !== 'text') continue
        for (const line of n.text?.lines ?? []) {
          for (const run of line.runs) {
            if (!run.redact) continue
            const hay = caseSensitive ? run.text : run.text.toLowerCase()
            if (hay.includes(needle)) return run.redact
          }
        }
      }
      return null
    }
    for (const slide of slides) {
      const label = walk(slide.nodes)
      if (label) {
        return {
          label,
          reason:
            `this replacement would rewrite text withheld from the model ({{${label}}}). ` +
            `The model was never shown those words, so it cannot have meant to change them. ` +
            `Rephrase around the placeholder instead.`,
        }
      }
    }
    return null
  }

  if (PAGE_DELETE_OPS.has(name)) {
    const label = withheldOnSlide(pageOf(op.slideIndex, slides))
    if (label) {
      return {
        label,
        reason: `deleting this page would drop a span withheld from the model ({{${label}}}). Clear the mark first if you really mean to remove it.`,
      }
    }
    return null
  }

  if (CONTENT_OPS.has(name)) {
    const label = labelOf(targetOf(op, pageOf(op.slideIndex, slides)) ?? ({} as RenderNode))
    if (label) {
      return {
        label,
        reason: `this edit would overwrite a span withheld from the model ({{${label}}}). Its words stay in the deck; rephrase around the placeholder instead of replacing them.`,
      }
    }
  }

  return null
}

export function guardPlaceholderLabel(label: string): string {
  return placeholderSource(label)
}
