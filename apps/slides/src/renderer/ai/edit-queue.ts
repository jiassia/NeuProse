import { textForModel } from './redact-view'
import type {
  GroupRenderNode,
  RenderNode,
  RenderNodeType,
  RenderSlide,
  TableRenderNode,
} from '@neuprose/pptx-render'
import type { StringKey } from '../i18n/locale'

export const NODE_NOUN_KEY: Record<RenderNodeType, StringKey> = {
  text: 'aiElText',
  shape: 'aiElShape',
  picture: 'aiElPicture',
  table: 'aiElTable',
  chart: 'aiElChart',
  group: 'aiElGroup',
  'placeholder-chip': 'aiElShape',
}

export const EDIT_QUEUE_MAX = 10

export const EDIT_INSTRUCTION_MAX = 500

export type EditQueueStatus = 'pending' | 'running' | 'done' | 'failed' | 'skipped'

export interface EditTargetRef {

  id: string

  sourceId: string
  type: RenderNodeType
}

export interface EditQueueItem {
  key: string

  slideIndex: number

  targets: EditTargetRef[]
  instruction: string
  status: EditQueueStatus
  error?: string
}

export interface NodeDescriptor {
  type: RenderNodeType

  text?: string

  promptText?: string
  rows?: number
  cols?: number
}

export function anchorId(node: RenderNode): string {
  return node.durableId ?? node.sourceId
}

function plainText(node: RenderNode, forDisplay = true): string {
  if (node.type === 'shape' || node.type === 'text') {
    return textForModel(node, forDisplay).replace(/\n/g, ' ').trim()
  }
  if (node.type === 'table') {
    return (
      textForModel(node, forDisplay)
        .split('\n')
        .find((t) => t.trim().length > 0)
        ?.trim() ?? ''
    )
  }
  return ''
}

export function describeNode(node: RenderNode): NodeDescriptor {

  const text = plainText(node, true).replace(/\s+/g, ' ')
  const promptText = plainText(node, false).replace(/\s+/g, ' ')
  const desc: NodeDescriptor = { type: node.type }
  if (text) desc.text = text
  if (promptText && promptText !== text) desc.promptText = promptText
  if (node.type === 'table') {

    const table = node as TableRenderNode
    desc.rows = Math.max(0, table.gridY.length - 1)
    desc.cols = Math.max(0, table.gridX.length - 1)
  }
  return desc
}

export function truncate(text: string, max: number): string {
  return text.length > max ? `${text.slice(0, max)}…` : text
}

export function promptLabel(desc: NodeDescriptor): string {
  const kind =
    desc.type === 'table' && desc.rows && desc.cols
      ? `${desc.rows}x${desc.cols} table`
      : desc.type === 'text'
        ? 'text box'
        : desc.type

  const forModel = desc.promptText ?? desc.text
  return forModel ? `${kind}, "${truncate(forModel, 60)}"` : kind
}

export function buildSelectionInstruction(
  slideIndex: number,
  targets: ReadonlyArray<{ id: string; desc: NodeDescriptor }>,
  instruction: string,
): string {
  return [
    'The user invoked "Send now" for a fixed canvas selection.',
    `Apply the request on page ${slideIndex + 1} (slideIndex=${slideIndex}) to exactly these elements:`,
    ...targets.map((target) => `- ${target.id} (${promptLabel(target.desc)})`),
    '',
    `Requested change: ${instruction}`,
    '',
    'Use the listed ids directly. Do not infer or substitute a nearby element, and do not modify unlisted elements.',
  ].join('\n')
}

interface FoundNode {
  node: RenderNode

  depth: number
}

function findNode(
  nodes: RenderNode[],
  target: EditTargetRef,
  by: 'source' | 'durable',
  depth = 0,
): FoundNode | null {
  for (const n of nodes) {
    const idHit = by === 'source' ? n.sourceId === target.sourceId : n.durableId === target.id
    if (idHit && n.type === target.type) return { node: n, depth }
    if (n.type === 'group') {
      const hit = findNode((n as GroupRenderNode).children, target, by, depth + 1)
      if (hit) return hit
    }
  }
  return null
}

export type ResolveFailure = 'deleted' | 'ambiguous' | 'nested'

export type ResolvedItem =
  | { ok: true; item: EditQueueItem; slideIndex: number; nodes: RenderNode[] }
  | { ok: false; item: EditQueueItem; reason: ResolveFailure }

function findAllOnSlide(
  slide: RenderSlide,
  targets: EditTargetRef[],
  by: 'source' | 'durable',
): FoundNode[] | null {
  const found: FoundNode[] = []
  for (const t of targets) {
    const hit = findNode(slide.nodes, t, by)
    if (!hit) return null
    found.push(hit)
  }
  return found
}

function scanDeck(
  slides: RenderSlide[],
  targets: EditTargetRef[],
  by: 'source' | 'durable',
): { index: number; found: FoundNode[] }[] {
  const hits: { index: number; found: FoundNode[] }[] = []
  slides.forEach((slide, index) => {
    const found = findAllOnSlide(slide, targets, by)
    if (found) hits.push({ index, found })
  })
  return hits
}

export function resolveQueueItem(slides: RenderSlide[], item: EditQueueItem): ResolvedItem {
  let hits = scanDeck(slides, item.targets, 'source')
  if (hits.length === 0) hits = scanDeck(slides, item.targets, 'durable')
  if (hits.length === 0) return { ok: false, item, reason: 'deleted' }
  if (hits.length > 1) {

    const cached = hits.find((h) => h.index === item.slideIndex)
    if (!cached) return { ok: false, item, reason: 'ambiguous' }
    hits = [cached]
  }
  const { index, found } = hits[0]!
  if (found.some((f) => f.depth > 1)) return { ok: false, item, reason: 'nested' }
  return { ok: true, item, slideIndex: index, nodes: found.map((f) => f.node) }
}

export function resolveQueue(slides: RenderSlide[], items: EditQueueItem[]): ResolvedItem[] {
  return items.map((item) => resolveQueueItem(slides, item))
}

export function groupByPage(
  resolved: ResolvedItem[],
): { slideIndex: number; entries: Extract<ResolvedItem, { ok: true }>[] }[] {
  const byPage = new Map<number, Extract<ResolvedItem, { ok: true }>[]>()
  for (const r of resolved) {
    if (!r.ok) continue
    const list = byPage.get(r.slideIndex) ?? []
    list.push(r)
    byPage.set(r.slideIndex, list)
  }
  return [...byPage.entries()]
    .sort((a, b) => a[0] - b[0])
    .map(([slideIndex, entries]) => ({ slideIndex, entries }))
}

function describeEntry(entry: Extract<ResolvedItem, { ok: true }>): string {
  const targets = entry.nodes
    .map((n) => `${anchorId(n)} (${promptLabel(describeNode(n))})`)
    .join('; ')
  return `- ${targets}\n  Requested change: ${entry.item.instruction}`
}

export function buildPageInstruction(
  group: { slideIndex: number; entries: Extract<ResolvedItem, { ok: true }>[] },
  totalPages: number,
  pageOrdinal: number,
): string {
  const lines = [
    `The user marked specific elements and submitted them as one batch of edits.`,
    `This request covers page ${group.slideIndex + 1} (slideIndex=${group.slideIndex}) only` +
      (totalPages > 1 ? `, part ${pageOrdinal} of ${totalPages} in the batch.` : '.'),
    '',
    'Edits to apply, each naming the element it targets:',
    ...group.entries.map(describeEntry),
    '',
    'Apply exactly these changes to exactly these elements. Read other elements on',
    'the page when alignment or consistency requires it, but do not modify anything',
    'outside the listed targets, and do not touch other pages — they have their own',
    'requests in this batch.',
  ]
  return lines.join('\n')
}

export function buildSubmissionSummary(
  resolved: ResolvedItem[],
  label: (slideIndex: number, instruction: string) => string,
): string {
  return resolved
    .filter((r): r is Extract<ResolvedItem, { ok: true }> => r.ok)
    .map((r) => label(r.slideIndex, r.item.instruction))
    .join('\n')
}
