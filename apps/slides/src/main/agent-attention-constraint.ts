import { elementDurableId, type OpenedPptx, type SlideElement } from '@neuprose/pptx-engine'
import { runTxn } from '@neuprose/pptx-ops'
import { AgentWorkspaceAuthorityError } from '../../../../packages/electron-utils/src/agent-workspace-wire'
import type { SlidesAttention } from './agent-focus'
import type { Session } from './session-state'

function authorState(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(authorState)
  if (!value || typeof value !== 'object') return value
  return Object.fromEntries(
    Object.entries(value)
      .filter(([key]) => key !== 'structureDirty' && key !== 'dirty' && !/^dirty[A-Z]/.test(key))
      .map(([key, item]) => [key, authorState(item)]),
  )
}
function outsideSelection(opened: OpenedPptx, attention: SlidesAttention): string {
  const selected = new Set(attention.selectedRuntimeIds)
  const stable = new Set(attention.selectedIds)
  const project = (elements: readonly SlideElement[]): unknown[] =>
    elements.flatMap((element) => {
      if (selected.has(element.id) || stable.has(elementDurableId(element) ?? '')) return []
      return [
        {
          ...element,
          ...(element.type === 'group' ? { children: project(element.children) } : {}),
        },
      ]
    })
  const deck = {
    ...opened.deck,
    slides: opened.deck.slides.map((slide) => ({
      ...slide,
      elements: slide.path === attention.partPath ? project(slide.elements) : slide.elements,
    })),
  }
  return JSON.stringify(authorState(deck))
}
function archiveUnchanged(
  before: OpenedPptx['archive']['entries'],
  after: OpenedPptx['archive']['entries'],
): boolean {
  if (before.size !== after.size) return false
  for (const [path, bytes] of before) {
    const next = after.get(path)
    if (
      !next ||
      next.byteLength !== bytes.byteLength ||
      bytes.some((value, index) => value !== next[index])
    )
      return false
  }
  return true
}

export function assertSlidesAttentionConstraint(
  session: Session,
  ops: unknown[],
  attention: SlidesAttention | undefined,
): void {
  if (!attention?.limitToFocus) return
  if (attention.kind !== 'slide' || !attention.selectedRuntimeIds.length)
    throw new AgentWorkspaceAuthorityError(
      'FOCUS_REQUIRED',
      'A selection-only request requires selected native objects at Send',
    )
  const archive = Object.assign(
    Object.create(Object.getPrototypeOf(session.opened.archive)),
    session.opened.archive,
    { entries: new Map(session.opened.archive.entries) },
  ) as OpenedPptx['archive']
  const isolated: OpenedPptx = { deck: structuredClone(session.opened.deck), archive }
  const result = runTxn(isolated, {
    ops: ops as Parameters<typeof runTxn>[1]['ops'],
    isolation: 'atomic',
  })
  if (!result.applied || result.failures?.length)
    throw new AgentWorkspaceAuthorityError(
      'DATA_INVALID',
      'Native transaction could not be validated for its selected object scope',
    )
  if (
    outsideSelection(session.opened, attention) !== outsideSelection(isolated, attention) ||
    !archiveUnchanged(session.opened.archive.entries, isolated.archive.entries)
  )
    throw new AgentWorkspaceAuthorityError(
      'RANGE_DENIED',
      'The native transaction changes content, slide structure or package parts outside the selected objects',
    )
}
