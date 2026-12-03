import {
  placeholderInstruction as buildInstruction,
  placeholderSource,
  type PlaceholderSpec,
} from '@neuprose/agent-core/redact-core'

const SLIDES_SPEC: PlaceholderSpec = {
  subject: 'presentation',
  opening:
    'Each stands in for something the reader has deliberately withheld from you; you cannot see what is inside, and that is the point.',
  boundary: 'a line break',
  middle: [
    'Write the prose around them as if each stood for the words it replaces, so "call {{client phone}}" reads as a natural instruction to phone someone.',
    'If a request needs what a placeholder hides, write around it rather than guessing.',
    'A placeholder may stand in for withheld media: a picture, a video or an audio clip. Treat it as content you were not given and write around it — you cannot open it, fetch it, or infer anything from how long or how large it is.',
  ],
}

export function placeholderInstruction(labels: readonly string[]): string {
  return buildInstruction(labels, SLIDES_SPEC)
}

export type MediaKind = 'picture' | 'video' | 'audio'

export interface MediaNodeLike {
  type?: string

  redact?: string
  name?: string
  media?: { kind: 'video' | 'audio'; target?: string; external?: boolean }
  transform?: { x: number; y: number; w: number; h: number }
  [key: string]: unknown
}

export interface MediaModelView {
  kind: MediaKind

  name?: string

  label?: string

  placeholder?: string

  frame?: { x: number; y: number; w: number; h: number }

  target?: string
  external?: boolean
}

export function isWithheldMedia(node: MediaNodeLike): boolean {
  return typeof node.redact === 'string' && node.redact !== ''
}

export function mediaLabelOf(node: MediaNodeLike): string | null {
  return isWithheldMedia(node) ? (node.redact as string) : null
}

function mediaKindOf(node: MediaNodeLike): MediaKind {
  return node.media?.kind ?? 'picture'
}

export function mediaModelView(node: MediaNodeLike): MediaModelView {
  const kind = mediaKindOf(node)
  const label = mediaLabelOf(node)
  if (label !== null) {

    return { kind, label, placeholder: placeholderSource(label) }
  }
  const view: MediaModelView = { kind }
  if (node.name) view.name = node.name
  if (node.transform) view.frame = { ...node.transform }
  if (node.media?.target) view.target = node.media.target
  if (node.media?.external) view.external = true
  return view
}

export {
  MAX_LABEL_LENGTH,
  checkPlaceholders,
  collectPlaceholders,
  isWholePlaceholder,
  placeholderSource,
  readPlaceholderLabel,
  sanitizeLabel,
  type PlaceholderIssue,
} from '@neuprose/agent-core/redact-core'
