import {
  placeholderInstruction as buildInstruction,
  type PlaceholderSpec,
} from '@neuprose/agent-core/redact-core'

export const REDACT_MARK = 'redaction'

const DOC_SPEC: PlaceholderSpec = {
  subject: 'document',
  opening:
    'Each stands in for something the reader has deliberately withheld from you; you cannot see what is inside, and that is the point.',
  boundary: 'a line break',
  middle: [
    'Write the prose around them as if each stood for the words it replaces, so "call {{client phone}}" reads as a natural instruction to phone someone.',
    'If a request needs what a placeholder hides, write around it rather than guessing.',
    'A placeholder may stand in for a picture: treat it as an image that was withheld and write around it.',
  ],
}

export function placeholderInstruction(labels: readonly string[]): string {
  return buildInstruction(labels, DOC_SPEC)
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
