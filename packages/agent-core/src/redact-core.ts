const OPEN = '{{'
const CLOSE = '}}'

export const MAX_LABEL_LENGTH = 40

const LABEL_STRIP = /[{}<>="']/g
const LABEL_STRIP_COMMENT = /[{}<>="'*/]/g

export interface SanitizeLabelOptions {

  forComment?: boolean
}

export function sanitizeLabel(raw: string, options: SanitizeLabelOptions = {}): string {
  return raw
    .replace(options.forComment ? LABEL_STRIP_COMMENT : LABEL_STRIP, '')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, MAX_LABEL_LENGTH)
    .trim()
}

export function placeholderSource(label: string): string {
  return `${OPEN}${sanitizeLabel(label) || 'private'}${CLOSE}`
}

export function isWholePlaceholder(text: string): boolean {
  const t = text.trim()
  return t.startsWith(OPEN) && t.endsWith(CLOSE) && t.length > OPEN.length + CLOSE.length
}

export function readPlaceholderLabel(text: string): string | null {
  const t = text.trim()
  if (!isWholePlaceholder(t)) return null
  return sanitizeLabel(t.slice(OPEN.length, t.length - CLOSE.length)) || null
}

export function collectPlaceholders(text: string): string[] {
  return [...text.matchAll(/\{\{[^{}]*\}\}/g)].map((m) => m[0])
}

export interface PlaceholderIssue {

  found: string

  expected: string
  reason: 'missing' | 'unknown' | 'split'
}

function leftoverBraces(text: string): string[] {
  const masked = text.replace(/\{\{[^{}]*\}\}/g, (m) => ' '.repeat(m.length))
  const out: string[] = []
  for (const m of masked.matchAll(/\{\{|\}\}/g)) out.push(m[0])
  for (const m of masked.matchAll(/(?<!\{)\{[^{}]*\}(?!\})/g)) out.push(m[0])
  return out
}

export function checkPlaceholders(before: string, after: string): PlaceholderIssue[] {
  const issues: PlaceholderIssue[] = []
  for (const stray of leftoverBraces(after)) {
    issues.push({ found: stray, expected: '', reason: 'split' })
  }

  const gotCounts = new Map<string, number>()
  for (const m of collectPlaceholders(after)) gotCounts.set(m, (gotCounts.get(m) ?? 0) + 1)
  const wantCounts = new Map<string, number>()
  for (const m of collectPlaceholders(before)) wantCounts.set(m, (wantCounts.get(m) ?? 0) + 1)

  for (const [marker, want] of wantCounts) {
    const have = gotCounts.get(marker) ?? 0
    if (have < want) {
      issues.push({ found: have ? marker : '', expected: marker, reason: 'missing' })
    }
  }
  for (const [marker, have] of gotCounts) {
    if (!wantCounts.has(marker)) {
      issues.push({ found: marker, expected: '', reason: 'unknown' })
      continue
    }
    if (have > (wantCounts.get(marker) ?? 0)) {
      issues.push({ found: marker, expected: marker, reason: 'unknown' })
    }
  }
  return issues
}

export interface PlaceholderSpec {

  subject: string

  opening: string

  boundary: string

  middle: readonly string[]
}

export function placeholderInstruction(labels: readonly string[], spec: PlaceholderSpec): string {
  const list = [...new Set(labels)].map((l) => `- ${placeholderSource(l)}`).join('\n')
  return [
    '## Private placeholders',
    `This ${spec.subject} contains {{...}} placeholders. ${spec.opening}`,
    '',
    'Treat every placeholder as one indivisible object:',
    '- Copy it character for character — same letters, same order, same spacing.',
    `- Never split it across ${spec.boundary} or put a space inside it.`,
    '- Never merge two into one, never split one into several, never reorder them.',
    '- Never rename, translate, re-case, expand or shorten it.',
    '- Never drop one, and never add a placeholder that was not already there.',
    '',
    ...spec.middle,
    '',
    `The placeholders in this ${spec.subject}:`,
    list,
  ].join('\n')
}
