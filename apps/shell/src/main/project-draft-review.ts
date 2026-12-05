import { writtenQuantities } from '../../../../packages/agent-runtime/src/focus-policy'
import { RuntimeError } from '../../../../packages/agent-runtime/src/types'

/** Count Unicode code points excluding whitespace. Punctuation and citation marks count. */
const lengthOf = (text: string) => Array.from(text.replace(/\s/gu, '')).length

export function reviewManuscriptDraft(lines: string[], input: Record<string, unknown>) {
  const { firstParagraph, lastParagraph, candidate, mode, maxCharacters } = input
  if (typeof firstParagraph !== 'number' || typeof lastParagraph !== 'number' ||
      !Number.isSafeInteger(firstParagraph) || !Number.isSafeInteger(lastParagraph) ||
      firstParagraph < 1 || lastParagraph < firstParagraph || lastParagraph > lines.length)
    throw new RuntimeError('INVALID_ARGUMENT', 'Choose an existing 1-based paragraph range.')
  if (typeof candidate !== 'string' || !candidate.trim() || candidate.length > 32000 ||
      (mode !== 'compression' && mode !== 'abstract'))
    throw new RuntimeError('INVALID_ARGUMENT', 'Provide a draft and its review mode.')
  if ((mode === 'compression' || maxCharacters !== undefined) &&
      (typeof maxCharacters !== 'number' || !Number.isSafeInteger(maxCharacters) || maxCharacters < 1 || maxCharacters > 32000))
    throw new RuntimeError('INVALID_ARGUMENT', 'Specify a positive character limit up to 32,000.')
  const required = input.retain ?? []
  if (!Array.isArray(required) || required.length > 40 || required.some(value =>
    typeof value !== 'string' || !value.trim() || value.length > 500))
    throw new RuntimeError('INVALID_ARGUMENT', 'Provide up to 40 short literal phrases to retain.')
  const paragraphs = lines.slice(firstParagraph - 1, lastParagraph)
  const original = paragraphs.join('\n')
  if (original.length > 250000) throw new RuntimeError('PAYLOAD_LIMIT', 'Narrow the paragraph range.')
  const sourceNumbers = writtenQuantities(original), candidateNumbers = writtenQuantities(candidate)
  const count = (items: string[]) => {
    const counts = new Map<string, number>()
    for (const item of items) counts.set(item, (counts.get(item) ?? 0) + 1)
    return counts
  }
  const oldCounts = count(sourceNumbers), newCounts = count(candidateNumbers)
  const removed = mode === 'compression'
    ? [...oldCounts].filter(([quantity, n]) => (newCounts.get(quantity) ?? 0) < n).map(([q]) => q) : []
  const unsupported = [...newCounts].filter(([quantity, n]) =>
    !oldCounts.has(quantity) || (mode === 'compression' && n > oldCounts.get(quantity)!)).map(([q]) => q)
  const sourceCitations = mode === 'compression' ? original.match(/\[(?:\d+(?:\s*[-–,，]\s*\d+)*|@[^\]\r\n]+)\]|\\(?:cite\w*|ref)\{[^}\r\n]+\}/gu) ?? [] : []
  const checks = [...new Set<string>([...required, ...sourceCitations])].map(phrase => {
    const at = paragraphs.findIndex(line => line.includes(phrase))
    return { phrase, sourceParagraph: at < 0 ? null : firstParagraph + at, retained: candidate.includes(phrase) }
  })
  const title = input.title, keywords = input.keywords ?? []
  if ((title !== undefined && (typeof title !== 'string' || !title.trim() || title.length > 300)) ||
      !Array.isArray(keywords) || keywords.length > 16 || keywords.some(k => typeof k !== 'string' || !k.trim() || k.length > 120))
    throw new RuntimeError('INVALID_ARGUMENT', 'Choose a short title and up to sixteen keywords.')
  const locate = (phrase: string) => {
    const at = paragraphs.findIndex(line => line.includes(phrase))
    return { phrase, sourceParagraph: at < 0 ? null : firstParagraph + at,
      status: at < 0 ? 'requires-author-review' : 'exact-passage' }
  }
  const coverage = mode === 'abstract' ? [...(typeof title === 'string' ? [title] : []), ...keywords,
    ...candidate.split(/[。！？!?\n]+/u).map(s => s.trim()).filter(Boolean)].map(locate) : []
  const before = lengthOf(original), after = lengthOf(candidate)
  const tooLong = typeof maxCharacters === 'number' && after > maxCharacters
  const firstMention = new Map<string, number>()
  paragraphs.forEach((line, index) => {
    for (const quantity of writtenQuantities(line))
      if (!firstMention.has(quantity)) firstMention.set(quantity, firstParagraph + index)
  })
  const evidence = [...new Set(candidateNumbers)].slice(0, 120).map(quantity => ({
    quantity, sourceParagraph: firstMention.get(quantity) ?? null,
  }))
  return { mode, firstParagraph, lastParagraph, before, after, removedCharacters: before - after,
    countRule: 'Unicode code points, including punctuation and citations, excluding whitespace',
    tooLong, removed, unsupported, checks, evidence, coverage,
    status: tooLong || removed.length || unsupported.length || coverage.some(item => item.sourceParagraph === null) || checks.some(item => !item.retained || item.sourceParagraph === null) ||
      (mode === 'compression' && after >= before) ? 'needs-review' : 'literal-checks-passed' }
}
