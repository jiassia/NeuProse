import type { WorkspaceFact } from '../../../../packages/project-store/src/conversation-index'

interface TextNode { type?: string; text?: string; content?: TextNode[] }

// The Word authority returns the native document tree. Read author text only,
// so styles, relationship IDs and cached metadata cannot be mistaken for prose.
export function manuscriptParagraphs(text: string, nativeWord: boolean): string[] {
  if (!nativeWord) return text.split(/\r\n|\n|\r/)
  const body = JSON.parse(text).body as TextNode | undefined
  if (body?.type !== 'doc') throw new Error('The editor did not return a Word document body.')
  const result: string[] = []
  function visit(node: TextNode) {
    if (['docParagraph', 'docHeading', 'docListItem'].includes(node.type ?? '')) {
      result.push((node.content ?? []).map(run => run.type === 'text' ? run.text : ' ').join(''))
    } else node.content?.forEach(visit)
  }
  visit(body)
  return result
}

export function checkManuscriptFact(text: string, path: string, fact: WorkspaceFact, nativeWord: boolean, start: number) {
  const lines = manuscriptParagraphs(text, nativeWord)
  if (start > lines.length) throw new Error('The requested paragraph offset exceeds the manuscript length.')
  const normalize = (value: string) => value.trim().normalize('NFC')
  const expected = normalize(fact.value)
  const label = normalize(fact.label)
  const exceptions = new Set(fact.exceptions?.split(/\r?\n/).map(normalize))
  const differences = []
  const paragraphs: number[] = []
  let compared = 0, excepted = 0, index = start
  for (; index < lines.length && differences.length < 40 && paragraphs.length < 120; index++) {
    const line = lines[index]!.trim()
    // Only compare a whole, explicitly named field. A subgroup, a different
    // unit or an incidental mention in prose must remain a separate assertion.
    const separator = line.search(/[:：=\t]/u)
    if (separator <= 0 || normalize(line.slice(0, separator).replace(/^[-*]\s+/u, '')) !== label) continue
    compared++
    paragraphs.push(index + 1)
    const actual = normalize(line.slice(separator + 1))
    if (actual === expected) continue
    const exception = path + ' | ' + line
    if (exceptions.has(normalize(exception))) { excepted++; continue }
    differences.push({ paragraph: index + 1, actual: actual.slice(0, 600), excerpt: line.slice(0, 700),
      ...(exception.length <= 6000 ? { exception } : {}) })
  }
  return { compared, excepted, differences, paragraphs, totalParagraphs: lines.length, ...(index < lines.length ? { nextOffset: index } : {}) }
}
