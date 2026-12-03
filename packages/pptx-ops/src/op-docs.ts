import textMd from './prompts/ops/text.md?raw'
import elementMd from './prompts/ops/element.md?raw'
import insertMd from './prompts/ops/insert.md?raw'
import tableMd from './prompts/ops/table.md?raw'
import slideMd from './prompts/ops/slide.md?raw'
import deckMd from './prompts/ops/deck.md?raw'

export type OpGroup = 'text' | 'element' | 'insert' | 'table' | 'slide' | 'deck'

export interface OpDoc {

  sig: string

  group: OpGroup

  aiCallable?: false

  pending?: true

  examples: string[]

  body: string
}

export interface OpGuide {
  group: OpGroup

  title: string

  summary: string

  content: string
}

const GROUP_ORDER: OpGroup[] = ['text', 'element', 'insert', 'table', 'slide', 'deck']

const SOURCES: Record<OpGroup, string> = {
  text: textMd,
  element: elementMd,
  insert: insertMd,
  table: tableMd,
  slide: slideMd,
  deck: deckMd,
}

const HEADING_RE = /^### ([A-Za-z][A-Za-z0-9]*)(?:\s+\(([^)]*)\))?\s*$/
const SIG_RE = /^`([^`]+)`\s*$/
const FENCE_JSON_RE = /^```json\s*$/
const FENCE_END_RE = /^```\s*$/

function parseGroup(group: OpGroup, md: string): { docs: Record<string, OpDoc>; guide: OpGuide } {
  const lines = md.split(/\r?\n/)
  const docs: Record<string, OpDoc> = {}
  let title = ''
  let summary = ''
  let i = 0

  for (; i < lines.length && !HEADING_RE.test(lines[i]!); i++) {
    const line = lines[i]!
    if (!title && line.startsWith('# ')) title = line.slice(2).trim()
    else if (title && !summary && line.startsWith('> ')) summary = line.slice(2).trim()
  }
  if (!title || !summary) {
    throw new Error(`op docs (${group}): missing "# Title" / "> summary" header`)
  }
  while (i < lines.length) {
    const heading = HEADING_RE.exec(lines[i]!)
    if (!heading) {
      i++
      continue
    }
    const name = heading[1]!
    const flags = (heading[2] ?? '')
      .split(',')
      .map((f) => f.trim())
      .filter(Boolean)
    for (const flag of flags) {
      if (flag !== 'not-ai-callable' && flag !== 'pending') {
        throw new Error(`op docs (${group}): unknown flag "${flag}" on ### ${name}`)
      }
    }
    if (docs[name]) throw new Error(`op docs (${group}): duplicate block ### ${name}`)

    i++
    while (i < lines.length && lines[i]!.trim() === '') i++
    const sigMatch = i < lines.length ? SIG_RE.exec(lines[i]!) : null
    if (!sigMatch) {
      throw new Error(
        `op docs (${group}): ### ${name} must be followed by its signature in backticks`,
      )
    }
    const sig = sigMatch[1]!
    i++

    const bodyLines: string[] = []
    const examples: string[] = []
    let fence: string[] | null = null
    while (i < lines.length && !HEADING_RE.test(lines[i]!)) {
      const line = lines[i]!
      if (fence) {
        if (FENCE_END_RE.test(line)) {
          examples.push(fence.join('\n'))
          fence = null
        } else fence.push(line)
      } else if (FENCE_JSON_RE.test(line)) {
        fence = []
      }
      bodyLines.push(line)
      i++
    }
    if (fence) throw new Error(`op docs (${group}): unterminated json fence in ### ${name}`)
    docs[name] = {
      sig,
      group,
      ...(flags.includes('not-ai-callable') ? { aiCallable: false as const } : {}),
      ...(flags.includes('pending') ? { pending: true as const } : {}),
      examples,
      body: bodyLines.join('\n').trim(),
    }
  }
  return { docs, guide: { group, title, summary, content: md } }
}

const parsed = GROUP_ORDER.map((g) => parseGroup(g, SOURCES[g]))

export const OP_DOCS: Record<string, OpDoc> = Object.assign({}, ...parsed.map((p) => p.docs))

export const OP_GUIDES: Record<OpGroup, OpGuide> = Object.fromEntries(
  parsed.map((p) => [p.guide.group, p.guide]),
) as Record<OpGroup, OpGuide>

function callableNames(group?: OpGroup): string[] {
  return Object.keys(OP_DOCS).filter((n) => {
    const d = OP_DOCS[n]!
    return (group === undefined || d.group === group) && d.aiCallable !== false && !d.pending
  })
}

export function opVocabulary(): string {
  return GROUP_ORDER.map((g) => `- ${g}: ${callableNames(g).join(', ')}`).join('\n')
}

export function opUsage(name: string): string | undefined {
  const doc = OP_DOCS[name]
  if (!doc || doc.pending) return undefined
  return `Usage: ${name} ${doc.sig}`
}

export function opSignatureIndex(): string {
  return GROUP_ORDER.map(
    (g) =>
      `## ${g}\n${callableNames(g)
        .map((n) => `${n} ${OP_DOCS[n]!.sig}`)
        .join('\n')}`,
  ).join('\n')
}

export function opGuide(group: string): string | undefined {
  return (OP_GUIDES as Record<string, OpGuide | undefined>)[group]?.content
}

export function opGuideCatalog(): string {
  return GROUP_ORDER.map((g) => `${g} — ${OP_GUIDES[g].summary}`).join('\n')
}

export const OP_GROUPS: readonly OpGroup[] = GROUP_ORDER
