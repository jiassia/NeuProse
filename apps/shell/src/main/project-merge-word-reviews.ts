import { createHash } from 'node:crypto'
import { posix } from 'node:path'
import { parseDocx, type Block, type CommentInfo, type Run, type TableModel } from '@neuprose/docx-engine'
import { RuntimeError } from '../../../../packages/agent-runtime/src/types'

export const wordReviewSourceField = { type: 'object', additionalProperties: false, required: ['path', 'version'], properties: {
  path: { type: 'string', minLength: 1, maxLength: 4096 }, version: { type: 'string', pattern: '^disk:[0-9a-f]{64}$' },
} }
export const mergeWordReviewsSchema = {
  type: 'object', additionalProperties: false, required: ['manuscript', 'copies', 'output', 'language'], properties: {
    manuscript: wordReviewSourceField, copies: { type: 'array', minItems: 1, maxItems: 10, items: wordReviewSourceField },
    output: { type: 'string', maxLength: 4096 }, language: { enum: ['zh', 'en'], type: 'string' },
  },
}
interface Source { path: string; version: string }
interface Paragraph { place: string; text: string; ranges: Map<string, { start: number; end: number; divided: boolean }> }
type Anchor = { key: string; quote: string; place?: string }
type Merged = { text: string; author: string; date?: string; image: boolean; anchor: Anchor; parent?: string; sources: { path: string; id: string; done: boolean }[] }

const hash = (text: string | Buffer) => createHash('sha256').update(text).digest('hex')
function invalid(message: string): never { throw new RuntimeError('INVALID_ARGUMENT', message) }
function source(value: unknown): Source {
  const file = value as Partial<Source> | undefined
  if (typeof file?.path !== 'string' || !/\.docx$/i.test(file.path) || typeof file.version !== 'string' || !/^disk:[a-f0-9]{64}$/.test(file.version))
    invalid('Select a saved DOCX and the disk version returned by folder_read.')
  return { path: file.path, version: file.version }
}
function bodyParagraphs(blocks: Block[]): Paragraph[] {
  const out: Paragraph[] = []
  function paragraph(runs: Run[], place: string) {
    const ranges: Paragraph['ranges'] = new Map()
    let text = ''
    for (const run of runs) {
      if (run.del) continue
      const start = text.length
      text += run.text
      if (start === text.length) continue
      for (const id of run.commentIds ?? []) {
        const prev = ranges.get(id)
        ranges.set(id, { start: prev?.start ?? start, end: text.length, divided: !!prev && (prev.divided || prev.end !== start) })
      }
    }
    out.push({ place, text, ranges })
  }
  function table(model: TableModel, place: string) {
    model.rows.forEach((row, r) => row.forEach((cell, c) => {
      const cellPlace = place + '.R' + (r + 1) + 'C' + (c + 1)
      cell.richParas?.forEach((p, i) => paragraph(p.runs, cellPlace + '.P' + (i + 1)))
      cell.nestedTables?.forEach((nested, i) => table(nested, cellPlace + '.T' + (i + 1)))
    }))
  }
  blocks.forEach((block, i) => {
    if (block.hidden) return
    if (block.table) table(block.table, 'T' + (i + 1))
    else if (block.runs) paragraph(block.runs, 'P' + (i + 1))
  })
  return out
}
function anchorFor(id: string, locations: Paragraph[], byText: Map<string, Paragraph[]>, file: string): Anchor {
  if (!locations.length) return { key: JSON.stringify([file, id]), quote: '' }
  const parts = locations.map(p => { const range = p.ranges.get(id)!; return p.text.slice(range.start, range.end) })
  const quote = parts.join('\n'), first = locations[0]!, range = first.ranges.get(id)!
  const target = byText.get(first.text)
  if (locations.length === 1 && !range.divided && quote.trim() && target?.length === 1)
    return { place: target[0]!.place, quote, key: JSON.stringify([target[0]!.place, range.start, range.end]) }
  // Without a unique matching author paragraph, never silently move the opinion to another occurrence.
  return { quote, key: JSON.stringify(locations.map(p => [p.place, p.text, p.ranges.get(id)])) }
}
const labels = {
  zh: { title: '合并审阅意见', target: '稿件', located: '已定位', unplaced: '待定位', files: '核对版本', quote: '原文', pending: '待处理', done: '已处理', reply: '回复', image: '图片批注，见审阅副本', unknown: '未署名' },
  en: { title: 'Merged review comments', target: 'Manuscript', located: 'Located', unplaced: 'Needs a location', files: 'Source versions', quote: 'Original text', pending: 'Open', done: 'Resolved', reply: 'Reply', image: 'Image comment, see review copy', unknown: 'Unknown author' },
}
const escape = (s: string) => s.replace(/[&]/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/[\\`*_{}\[\]()#+.!|~$-]/g, '\\$&')

export async function mergeWordReviews(input: Record<string, unknown>, load: (path: string) => Promise<{ path: string; bytes: Buffer }>, signal: AbortSignal) {
  if (input.language !== 'zh' && input.language !== 'en') invalid('Select zh or en for the review checklist.')
  if (typeof input.output !== 'string' || !/\.md$/i.test(input.output)) invalid('Select a new Markdown report.')
  if (!Array.isArray(input.copies) || !input.copies.length || input.copies.length > 10) invalid('Select 1–10 DOCX review copies.')
  const files = [source(input.manuscript), ...input.copies.map(source)]
  const t = labels[input.language]
  const baseByText = new Map<string, Paragraph[]>()
  const merged = new Map<string, Merged>(), sources: Source[] = []
  const pathKey = (p: string) => process.platform === 'win32' ? p.toLowerCase() : p
  let totalBytes = 0, seenCount = 0
  for (const file of files) {
    if (signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Review merge cancelled.')
    const loaded = await load(file.path)
    if (sources.some(other => pathKey(loaded.path) === pathKey(other.path))) invalid('Select each file once.')
    if ((totalBytes += loaded.bytes.length) > 100 * 1024 * 1024) throw new RuntimeError('PAYLOAD_LIMIT', 'Select up to 100 MB of review documents.')
    if ('disk:' + hash(loaded.bytes) !== file.version) throw new RuntimeError('CONFLICT', 'Review document version changed: ' + loaded.path)
    const doc = await parseDocx(loaded.bytes)
    const paras = bodyParagraphs(doc.blocks)
    if ((seenCount += doc.comments.length) > 3000) throw new RuntimeError('PAYLOAD_LIMIT', 'Select up to 3,000 comments.')
    if (!sources.length) for (const p of paras) {
      const matches = baseByText.get(p.text)
      if (matches) matches.push(p)
      else baseByText.set(p.text, [p])
    }
    sources.push({ path: loaded.path, version: file.version })
    const positions = new Map<string, Paragraph[]>()
    for (const p of paras) for (const id of p.ranges.keys()) {
      const locations = positions.get(id)
      if (locations) locations.push(p)
      else positions.set(id, [p])
    }
    const byId = new Map(doc.comments.map(c => [c.id, c])), keys = new Map<string, string>(), visiting = new Set<string>()
    const occurrences = new Map<string, number>()
    function collect(c: CommentInfo): string {
      const already = keys.get(c.id)
      if (already) return already
      if (visiting.has(c.id) || visiting.size > 100) invalid('Invalid comment reply chain.')
      visiting.add(c.id)
      const p = c.parentId ? byId.get(c.parentId) : undefined
      const parent = p ? collect(p) : undefined
      const anchor = parent ? merged.get(parent)!.anchor : anchorFor(c.id, positions.get(c.id) ?? [], baseByText, loaded.path)
      const signature = hash(JSON.stringify([parent ?? anchor.key, c.author, c.date ?? c.paraId ?? [loaded.path, c.id],
        c.text, c.image ? hash(c.image.base64) : '']))
      const ordinal = (occurrences.get(signature) ?? 0) + 1
      occurrences.set(signature, ordinal)
      const key = hash(JSON.stringify([signature, ordinal]))
      const existing = merged.get(key)
      const entry = { path: loaded.path, id: c.id, done: c.done === true }
      if (existing) existing.sources.push(entry)
      else merged.set(key, { text: c.text, author: c.author, ...(c.date ? { date: c.date } : {}), image: !!c.image,
        anchor, ...(parent ? { parent } : {}), sources: [entry] })
      visiting.delete(c.id)
      keys.set(c.id, key)
      return key
    }
    for (const comment of doc.comments) collect(comment)
  }
  const outputFolder = posix.dirname(input.output.replaceAll('\\', '/'))
  const link = (p: string) => '[' + escape(p) + '](' + posix.relative(outputFolder, p).split('/').map(s => encodeURIComponent(s).replace(/\(/g, '%28').replace(/\)/g, '%29')).join('/') + ')'
  const lines = ['# ' + t.title, '', t.target + ' · ' + link(sources[0]!.path), '']
  const roots = [...merged.entries()].filter(([, note]) => !note.parent)
  const children = new Map<string, [string, Merged][]>()
  for (const entry of merged) if (entry[1].parent) {
    const list = children.get(entry[1].parent) ?? []
    list.push(entry); children.set(entry[1].parent, list)
  }
  function render(key: string, note: Merged, depth: number) {
    const pad = '  '.repeat(depth)
    const done = note.sources.every(s => s.done)
    lines.push(pad + '- [' + (done ? 'x' : ' ') + '] ' + (depth ? t.reply + ' · ' : '') +
      [note.author || t.unknown, note.date, note.anchor.place].filter(Boolean).map(s => escape(s!)).join(' · ') +
      ' · `C-' + key.slice(0, 12) + '`')
    for (const line of note.text.split(/\r\n|\n|\r/)) lines.push(pad + '  > ' + escape(line))
    if (note.image) lines.push(pad + '  ' + t.image)
    if (!depth && note.anchor.quote) lines.push(pad + '  ' + t.quote + ' · ' + escape(note.anchor.quote).replaceAll('\n', ' / '))
    lines.push(pad + '  ' + note.sources.map(s => link(s.path) + ' #' + escape(s.id) + ' (' + (s.done ? t.done : t.pending) + ')').join(' · '), '')
    for (const [childKey, child] of children.get(key) ?? []) render(childKey, child, depth + 1)
  }
  for (const [located, title] of [[true, t.located], [false, t.unplaced]] as const) {
    const entries = roots.filter(([, row]) => !!row.anchor.place === located)
    lines.push('## ' + title + ' (' + entries.length + ')', '')
    for (const [key, note] of entries) render(key, note, 0)
  }
  lines.push('## ' + t.files, '', ...sources.map(s => '- ' + link(s.path) + ' · `' + s.version + '`'), '')
  const report = lines.join('\n')
  if (report.length > 2_000_000) throw new RuntimeError('PAYLOAD_LIMIT', 'Split these review documents into smaller sets.')
  return { report, sources, comments: merged.size, duplicates: seenCount - merged.size, unplaced: roots.filter(([, row]) => !row.anchor.place).length }
}
