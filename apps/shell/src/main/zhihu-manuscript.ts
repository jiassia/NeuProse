import { createHash, randomUUID } from 'node:crypto'
import {
  constants,
  copyFileSync,
  existsSync,
  linkSync,
  mkdirSync,
  readFileSync,
  unlinkSync,
} from 'node:fs'
import { open, unlink } from 'node:fs/promises'
import { basename, dirname, extname, join, resolve } from 'node:path'
import JSZip from 'jszip'
import { buildBlankDocx, parseDocx } from '@neuprose/docx-engine'
import { writeJsonAtomic } from '@neuprose/electron-utils/atomic-write'
import { canonicalPathKey } from '@neuprose/project-store'
import { docxToText, pdfToTextPages } from '../../../../packages/file-parse/src/index'
import { readBasicWorkbook } from '@neuprose/xlsx-gateway/gateway/xlsx-gateway'
import {
  parseRange,
  formatAddress,
  rangeCellCount,
} from '@neuprose/xlsx-gateway/domain/cell-address'
import {
  MAX_GAP_PASSAGES,
  questionLink,
  type WritingContext,
  type WritingSource,
  type WritingTask,
} from '../../../../packages/ui/src/zhihu-writing'
import { readSavedProjectFile } from './project-saved-file'
import { newUnverifiedFacts } from '../../../../packages/ui/src/zhihu-material-match'

export interface ManuscriptIdentity {
  documentId: string
  workspaceId: string
  kind: 'docs' | 'markdown'
  title: string
  path?: string | undefined
  root?: string | undefined
}
type RecordOnDisk = {
  context: WritingContext
  original?: string
  files: Record<string, { path: string; version: string }>
}
const hash = (s: string | Buffer) => createHash('sha256').update(s).digest('hex')
const copy = <T>(v: T): T => structuredClone(v)
const initial = (): WritingTask => ({ question: null, sources: [], reviews: [] })
const linesOf = (s: string) => s.split(/\r\n?|\n/)
function safeUrl(s: string) {
  try {
    const u = new URL(s)
    return ['https:', 'http:'].includes(u.protocol) && !u.username && !u.password
  } catch {
    return false
  }
}
function checked(text: unknown, max: number, optional = false): text is string {
  return (
    typeof text === 'string' &&
    text.length <= max &&
    (optional || !!text.trim()) &&
    !/[\x00-\x08\x0b\x0c\x0e-\x1f]/.test(text)
  )
}
export function checkWritingTask(value: WritingTask): boolean {
  if (
    !value ||
    !Array.isArray(value.sources) ||
    !Array.isArray(value.reviews) ||
    value.sources.length > 80 ||
    value.reviews.length > 120
  )
    return false
  const q = value.question
  if (
    q &&
    (!checked(q.title, 500) || !questionLink(q.url) || !['official', 'manual'].includes(q.origin))
  )
    return false
  const sources = new Set<string>()
  for (const s of value.sources) {
    if (
      !s ||
      !checked(s.id, 128) ||
      sources.has(s.id) ||
      !checked(s.title, 500) ||
      !checked(s.excerpt, 6000, true) ||
      !['manual', 'official', 'attachment'].includes(s.origin) ||
      !checked(s.coverage, 100) ||
      !checked(s.fetchedAt, 40) ||
      (s.url !== undefined && (!checked(s.url, 2500) || !safeUrl(s.url))) ||
      (s.author !== undefined && !checked(s.author, 500, true)) ||
      (s.anchor !== undefined && !checked(s.anchor, 500, true)) ||
      (s.kind !== undefined && !checked(s.kind, 100)) ||
      (s.remoteId !== undefined && !checked(s.remoteId, 256)) ||
      (s.publishedAt !== undefined && !checked(s.publishedAt, 100))
    )
      return false
    sources.add(s.id)
  }
  const ids = new Set<string>()
  return value.reviews.every((r) => {
    if (
      !r ||
      !questionLink(r.questionUrl) ||
      (r.evidenceState &&
        !['supported', 'missing', 'conflict', 'summary'].includes(r.evidenceState)) ||
      !checked(r.id, 128) ||
      (r.batchId !== undefined && !checked(r.batchId, 128)) ||
      (r.priority !== undefined &&
        (!Number.isInteger(r.priority) || r.priority < 1 || r.priority > MAX_GAP_PASSAGES)) ||
      ids.has(r.id) ||
      !checked(r.before, 12000) ||
      !checked(r.after, 12000) ||
      !checked(r.evidence, 6000, true) ||
      !checked(r.reason, 2000, true) ||
      !/^[a-f0-9]{64}$/.test(r.version) ||
      !['author', 'model'].includes(r.origin) ||
      !['pending', 'accepted', 'rejected', 'restored'].includes(r.status) ||
      !Array.isArray(r.basis) ||
      !r.basis.every((id) => sources.has(id))
    )
      return false
    ids.add(r.id)
    return true
  })
}
export function validateComposed(input: string[], composed: unknown): string[] {
  if (!Array.isArray(composed) || composed.length !== input.length)
    throw new Error('The answer does not match the selected passages.')
  return composed.map((p, i) => {
    const source = input[i]!.replace(/(?: \[\d+\])+$/g, '')
    if (
      !checked(p, 18000) ||
      /[\r\n]|\[\d+\]/.test(p) ||
      newUnverifiedFacts(p, [source]).length ||
      (p.match(/https?:\/\/\S+/g) ?? []).some((url) => !source.includes(url))
    )
      throw new Error('The answer contains an unverified claim or citation.')
    return p.trim()
  })
}
export function answerParagraphs(
  task: WritingTask,
  selection: string[],
  comparison: { id: string; condition: string }[] = [],
) {
  if (
    !task.question ||
    !Array.isArray(selection) ||
    !selection.length ||
    selection.length > 400 ||
    !selection.every((p) => checked(p, 18000))
  )
    throw new Error('Select the question and the manuscript passages to include.')
  const used: WritingSource[] = []
  const pending: string[] = []
  const body = selection.map((p) => {
    const reviews = task.reviews.filter(
      (r) => r.status === 'accepted' && r.questionUrl === task.question?.url && p.includes(r.after),
    )
    let confirmed = p
    for (const review of reviews) {
      if (review.evidenceState && review.evidenceState !== 'supported') {
        if (!confirmed.includes(review.after)) continue
        pending.push([review.after, review.reason].filter(Boolean).join(' · '))
        // A later author edit can add text on either side of this exact reviewed passage.
        confirmed = confirmed.replaceAll(review.after, () => review.before)
      }
    }
    const ids = new Set(
      reviews
        .filter(
          (r) =>
            (!r.evidenceState || r.evidenceState === 'supported') && confirmed.includes(r.after),
        )
        .flatMap((r) => r.basis),
    )
    const refs: string[] = []
    for (const id of ids) {
      const s = task.sources.find((item) => item.id === id)
      if (!s) throw new Error('A cited source has been removed.')
      if (!used.some((item) => item.id === id)) used.push(s)
      refs.push('[' + (used.findIndex((item) => item.id === id) + 1) + ']')
    }
    return confirmed + (refs.length ? ' ' + refs.join(' ') : '')
  })
  if (
    !Array.isArray(comparison) ||
    comparison.length === 1 ||
    comparison.length > 20 ||
    new Set(comparison.map((c) => c.id)).size !== comparison.length
  )
    throw new Error('Choose two or more distinct sources for a comparison.')
  const table = comparison.map((item) => {
    const s = task.sources.find((source) => source.id === item.id)
    if (!s?.excerpt || !checked(item.condition, 1500, true))
      throw new Error('Each viewpoint needs a source excerpt.')
    if (!used.includes(s)) used.push(s)
    return [s.title + ' [' + (used.indexOf(s) + 1) + ']', s.excerpt, item.condition || '待核实']
  })
  return {
    title: task.question.title,
    body,
    question: task.question.url,
    pending,
    table,
    references: used.map(
      (s, i) =>
        '[' + (i + 1) + '] ' + [s.title, s.author, s.anchor, s.url].filter(Boolean).join(' · '),
    ),
  }
}
const escapeXml = (s: string) =>
  s.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;')
export async function answerBytes(
  kind: ManuscriptIdentity['kind'],
  answer: ReturnType<typeof answerParagraphs>,
) {
  const notes = answer.pending.length ? ['待核实', ...answer.pending] : []
  const ending = [...notes, answer.question, ...answer.references]
  const rows = answer.table.length ? [['来源', '观点摘录', '适用条件'], ...answer.table] : []
  if (kind === 'markdown') {
    const row = (cells: string[]) =>
      '| ' + cells.map((s) => s.replaceAll('|', '\\|').replace(/[\r\n]+/g, ' ')).join(' | ') + ' |'
    const table = rows.length
      ? [[row(rows[0]!), row(['---', '---', '---']), ...rows.slice(1).map(row)].join('\n')]
      : []
    return Buffer.from(
      ['# ' + answer.title, ...answer.body, ...table, ...ending].join('\n\n') + '\n',
    )
  }
  const zip = await JSZip.loadAsync(await buildBlankDocx())
  const doc = await zip.file('word/document.xml')!.async('string')
  const relationships: string[] = []
  const run = (s: string) => '<w:r><w:t xml:space="preserve">' + escapeXml(s) + '</w:t></w:r>'
  function richText(line: string) {
    const url = /https?:\/\/[^\s<>"']+$/.exec(line)
    if (!url || !safeUrl(url[0])) return run(line)
    const rid = 'rIdZhihuSource' + (relationships.length + 1)
    relationships.push(
      '<Relationship Id="' +
        rid +
        '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="' +
        escapeXml(url[0]).replaceAll('"', '&quot;') +
        '" TargetMode="External"/>',
    )
    return (
      run(line.slice(0, url.index)) +
      '<w:hyperlink r:id="' +
      rid +
      '">' +
      run(url[0]) +
      '</w:hyperlink>'
    )
  }
  const paragraph = (line: string, heading = false) =>
    '<w:p>' +
    (heading ? '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>' : '') +
    richText(line) +
    '</w:p>'
  const table = rows.length
    ? '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2200"/><w:gridCol w:w="4800"/><w:gridCol w:w="2200"/></w:tblGrid>' +
      rows
        .map(
          (cells) =>
            '<w:tr>' +
            cells.map((cell) => '<w:tc>' + paragraph(cell) + '</w:tc>').join('') +
            '</w:tr>',
        )
        .join('') +
      '</w:tbl>'
    : ''
  const paragraphs = [
    paragraph(answer.title, true),
    ...answer.body.map((s) => paragraph(s)),
    table,
    ...ending.map((s) => paragraph(s)),
  ].join('')
  const relPath = 'word/_rels/document.xml.rels'
  const rels = await zip.file(relPath)!.async('string')
  zip.file(
    relPath,
    rels.replace('</Relationships>', () => relationships.join('') + '</Relationships>'),
  )
  zip.file(
    'word/document.xml',
    doc.replace(/(<w:body>)[\s\S]*?(<w:sectPr\b)/, (_m, start, end) => start + paragraphs + end),
  )
  const bytes = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
  const reopened = await parseDocx(bytes)
  if (!reopened.blocks.some((b) => b.runs?.map((r) => r.text).join('') === answer.title))
    throw new Error('Cannot reopen the new Word document.')
  return bytes
}
export class ZhihuManuscripts {
  constructor(
    private dir: string,
    private fallback: string,
  ) {
    mkdirSync(dir, { recursive: true })
  }
  private file(id: string) {
    return join(this.dir, id + '.json')
  }
  private alias(path: string) {
    return join(this.dir, 'output-' + hash(canonicalPathKey(path)) + '.json')
  }
  private loadRecord(bound: ManuscriptIdentity) {
    const own = hash(JSON.stringify([bound.workspaceId, bound.documentId]))
    const alias = bound.path && this.alias(bound.path)
    const id: string = alias && existsSync(alias) ? JSON.parse(readFileSync(alias, 'utf8')).id : own
    if (!/^[a-f0-9]{64}$/.test(id)) throw new Error('Invalid manuscript identity.')
    const file = this.file(id)
    const row: RecordOnDisk = existsSync(file)
      ? JSON.parse(readFileSync(file, 'utf8'))
      : {
          context: {
            id,
            revision: 0,
            mirror: false,
            title: bound.title,
            directory: bound.root || (bound.path && dirname(bound.path)) || this.fallback,
            task: initial(),
          },
          files: {},
        }
    if (own === id) {
      if (bound.path) row.original = bound.path
      row.context.directory = bound.root || (bound.path && dirname(bound.path)) || this.fallback
    }
    return { row, mirror: id !== own }
  }
  context(bound: ManuscriptIdentity) {
    const { row, mirror } = this.loadRecord(bound)
    return { ...copy(row.context), mirror }
  }
  private target(bound: ManuscriptIdentity, id: string, revision?: number) {
    const record = this.loadRecord(bound)
    if (
      record.row.context.id !== id ||
      (revision !== undefined && record.row.context.revision !== revision)
    )
      throw new Error(
        'The manuscript or task changed. Reopen the writing panel to review its current version.',
      )
    return record
  }
  store(bound: ManuscriptIdentity, id: string, revision: number, task: WritingTask) {
    const { row, mirror } = this.target(bound, id, revision)
    if (mirror || !checkWritingTask(task) || JSON.stringify(task).length > 1500000)
      throw new Error('Invalid manuscript review.')
    row.context.task = copy(task)
    row.context.revision++
    writeJsonAtomic(this.file(id), row)
    return this.context(bound)
  }
  async attachment(bound: ManuscriptIdentity, id: string, path: string, locator: string) {
    this.target(bound, id)
    if (!checked(locator, 150)) throw new Error('Choose a page, line or cell range.')
    const ext = extname(path).toLowerCase(),
      line = Number(locator)
    if (ext !== '.xlsx' && (!Number.isSafeInteger(line) || line < 1 || line > 100000))
      throw new Error('Choose a valid page or line number.')
    const bytes = await readSavedProjectFile(path, () => this.target(bound, id))
    let excerpt = '',
      anchor = ''
    if (ext === '.pdf') {
      excerpt = (await pdfToTextPages(bytes, 4000, line))[0] ?? ''
      anchor = 'p. ' + line
    } else if (ext === '.xlsx') {
      const match = /^(.+)!([A-Z]+\d+:[A-Z]+\d+)$/.exec(locator)
      if (!match) throw new Error('Enter a worksheet and range such as Sheet1!A1:D3.')
      const range = parseRange(match[2]!)
      if (!range || rangeCellCount(range) > 200) throw new Error('Select up to 200 cells.')
      const sheet = (await readBasicWorkbook(bytes)).snapshot.sheets.find(
        (s) => s.name === match[1],
      )
      if (!sheet) throw new Error('Worksheet not found.')
      const values: string[] = []
      for (let r = range.startRow; r <= range.endRow; r++)
        for (let c = range.startColumn; c <= range.endColumn; c++) {
          const addr = formatAddress(r, c),
            cell = sheet.cells[addr]
          if (cell?.value != null) values.push(addr + ' = ' + String(cell.value))
        }
      excerpt = values.join(', ')
      anchor = locator
    } else {
      const raw =
        ext === '.docx'
          ? await docxToText(bytes)
          : ['.md', '.markdown', '.txt', '.csv'].includes(ext)
            ? new TextDecoder('utf-8', { fatal: true }).decode(bytes)
            : ''
      const lines = linesOf(raw)
      excerpt = lines[line - 1] ?? ''
      anchor = 'L' + line
    }
    if (!excerpt.trim()) throw new Error('No readable evidence at this location.')
    const row = this.target(bound, id).row,
      key = randomUUID()
    row.files[key] = { path, version: hash(bytes) }
    writeJsonAtomic(this.file(id), row)
    return {
      id: key,
      origin: 'attachment',
      title: basename(path),
      excerpt: excerpt.trim().slice(0, 6000),
      anchor,
      coverage: ext === '.pdf' ? 'page excerpt' : ext === '.xlsx' ? 'cell range' : 'line excerpt',
      fetchedAt: new Date().toISOString(),
    } satisfies WritingSource
  }
  async source(bound: ManuscriptIdentity, id: string, sourceId: string) {
    const { row } = this.target(bound, id)
    const source = row.context.task.sources.find((s) => s.id === sourceId)
    if (!source) throw new Error('Source no longer in this task.')
    if (source.origin !== 'attachment')
      return source.url && safeUrl(source.url) ? { url: source.url } : null
    const f = row.files[sourceId]
    if (!f || hash(await readSavedProjectFile(f.path, () => this.target(bound, id))) !== f.version)
      throw new Error('Source file has changed. Select and verify its excerpt again.')
    return {
      path: f.path,
      version: 'disk:' + f.version,
      anchor: source.anchor,
      excerpt: source.excerpt,
    }
  }
  open(bound: ManuscriptIdentity, id: string, target: string) {
    const { row } = this.target(bound, id)
    return target === 'original'
      ? row.original
      : target === 'output'
        ? row.context.output
        : undefined
  }
  async export(
    bound: ManuscriptIdentity,
    id: string,
    revision: number,
    paragraphs: string[],
    choose?: (name: string) => Promise<string | undefined>,
    comparison?: { id: string; condition: string }[],
    composed?: string[],
  ) {
    const { row, mirror } = this.target(bound, id, revision)
    if (mirror) throw new Error('Open the original manuscript to export its answer.')
    const answer = answerParagraphs(row.context.task, paragraphs, comparison)
    if (composed) {
      const checkedBody = validateComposed(answer.body, composed)
      answer.body = checkedBody.map(
        (p, i) => p + (answer.body[i]!.match(/(?: \[\d+\])+$/)?.[0] ?? ''),
      )
    }
    const bytes = await answerBytes(bound.kind, answer)
    const ext = bound.kind === 'docs' ? '.docx' : '.md'
    const base =
      (answer.title
        .replace(/[<>:"/\\|?*\x00-\x1f]/g, ' ')
        .trim()
        .slice(0, 75) || 'Answer') + ' — 答稿'
    const defaultPath = join(row.context.directory, base + ext)
    let out = choose ? await choose(defaultPath) : defaultPath
    if (!out) return null
    if (extname(out).toLowerCase() !== ext)
      throw new Error('Choose a filename with the manuscript format.')
    if (!choose && row.context.directory === this.fallback)
      mkdirSync(this.fallback, { recursive: true })
    let temp = join(dirname(out), '.neuprose-answer-' + randomUUID() + '.tmp')
    const fd = await open(temp, 'wx', 0o600).catch(async (e) => {
      if (
        choose ||
        !['EROFS', 'EACCES', 'EPERM', 'ENOENT'].includes((e as NodeJS.ErrnoException).code ?? '') ||
        dirname(out!) === this.fallback
      )
        throw e
      mkdirSync(this.fallback, { recursive: true })
      out = join(this.fallback, base + ext)
      temp = join(this.fallback, '.neuprose-answer-' + randomUUID() + '.tmp')
      return open(temp, 'wx', 0o600)
    })
    try {
      try {
        await fd.writeFile(bytes)
        await fd.sync()
      } finally {
        await fd.close()
      }
      for (let n = 2; ; n++) {
        this.target(bound, id, revision)
        try {
          try {
            linkSync(temp, out)
          } catch (e) {
            // Removable drives and some shared folders allow exclusive copies but not hard links.
            if (
              !['ENOTSUP', 'EOPNOTSUPP', 'ENOSYS', 'EXDEV', 'EPERM', 'EINVAL'].includes(
                (e as NodeJS.ErrnoException).code ?? '',
              )
            )
              throw e
            copyFileSync(temp, out, constants.COPYFILE_EXCL)
          }
          break
        } catch (error) {
          if (choose || (error as NodeJS.ErrnoException).code !== 'EEXIST' || n > 1000) throw error
          out = join(dirname(out), base + ' (' + n + ')' + ext)
        }
      }
      // Merge attachment metadata and only advance the exact revision used to generate this artifact.
      const alias = this.alias(out)
      let aliasWritten = false
      try {
        const latest = this.target(bound, id, revision).row
        latest.context.output = resolve(out)
        latest.context.revision++
        writeJsonAtomic(alias, { id })
        aliasWritten = true
        writeJsonAtomic(this.file(id), latest)
        return { ...copy(latest.context), mirror: false }
      } catch (e) {
        try {
          unlinkSync(out)
        } finally {
          if (aliasWritten) unlinkSync(alias)
        }
        throw e
      }
    } finally {
      await unlink(temp).catch(() => {})
    }
  }
}
