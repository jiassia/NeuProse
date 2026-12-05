import { mkdtempSync, mkdirSync, readFileSync, writeFileSync, existsSync } from 'node:fs'
import { createHash } from 'node:crypto'
import { canonicalPathKey } from '@neuprose/project-store'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { PDFDocument } from 'pdf-lib'
import { Document, Packer, Paragraph } from 'docx'
import { csvToXlsxBuffer } from '@neuprose/xlsx-gateway/gateway/csv-import-xlsx'
import {
  ZhihuManuscripts,
  answerBytes,
  answerParagraphs,
  checkWritingTask,
  validateComposed,
  type ManuscriptIdentity,
} from '../src/main/zhihu-manuscript'
import {
  markdownPassages,
  questionLink,
  type WritingTask,
} from '../../../packages/ui/src/zhihu-writing'
import {
  closestPassage,
  draftKeywords,
  newUnverifiedFacts,
} from '../../../packages/ui/src/zhihu-material-match'

function setup() {
  const root = mkdtempSync(join(tmpdir(), 'neu-zhihu-write-')),
    user = join(root, 'task'),
    fallback = join(root, 'outputs'),
    dir = join(root, 'source')
  mkdirSync(dir)
  const path = join(dir, 'original.md')
  writeFileSync(path, 'before\n\nunrelated')
  const service = new ZhihuManuscripts(user, fallback)
  const bound: ManuscriptIdentity = {
    documentId: 'one',
    workspaceId: 'conversation-one',
    kind: 'markdown',
    title: 'original.md',
    path,
  }
  const task: WritingTask = {
    question: {
      title: 'Which method?',
      url: 'https://www.zhihu.com/question/123',
      origin: 'manual',
    },
    sources: [],
    reviews: [],
  }
  return { root, dir, path, fallback, service, bound, task }
}
describe('local Zhihu writing artifacts', () => {
  it('never reports a saved file after recording its link fails, and only one concurrent save wins', async () => {
    const { root, dir, service, bound, task } = setup()
    const ctx = service.context(bound)
    service.store(bound, ctx.id, 0, task)
    const dest = join(dir, 'chosen.md')
    const key = createHash('sha256').update(canonicalPathKey(dest)).digest('hex')
    mkdirSync(join(root, 'task', 'output-' + key + '.json'))
    await expect(service.export(bound, ctx.id, 1, ['before'], async () => dest)).rejects.toThrow()
    expect(existsSync(dest)).toBe(false)
    expect(service.context(bound)).toMatchObject({ revision: 1 })
    expect(service.context(bound).output).toBeUndefined()
    const results = await Promise.allSettled([
      service.export(bound, ctx.id, 1, ['before']),
      service.export(bound, ctx.id, 1, ['before']),
    ])
    expect(results.filter((row) => row.status === 'fulfilled')).toHaveLength(1)
    expect(results.filter((row) => row.status === 'rejected')).toHaveLength(1)
    expect(service.context(bound).revision).toBe(2)
  })
  it('keeps current document scope, guards stale updates and maps a saved answer back to its source', async () => {
    const { service, bound, task, path, dir } = setup()
    const empty = service.context(bound),
      saved = service.store(bound, empty.id, 0, task)
    expect(() => service.store(bound, saved.id, 0, task)).toThrow(/changed/)
    const result = await service.export(bound, saved.id, saved.revision, ['before'])
    expect(result!.output).toContain(dir)
    expect(readFileSync(path, 'utf8')).toBe('before\n\nunrelated')
    expect(readFileSync(result!.output!, 'utf8')).toContain('Which method?')
    const other = { ...bound, documentId: 'generated', path: result!.output }
    expect(service.context(other)).toMatchObject({ mirror: true, id: empty.id, task })
    expect(() => service.store(other, saved.id, result!.revision, task)).toThrow()
    expect(service.open(other, saved.id, 'original')).toBe(path)
    expect(
      service.context({ ...bound, workspaceId: 'different-conversation' }).task.question,
    ).toBeNull()
  })
  it('opens only explicitly selected attachment, pins the cited line and invalidates its replacement', async () => {
    const { service, bound, task, dir } = setup(),
      ctx = service.context(bound),
      path = join(dir, 'evidence.txt')
    writeFileSync(path, 'header\n73 units\nother line')
    const s = await service.attachment(bound, ctx.id, path, '2')
    expect(s).toMatchObject({ excerpt: '73 units', anchor: 'L2' })
    const saved = service.store(bound, ctx.id, 0, { ...task, sources: [s] })
    expect(await service.source(bound, saved.id, s.id)).toMatchObject({ path, excerpt: '73 units' })
    writeFileSync(path, 'header\n31 units\nother line')
    await expect(service.source(bound, saved.id, s.id)).rejects.toThrow(/changed/)
    await expect(service.attachment(bound, ctx.id, path, '9')).rejects.toThrow(/No readable/)
  })
  it('extracts only the requested PDF page, spreadsheet cells and Word text line from real files', async () => {
    const { service, bound, dir } = setup()
    const id = service.context(bound).id
    const pdf = await PDFDocument.create()
    pdf.addPage().drawText('Excluded first page.')
    pdf.addPage().drawText('Selected second page.')
    const pdfPath = join(dir, 'source.pdf')
    writeFileSync(pdfPath, await pdf.save())
    const page = await service.attachment(bound, id, pdfPath, '2')
    expect(page).toMatchObject({ anchor: 'p. 2', coverage: 'page excerpt' })
    expect(page.excerpt).toContain('Selected second page.')
    expect(page.excerpt).not.toContain('Excluded')
    const xlsx = join(dir, 'source.xlsx')
    writeFileSync(xlsx, await csvToXlsxBuffer('case,reading\nexcluded,72\nother,95', 'Test'))
    const cells = await service.attachment(bound, id, xlsx, 'Test!B2:B2')
    expect(cells).toMatchObject({
      anchor: 'Test!B2:B2',
      excerpt: 'B2 = 72',
      coverage: 'cell range',
    })
    await expect(service.attachment(bound, id, xlsx, 'Test!A1:Z99')).rejects.toThrow(/200/)
    const word = join(dir, 'source.docx')
    writeFileSync(
      word,
      await Packer.toBuffer(
        new Document({
          sections: [
            {
              children: [new Paragraph('Confirmed Word note.'), new Paragraph('Other Word note.')],
            },
          ],
        }),
      ),
    )
    expect(await service.attachment(bound, id, word, '1')).toMatchObject({
      anchor: 'L1',
      excerpt: 'Confirmed Word note.',
    })
  })
  it('obeys named and unnamed workspaces and reports failures for an explicitly chosen destination', async () => {
    const { service, task, root, fallback, bound } = setup(),
      folder = join(root, 'folder')
    mkdirSync(folder)
    for (const [d, preferred] of [
      [{ ...bound, documentId: 'named', root: folder }, folder],
      [{ ...bound, documentId: 'unnamed', path: undefined }, fallback],
    ] as const) {
      const c = service.context(d)
      service.store(d, c.id, 0, task)
      expect((await service.export(d, c.id, 1, ['a']))!.output).toContain(preferred)
      await expect(
        service.export(d, c.id, 2, ['b'], async () => join(root, 'missing', 'answer.md')),
      ).rejects.toThrow()
      expect(service.context(d).revision).toBe(2)
      const occupied = join(root, 'exists.md')
      writeFileSync(occupied, 'keep')
      await expect(service.export(d, c.id, 2, ['b'], async () => occupied)).rejects.toThrow()
      expect(readFileSync(occupied, 'utf8')).toBe('keep')
    }
  })
  it('preserves source numbering and native comparison tables; unresolved claims appear only in verification notes', async () => {
    const { task } = setup()
    task.sources = ['A', 'B'].map((id) => ({
      id,
      title: id,
      excerpt: id === 'A' ? 'a|b' : 'c',
      url: 'https://example.org/' + id,
      origin: 'manual',
      coverage: 'excerpt',
      fetchedAt: '2026-12-05',
    }))
    task.reviews = [
      {
        id: 'rev',
        questionUrl: task.question!.url,
        version: '1'.repeat(64),
        before: 'Earlier.',
        after: 'Unverified 100%.',
        reason: 'No baseline.',
        evidence: '',
        evidenceState: 'conflict',
        basis: ['A'],
        origin: 'model',
        status: 'accepted',
      },
    ]
    expect(checkWritingTask(task)).toBe(true)
    const a = answerParagraphs(
      task,
      ['Unverified 100%.'],
      [
        { id: 'B', condition: 'winter' },
        { id: 'A', condition: 'summer' },
      ],
    )
    expect(a.body).toEqual(['Earlier.'])
    expect(a.pending[0]).toContain('Unverified 100%')
    expect(
      answerParagraphs(task, ['Author introduction. Unverified 100%. Author follow-up.']).body,
    ).toEqual(['Author introduction. Earlier. Author follow-up.'])
    expect(a.references[0]).toContain('B')
    expect(a.references[1]).toContain('A')
    const md = (await answerBytes('markdown', a)).toString()
    expect(md).toContain('a\\|b')
    const zip = await JSZip.loadAsync(await answerBytes('docs', a)),
      xml = await zip.file('word/document.xml')!.async('string')
    expect(xml).toContain('<w:tbl>')
    expect(xml).toContain('summer')
    const rels = await zip.file('word/_rels/document.xml.rels')!.async('string')
    expect(xml).toContain('<w:hyperlink r:id=')
    expect(rels).toContain('Target="https://example.org/B" TargetMode="External"')
    expect(() => answerParagraphs(task, ['x'], [{ id: 'A', condition: '' }])).toThrow()
    expect(checkWritingTask({ ...task, sources: [] })).toBe(false)
  })
  it('keeps adopted model rewrites confined to the selected material and lets the exporter number references', () => {
    const selected = ['Only 20% qualified. [1]']
    expect(validateComposed(selected, ['The qualified share was 20%.'])).toEqual([
      'The qualified share was 20%.',
    ])
    for (const ungrounded of [
      ['Raised to 25%.'],
      ['New claim [2]'],
      ['See https://example.org/extra'],
      ['First.', 'Second.'],
    ])
      expect(() => validateComposed(selected, ungrounded)).toThrow()
  })
  it('preserves author format and ranks actual returned material by the manuscript', () => {
    expect(questionLink('https://www.zhihu.com/question/456/answer/123')).toBeUndefined()
    expect(questionLink('https://www.zhihu.com/question/456?tracking=1')).toBe(
      'https://www.zhihu.com/question/456',
    )
    const text =
      '\uFEFF---\r\na: b\r\n---\r\n\r\nBattery tests in a cold room.\r\n\r\n~~\u007e\r\nsecret code\r\n~~~\r\n\r\n![fig](a.png)\r\n\r\n| A | B |'
    expect(markdownPassages(text)).toEqual(['Battery tests in a cold room.'])
    expect(draftKeywords(markdownPassages(text))).toMatch(/battery/i)
    expect(
      closestPassage('battery performance', ['other', 'Battery tests in a cold room.']).passage,
    ).toContain('Battery')
    expect(newUnverifiedFacts('We tested 25% against 20%.', ['20%'])).toContain('25%')
    expect(newUnverifiedFacts('20% applied.', ['20%'])).toEqual([])
  })
})
