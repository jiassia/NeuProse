import { mkdtempSync, mkdirSync, readFileSync, unlinkSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { projectFolderTools } from '../src/main/project-folder-tools'
import type { RuntimeToolContext } from '../../../packages/agent-runtime/src/types'

it('rechecks a generated table report after a source update, preserving annotations and earlier unsupported reports', async () => {
  const root = mkdtempSync(join(tmpdir(), 'np-report-links-')), stage = join(root, '.stage')
  mkdirSync(stage); mkdirSync(join(root, '成果'))
  const tools = projectFolderTools({ directory: () => root, liveSource: async () => undefined, stagePath: (_, id) => join(stage, id),
    commit: async input => { writeFileSync(String(input.destination), readFileSync(String(input.source)), { flag: 'wx' }); return { savedPath: input.destination } } })
  const ctx = { scope: {}, signal: new AbortController().signal } as RuntimeToolContext
  const run = (id: string, args: Record<string, unknown>) => tools.find(t => t.name === id)!.execute(args, ctx) as Promise<Record<string, any>>
  const path = '流水.csv', output = '成果/小结.md'
  const data = (n: number) => 'id,group,status,amount\nR1,001,paid,' + n + '\n'
  writeFileSync(join(root, path), data(210))
  const source = await run('folder_read', { path })
  await run('folder_create_table_report', { path, range: 'A1:D2', idColumn: 'id', groupColumn: 'group', statusColumn: 'status',
    amountColumn: 'amount', includeStatuses: ['paid'], version: source.version, language: 'zh', output })
  const report = await run('folder_read', { path: output })
  expect(report.text).toContain('](<../%E6%B5%81%E6%B0%B4.csv>)')
  const check = (version: string) => run('folder_recheck_table_report', { path: output, version })
  expect(await check(report.version)).toMatchObject({ status: 'current', previousTotal: 210, currentTotal: 210, paragraph: 3 })
  writeFileSync(join(root, path), data(220))
  const annotated = '手工说明\n' + report.text
  writeFileSync(join(root, output), annotated)
  await expect(check(report.version)).rejects.toThrow('version changed')
  const next = await run('folder_read', { path: output })
  expect(await check(next.version)).toMatchObject({ status: 'needs-review', previousTotal: 210, currentTotal: 220, paragraph: 4 })
  unlinkSync(join(root, path))
  expect(await check(next.version)).toMatchObject({ status: 'missing-source', previousTotal: 210 })
  expect(readFileSync(join(root, output), 'utf8')).toBe(annotated)
  writeFileSync(join(root, output), '旧版独立手工报告。')
  expect(await check((await run('folder_read', { path: output })).version)).toMatchObject({ status: 'no-verifiable-link' })
})

it('lists just the affected claim after a source changes and locates the moved manuscript paragraph after reopening', async () => {
  const root = mkdtempSync(join(tmpdir(), 'neu-evidence-impact-')), stage = join(root, '.task')
  mkdirSync(stage)
  writeFileSync(join(root, '稿.md'), '2025年末，共120个样本。\n2026年新增后，共135个样本。')
  writeFileSync(join(root, '口径.md'), '截至2025年末，共120个样本。\n2026年新增后，共135个样本。')
  const connect = () => {
    const defs = projectFolderTools({ directory: () => root, liveSource: async () => undefined,
      stagePath: (_, name) => join(stage, name), commit: async input => {
        writeFileSync(String(input.destination), readFileSync(String(input.source)), { flag: 'wx' })
        return { savedPath: input.destination }
      } })
    const context = { scope: {}, signal: new AbortController().signal } as RuntimeToolContext
    return (tool: string, args: Record<string, unknown>) =>
      defs.find(t => t.name === tool)!.execute(args, context) as Promise<Record<string, any>>
  }
  let run = connect()
  const manuscript = (await run('folder_read', { path: '稿.md' })).version
  const source = (await run('folder_read', { path: '口径.md' })).version
  const claims = ['共120个样本', '共135个样本'].map((quote, i) => ({ path: '稿.md', version: manuscript,
    paragraph: i + 1, quote, evidence: [{ path: '口径.md', version: source, paragraph: i + 1, quote, relation: 'support' }] }))
  await run('folder_save_evidence_list', { output: '论点.evidence.json', claims })
  await run('folder_save_evidence_list', { output: '可读论点.md', claims })
  const evidenceTable = readFileSync(join(root, '可读论点.md'), 'utf8')
  expect(evidenceTable).toContain('口径.md · ¶ 2](projectcite:')
  expect(evidenceTable).not.toContain(root)
  writeFileSync(join(root, '口径.md'), '截至2025年末，共120个样本。\n2026年新增后，共138个样本。')
  writeFileSync(join(root, '稿.md'), '导言\n2025年末，共120个样本。\n2026年新增后，共135个样本。')
  run = connect()
  const result = await run('folder_recheck_evidence_list', { path: '论点.evidence.json' })
  expect((await run('folder_recheck_evidence_list', { path: '可读论点.md' })).affected).toEqual(result.affected)
  expect(result.affected).toEqual([{ path: '稿.md', paragraph: 3, quote: '共135个样本' }])
  expect(result.reports[1].evidence[0]).toMatchObject({ status: 'quote-not-found', quote: '共135个样本', excerpt: '2026年新增后，共138个样本。' })
  expect(result.reports[0].claim).toMatchObject({ paragraph: 2, recordedParagraph: 1 })
  expect(readFileSync(join(root, '稿.md'), 'utf8')).toContain('135')
})

it('links separate versioned quotations without treating different growth measures as equivalent', async () => {
  const root = mkdtempSync(join(tmpdir(), 'neu-evidence-list-'))
  for (const [name, text] of [['稿.md', '正文\n样本增长9%，利润增长15%。'], ['统计.md', '2025年，名义增长9%。\n2025年，实际增长5%。']])
    writeFileSync(join(root, name!), text!)
  const tools = projectFolderTools({ directory: () => root, liveSource: async () => undefined,
    stagePath: () => '', commit: async () => { throw new Error('unexpected write') } })
  const ctx = { scope: {}, signal: new AbortController().signal } as RuntimeToolContext
  const run = (name: string, args: Record<string, unknown>) => tools.find(tool => tool.name === name)!.execute(args, ctx) as Promise<Record<string, any>>
  const version = (await run('folder_read', { path: '稿.md' })).version
  const before = (await run('folder_read', { path: '统计.md' })).version
  const first = { path: '统计.md', version: before, paragraph: 1, quote: '名义增长9%', relation: 'support' }
  const args = { path: '稿.md', version, paragraph: 2, quote: '样本增长9%，利润增长15%。',
    evidence: [first, { ...first, paragraph: 2, quote: '实际增长5%', relation: 'qualification' }] }
  const result = await run('folder_check_claim', args)
  expect(result).toMatchObject({ missingSupport: false, uncoveredQuantities: ['15%'], evidence: [
    { status: 'located', excerpt: '2025年，名义增长9%。' }, { status: 'located', excerpt: '2025年，实际增长5%。' }] })
  expect(await run('folder_check_claim', { ...args, evidence: [] })).toMatchObject({ missingSupport: true })
  writeFileSync(join(root, '统计.md'), '资料已更新')
  expect(await run('folder_check_claim', args)).toMatchObject({ missingSupport: true, evidence: [
    { status: 'needs-review' }, { status: 'needs-review' }] })
  await expect(run('folder_check_claim', { ...args, quote: '稿中不存在' })).rejects.toThrow('does not match')
})

it('distinguishes live, changed and missing sources and retains an unsaved candidate on conflict', async () => {
  const path = mkdtempSync(join(tmpdir(), 'neu-folder-evidence-')), stage = join(path, '.work')
  mkdirSync(stage)
  writeFileSync(join(path, '稿.md'), 'disk version')
  let editing = false, candidate = ''
  const defs = projectFolderTools({
    directory: () => path,
    liveSource: async () => editing ? { revision: 'edit-1', text: 'unsaved text' } : undefined,
    stagePath: (_scope, name) => (candidate = join(stage, name)),
    commit: async () => { throw new Error('destination already exists') },
  })
  const context = { scope: {}, signal: new AbortController().signal } as RuntimeToolContext
  const run = async (name: string, input: Record<string, unknown>) => defs.find(d => d.name === name)!.execute(input, context) as Promise<Record<string, any>>
  expect((await run('folder_list', {})).items).toEqual([{ kind: 'file', path: '稿.md' }])
  const first = await run('folder_read', { path: '稿.md', limit: 4 })
  expect(first).toMatchObject({ text: 'disk', nextOffset: 4, source: 'disk' })
  editing = true
  const live = await run('folder_read', { path: '稿.md' })
  expect(live).toMatchObject({ text: 'unsaved text', source: 'editor', version: 'editor:edit-1' })
  await expect(run('folder_read', { path: '稿.md', offset: 4, version: first.version })).rejects.toThrow('changed')
  editing = false
  writeFileSync(join(path, '稿.md'), 'external edit')
  const checks = await run('folder_check_sources', { sources: [{ path: '稿.md', version: first.version }, { path: '缺失.md', version: 'disk:old' }] })
  expect(checks.sources.map((s: { status: string }) => s.status)).toEqual(['needs-review', 'missing'])
  await expect(run('folder_create_text', { path: '稿.md', text: 'draft' })).rejects.toThrow('Draft retained')
  expect(readFileSync(candidate, 'utf8')).toBe('draft')
  expect(readFileSync(join(path, '稿.md'), 'utf8')).toBe('external edit')
})

it('compares unique IDs in versioned batches and withholds totals for ambiguous data', async () => {
  const root = mkdtempSync(join(tmpdir(), 'neu-compare-'))
  const heading = 'id,group,state,amount'
  const rows = (paid: string) => Array.from({ length: 42 }, (_, index) =>
    [String(index).padStart(3, '0'), 'main', 'paid', paid].join(','))
  const write = (file: string, lines: string[]) => writeFileSync(join(root, file), [heading, ...lines].join('\n'))
  write('previous.csv', rows('-0.01'))
  write('current.csv', rows('0.00'))
  const defs = projectFolderTools({ directory: () => root, liveSource: async () => undefined,
    stagePath: () => '', commit: async () => { throw new Error('unexpected write') } })
  const context = { scope: {}, signal: new AbortController().signal } as RuntimeToolContext
  const args = { path: 'current.csv', oldPath: 'previous.csv', range: 'A1:D43', oldRange: 'A1:D43',
    idColumn: 'id', groupColumn: 'group', statusColumn: 'state', amountColumn: 'amount', includeStatuses: ['paid'] }
  const run = (extra: Record<string, unknown> = {}) =>
    defs.find(tool => tool.name === 'folder_compare_tables')!.execute({ ...args, ...extra }, context) as Promise<Record<string, any>>
  const first = await run()
  expect(first).toMatchObject({ status: 'calculated', changeCount: 42, previousTotal: -0.42, currentTotal: 0,
    difference: 0.42, nextOffset: 40 })
  expect(first.changes[0]).toMatchObject({ id: '000', delta: 0.01, current: { address: 'A2', contribution: 0, included: true } })
  expect(first.changes).toHaveLength(40)
  await expect(run({ offset: 40 })).rejects.toThrow('both')
  const next = { offset: 40, oldVersion: first.sources[0].version, version: first.sources[1].version }
  expect((await run(next)).changes.map((row: { id: string }) => row.id)).toEqual(['040', '041'])
  write('current.csv', [...rows('0.00').slice(0, 41), '040,main,paid,0.00'])
  await expect(run(next)).rejects.toThrow('version changed')
  const ambiguous = await run()
  expect(ambiguous.status).toBe('needs-review')
  expect(ambiguous.sources[1].issues).toContainEqual({ reason: 'duplicate-record-id', address: 'A43', first: 'A42' })
  expect(ambiguous).not.toHaveProperty('difference')
})

it('reads the confirmed OCR of the requested disk page and invalidates a citation when its review changes', async () => {
  const { PDFDocument } = await import('pdf-lib')
  const { readPdfOcrReviews, writePdfOcrReview, writePdfRegionReview } = await import('../../pdf/src/main/ocr-review-store')
  const { createHash } = await import('node:crypto')
  const root = mkdtempSync(join(tmpdir(), 'neu-ocr-source-'))
  const data = mkdtempSync(join(tmpdir(), 'neu-ocr-profile-'))
  const path = join(root, 'source.pdf')
  const pdf = await PDFDocument.create()
  pdf.addPage().drawText('Original page one')
  pdf.addPage()
  const bytes = await pdf.save()
  writeFileSync(path, bytes)
  const sha = createHash('sha256').update(bytes).digest('hex')
  const defs = projectFolderTools({ directory: () => root, liveSource: async () => undefined,
    reviewedPdf: (file, hash) => readPdfOcrReviews(data, file, hash),
    stagePath: () => '', commit: async () => { throw new Error('unexpected write') } })
  const context = { scope: {}, signal: new AbortController().signal } as RuntimeToolContext
  const run = (name: string, args: Record<string, unknown>) =>
    defs.find(tool => tool.name === name)!.execute(args, context) as Promise<Record<string, any>>
  const args = { path: 'source.pdf', page: 2 }
  const untouched = await run('folder_read', args)
  expect(untouched).toMatchObject({ version: 'disk:' + sha, textStatus: 'no-text' })
  writePdfOcrReview(data, path, sha, 2, 'Reviewed figure 259', '')
  const confirmed = await run('folder_read', args)
  expect(confirmed).toMatchObject({ text: 'Reviewed figure 259', textOrigin: 'user-confirmed', page: 2 })
  expect(confirmed.version).not.toBe(untouched.version)
  expect((await run('folder_read', { ...args, page: 1 })).text).not.toContain('259')
  expect((await run('folder_read', { path: args.path })).text).toContain('Reviewed figure 259')
  await expect(run('folder_read', { ...args, version: untouched.version })).rejects.toThrow('version changed')
  const checks = await run('folder_check_sources', { sources: [{ path: args.path, version: untouched.version }, { path: args.path, version: confirmed.version }] })
  expect(checks.sources.map((entry: { status: string }) => entry.status)).toEqual(['needs-review', 'unchanged'])
  writePdfRegionReview(data, path, sha, 'chart', { id: 'chart', page: 1, rect: [10, 20, 45, 60],
    text: 'Corrected image evidence 261' }, readPdfOcrReviews(data, path, sha).revision)
  expect(await run('folder_read', { ...args, page: 1 })).toMatchObject({ textOrigin: 'includes-user-confirmed',
    text: expect.stringContaining('[p. 1 · 10, 20, 45, 60] Corrected image evidence 261') })
  const search = await run('folder_search', { query: 'image evidence 261', mode: 'content' })
  expect(search.sources).toEqual(expect.arrayContaining([expect.objectContaining({ path: 'source.pdf' })]))
})

it('keeps entity, date, growth period and percentage-point scopes distinct in the same manuscript', async () => {
  const root = mkdtempSync(join(tmpdir(), 'neu-fact-scopes-')), path = '调查.md'
  const body = ['甲单位调查日：2025-12-01', '乙单位调查日：2026-05-01', '甲单位调查日：2026-12-01',
    '总样本：259', '子样本：25', '同比：9%', '环比：5%', '占比变化：9个百分点', '同比：9个百分点'].join('\n')
  writeFileSync(join(root, path), body)
  const facts = Object.entries({ 甲单位调查日: '2025-12-01', 总样本: '259', 同比: '9%' })
    .map(([label, value]) => ({ label, value, appliesTo: path, revision: 'confirmed' }))
  const defs = projectFolderTools({ directory: () => root, facts: () => facts, liveSource: async () => undefined,
    stagePath: () => '', commit: async () => { throw new Error('unexpected write') } })
  const ctx = { scope: {}, signal: new AbortController().signal } as RuntimeToolContext
  const check = async (label: string) => await defs.find(tool => tool.name === 'folder_check_facts')!.execute({ path, label }, ctx) as Record<string, unknown>
  expect(await check('甲单位调查日')).toMatchObject({ paragraphs: [1, 3], differences: [{ paragraph: 3, actual: '2026-12-01' }] })
  expect(await check('总样本')).toMatchObject({ paragraphs: [4], differences: [] })
  expect(await check('同比')).toMatchObject({ paragraphs: [6, 9], differences: [{ paragraph: 9, actual: '9个百分点' }] })
  expect(readFileSync(join(root, path), 'utf8')).toBe(body)
})

it('checks a compression candidate and an outdated abstract against only the chosen paragraphs', async () => {
  const root = mkdtempSync(join(tmpdir(), 'neu-draft-source-'))
  const path = join(root, '报告.md')
  writeFileSync(path, '旧摘要：共计 399 城。\n这次调查一共覆盖 259 城，其中 30 城公开数据，20 城复核，仅供参考[2]。')
  const tools = projectFolderTools({ directory: () => root, liveSource: async () => undefined,
    stagePath: () => '', commit: async () => { throw new Error('unexpected write') } })
  const ctx = { scope: {}, signal: new AbortController().signal } as RuntimeToolContext
  const run = (name: string, input: Record<string, unknown>) =>
    tools.find(tool => tool.name === name)!.execute(input, ctx) as Promise<Record<string, any>>
  const { version } = await run('folder_read', { path: '报告.md' })
  const criteria = { path: '报告.md', version, mode: 'compression', firstParagraph: 2, lastParagraph: 2,
    maxCharacters: 36, retain: ['仅供参考'] }
  const good = await run('folder_review_draft', { ...criteria, candidate: '覆盖259城，30城公开、20城复核，仅供参考[2]。' })
  expect(good).toMatchObject({ status: 'literal-checks-passed', removed: [], unsupported: [] })
  expect(good.after).toBeLessThan(good.before)
  const short = await run('folder_review_draft', { ...criteria, maxCharacters: 3, candidate: '仅覆盖259城。' })
  expect(short).toMatchObject({ status: 'needs-review', tooLong: true, removed: ['30', '20', '2'] })
  expect(short.checks).toContainEqual({ phrase: '仅供参考', sourceParagraph: 2, retained: false })
  const stale = await run('folder_review_draft', { ...criteria, mode: 'abstract', candidate: '覆盖399城，仅供参考。' })
  expect(stale.unsupported).toEqual(['399'])
  const abstract = { ...criteria, mode: 'abstract', retain: [], candidate: 'A样本', title: 'A样本效果优于其他方法', keywords: ['A样本'] }
  writeFileSync(path, '引言\nA样本')
  const approvedVersion = (await run('folder_read', { path: '报告.md' })).version
  expect(await run('folder_review_draft', { ...abstract, version: approvedVersion })).toMatchObject({ status: 'needs-review',
    coverage: [{ status: 'requires-author-review' }, { sourceParagraph: 2 }, { sourceParagraph: 2 }] })
  writeFileSync(path, '引言\nB样本')
  expect(await run('folder_review_draft', { ...abstract, recheck: true, version: approvedVersion })).toMatchObject({
    status: 'needs-review', previousVersion: approvedVersion, reason: 'source-version-changed' })
  writeFileSync(path, '已更新的稿件')
  await expect(run('folder_review_draft', { ...criteria, candidate: '候选稿' })).rejects.toThrow('version changed')
})
