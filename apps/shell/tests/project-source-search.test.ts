import { createHash } from 'node:crypto'
import { mkdtemp, mkdir, rename, rm, unlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { degrees, PDFDocument } from 'pdf-lib'
import { expect, it } from 'vitest'
import { projectFolderTools } from '../src/main/project-folder-tools'
import { readPdfOcrReviews, writePdfRegionReview } from '../../pdf/src/main/ocr-review-store'
import type { RuntimeToolContext } from '../../../packages/agent-runtime/src/types'

it('searches confirmed regional readings and drops their anchors when the PDF rotates', async () => {
  const temp = await mkdtemp(join(tmpdir(), 'project-region-search-'))
  try {
    const root = join(temp, 'work')
    await mkdir(root)
    const profile = join(temp, 'profile')
    const path = join(root, 'chart.pdf')
    const pdf = await PDFDocument.create()
    const page = pdf.addPage()
    page.drawText('Native chart legend')
    const bytes = await pdf.save()
    await writeFile(path, bytes)
    const hash = createHash('sha256').update(bytes).digest('hex')
    const review = readPdfOcrReviews(profile, path, hash)
    writePdfRegionReview(profile, path, hash, 'caption', {
      id: 'caption', page: 1, rect: [10, 20, 80, 50], text: 'Corrected regional caption',
    }, review.revision)
    const tools = projectFolderTools({
      directory: () => root, liveSource: async () => undefined,
      reviewedPdf: (file, digest) => readPdfOcrReviews(profile, file, digest),
      stagePath: () => '', commit: async () => { throw new Error('Unexpected document write') },
    })
    const context = { scope: { projectWorkspaceId: 'w', projectLocationVersion: 'v1' }, signal: new AbortController().signal } as RuntimeToolContext
    const search = () => tools.find(tool => tool.name === 'folder_search')!.execute(
      { query: 'Corrected regional caption' }, context,
    )
    expect(await search()).toMatchObject({ sources: [{ path: 'chart.pdf', excerpt: expect.stringContaining('Corrected regional caption') }] })
    page.setRotation(degrees(90))
    await writeFile(path, await pdf.save())
    expect(await search()).toMatchObject({ sources: [] })
  } finally {
    await rm(temp, { recursive: true, force: true })
  }
})

it('searches newly added PDFs and live text in batches, reports damaged sources, and follows renames and deletions', async () => {
  const root = await mkdtemp(join(tmpdir(), 'project-search-'))
  await mkdir(join(root, 'sub'))
  const held = join(root, 'sub', 'live.md')
  await writeFile(held, 'unrelated disk copy')
  await writeFile(join(root, 'sub', 'broken.pdf'), 'invalid PDF')
  await writeFile(join(root, 'report-by-name.md'), 'no body match')
  await writeFile(join(root, '.private.md'), 'report matching internal file')
  for (const dir of ['.neuprose/index', '.neuprose/history', '.neuprose/tasks/cache', 'node_modules/fixture']) {
    await mkdir(join(root, dir), { recursive: true })
    await writeFile(join(root, dir, 'report.md'), 'report from an internal record')
  }
  const engine = projectFolderTools({
    directory: () => root, liveSource: async path => path === held ? { revision: 'open-2', text: 'Draft report under revision.' } : undefined,
    stagePath: () => '', commit: async () => { throw new Error('unexpected write') },
  })
  const context = { scope: { projectWorkspaceId: 'work', projectLocationVersion: 'v1' }, signal: new AbortController().signal } as RuntimeToolContext
  const search = (input: Record<string, unknown>) =>
    engine.find(tool => tool.name === 'folder_search')!.execute(input, context) as Promise<Record<string, any>>
  const first = await search({ query: 'report', limit: 1 })
  await expect(search({ query: 'different', offset: first.nextOffset, listingVersion: first.listingVersion })).rejects.toThrow('listing or search changed')
  await expect(search({ query: 'report', offset: 1 })).rejects.toThrow('continuation')
  const pdf = await PDFDocument.create()
  pdf.addPage().drawText('Report from material')
  await writeFile(join(root, 'sub', 'new.pdf'), await pdf.save())
  const results = [], issues = [], names = []
  let cursor = {}
  for (;;) {
    const found = await search({ query: 'report', limit: 2, ...cursor })
    results.push(...found.sources); issues.push(...found.issues); names.push(...found.names)
    if (found.nextOffset === undefined) { expect(found.enumeratedAll).toBe(true); break }
    cursor = { offset: found.nextOffset, listingVersion: found.listingVersion }
  }
  expect(names).toEqual([{ path: 'report-by-name.md' }])
  expect(results).toEqual(expect.arrayContaining([
    expect.objectContaining({ path: 'sub/live.md', version: 'editor:open-2', excerpt: 'Draft report under revision.', offset: 6 }),
    expect.objectContaining({ path: 'sub/new.pdf', version: expect.stringMatching(/^disk:[0-9a-f]{64}$/), excerpt: expect.stringContaining('Report from material') }),
  ]))
  expect(results).toHaveLength(2)
  expect(issues).toEqual([expect.objectContaining({ path: 'sub/broken.pdf', reason: expect.stringContaining('mismatch') })])
  await rename(join(root, 'sub', 'new.pdf'), join(root, 'sub', 'renamed.pdf'))
  expect((await search({ path: 'sub', mode: 'name', query: '.pdf' })).names.map((item: {path: string}) => item.path).sort())
    .toEqual(['sub/broken.pdf', 'sub/renamed.pdf'])
  await unlink(join(root, 'sub', 'renamed.pdf'))
  expect((await search({ path: 'sub', mode: 'content', query: 'material' })).sources).toEqual([])
})
