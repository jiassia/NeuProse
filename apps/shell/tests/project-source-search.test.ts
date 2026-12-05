import { mkdtemp, mkdir, rename, unlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { PDFDocument } from 'pdf-lib'
import { expect, it } from 'vitest'
import { projectFolderTools } from '../src/main/project-folder-tools'
import type { RuntimeToolContext } from '../../../packages/agent-runtime/src/types'

it('searches newly added PDFs and live text in batches, reports damaged sources, and follows renames and deletions', async () => {
  const root = await mkdtemp(join(tmpdir(), 'project-search-'))
  await mkdir(join(root, 'sub'))
  const held = join(root, 'sub', 'live.md')
  await writeFile(held, 'unrelated disk copy')
  await writeFile(join(root, 'sub', 'broken.pdf'), 'invalid PDF')
  await writeFile(join(root, 'report-by-name.md'), 'no body match')
  await writeFile(join(root, '.private.md'), 'report matching internal file')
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
