import { mkdtemp, mkdir, readFile, unlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { projectFolderTools } from '../src/main/project-folder-tools'
import type { RuntimeToolContext } from '../../../packages/agent-runtime/src/types'

it('checks a selected passage, searches its saved purpose, detects newer originals and keeps copies self-contained', async () => {
  const root = await mkdtemp(join(tmpdir(), 'np-snippet-')), stage = join(root, '.temp')
  await mkdir(stage)
  const tools = projectFolderTools({ directory: () => root, liveSource: async () => undefined, stagePath: (_, name) => join(stage, name),
    commit: async input => { await writeFile(String(input.destination), await readFile(String(input.source)), { flag: 'wx' }); return { savedPath: input.destination } } })
  const ctx = { scope: {}, signal: new AbortController().signal } as RuntimeToolContext
  const run = (name: string, args: Record<string, unknown>) => tools.find(t => t.name === name)!.execute(args, ctx) as Promise<Record<string, any>>
  const path = '材料.md', snippet = '方法.snippet.json', quote = '采用双盲核验。'
  await writeFile(join(root, path), quote)
  const version = (await run('folder_read', { path })).version
  await run('folder_save_excerpt', { path, version, output: snippet, purpose: '分析方法', quote })
  expect((await run('folder_search', { query: '分析方法', mode: 'content' })).sources).toEqual([expect.objectContaining({ path: snippet })])
  const args = { snippet, version: (await run('folder_read', { path: snippet })).version, output: '新稿.md', language: 'zh', adapted: '本报告采用双盲核验。' }
  await run('folder_reuse_excerpt', args)
  await writeFile(join(root, path), '改为单盲。')
  await expect(run('folder_reuse_excerpt', { ...args, output: '存档稿.md' })).rejects.toThrow('archived')
  await run('folder_reuse_excerpt', { ...args, output: '存档稿.md', useArchived: true })
  await unlink(join(root, snippet))
  const copy = await readFile(join(root, args.output), 'utf8')
  for (const term of ['已改写', '已核对来源', args.adapted, version, '材料.md']) expect(copy).toContain(term)
  expect(await readFile(join(root, '存档稿.md'), 'utf8')).toContain('使用存档版本')
  expect(await readFile(join(root, path), 'utf8')).toBe('改为单盲。')
})
