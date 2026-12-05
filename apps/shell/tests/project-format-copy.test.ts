import { expect, it } from 'vitest'
import { mkdtemp, mkdir, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { RuntimeToolContext } from '../../../packages/agent-runtime/src/types'
import { projectFolderTools } from '../src/main/project-folder-tools'

it.skipIf(!process.env.NEUPROSE_PANDOC)('reopens native Word, Markdown and LaTeX copies, includes object counts and keeps the source version', async () => {
  const directory = await mkdtemp(join(tmpdir(), 'neu-format-')), stage = join(directory, '.stage')
  await mkdir(stage)
  const defs = projectFolderTools({ directory: () => directory, stagePath: (_, name) => join(stage, name),
    liveSource: async () => undefined, commit: async input => {
      await writeFile(String(input.destination), await readFile(String(input.source)), { flag: 'wx' })
      return { savedPath: input.destination }
    } })
  const context = { scope: {}, signal: new AbortController().signal } as RuntimeToolContext
  const run = (name: string, input: Record<string, unknown>) =>
    defs.find(d => d.name === name)!.execute(input, context) as Promise<Record<string, any>>
  const original = '# 原稿\n\n样本 $x^2$ 与脚注[^a]，引用 [@sample2025]。\n\n[^a]: 样本限制。\n\n|甲|乙|\n|---|---|\n|1|2|\n'
  await writeFile(join(directory, '稿.md'), original)
  for (const [path, output] of [['稿.md','工作稿.docx'], ['稿.md','工作稿.tex'], ['工作稿.docx','返回.md'], ['工作稿.tex','返回.docx']]) {
    const preview = await run('folder_preview_format_copy', { path, output })
    expect(preview.before).toMatchObject({ Note: 1, Math: 1, Table: 1 })
    expect(preview.after).toMatchObject({ Note: 1, Math: 1, Table: 1 })
    const receipt = await run('folder_create_format_copy', { path, output, version: preview.version })
    expect(receipt.savedPath).toBe(join(directory, output!))
    if (output!.endsWith('.md')) expect(await readFile(join(directory, output!), 'utf8')).toContain('格式迁移核对')
    if (output!.endsWith('.docx')) expect((await readFile(join(directory, output!))).subarray(0, 2).toString()).toBe('PK')
  }
  expect(await readFile(join(directory, '稿.md'), 'utf8')).toBe(original)
  await expect(run('folder_create_format_copy', { path: '稿.md', output: '过期.tex', version: 'disk:old' })).rejects.toThrow('源稿已改动')
}, 120_000)
