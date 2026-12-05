import { expect, it } from 'vitest'
import { mkdir, mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { tmpdir } from 'node:os'
import { projectFolderTools } from '../src/main/project-folder-tools'
import type { RuntimeToolContext } from '../../../packages/agent-runtime/src/types'

it('resumes only unfinished chapters, preserves a human edit, and rebinds a copied plan to new inputs', async () => {
  const base = await mkdtemp(join(tmpdir(), 'np-chapters-')), plan = 'chapters.workflow.json'
  const source = join(base, 'original'), copied = join(base, 'copy')
  for (const root of [source, copied]) await mkdir(join(root, '.task'), { recursive: true })
  const steps = [1, 2, 3].map((i) => ({ title: '第' + i + '章', instruction: '从指定材料整理本章。',
    inputs: i === 3 ? ['2.md', 'third.txt'] : ['source.txt'], output: i + '.md' }))
  const connect = (root: string, signal = new AbortController().signal) => {
    const context = { scope: {}, signal } as RuntimeToolContext
    const tools = projectFolderTools({ directory: () => root, liveSource: async () => undefined,
      stagePath: (_, name) => join(root, '.task', name), commit: async input => {
        const bytes = await readFile(String(input.source))
        await writeFile(String(input.destination), bytes, { flag: 'wx' })
        return { savedPath: input.destination }
      } })
    return (tool: string, args: Record<string, unknown> = {}) =>
      tools.find(t => t.name === tool)!.execute({ plan, ...args }, context) as Promise<Record<string, any>>
  }
  let run = connect(source)
  await writeFile(join(source, 'source.txt'), '本月流水')
  await run('folder_create_workflow', { steps })
  let state = await run('folder_workflow_status')
  for (let i = 1; i <= 2; i++) await run('folder_save_workflow_step', { step: i, stamp: state.steps[i - 1].stamp, text: '稿件' + i })
  run = connect(source)
  state = await run('folder_workflow_status')
  expect(state.steps.map((s: { status: string }) => s.status)).toEqual(['completed', 'completed', 'waiting-for-input'])
  const original = await readFile(join(source, '1.md'))
  expect(await run('folder_save_workflow_step', { step: 1, stamp: state.steps[0].stamp, text: '不得重新执行' }))
    .toMatchObject({ status: 'already-completed' })
  expect(await readFile(join(source, '1.md'))).toEqual(original)
  await writeFile(join(source, 'third.txt'), '补齐的第三章资料')
  await expect(run('folder_save_workflow_step', { step: 3, stamp: state.steps[2].stamp, text: '旧口径' })).rejects.toThrow('changed')
  state = await run('folder_workflow_status')
  await run('folder_save_workflow_step', { step: 3, stamp: state.steps[2].stamp, text: '第三章正文' })
  expect((await run('folder_workflow_status')).steps[2].status).toBe('completed')
  await writeFile(join(source, '2.md'), '作者手改')
  expect((await run('folder_workflow_status')).steps.map((s: { status: string }) => s.status))
    .toEqual(['completed', 'existing-user-file', 'inputs-changed'])
  await writeFile(join(copied, plan), await readFile(join(source, plan)))
  const status = await connect(copied)('folder_workflow_status')
  expect(status.steps.map((s: { status: string }) => s.status)).toEqual(Array(3).fill('waiting-for-input'))
  await expect(connect(source, AbortSignal.abort())('folder_save_workflow_step', { step: 2, stamp: '', text: '晚到的结果' })).rejects.toThrow('cancelled')
  expect(await readFile(join(source, '2.md'), 'utf8')).toBe('作者手改')
})
