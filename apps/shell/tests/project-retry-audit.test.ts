import { execFileSync } from 'node:child_process'
import { chmodSync, existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, renameSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { basename, dirname, join } from 'node:path'
import { afterEach, expect, it, vi } from 'vitest'
import type { ResolvedScope, RuntimeToolContext } from '../../../packages/agent-runtime/src/types'
import { createAccessPolicy } from '../src/main/agent-access-policy'
import { createFileBroker } from '../src/main/agent-file-broker'
import { describeExtraRoot } from '../src/main/folder-roots'
import { projectFolderTools } from '../src/main/project-folder-tools'

const faults = vi.hoisted(() => ({ fullDirectory: undefined as string | undefined }))
vi.mock('node:fs/promises', async (importOriginal) => {
  const real = await importOriginal<typeof import('node:fs/promises')>()
  return {
    ...real,
    async open(...args: Parameters<typeof real.open>) {
      const handle = await real.open(...args)
      const dest = args[0]
      if (typeof dest === 'string' && dirname(dest) === faults.fullDirectory && basename(dest).startsWith('.neuprose-commit-')) {
        const write = handle.writeFile.bind(handle)
        handle.writeFile = async () => {
          await write('partial bytes from a failed write')
          throw Object.assign(new Error('No space left on device'), { code: 'ENOSPC' })
        }
      }
      return handle
    },
  }
})

const directories: string[] = []
afterEach(() => {
  faults.fullDirectory = undefined
  for (const directory of directories.splice(0)) rmSync(directory, { recursive: true, force: true })
})

function workspace() {
  const directory = mkdtempSync(join(tmpdir(), 'neu-project-retry-'))
  directories.push(directory)
  const root = join(directory, 'project'), stage = join(directory, 'task'), alternate = join(directory, 'project-alternate')
  for (const path of [root, stage, alternate]) mkdirSync(path)
  const scope: ResolvedScope = {
    accountScope: 'local', documentId: 'audit-document', workspaceId: 'audit-workspace',
    projectWorkspaceId: 'audit-project', conversationId: 'audit-conversation', documentKind: 'workspace', segmentId: 'audit-segment',
  }
  const context: RuntimeToolContext = {
    ...scope, scope, signal: new AbortController().signal, runId: 'audit-run', toolCallId: 'audit-tool', sessionId: 'session',
    rootSessionId: 'session', actor: 'root-coordinator', isActiveChild: () => false, resolveActiveChild: async () => undefined,
  }
  function connect(project = root, workInProject = true) {
    const broker = createFileBroker({
      snapshotRoot: join(directory, 'history'), projectDirectory: () => workInProject ? project : undefined, workspaceFor: () => stage,
      policyFor: () => createAccessPolicy({ workspace: () => stage, authorizedRoots: () => [root, alternate] }), isAborted: () => false,
    })
    const publish = broker.tools(scope).find(tool => tool.name === 'files_commit')!
    const tools = projectFolderTools({
      directory: () => project, liveSource: async () => undefined, stagePath: broker.workspaceTarget, commit: publish.execute,
    })
    return (name: string, args: Record<string, unknown>) => [...tools, publish].find(tool => tool.name === name)!.execute(args, context)
  }
  return { root, stage, alternate, connect }
}

it('keeps a recoverable draft and no false published result when the destination runs out of space mid-write', async () => {
  const { root, stage, alternate, connect } = workspace()
  const run = connect(), text = '# 本期待复核稿\n\nThe original draft is retained.'
  faults.fullDirectory = root
  await expect(run('folder_create_text', { path: 'report.md', text })).rejects.toMatchObject({
    code: 'SAVE_FAILED', message: expect.stringMatching(/No space left on device.*Draft retained in the task workspace:/),
  })
  expect(readdirSync(root)).toEqual([])
  expect(readdirSync(alternate)).toEqual([])
  const drafts = readdirSync(stage)
  expect(drafts).toEqual([expect.stringMatching(/-report\.md$/)])
  expect(readFileSync(join(stage, drafts[0]), 'utf8')).toBe(text)

  faults.fullDirectory = undefined
  const destination = join(root, 'report.md')
  await expect(run('files_commit', { source: drafts[0], destination, mode: 'create' })).resolves.toMatchObject({ savedPath: destination })
  expect(readdirSync(root)).toEqual(['report.md'])
  expect(readFileSync(destination, 'utf8')).toBe(text)
})

type WorkflowState = { steps: { stamp: string; status: string; outputVersion: string | null }[] }

it('resumes one failed output from the retained draft without rewriting the completed output', async () => {
  const { root, stage, connect } = workspace()
  const plan = 'deliverables.workflow.json', first = join(root, 'summary.md'), second = join(root, 'appendices', 'methods.md')
  const run = connect()
  writeFileSync(join(root, 'evidence.txt'), 'Original source for both deliverables.')
  await run('folder_create_workflow', { plan, steps: [
    { title: 'Summary', instruction: 'Summarize the source.', inputs: ['evidence.txt'], output: 'summary.md' },
    { title: 'Methods', instruction: 'Describe the method from the source.', inputs: ['evidence.txt'], output: 'appendices/methods.md' },
  ] })
  const start = await run('folder_workflow_status', { plan }) as WorkflowState
  expect(start.steps.map(step => step.status)).toEqual(['ready', 'ready'])
  await expect(run('folder_save_workflow_step', {
    plan, step: 1, stamp: start.steps[0].stamp, text: 'The independently saved summary.',
  })).resolves.toMatchObject({ savedPath: first })
  const firstBytes = readFileSync(first), firstStat = statSync(first)
  await expect(run('folder_save_workflow_step', {
    plan, step: 2, stamp: start.steps[1].stamp, text: 'The method that originally failed to save.',
  })).rejects.toMatchObject({ code: 'RESOURCE_UNAVAILABLE', message: expect.stringContaining('Draft retained in the task workspace') })
  expect(existsSync(second)).toBe(false)
  const failureDrafts = readdirSync(stage)
  expect(failureDrafts).toEqual([expect.stringMatching(/-methods\.md$/)])
  const stagedBytes = readFileSync(join(stage, failureDrafts[0]))
  expect(stagedBytes.toString()).toContain('The method that originally failed to save.')

  const resumed = connect()
  const afterFailure = await resumed('folder_workflow_status', { plan }) as WorkflowState
  expect(afterFailure.steps.map(step => step.status)).toEqual(['completed', 'ready'])
  expect(afterFailure.steps[0].outputVersion).toMatch(/^disk:/)
  expect(afterFailure.steps[1].outputVersion).toBeNull()
  mkdirSync(dirname(second))
  await expect(resumed('files_commit', { source: failureDrafts[0], destination: second, mode: 'create' })).resolves.toMatchObject({ savedPath: second })
  const complete = await resumed('folder_workflow_status', { plan }) as WorkflowState
  expect(complete.steps.map(step => step.status)).toEqual(['completed', 'completed'])
  expect(complete.steps[0].outputVersion).toBe(afterFailure.steps[0].outputVersion)
  expect(readFileSync(first)).toEqual(firstBytes)
  expect(statSync(first).mtimeMs).toBe(firstStat.mtimeMs)
  expect(readFileSync(second)).toEqual(stagedBytes)
})

function blockCreate(directory: string) {
  if (process.platform !== 'win32') {
    chmodSync(directory, 0o555)
    return () => chmodSync(directory, 0o755)
  }
  const user = execFileSync('whoami.exe', ['/user', '/fo', 'csv', '/nh'], { encoding: 'utf8' }).match(/S-1-[\d-]+/)?.[0]
  if (!user) throw new Error('Windows did not identify the current test user')
  execFileSync('icacls.exe', [directory, '/deny', `*${user}:(WD)`])
  return () => { execFileSync('icacls.exe', [directory, '/remove:d', `*${user}`]) }
}

it.skipIf(process.getuid?.() === 0)('keeps a genuinely read-only project readable and requires an explicit alternative for recovery', async () => {
  const { root, stage, alternate, connect } = workspace()
  writeFileSync(join(root, 'history.md'), '# Existing readable history')
  const restore = blockCreate(root)
  const draft = '# Work drafted in a read-only project'
  try {
    expect(() => writeFileSync(join(root, 'os-check.txt'), 'must fail')).toThrow()
    expect(describeExtraRoot(root)).toMatchObject({ readable: true, usable: false })
    const run = connect()
    await expect(run('folder_read', { path: 'history.md' })).resolves.toMatchObject({ text: '# Existing readable history' })
    await expect(run('folder_create_text', { path: 'new.md', text: draft })).rejects.toMatchObject({
      code: 'SAVE_FAILED', message: expect.stringContaining('Draft retained in the task workspace'),
    })
    expect(readdirSync(root)).toEqual(['history.md'])
    expect(readdirSync(alternate)).toEqual([])
    const drafts = readdirSync(stage)
    expect(drafts).toEqual([expect.stringMatching(/-new\.md$/)])
    expect(readFileSync(join(stage, drafts[0]), 'utf8')).toBe(draft)
    const destination = join(alternate, 'new.md')
    await expect(run('files_commit', { source: drafts[0], destination, mode: 'create' })).rejects.toMatchObject({ code: 'CAPABILITY_DENIED' })
    await expect(connect(alternate)('files_commit', { source: drafts[0], destination, mode: 'create' }))
      .resolves.toMatchObject({ savedPath: destination })
    expect(readFileSync(destination, 'utf8')).toBe(draft)
    const explicitExport = join(alternate, 'explicit-export.md')
    await expect(connect(root, false)('files_commit', { source: drafts[0], destination: explicitExport, mode: 'create' }))
      .resolves.toMatchObject({ savedPath: explicitExport })
    expect(readFileSync(join(root, 'history.md'), 'utf8')).toBe('# Existing readable history')
  } finally {
    restore()
  }
  expect(describeExtraRoot(root)).toMatchObject({ readable: true, usable: true })
})

it('exposes a vanished project without recreating it and publishes the staged result after the project returns', async () => {
  const { root, stage, alternate, connect } = workspace()
  const away = join(dirname(root), 'disconnected-project')
  const source = 'existing-draft.md', text = '# Existing staged draft'
  writeFileSync(join(stage, source), text)
  renameSync(root, away)
  const run = connect()
  const destination = join(root, 'recovered.md')
  expect(describeExtraRoot(root)).toMatchObject({ readable: false, usable: false })
  await expect(run('files_commit', { source, destination, mode: 'create' })).rejects.toMatchObject({ code: 'CAPABILITY_DENIED' })
  expect(existsSync(root)).toBe(false)
  expect(readdirSync(alternate)).toEqual([])
  expect(readFileSync(join(stage, source), 'utf8')).toBe(text)
  renameSync(away, root)
  expect(describeExtraRoot(root)).toMatchObject({ readable: true, usable: true })
  await expect(run('files_commit', { source, destination, mode: 'create' })).resolves.toMatchObject({ savedPath: destination })
  expect(readFileSync(destination, 'utf8')).toBe(text)
})
