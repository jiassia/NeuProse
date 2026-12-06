import { EventEmitter } from 'node:events'
import { createHash } from 'node:crypto'
import { mkdtemp, mkdir, readFile, rm, unlink, writeFile } from 'node:fs/promises'
import { mkdtempSync, readFileSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { basename, dirname, join, resolve, sep } from 'node:path'
import type { WebContents } from 'electron'
import { PNG } from 'pngjs'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { parseSkillFrontmatter } from '@neuprose/agent-core'
import type { DshRuntimeAdapterOptions } from '../../../packages/agent-runtime/src/dsh-adapter'
import type { ResolvedScope, RuntimeToolContext } from '../../../packages/agent-runtime/src/types'
import { createLiveAuthorityHandler } from '../../../packages/electron-utils/src/agent-workspace-live'
import {
  bindAgentWorkspace,
  configureAgentWorkspaceCheckpoints,
} from '../../../packages/electron-utils/src/agent-workspace-main'
import { AgentWorkspaceAuthorityError } from '../../../packages/electron-utils/src/agent-workspace-wire'
import { installDocumentAgentRuntime, isLightweightGreeting, limitOfficeContext } from '../src/main/document-agent-runtime'
import { TOOL_META_ROWS } from '../src/main/agent-tool-meta'
import { HOME_KNOWLEDGE_WORKSPACE_KEY } from '../src/main/home-agent-workspace'
import type { Image2PptRunnerOptions } from '../../../packages/pipelines/src/slides/image2ppt-runner'
import { createImage2PptWorkflow, IMAGE2PPT_MAX_COLLABORATORS } from '../src/main/agent-image2ppt-workflow'

const captured = vi.hoisted(() => ({
  options: undefined as DshRuntimeAdapterOptions | undefined,
  prompts: [] as string[],
}))
vi.mock('../../../packages/agent-runtime/src/dsh-adapter', () => ({
  createRuntimeImageResult: (_context: RuntimeToolContext, image: {
    data: Uint8Array; mediaType: string; onDelivered?: () => void
  }) => { image.onDelivered?.(); return { data: image.data, mediaType: image.mediaType } },
  DshRuntimeAdapter: class {
    constructor(private readonly options: DshRuntimeAdapterOptions) {
      captured.options = options
    }
    async prewarm() {
      await Promise.resolve()
      const prompt = this.options.systemPrompt
      captured.prompts.push(typeof prompt === 'function' ? prompt('auto') : (prompt ?? ''))
    }
    async cancel() {}
    async close() {}
  },
}))
vi.mock('electron', () => ({
  BrowserWindow: { getFocusedWindow: () => null },
  webContents: { fromId: () => undefined },
  ipcMain: { on: vi.fn(), handle: vi.fn(), removeHandler: vi.fn(), removeListener: vi.fn() },
}))
vi.mock('../../slides/src/main/agent-workspace', async (importOriginal) => ({
  ...(await importOriginal<typeof import('../../slides/src/main/agent-workspace')>()),
  slidesAgentWorkspaceReady: () => true,
}))
vi.mock('../../slides/src/main/slides-main', () => ({
  applySessionTxn: vi.fn(),
  syncAttachedPaths: vi.fn(),
}))
vi.mock('../../slides/src/main/fonts', async () => {
  const { HeuristicMetrics } = await import('@neuprose/pptx-render')
  return {
    createSystemFontMetrics: () => new HeuristicMetrics(),
    resetFontRegistry: vi.fn(),
    familyAvailable: () => true,
    checkFontGlyphCoverage: () => ({ status: 'passed', complete: true, missing: [], faces: [] }),
    listPrivateFontFaces: () => [],
    getPrivateFontData: () => undefined,
  }
})

const cleanup: Array<() => Promise<void>> = []
afterEach(async () => {
  for (const dispose of cleanup.splice(0).reverse()) await dispose()
  configureAgentWorkspaceCheckpoints(undefined)
  captured.options = undefined
  captured.prompts.length = 0
})

it('requests one parallel PPT intake turn and loads optional references only when requested', async () => {
  const directory = mkdtempSync(join(tmpdir(), 'document-ppt-skill-'))
  const builtinSkillsDirectory = resolve(__dirname, '../../../skills')
  const skillDirectory = join(builtinSkillsDirectory, 'neuprose-ppt')
  const editor = Object.assign(new EventEmitter(), {
    id: 93001,
    mainFrame: {},
    destroyed: false,
    send: vi.fn(),
    isDestroyed() { return this.destroyed },
  })
  const wc = editor as unknown as WebContents
  const native = createLiveAuthorityHandler({
    kind: 'docs',
    currentRevision: () => 'source-1',
    snapshot: () => ({ title: 'PPT skill test' }),
  })
  const host = installDocumentAgentRuntime({
    userData: directory,
    runtimeDirectory: join(directory, 'unused-runtime'),
    builtinSkillsDirectory,
    describe: () => ({ kind: 'docs', title: 'PPT skill test' }),
    findByPath: () => wc,
    bindWorkspace(contents, binding) {
      bindAgentWorkspace(contents, binding, native)
      return true
    },
  })
  cleanup.push(async () => {
    await host.close()
    editor.destroyed = true
    editor.emit('destroyed')
    const absolute = resolve(directory)
    if (!absolute.startsWith(`${resolve(tmpdir())}${sep}document-ppt-skill-`))
      throw new Error('Unexpected fixture directory')
    rmSync(absolute, { recursive: true, force: true })
  })

  const bound = await host.service.binding(wc)
  if (!bound.scope || !captured.options) throw new Error('Document host did not bind')
  const scope = bound.scope
  const target: ResolvedScope = {
    ...scope,
    documentKind: 'docs',
    segmentId: 'test-segment',
    sessionId: 'test-session',
  }
  const { run } = host.ledger.admit(
    { scope, requestId: 'ppt-skill', prompt: 'Create a presentation.', entryChannel: 'sidebar' },
    'docs',
  )
  host.ledger.update(scope, run.runId, { status: 'running', dispatch: 'acknowledged' })
  const definitions = await captured.options.tools(target, run)
  const context: RuntimeToolContext = {
    ...target,
    scope,
    runId: run.runId,
    sessionId: 'test-session',
    rootSessionId: 'test-session',
    actor: 'root-coordinator',
    isActiveChild: () => false,
    resolveActiveChild: async () => undefined,
    toolCallId: 'unused',
    signal: new AbortController().signal,
  }
  const systemPrompt = typeof captured.options.systemPrompt === 'function'
    ? captured.options.systemPrompt('auto')
    : captured.options.systemPrompt
  expect(systemPrompt).not.toContain('ppt_get_contract')
  const calls = [
    { skillId: 'builtin:neuprose-ppt' },
    { skillId: 'builtin:neuprose-ppt', reference: 'references/visual-design.md' },
    { skillId: 'builtin:neuprose-ppt', reference: 'references/image-guided.md' },
    { skillId: 'builtin:neuprose-ppt', reference: 'references/native-layout.md' },
  ]
  const load = definitions.find((definition) => definition.name === 'skills_load')
  expect(load).toBeDefined()
  const results = []
  for (const [index, input] of calls.entries()) {
    results.push(await load!.execute(input, { ...context, toolCallId: `load-${index}` }))
  }

  const body = parseSkillFrontmatter(readFileSync(join(skillDirectory, 'SKILL.md'), 'utf8'))!.body
  expect(Buffer.byteLength(body)).toBeLessThan(4000)
  expect(body).toContain('specification.auditMockup=true')
  expect(body).toContain('Never call `ppt_create_draft` without the actual registered `planId`')
  expect(results).toEqual([
    { text: body, sourceHash: expect.any(String), relativePath: 'SKILL.md' },
    {
      text: readFileSync(join(skillDirectory, 'references', 'visual-design.md'), 'utf8'),
      sourceHash: expect.any(String),
      relativePath: 'references/visual-design.md',
    },
    {
      text: readFileSync(join(skillDirectory, 'references', 'image-guided.md'), 'utf8'),
      sourceHash: expect.any(String),
      relativePath: 'references/image-guided.md',
    },
    {
      text: readFileSync(join(skillDirectory, 'references', 'native-layout.md'), 'utf8'),
      sourceHash: expect.any(String),
      relativePath: 'references/native-layout.md',
    },
  ])
  const nativeLayout = results[3] as { text: string; relativePath: string }
  expect(nativeLayout.relativePath).toBe('references/native-layout.md')
  for (const guidance of [
    'main title font size and scale', 'right-side focal panel proportion', 'accent rule',
    '36-40 pt Chinese title', 'at least 520 pt wide', 'natural phrase boundary', 'cjk_orphan_wrap',
    'value and single-line label as a stack', 'valign: "middle"', 'first-render VLM review with zero QA rework',
  ]) expect(nativeLayout.text).toContain(guidance)
  expect(new Set(results.map((result: any) => result.sourceHash)).size).toBe(1)
})

let editorId = 94000
const reason = 'ops[0].target: unsupported nodeId; use blockIndexes'
const allowed = { allowContinuation: true, continuationCount: 0 }

async function fixture(kind: ResolvedScope['documentKind'] = 'docs', html = '<p>Short</p>') {
  const directory = mkdtempSync(join(tmpdir(), 'document-agent-recovery-'))
  const editor = Object.assign(new EventEmitter(), {
    id: ++editorId,
    mainFrame: {},
    destroyed: false,
    send: vi.fn(),
    isDestroyed() { return this.destroyed },
  })
  const wc = editor as unknown as WebContents
  let revision = 1
  let text = 'Original'
  const snapshotCalls = vi.fn()
  const native = createLiveAuthorityHandler({
    kind: kind === 'workspace' ? 'markdown' : kind,
    currentRevision: () => String(revision),
    snapshot: (_binding, request) => {
      snapshotCalls(request)
      return {
        title: 'Test document', context: html, selection: { startIndex: 0 },
        outline: [{ title: 'Section' }], focus: { mode: 'selection' }, summary: 'Short summary',
      }
    },
    readTools: [{
      definition: { name: 'read_blocks', description: 'R'.repeat(25_000), inputSchema: { type: 'object' }, effect: 'read' },
      read: () => ({ ok: false, errors: ['read-only diagnostic'] }),
    }],
    checkpoint: {
      adapterVersion: 'recovery-test/1',
      components: ['text'],
      capture: () => ({ state: { text }, fingerprint: { text }, complete: true }),
      restore: (value) => { text = (value as { text: string }).text; revision++ },
    },
    writeTools: [{
      definition: { name: 'apply_ops', description: 'Format', inputSchema: { type: 'object' }, effect: 'write' },
      validate(input) {
        const code = (input as { code?: string }).code
        if (code) throw new AgentWorkspaceAuthorityError(code, 'Tool validation rejected the call')
      },
      commit(input) {
        const operation = (input as { operation?: string }).operation
        const inputResult = (input as { result?: Record<string, unknown> }).result
        if (inputResult) {
          if (operation === 'changed-checkpoint') { text = 'Unexpected change'; revision++ }
          return inputResult
        }
        if (operation === 'corrected') { text = 'Formatted'; revision++; return { mutated: true } }
        if (operation === 'noop') return { mutated: false }
        if (operation === 'unsafe-failure') {
          text = 'Unexpected change'
          revision++
          return { output: reason, isError: true, mutated: true }
        }
        return { output: reason, isError: true, mutated: false }
      },
    }],
  })
  const host = installDocumentAgentRuntime({
    userData: directory,
    runtimeDirectory: join(directory, 'unused-runtime'),
    builtinSkillsDirectory: join(directory, 'unused-skills'),
    describe: () => ({
      kind, title: 'Test document',
      ...(kind === 'workspace' ? { stableCreationKey: HOME_KNOWLEDGE_WORKSPACE_KEY } : {}),
    }),
    extraTools: () => [{
      name: 'test_write', description: 'Test non-native write', effect: 'write', inputSchema: { type: 'object' },
      execute: async () => ({ payload: { ok: false, message: 'host warning' }, mutated: false }),
    }],
    findByPath: () => wc,
    bindWorkspace(contents, binding) {
      bindAgentWorkspace(contents, binding, native)
      return true
    },
  })
  cleanup.push(async () => {
    await host.close()
    editor.destroyed = true
    editor.emit('destroyed')
    const absolute = resolve(directory)
    if (!absolute.startsWith(`${resolve(tmpdir())}${sep}document-agent-recovery-`))
      throw new Error('Unexpected fixture directory')
    rmSync(absolute, { recursive: true, force: true })
  })
  const bound = await host.service.binding(wc)
  if (!bound.scope || !captured.options?.verifyCompletion) throw new Error('Host did not bind')
  const options = captured.options
  const scope = bound.scope
  const target: ResolvedScope = { ...scope, documentKind: kind, segmentId: 'segment', sessionId: 'session' }
  const { run } = host.ledger.admit({ scope, requestId: 'format', prompt: 'Format the text', entryChannel: 'sidebar' }, kind)
  host.ledger.update(scope, run.runId, { status: 'running', dispatch: 'acknowledged' })
  const signal = new AbortController()
  const definitions = await options.tools(target, run)
  const context: RuntimeToolContext = {
    ...target, scope, runId: run.runId, sessionId: 'session', rootSessionId: 'session',
    actor: 'root-coordinator', signal: signal.signal, toolCallId: 'unused',
    isActiveChild: () => false, resolveActiveChild: async () => undefined,
  }
  let sequence = 0
  return {
    snapshotCalls,
    async prepareGreeting() {
      host.ledger.update(scope, run.runId, { status: 'completed', dispatch: 'terminal' })
      const { run: greeting } = host.ledger.admit({
        scope, requestId: 'hello', prompt: '\u4f60\u597d', entryChannel: 'sidebar', options: { focusToken: 'caret-token' },
      }, kind)
      await options.beforeRunStart!(greeting, target, signal.signal)
      const greetingTools = await options.tools(target, greeting)
      host.ledger.update(scope, greeting.runId, { status: 'running' })
      return () => greetingTools.find(tool => tool.name === 'office_get_context')!.execute({}, { ...context, runId: greeting.runId })
    },
    call(name: string, input: Record<string, unknown> = {}) {
      return definitions.find((tool) => tool.name === name)!.execute(name === 'apply_ops' ? { target: { blockIndexes: [0] }, ...input } : input, {
        ...context, toolCallId: `call-${++sequence}`,
      })
    },
    verify: (verification = allowed) => options.verifyCompletion!(run, verification),
    prewarm: () => host.router.prewarm(scope),
    audit: () => host.ledger.getControl<{ unknown: boolean; failures: Array<{ code: string; documentRecoveryReason?: string }> }>(
      'run-failure-audit', run.runId,
    ),
    definitions,
    cancel: () => signal.abort(),
  }
}

describe('LaTeX 绑定项目与修复指引', () => {
  it('为中文完整文档配置 XeLaTeX 导言，并保留已选文档类与现有中文设置', async () => {
    await (await fixture('latex')).prewarm()
    const prompt = captured.prompts[0]!
    expect(prompt).toContain('For Chinese content in a complete document, inspect the root preamble')
    expect(prompt).toContain(String.raw`\documentclass[UTF8,fontset=fandol]{ctexart}`)
    expect(prompt).toContain('Keep a user-selected class and template')
    expect(prompt).toContain(String.raw`\usepackage[UTF8,fontset=fandol]{ctex}`)
    expect(prompt).toContain('Reuse existing CJK and font settings without loading conflicting packages')
    expect(prompt).toContain('The exported source must carry its own necessary preamble')
    expect(prompt).toContain('inspect the current build log for missing-character and font warnings')
    expect(prompt).toContain('A successful compiler exit alone does not verify Chinese rendering')
  })
  it('从已授权界面读取项目，以明确的项目相对路径后台编辑；无需人为移动光标', async () => {
    await (await fixture('latex')).prewarm()
    const prompt = captured.prompts[0]!
    for (const field of ['rootFile', 'rootCandidates', 'openTabs', 'defaultWriteFile']) expect(prompt).toContain(field)
    expect(prompt).toContain('do not require the user to open a tab, click the source or place a caret')
    expect(prompt).toContain('latex_get_outline'); expect(prompt).toContain('latex_read_source({filePath})')
    expect(prompt).toContain('If verified blank, initialize it directly')
    expect(prompt).toContain('do not silently edit the active file instead')
    expect(prompt).toContain('not authorization for any other project or file')
    expect(prompt).toContain('Never bypass a selection-only scope')
  })
  it('区分咨询和修复；先核对日志与编译版本，最小改动后重新验证，不以环境故障为源码问题', async () => {
    await (await fixture('latex')).prewarm()
    const prompt = captured.prompts[0]!
    expect(prompt).toContain('A question about a build is not permission to repair it')
    expect(prompt).toMatch(/Fix action, actually call latex_get_diagnostics and latex_read_log/)
    expect(prompt).toMatch(/evidence is stale.*?latex_compile\(\{\}\) first.*?reread diagnostics and log/)
    expect(prompt).toMatch(/compiler startup failure.*?isolation error.*?report the actual diagnostic and stop/)
    expect(prompt).toContain('do not change source to mask it, retry indefinitely, or bypass isolation')
    expect(prompt).toMatch(/smallest justified change with latex_patch_source.*?Then run latex_compile\(\{\}\) for the edited revision/)
    expect(prompt).toContain('Only report a verified fix for a successful build of that revision')
  })
  it('工具面板明确区分项目证据读取、源码修改和编译，且无重复标识', () => {
    const rows = TOOL_META_ROWS.filter(row => row[0].startsWith('latex_'))
    expect(new Set(rows.map(row => row[0])).size).toBe(rows.length)
    for (const id of ['latex_get_context', 'latex_get_outline', 'latex_search_project', 'latex_read_source', 'latex_get_diagnostics', 'latex_read_log']) expect(rows.find(row => row[0] === id)?.slice(4, 6)).toEqual(['read', 'app'])
    for (const id of ['latex_compile', 'latex_patch_source', 'latex_batch_replace', 'latex_set_root_file']) expect(rows.find(row => row[0] === id)?.slice(4, 6)).toEqual(['write', 'app'])
    expect(rows.find(row => row[0] === 'latex_patch_source')?.[2]).toContain('filePath')
  })
})

describe('document host recovery', () => {
  it('continues a returned apply_ops failure and accepts a checkpoint-backed correction', async () => {
    const f = await fixture()
    await expect(f.call('apply_ops')).rejects.toThrow(reason)
    const report = await f.verify()
    expect(report.status).toBe('partial')
    expect(report.continuation?.prompt).toContain('apply_ops (DATA_INVALID)')
    expect(report.continuation?.prompt).toContain(reason)
    await f.call('apply_ops', { operation: 'noop' })
    expect((await f.verify({ ...allowed, continuationCount: 1 })).continuation).toBeDefined()
    await f.call('apply_ops', { operation: 'corrected' })
    expect(await f.verify({ ...allowed, continuationCount: 2 })).toEqual({ status: 'completed' })
  })

  it.each([
    { allowContinuation: true, continuationCount: 2 },
    { allowContinuation: false, continuationCount: 0 },
  ])('does not resume when verification disallows recovery: %o', async (verification) => {
    const f = await fixture()
    await expect(f.call('apply_ops')).rejects.toThrow(reason)
    const report = await f.verify(verification)
    expect(report.status).toBe('partial')
    expect(report.continuation).toBeUndefined()
  })

  it.each(['TOOL_SCRIPT_APPROVAL_DENIED', 'CAPABILITY_DENIED', 'PERMISSION_DENIED', 'CANCELLED',
    'MISSING_API_KEY', 'AUTHENTICATION_FAILED'])('does not retry terminal failure %s', async (code) => {
    const f = await fixture()
    await expect(f.call('apply_ops')).rejects.toThrow(reason)
    await expect(f.call('apply_ops', { code })).rejects.toMatchObject({ code })
    const report = await f.verify()
    expect(report.status).toBe('partial')
    expect(report.continuation).toBeUndefined()
  })

  it('recovers a thrown validation failure with its original tool diagnostic', async () => {
    const f = await fixture()
    await expect(f.call('apply_ops', { code: 'INVALID_ARGUMENT' })).rejects.toThrow('Tool validation rejected the call')
    const report = await f.verify()
    expect(report.continuation?.prompt).toContain('apply_ops (INVALID_ARGUMENT)')
    expect(report.continuation?.prompt).toContain('Tool validation rejected the call')
    await f.call('apply_ops', { operation: 'corrected' })
    expect((await f.verify()).status).toBe('completed')
  })

  it('does not replay a failed operation whose checkpoint shows a write', async () => {
    const f = await fixture()
    await expect(f.call('apply_ops', { operation: 'unsafe-failure' })).rejects.toThrow(reason)
    const report = await f.verify()
    expect(report.status).toBe('partial')
    expect(report.continuation).toBeUndefined()
  })

  it('does not resume an aborted run even with a recoverable failure', async () => {
    const f = await fixture()
    await expect(f.call('apply_ops')).rejects.toThrow(reason)
    f.cancel()
    expect((await f.verify()).continuation).toBeUndefined()
  })

  it('passes verification without a failure', async () => {
    expect(await (await fixture()).verify()).toEqual({ status: 'completed' })
  })

  it.each([
    ['docs', 'Docs', ['docs_operation_guide', 'list_styles', '0-based', 'afterBlockIndex: -1', 'dryRun',
      'match counts', 'mutated', 'setFont', 'fontFamily?', 'fontSize?', 'setParagraphFormat', 'indentFirstLine?',
      '1pt = 20 twips', 'blockIndexes: number[]', 'nodeId is not supported', 'applyStyle', 'styleId',
      'insert_content({html, afterBlockIndex?})', 'text-align:center; font-family:', 'font-size:18pt; text-indent:2em; line-height:1.75',
      'Do not repeat office_get_context']],
    ['sheets', 'Sheets', ['get_workbook_context', 'read_range', '0-based and half-open', 'structureRevision',
      'patch_cells', 'literal (leading = stays text)', 'formula (must start with =)', 'clear-content',
      'structural edits', 'calculation: "pending"', 'avoid repeated full context reads']],
    ['slides', 'Slides', ['slides_read', '0-based start', 'slides_operation_guide({group})', 'slides_apply_txn',
      'atomic, 1\u201350', 'does not save', 'persistent IDs', 'returned IDs', 'EMU', 'fonts use pt',
      'percentage', 'slides_adjust_element_box', 'whole-deck generation']],
    ['pdf', 'PDF', ['pdf_read_pages', '1-based', 'pdf_apply_ops', 'pdf_add_note', '0-based pageIndex',
      'user-space coordinates (y up)', 'mappingRevision/geometryRevision', 'top-left screen coordinates',
      'signature fields cannot be set', 'pending until saved', 'pdf_extract_pages', 'actual output pageCount']],
    ['markdown', 'Markdown', ['read_source', 'UTF-16 offset and revision', 'source_patch', 'non-overlapping',
      '0-based half-open UTF-16 code unit', '[from, to)', 'oldText', 'from === to', 'oldText === ""',
      'apply_ops', 'camelCase', 'inclusive end', 'after: -1', 'match counts', 'final preview']],
    ['latex', 'LaTeX', ['latex_get_context', 'latex_read_source', 'latex_patch_source', 'preserve existing preambles']],
    ['workspace', 'Workspace', ['knowledge_list', 'knowledge_search', 'knowledge_read', 'vary keywords',
      'read files individually', 'zero hits do not prove absence', 'nextOffset', 'cite links', 'resourceId',
      'read-only', 'authorized paths', 'authorized workflow']],
  ] as const)('injects only the current module quick reference: %s', async (kind, label, parts) => {
    await (await fixture(kind)).prewarm()
    expect(captured.prompts).toHaveLength(1)
    const [prompt] = captured.prompts
    expect(prompt).toContain('You are the NeuProse document assistant')
    expect(prompt).not.toMatch(/Deepseek Harness/i)
    expect(prompt).toContain(`Active document kind: ${kind}.`)
    expect(prompt).toContain('answer in chat only')
    expect(prompt).toContain('first read its live state')
    expect(prompt).toContain('If verified blank, write the requested content directly')
    expect(prompt).toContain('If placement is unclear')
    expect(prompt).toContain('call ask_user_question with a structured question card before any write')
    expect(prompt).toContain('Follow the selected option or custom answer')
    expect(prompt).toContain('skipped, cancelled, expired or unanswered choice grants no permission')
    expect(prompt).toContain('Claim a save only after a successful save receipt')
    if (kind !== 'latex') expect(prompt).not.toContain('For Chinese content in a complete document')
    if (kind === 'pdf') expect(prompt).toContain('Never overwrite the source PDF')
    if (kind === 'slides') {
      expect(prompt).toContain('in ONE parallel turn call host skills_load({"skillId":"builtin:neuprose-ppt"}), office_get_context({}), models_capabilities({}), and ppt_get_contract({"kind":"plan-proposal"})')
      expect(prompt).toContain('no upfront references or Scene schema')
      expect(prompt).toContain('no text-only style poll')
      expect(prompt).not.toContain('"reference":"references/')
    } else {
      expect(prompt).not.toContain('ppt_get_contract')
      expect(prompt).not.toContain('For slide layout inspection')
    }
    expect(prompt.match(/\b\w+ quick reference:/g)).toEqual([`${label} quick reference:`])
    for (const part of parts) expect(prompt).toContain(part)
    expect(prompt).not.toMatch(/\b(?:load_guide|apply_sheet_ops|search_knowledge_base)\b/)
    expect(prompt).toContain('correct the arguments or target')
    expect(prompt).toContain('current approval mode permits')
    expect(prompt).toContain('sandboxed Python or Node script')
    expect(prompt).toContain('Fix unresolved writes and formatting before saving')
  })

  it.each([
    [{ ok: false, error: 'invalid target' }, 'invalid target'],
    [{ output: JSON.stringify({ failedOps: [{ error: { code: 'INVALID_ARGUMENT', message: 'bad table row' } }] }) }, 'bad table row'],
    [{ structuredContent: { errors: [{ message: 'invalid shape' }] } }, 'invalid shape'],
    [{ content: [{ type: 'text', text: JSON.stringify({ ok: false, message: 'invalid note' }) }] }, 'invalid note'],
  ] as const)('audits a structured failure and offers only bounded continuation: %o', async (result, detail) => {
    const f = await fixture()
    await expect(f.call('apply_ops', { result: { ...result, mutated: false } })).rejects.toMatchObject({ code: 'DATA_INVALID' })
    expect(f.audit()).toMatchObject({ unknown: false, failures: [{ code: 'DATA_INVALID', documentRecoveryReason: expect.stringContaining(detail) }] })
    for (const continuationCount of [0, 1]) {
      expect((await f.verify({ ...allowed, continuationCount })).continuation?.prompt).toContain(detail)
    }
    const terminal = await f.verify({ ...allowed, continuationCount: 2 })
    expect(terminal.status).toBe('partial')
    expect(terminal.continuation).toBeUndefined()
  })

  it('resolves a structured failure only with a later checkpoint-backed correction', async () => {
    const f = await fixture()
    await expect(f.call('apply_ops', { result: { ok: false, mutated: false } })).rejects.toThrow('failed write')
    expect((await f.verify()).continuation).toBeDefined()
    await f.call('apply_ops', { operation: 'corrected' })
    expect(await f.verify({ ...allowed, continuationCount: 1 })).toEqual({ status: 'completed' })
  })

  it.each(['changed-checkpoint', 'denied', 'unproven'])('does not retry a structured %s failure', async (operation) => {
    const f = await fixture()
    const diagnostic = operation === 'denied' ? 'CAPABILITY_DENIED' : 'invalid target'
    await expect(f.call('apply_ops', { operation, result: { errors: [diagnostic], ...(operation === 'unproven' ? {} : { mutated: false }) } })).rejects.toThrow(diagnostic)
    const report = await f.verify()
    expect(report.status).toBe('partial')
    expect(report.continuation).toBeUndefined()
  })

  it('blocks retry of a non-native write failure without a host checkpoint', async () => {
    const f = await fixture()
    await expect(f.call('test_write')).rejects.toMatchObject({
      code: 'COMMIT_OUTCOME_UNKNOWN', sideEffect: 'may-have-occurred', message: expect.stringContaining('host warning'),
    })
    expect(f.audit()).toMatchObject({ unknown: true, failures: [{ documentRecoveryReason: 'host warning' }] })
    const report = await f.verify()
    expect(report.status).toBe('partial')
    expect(report.continuation).toBeUndefined()
  })

  it('does not mistake read diagnostics or empty error lists for failed writes', async () => {
    const f = await fixture()
    await expect(f.call('read_blocks')).resolves.toMatchObject({ ok: false })
    await expect(f.call('apply_ops', { result: { ok: true, errors: [], failedOps: [] } })).resolves.toMatchObject({ ok: true })
    expect(await f.verify()).toEqual({ status: 'completed' })
  })
})

describe('office_get_context snapshot budget', () => {
  it('keeps short snapshots intact apart from the duplicate tool catalog', async () => {
    const snapshot = { nested: { html: '<p>' + 'm'.repeat(12_000) + '</p>' } }
    expect(limitOfficeContext(snapshot)).toBe(snapshot)
    const f = await fixture()
    expect(f.definitions.find((tool) => tool.name === 'read_blocks')?.description).toHaveLength(25_000)
    const result = await f.call('office_get_context') as { context: unknown }
    expect(result).toMatchObject({
      revision: '1', context: {
        title: 'Test document', context: '<p>Short</p>', outline: [{ title: 'Section' }],
        selection: { startIndex: 0 }, focus: { mode: 'selection' }, summary: 'Short summary',
      },
    })
    expect(result.context).not.toHaveProperty('tools')
    expect(JSON.stringify(result.context).length).toBeLessThanOrEqual(24_000)
  })

  it('returns a bounded head/tail preview and retains Word focus metadata', async () => {
    const html = '<p>HEAD' + '"'.repeat(15_000) + 'OMITTED-MIDDLE' + '"'.repeat(15_000) + 'TAIL</p>'
    const f = await fixture('docs', html)
    const result = await f.call('office_get_context') as { context: unknown }
    expect(result.context).toMatchObject({
      title: 'Test document', selection: { startIndex: 0 },
      context: {
        truncated: true, originalLength: html.length,
        head: expect.stringMatching(/^<p>HEAD/), tail: expect.stringMatching(/TAIL<\/p>$/),
        notice: expect.stringContaining('read_blocks'),
      },
    })
    expect(result.context).not.toHaveProperty('tools')
    expect(JSON.stringify(result.context)).not.toContain('OMITTED-MIDDLE')
    expect(JSON.stringify(result.context).length).toBeLessThanOrEqual(24_000)
  })

  it('also bounds a raw string and snapshots containing arbitrary nested HTML fields', () => {
    const raw = 'BEGIN' + 'x'.repeat(30_000) + 'END'
    expect(limitOfficeContext(raw)).toMatchObject({
      originalLength: raw.length, head: expect.stringMatching(/^BEGIN/), tail: expect.stringMatching(/END$/),
    })
    const snapshot = { deep: { html: raw } }
    const excerpt = limitOfficeContext(snapshot)
    expect(excerpt).toMatchObject({ originalLength: JSON.stringify(snapshot).length, truncated: true })
    expect(JSON.stringify(excerpt).length).toBeLessThanOrEqual(24_000)
  })
})

it('only treats complete greeting or small-talk messages as lightweight', () => {
  expect(isLightweightGreeting('  \u4f60\u597d\uff01')).toBe(true)
  expect(isLightweightGreeting('How are you?')).toBe(true)
  expect(isLightweightGreeting('Hi, edit the first paragraph.')).toBe(false)
})

it('starts a greeting with a captured caret without a document snapshot when the tool catalog is already cached', async () => {
  const f = await fixture()
  expect(f.snapshotCalls).toHaveBeenCalledOnce()
  const readContext = await f.prepareGreeting()
  expect(f.snapshotCalls).toHaveBeenCalledOnce()
  await expect(readContext()).resolves.toMatchObject({ revision: '1' })
  expect(f.snapshotCalls).toHaveBeenCalledTimes(2)
  expect(f.snapshotCalls.mock.lastCall?.[0]).toMatchObject({
    method: 'snapshot', params: { input: { focusToken: 'caret-token', limitToFocus: false } },
  })
})

const image2pptMock = vi.hoisted(() => ({ createRunner: vi.fn() }))
vi.mock('../../../packages/pipelines/src/slides/image2ppt-runner', async (importOriginal) => ({
  ...(await importOriginal<typeof import('../../../packages/pipelines/src/slides/image2ppt-runner')>()),
  Image2PptRunner: class {
    constructor(options: Image2PptRunnerOptions) { return image2pptMock.createRunner(options) }
  },
}))

const temporary: string[] = []
afterEach(async () => {
  image2pptMock.createRunner.mockReset()
  for (const directory of temporary.splice(0)) {
    const target = resolve(directory)
    if (dirname(target) !== resolve(tmpdir()) || !basename(target).startsWith('image2ppt-worker-bounds-'))
      throw new Error('Unexpected fixture directory')
    await rm(target, { recursive: true, force: true })
  }
})

async function image2pptFixture(render?: 'valid' | 'missing' | 'empty', workerReadyWaitMs?: number) {
  const directory = await mkdtemp(join(tmpdir(), 'image2ppt-worker-bounds-'))
  temporary.push(directory)
  const pixels = PNG.sync.write(new PNG({ width: 48, height: 27 }))
  const imagePath = join(directory, 'approved.png')
  await writeFile(imagePath, pixels)
  const imageSha256 = createHash('sha256').update(pixels).digest('hex')
  const names = ['alpha', 'beta', 'gamma', 'delta', 'epsilon']
  const slides = names.map((_name, index) => ({
    slideId: `slide-${index + 1}`, imagePath, imageSha256, notes: '', requirements: [],
  }))
  const pages = slides.map((_slide, index) => ({
    pageId: `page_${String(index + 1).padStart(3, '0')}`,
    pageDir: join(directory, `page-${index + 1}`), status: 'pending', job: {} as { dispatch?: { agent_id: string } },
  }))
  await mkdir(join(directory, 'confirmed-inputs'))
  for (const [index, page] of pages.entries()) {
    await writeFile(join(directory, 'confirmed-inputs', `${String(index + 1).padStart(4, '0')}.png`), pixels)
    await mkdir(page.pageDir)
  }
  const prepare = vi.fn(async () => ({
    doctor: { status: 'succeeded' }, result: { status: 'succeeded' }, runId: 'image-run', runDir: directory,
  }))
  const raster = PNG.sync.write(new PNG({ width: 47, height: 27 }))
  const renderedSha256 = createHash('sha256').update(raster).digest('hex')
  const reports = (ids: string[]) => ({
    'image2ppt_qa.json': { passed: true, errors: [] },
    'validation.json': { passed: true },
    'visual-review-evidence.template.json': {
      schema_version: 'image2ppt-visual-review-evidence-v1',
      pages: ids.map((id) => ({ page_id: id, source_sha256: imageSha256, rendered_sha256: renderedSha256,
        checks: { layout: true } })),
    },
  })
  const finalDir = join(directory, 'final')
  const pptxBytes = 'fixture PPTX bytes'
  const renderPptxToPngs = vi.fn(async (pptx: string, outDir: string) => {
    expect(await readFile(pptx, 'utf8')).toBe(pptxBytes)
    if (render === 'missing') return []
    const count = dirname(pptx) === finalDir ? pages.length : 1
    const outputs = []
    for (let i = 1; i <= count; i++) {
      const path = join(outDir, `slide_${String(i).padStart(2, '0')}.png`)
      await writeFile(path, render === 'empty' ? '' : raster)
      outputs.push(path)
    }
    return outputs
  })
  const prepareQaPptx = vi.fn(async (_runId: string, options: { page?: { id: string } }) => {
    const dir = options.page ? pages.find((page) => page.pageId === options.page!.id)!.pageDir : finalDir
    await mkdir(dir, { recursive: true })
    const pptx = join(dir, options.page ? 'page.pptx' : 'deck_edited.pptx')
    await writeFile(pptx, pptxBytes)
    return pptx
  })
  const success = { status: 'succeeded', exitCode: 0, stdout: '', stderr: '' }
  const workerPrompt = vi.fn(async () => ({ result: { status: 'succeeded' } }))
  const finalQa = vi.fn(async () => success)
  const dispatch = vi.fn()
  const writePageManifest = vi.fn()
  const pageBuild = vi.fn(async (_runId: string, _pageId: string) => success)
  const pageContactSheet = vi.fn(async () => ({ status: 'succeeded' }))
  const pageQa = vi.fn(async () => render ? success
    : { status: 'failed', exitCode: 1, stdout: '', stderr: 'Page contract violations' })
  const readPageQa = vi.fn<(runId: string, id: string) => Promise<Record<string, unknown>>>()
    .mockImplementation(async (_runId, id) => render ? reports([id]) : {})
  const processAssetSheet = vi.fn(async () => ({
    result: success, jobId: 'sheet-job', sourcePaths: [join(directory, 'sheet.png')],
    derivedAssets: [{ path: join(directory, 'badge.png'), sha256: renderedSha256 }],
  }))
  image2pptMock.createRunner.mockImplementation((options: Image2PptRunnerOptions) => ({
    prepare, writePageManifest, pageBuild, pageContactSheet, pageQa, readPageQa, prepareQaPptx, finalQa,
    readPageRenderedImage: async () => raster,
    readFinalRenderedImage: async () => raster,
    writePageReviewEvidence: vi.fn(), writeFinalReviewEvidence: vi.fn(),
    writePageResult: vi.fn(), record: async (_runId: string, pageId: string) => {
      pages.find((page) => page.pageId === pageId)!.status = 'recorded'
      return success
    },
    finalize: async () => success, finalOutput: async () => join(finalDir, 'deck_edited.pptx'),
    readFinalQa: async () => reports(pages.map((page) => page.pageId)),
    inspectRun: async () => ({ pages, jobs: { run_status: 'ready' } }),
    readPageInfo: async (_runId: string, pageId: string) => pages.find((page) => page.pageId === pageId),
    readPage: async (_runId: string, pageId: string) => ({
      page: pages.find((page) => page.pageId === pageId), source: { bytes: pixels }, request: { source_size_px: { width: 48, height: 27 } },
    }),
    workerPrompt,
    writePageAsset: async () => join(directory, 'independent.png'),
    importGeneratedPageAsset: async () => ({ result: success, path: join(directory, 'sheet.png'), jobId: 'sheet-job' }),
    processAssetSheet,
    dispatch: async (runId: string, pageId: string, workerId: string) => {
      expect(await options.verifyWorkerStarted?.({ runId, pageId, workerId })).toBe(true)
      dispatch(pageId, workerId)
      const page = pages.find((entry) => entry.pageId === pageId)!
      page.status = 'dispatched'
      page.job.dispatch = { agent_id: workerId }
      return { status: 'succeeded' }
    },
  }))
  const publish = vi.fn<Parameters<typeof createImage2PptWorkflow>[0]['publish']>(async () => {
    throw new Error('Unexpected publication')
  })
  const newWorkflow = () => createImage2PptWorkflow({
    ...(workerReadyWaitMs === undefined ? {} : { workerReadyWaitMs }),
    runtimeModulePath: join(directory, 'runtime.cjs'), privateDataDirectory: directory,
    ...(render ? { renderPptxToPngs } : {}),
    imageBackend: 'neuprose-image',
    getApprovedPreview: async () => ({ planId: 'plan', revision: 'revision', pages: slides }),
    isCurrent: async () => true,
    readIndependentAsset: async (context, { resourceId, planId }) => {
      if (resourceId !== 'independent-image') throw new Error('Unexpected asset read')
      return { resourceId, runId: context.runId, planId, kind: 'independent', sourceType: 'user-provided',
        mime: 'image/png', bytes: raster, sha256: renderedSha256 }
    },
    editPageImage: async () => ({
      resourceId: 'generated-sheet', bytes: raster, sha256: renderedSha256, mime: 'image/png',
      producer: { backend: 'neuprose-image' },
    }),
    publish,
    readPublication: async () => undefined, readPublicationState: async () => undefined,
  })
  const workflow = newWorkflow()
  const scope = { accountScope: 'account', workspaceId: 'workspace', documentId: 'document', conversationId: 'chat' }
  const active = new Map(names.map((name) => [name, `${name}-session`]))
  const abort = new AbortController()
  const context: RuntimeToolContext = {
    ...scope, scope, documentKind: 'slides', segmentId: 'segment', runId: 'runtime-run',
    actor: 'root-coordinator', rootSessionId: 'root', sessionId: 'root', toolCallId: 'test',
    signal: abort.signal,
    isActiveChild: (id) => [...active.values()].includes(id),
    resolveActiveChild: async (name) => active.get(name),
    listActiveChildren: async () => [...active.keys()],
  }
  const control = workflow.tools().find((tool) => tool.name === 'image2ppt_control')!
  const stage = workflow.tools().find((tool) => tool.name === 'image2ppt_stage_page_proposal')!
  const image = workflow.tools().find((tool) => tool.name === 'image2ppt_read_page_image')!
  const child = (target: string) => ({ ...context, actor: 'subagent' as const, sessionId: active.get(target)! })
  const view = (pageId: string, view: string, target?: string, resourceId?: string) =>
    image.execute({ pageId, view, ...(resourceId === undefined ? {} : { resourceId }) }, target ? child(target) : context)
  const call = (input: Record<string, unknown>) => control.execute(input, context)
  const prepared = await call({ action: 'prepare', planId: 'plan' })
  const worker = (target: string, pageId: string, input: Record<string, unknown> = { action: 'context' }) =>
    stage.execute({ ...input, pageId }, child(target))
  return { call, control, stageTool: stage, prepared, prepare, dispatch, pages, worker, active, abort, names, writePageManifest,
    pageBuild, pageContactSheet, pageQa, readPageQa, prepareQaPptx, finalQa, renderPptxToPngs, finalDir, view, newWorkflow, context, directory, publish,
    processAssetSheet, workerPrompt }
}

describe('Route B page and part worker orchestration', () => {
  it('builds a second worker page while the first worker build is still running', async () => {
    const f = await image2pptFixture('valid')
    const first = f.pages[0]!.pageId, second = f.pages[1]!.pageId
    await f.call({ action: 'assign', pageId: first, target: 'alpha' })
    await f.call({ action: 'assign', pageId: second, target: 'beta' })
    let unblock!: () => void
    const gate = new Promise<void>((resolve) => { unblock = resolve })
    f.pageBuild.mockImplementationOnce(async () => {
      await gate
      return { status: 'succeeded', exitCode: 0, stdout: '', stderr: '' }
    })
    const pending = f.worker('alpha', first, { action: 'build' })
    try {
      await vi.waitFor(() => expect(f.pageBuild).toHaveBeenCalledTimes(1))
      const other = f.worker('beta', second, { action: 'build' })
      await vi.waitFor(() => expect(f.pageBuild).toHaveBeenCalledTimes(2))
      await expect(other).resolves.toMatchObject({ status: 'review_required' })
    } finally {
      unblock()
      await pending
    }
  })

  it('overlaps four builds while serializing concurrent operations for the same page', async () => {
    const f = await image2pptFixture('valid')
    const bindings = f.pages.slice(0, 4).map(({ pageId }, index) => ({ pageId, target: f.names[index]! }))
    for (const { pageId, target } of bindings) await f.call({ action: 'assign', pageId, target })
    const intervals: { pageId: string; start: number; end: number }[] = []
    let release!: () => void
    const allPagesStarted = new Promise<void>(resolve => { release = resolve })
    f.pageBuild.mockImplementation(async (_runId, pageId) => {
      const current = { pageId, start: performance.now(), end: 0 }
      intervals.push(current)
      if (intervals.length === bindings.length) release()
      await allPagesStarted
      await new Promise<void>(resolve => setImmediate(resolve))
      current.end = performance.now()
      return { status: 'succeeded', exitCode: 0, stdout: '', stderr: '' }
    })
    const built = await Promise.all(bindings.map(({ pageId, target }) => f.worker(target, pageId, { action: 'build' })))
    expect(built).toEqual(bindings.map(() => expect.objectContaining({ status: 'review_required' })))
    expect(intervals).toHaveLength(4)
    for (const [index, first] of intervals.entries()) {
      for (const second of intervals.slice(index + 1))
        expect(Math.max(first.start, second.start)).toBeLessThan(Math.min(first.end, second.end))
    }
    const { pageId, target } = bindings[0]!
    await Promise.all([f.worker(target, pageId, { action: 'build' }), f.worker(target, pageId, { action: 'build' })])
    const [first, second] = intervals.slice(4)
    expect(first!.pageId).toBe(pageId)
    expect(second!.pageId).toBe(pageId)
    expect(first!.end).toBeLessThanOrEqual(second!.start)
  })

  it('restores host state after restart and reuses an already recorded page', async () => {
    const f = await image2pptFixture()
    f.pages[0]!.status = 'recorded'
    const indexFile = join(f.directory, 'image2ppt-host-states',
      `${createHash('sha256').update(f.context.runId).digest('hex')}.json`)
    const persisted = await readFile(indexFile, 'utf8')
    expect(await readFile(join(f.directory, 'image2ppt-runs', 'image-run', 'host-state.json'), 'utf8')).toBe(persisted)
    expect(JSON.parse(persisted)).toMatchObject({ version: 1, runtimeRunId: f.context.runId, runId: 'image-run' })
    const restarted = f.newWorkflow()
    const control = restarted.tools().find(({ name }) => name === 'image2ppt_control')!
    const context = { ...f.context, rootSessionId: 'new-root', sessionId: 'new-root' }
    const call = (input: Record<string, unknown>) => control.execute(input, context)
    await expect(restarted.getCompletionReceipt({ runId: context.runId, scope: context.scope })).resolves
      .toMatchObject({ status: 'partial' })
    await expect(call({ action: 'status' })).resolves.toMatchObject({ recovered: true, recordedPages: ['page_001'],
      pages: [expect.objectContaining({ pageId: 'page_001', status: 'recorded' }), ...f.pages.slice(1).map(({ pageId }) => expect.objectContaining({ pageId }))],
    })
    await expect(call({ action: 'assign', pageId: 'page_001', target: 'alpha' }))
      .rejects.toMatchObject({ code: 'INVALID_STATE', message: expect.stringContaining('already recorded') })
    const workers = [{ target: 'beta', role: 'region', partId: 'main' }]
    await expect(call({ action: 'collaborate', pageId: 'page_001', workers }))
      .rejects.toMatchObject({ code: 'INVALID_STATE', message: expect.stringContaining('already recorded') })
    await expect(call({ action: 'collaborate', pageId: 'page_002', workers })).resolves.toMatchObject({ recovered: true })
    expect(f.dispatch.mock.calls).toEqual([['page_002', 'beta-session']])
    expect(f.prepare).toHaveBeenCalledTimes(1)
  })

  it('uses the same collaboration cap for schema, preparation and dispatch', async () => {
    const f = await image2pptFixture()
    const max = IMAGE2PPT_MAX_COLLABORATORS
    expect(f.control.inputSchema).toMatchObject({ properties: { workers: { minItems: 1, maxItems: max } } })
    expect(f.prepared).toMatchObject({ status: 'prepared', maxCollaborators: max,
      instruction: expect.stringContaining(`1..${max} distinct teammates`) })
    expect(f.prepared).toMatchObject({ instruction: expect.stringContaining('wait for status="dispatched" BEFORE waking teammates') })
    expect(f.prepare).toHaveBeenCalledWith(expect.objectContaining({ maxConcurrentPages: max }))
    const pageId = f.pages[0]!.pageId
    const specs = f.names.map((target, index) => ({ target, partId: `part-${index}`, role: 'region' }))
    await expect(f.call({ action: 'collaborate', pageId, workers: specs }))
      .rejects.toMatchObject({ code: 'INVALID_ARGUMENT' })

    f.active.set('alias', f.active.get('alpha')!)
    await expect(f.call({ action: 'collaborate', pageId,
      workers: [specs[0], { ...specs[1], target: 'alias' }] })).rejects.toMatchObject({ code: 'INVALID_ARGUMENT' })
    expect(f.dispatch).not.toHaveBeenCalled()
    const workers = specs.slice(0, max)
    await expect(f.call({ action: 'collaborate', pageId, workers })).resolves.toMatchObject({
      status: 'collaborating', pageId, parts: workers,
    })
    expect(f.dispatch).toHaveBeenCalledExactlyOnceWith(pageId, 'alpha-session')
    for (const part of workers)
      await expect(f.worker(part.target, pageId)).resolves.toMatchObject({ pageId,
        partAssignment: { partId: part.partId, role: part.role } })
    const status = await f.call({ action: 'status' }) as { pages: Array<Record<string, unknown>> }
    expect(status.pages[0]).not.toHaveProperty('recovery')
  })

  it('dispatches a page when a worker becomes active after five seconds of startup', async () => {
    const f = await image2pptFixture()
    const pageId = f.pages[0]!.pageId
    f.active.delete('alpha')
    vi.useFakeTimers()
    try {
      const assignment = f.call({ action: 'assign', pageId, target: 'alpha' })
      await vi.advanceTimersByTimeAsync(5_750)
      expect(f.dispatch).not.toHaveBeenCalled()
      f.active.set('alpha', 'alpha-session')
      await vi.advanceTimersByTimeAsync(250)
      await expect(assignment).resolves.toMatchObject({ status: 'dispatched', pageId })
      expect(f.dispatch).toHaveBeenCalledExactlyOnceWith(pageId, 'alpha-session')
    } finally {
      vi.useRealTimers()
    }
  })

  it('returns worker_not_ready after the configured short startup window', async () => {
    const f = await image2pptFixture(undefined, 75)
    f.active.clear()
    vi.useFakeTimers()
    try {
      const assignment = f.call({ action: 'assign', pageId: f.pages[0]!.pageId, target: 'alpha' })
      await vi.advanceTimersByTimeAsync(75)
      await expect(assignment).resolves.toEqual({
        status: 'worker_not_ready', retryable: true, target: 'alpha', availableTargets: [],
        instruction: expect.stringMatching(/0 registered team members \(availableTargets=\[\]\).*MUST spawn active standby teammates \(team members, NOT one-off standalone subagents\).*before calling action="assign"/),
      })
      expect(f.dispatch).not.toHaveBeenCalled()
    } finally {
      vi.useRealTimers()
    }
  })

  it('gives exact-name assignment guidance when a teammate exits during prompt preparation', async () => {
    const f = await image2pptFixture()
    const target = 'alpha'
    expect(f.prepared).toMatchObject({
      instruction: expect.stringContaining('always pass the exact teammate member name returned by list_agents as target in action="assign".'),
    })
    f.workerPrompt.mockImplementationOnce(async () => {
      f.active.clear()
      f.active.set('w1', 'w1-session')
      f.active.set('w2', 'w2-session')
      return { result: { status: 'succeeded' } }
    })

    await expect(f.call({ action: 'assign', pageId: f.pages[0]!.pageId, target })).resolves.toEqual({
      status: 'worker_not_ready', retryable: true, target, availableTargets: ['w1', 'w2'],
      instruction: expect.stringMatching(/Retry action="assign" directly.*exact teammate member names \[w1, w2\] as target/),
    })
    expect(f.dispatch).not.toHaveBeenCalled()
  })

  it('stops polling on cancellation without dispatching a worker', async () => {
    const f = await image2pptFixture()
    f.active.delete('alpha')
    vi.useFakeTimers()
    try {
      const assignment = f.call({ action: 'assign', pageId: f.pages[0]!.pageId, target: 'alpha' })
      const cancelled = expect(assignment).rejects.toMatchObject({ code: 'CANCELLED' })
      await vi.advanceTimersByTimeAsync(125)
      f.abort.abort()
      await cancelled
      expect(vi.getTimerCount()).toBe(0)
      expect(f.dispatch).not.toHaveBeenCalled()
    } finally {
      vi.useRealTimers()
    }
  })

  it('binds different whole-page workers from one parallel dispatch turn without sharing pages', async () => {
    const f = await image2pptFixture()
    const pairs = f.pages.slice(0, 3).map(({ pageId }, i) => ({ pageId, target: f.names[i]! }))
    const results = await Promise.all(pairs.map((pair) => f.call({ action: 'assign', ...pair })))
    expect(results).toMatchObject(pairs.map((pair) => ({ status: 'dispatched', ...pair })))
    await Promise.all(pairs.map(({ pageId, target }) => expect(f.worker(target, pageId)).resolves.toMatchObject({ pageId })))
    await expect(f.worker(pairs[0]!.target, pairs[1]!.pageId)).rejects.toMatchObject({ code: 'CAPABILITY_DENIED' })
  })
  it('defaults ordinary decks to distinct whole-page assignments and reserves collaboration for complex pages', async () => {
    const f = await image2pptFixture()

    const { instruction } = f.prepared as { instruction: string }
    expect(instruction).toMatch(/standard multi-page decks.*default to action="assign" with one distinct whole-page specialist per page/)
    expect(instruction).toContain('three pages use three specialists in parallel')
    expect(instruction).toContain('Never use action="collaborate" for simple covers, KPI cards, or table slides')
    expect(instruction).toMatch(/action="collaborate" only when a single page has both a complex foreground illustration and more than 15 complex layers/)
  })

  it('tells unassigned workers to end their turn instead of polling status', async () => {
    const f = await image2pptFixture()

    const status = await f.worker('alpha', f.pages[0]!.pageId, { action: 'status' }) as {
      status: string; instruction: string
    }
    expect(status.status).toBe('waiting_for_assignment')
    expect(status.instruction).toContain('Do NOT poll action=status in a loop')
    expect(status.instruction).toContain('end this turn cleanly and wait for root to wake you via send_message')
  })

  it('rejects manifest calls before assignment and tells workers to wait for a message', async () => {
    const f = await image2pptFixture()
    await expect(f.worker('alpha', f.pages[0]!.pageId, { action: 'manifest', manifest: {} }))
      .rejects.toMatchObject({
        code: 'CAPABILITY_DENIED',
        message: 'Waiting for root coordinator assignment; do NOT call action=status or retry tools—end this turn cleanly and wait for send_message.',
      })
    expect(f.writePageManifest).not.toHaveBeenCalled()
  })

  it('reports exact staged and missing part IDs before and after staging a part', async () => {
    const f = await image2pptFixture()
    const pageId = f.pages[0]!.pageId
    await f.call({ action: 'collaborate', pageId, workers: [
      { target: 'alpha', partId: 'geometry', role: 'geometry' },
      { target: 'beta', partId: 'assets', role: 'assets' },
    ] })
    const expectPartStatus = async (stagedPartIds: string[], missingPartIds: string[]) => {
      await expect(f.call({ action: 'status' })).resolves.toMatchObject({
        collaborators: [expect.objectContaining({ pageId, stagedPartIds, missingPartIds })],
      })
    }

    await expectPartStatus([], ['geometry', 'assets'])
    await expect(f.worker('alpha', pageId, { action: 'stage_part', partId: 'geometry', part: {
      shapes: [{ id: 'panel', type: 'rect', box_px: [0, 0, 12, 12], stroke: 'none' }],
    } })).resolves.toMatchObject({ status: 'part_staged' })
    await expectPartStatus(['geometry'], ['assets'])
  })

  it('guides rejected part assets without exposing local file paths', async () => {
    const f = await image2pptFixture()
    const pageId = f.pages[0]!.pageId
    await f.call({ action: 'collaborate', pageId, workers: [
      { target: 'alpha', partId: 'assets', role: 'assets' },
    ] })
    const stageAsset = (path: string) => f.worker('alpha', pageId, { action: 'stage_part', partId: 'assets', part: {
      images: [{ id: 'icon', path, box_px: [1, 1, 12, 12] }],
    } })
    const absolutePath = join(f.directory, 'unapproved.png')
    const deniedMessage = async (path: string) => {
      const failure = await stageAsset(path).catch((error: unknown) => error)
      expect(failure).toMatchObject({ code: 'CAPABILITY_DENIED' })
      const { message } = failure as Error
      expect(message).toMatch(/^Manifest file references must use a host-issued independent asset token/)
      expect(message).toContain('Use assetToken in images[].path and asset_provenance[].path/source.')
      expect(message).toContain('Invalid reference at field "images[0].path"')
      expect(message).not.toContain(f.directory)
      return message
    }

    const empty = await deniedMessage(absolutePath)
    expect(empty).toContain('No asset tokens issued yet')
    expect(empty).toContain('call action="edit_image"(role="asset_sheet", prompt="...") then action="process_sheet"(jobId, despill=true)')
    expect(empty).toContain('Use action="asset" ONLY for existing user resourceIds')
    const { assetToken } = await f.worker('alpha', pageId, { action: 'asset', resourceId: 'independent-image' }) as {
      assetToken: string
    }
    expect(assetToken).toMatch(/^asset:[a-z]+\d+$/)
    expect(assetToken.length).toBeLessThanOrEqual(20)
    for (const invalidPath of [absolutePath, 'asset:unissued']) {
      const message = await deniedMessage(invalidPath)
      expect(message).toContain(`Issued tokens: ${assetToken}`)
      expect(message).toContain('Usable image tokens for images[].path')
      expect(message).not.toContain(invalidPath)
    }
    await expect(stageAsset(assetToken)).resolves.toMatchObject({ status: 'part_staged' })
  })

  it('reports the key and non-whitespace length of a short visual observation', async () => {
    const f = await assignedPage('valid')
    await expect(f.stage({ action: 'build' })).resolves.toMatchObject({
      status: 'review_required', review: { requiredChecks: ['layout'] },
    })
    await f.view(f.pageId, 'source', 'alpha')
    await f.view(f.pageId, 'rendered', 'alpha')
    await expect(f.stage({ action: 'review', reviewed: true, finalizePage: true, checks: { layout: ' o k ' } }))
      .rejects.toMatchObject({
        code: 'INVALID_ARGUMENT',
        message: expect.stringMatching(/^Every visual observation must be specific and at least 12 characters .*Invalid keys: \[layout\(2\)\]/),
      })
  })

  it('points a misplaced region reference to the matching top-level object array', async () => {
    const f = await assignedPage()
    await expect(f.stage({ action: 'manifest', manifest: {
      schema_version: 2, visual_inventory: [],
      shapes: [{ id: 'cross1', type: 'rect', box_px: [0, 0, 24, 24] }],
      image2ppt_region_decomposition: {
        schema_version: 'image2ppt-region-decomposition-v1',
        regions: [{ id: 'cross', manifest_ids: { text_boxes: ['cross1'] } }],
      },
    } })).rejects.toMatchObject({
      code: 'INVALID_ARGUMENT',
      message: expect.stringMatching(/references missing object: cross1 \(found in shapes\[\], move "cross1" from manifest_ids\.text_boxes to manifest_ids\.shapes\)/),
    })
    expect(f.writePageManifest).not.toHaveBeenCalled()
  })

  it('instructs the coordinator to assign and wake each wave in parallel turns', async () => {
    const f = await image2pptFixture()
    const { instruction } = f.prepared as { instruction: string }
    expect(instruction).toContain('ALL action="assign" calls for the current wave in parallel in the same turn')
    expect(instruction).toContain('never assign pages serially across turns')
    expect(instruction).toContain('After every assign call in the wave has returned status="dispatched"')
    expect(instruction).toContain('ALL send_message wake-ups with page-work instructions in parallel in the same turn')
  })

  it('explains how to inspect and finalize a page after build', async () => {
    const f = await assignedPage('valid')
    const result = await f.stage({ action: 'build' })
    expect(result).toMatchObject({ status: 'review_required' })
    const { instruction } = result as { instruction: string }
    expect(instruction).toContain('image2ppt_read_page_image(view="rendered")')
    expect(instruction).toContain('read view="source" if you have not read it in the current session')
    expect(instruction).toContain('action="review" with reviewed: true, finalizePage: true')
    expect(instruction).toContain('>=12 non-whitespace characters for every requiredChecks key')

    expect(instruction).toContain(
      'Compare with view=source and verify that every oversized KPI display value remains prominent in large type in view=rendered',
    )
  })

  it('lists valid anchor kinds and recommends lower risk for normal text and cards', async () => {

    const f = await assignedPage()
    const region = { id: 'card', risk_level: 'high', manifest_ids: { shapes: ['card'] } }
    const stageRegion = (entry: typeof region & { protected_visual_anchors?: unknown[] }) =>
      f.stage({ action: 'manifest', manifest: {
        schema_version: 2, visual_inventory: [],
        shapes: [{ id: 'card', type: 'rect', box_px: [0, 0, 24, 24] }],
        image2ppt_region_decomposition: { schema_version: 'image2ppt-region-decomposition-v1', regions: [entry] },
      } })

    await expect(stageRegion({ ...region, protected_visual_anchors: [
      { id: 'a1', kind: 'invalid-kind', manifest_id: 'card', source_bbox_px: [0, 0, 24, 24] },
    ] })).rejects.toMatchObject({
      code: 'INVALID_ARGUMENT',
      message: expect.stringMatching(/protected_visual_anchors\[0\]\.kind is not a supported visual anchor kind.*Valid kinds: \[.*circle-node.*label-anchor.*\]/),
    })
    await expect(stageRegion(region)).rejects.toMatchObject({
      code: 'INVALID_ARGUMENT',
      message: expect.stringMatching(/protected_visual_anchors must be a list and contain at least one anchor for high-risk regions.*Use risk_level="low" or "medium" for normal text\/card regions/),
    })
    expect(f.writePageManifest).not.toHaveBeenCalled()
  })

  it('requires flat string checks in build instructions and both tool schemas', async () => {

    const f = await assignedPage('valid')
    const plainStringRule = expect.stringMatching(/flat object.*PLAIN STRING.*NEVER pass nested objects/)
    await expect(f.stage({ action: 'build' })).resolves.toMatchObject({
      status: 'review_required', instruction: plainStringRule,
    })
    expect(f.stageTool.inputSchema).toMatchObject({ properties: {
      checks: { description: plainStringRule },
    } })
    expect(f.control.inputSchema).toMatchObject({ properties: {
      checks: { description: plainStringRule },
      reviews: { description: plainStringRule },
    } })
  })
})

async function assignedPage(render?: Parameters<typeof image2pptFixture>[0]) {
  const f = await image2pptFixture(render)
  const pageId = f.pages[0]!.pageId
  await f.call({ action: 'assign', pageId, target: 'alpha' })
  return { ...f, pageId, stage: (input: Record<string, unknown>) => f.worker('alpha', pageId, input) }
}

function compositeKpiManifest(height: number) {
  return {
    schema_version: 2, visual_inventory: [],
    shapes: [{ id: 'kpi-chart', type: 'rect', fill: '#1E293B', box_px: [38, 250, 920, height] }],
    text_boxes: [
      { id: 'kpi', text: '62%', align: 'left', box_px: [138, 270, 160, 36] },
      { id: 'caption', text: '端到端交付周期缩短', align: 'left', box_px: [138, 326, 300, 32] },
      { id: 'chart100', text: '100%', box_px: [620, 386, 96, 28] },
      { id: 'chart38', text: '38%', box_px: [510, 432, 96, 28] },
      { id: 'oldlabel', text: '旧版', box_px: [138, 386, 96, 28] },
      { id: 'newlabel', text: '新版', box_px: [138, 432, 96, 28] },
    ],
  }
}

describe('Route B early manifest and page QA validation', () => {
  it('tells page workers to preserve card and row badges and the source title', async () => {
    const f = await assignedPage()

    const { instructions } = await f.stage({ action: 'status' }) as { instructions: string }
    expect(instructions).toContain('preserve every in-card and in-row icon badge from view=source')
    expect(instructions).toContain('Keep page title wording faithful to view=source')
  })

  it.each([
    [{ id: 'background', manifest_ids: {} }, 'must reference at least one existing object'],
    [{ id: 'diagram', risk_level: 'high', manifest_ids: { shapes: ['card'] } }, 'protected_visual_anchors'],
    [{ id: 'bad-link', manifest_ids: { shapes: ['missing'] } }, 'references missing object: missing'],
    [{ id: 'badge', label: 'KPI BADGE', manifest_ids: { text_boxes: ['caption'] } }, 'a shape or image'],
    [{ id: 'illustration', reason: '保留插画', manifest_ids: { text_boxes: ['caption'] } }, 'a shape or image'],
  ])('rejects invalid region evidence before writing: %o', async (region, message) => {
    const f = await assignedPage()
    await expect(f.stage({ action: 'manifest', manifest: {
      schema_version: 2, visual_inventory: [],
      shapes: [{ id: 'card', type: 'rect', box_px: [0, 0, 24, 24] }],
      text_boxes: [{ id: 'caption', text: 'Footer', box_px: [0, 0, 24, 12] }],
      image2ppt_region_decomposition: { schema_version: 'image2ppt-region-decomposition-v1', regions: [region] },
    } })).rejects.toMatchObject({ code: 'INVALID_ARGUMENT', message: expect.stringContaining(message) })
    expect(f.writePageManifest).not.toHaveBeenCalled()
  })

  it('blocks a collapsed text box before staging or building a manifest already on disk', async () => {
    const f = await assignedPage()
    const manifest = { schema_version: 2, visual_inventory: [],
      shapes: [{ id: 'hidden', type: 'rect', text: 'Footer', box_px: [0, 0, 24, 11] }],
    }
    await expect(f.stage({ action: 'manifest', manifest })).rejects.toThrow('manifest: shapes[0].box_px (hidden)')
    expect(f.writePageManifest).not.toHaveBeenCalled()
    await writeFile(join(f.pages[0]!.pageDir, 'manifest.json'), JSON.stringify(manifest))
    await expect(f.stage({ action: 'build' })).rejects.toThrow('build: shapes[0].box_px (hidden)')
    expect(f.pageBuild).not.toHaveBeenCalled()
  })

  it('rejects an empty wireframe used as a label before staging the manifest', async () => {
    const f = await assignedPage()
    await expect(f.stage({ action: 'manifest', manifest: {
      schema_version: 2, visual_inventory: [],
      shapes: [{ id: 'doc-label', type: 'rect', fill: 'none', box_px: [0, 0, 24, 24] }],
    } })).rejects.toMatchObject({
      code: 'INVALID_ARGUMENT',
      message: expect.stringContaining('manifest: empty wireframe "doc-label"'),
    })
    expect(f.writePageManifest).not.toHaveBeenCalled()
  })

  it('rejects multiple default or black wireframes when images is empty', async () => {
    const f = await assignedPage()
    await expect(f.stage({ action: 'manifest', manifest: {
      schema_version: 2, visual_inventory: [], images: [],
      shapes: [
        { id: 'panel-one', type: 'rect', fill: 'transparent', box_px: [0, 0, 24, 24] },
        { id: 'panel-two', type: 'rect', stroke: '#000000', box_px: [30, 0, 24, 24] },
      ],
    } })).rejects.toMatchObject({
      code: 'INVALID_ARGUMENT',
      message: expect.stringContaining('manifest: images[] is empty; multiple empty wireframe placeholders with no fill and default or black strokes are not allowed: [panel-one, panel-two]'),
    })
    expect(f.writePageManifest).not.toHaveBeenCalled()
  })

  it.each([
    ['a transparent card with a light gray border', { fill: 'none', stroke: '#CBD5E1' }],
    ['a filled card', { fill: '#1E293B' }],
    ['a single default wireframe', {}],
  ])('stages a manifest with %s', async (_description, style) => {
    const f = await assignedPage()
    await expect(f.stage({ action: 'manifest', manifest: {
      schema_version: 2, visual_inventory: [], images: [],
      shapes: [{ id: 'card', type: 'rect', box_px: [0, 0, 24, 24], ...style }],
    } })).resolves.toMatchObject({ status: 'manifest_staged' })
  })

  it('normalizes literal newline escapes in manifest text without changing existing newlines', async () => {
    const f = await assignedPage()
    const text = 'First\\nSecond\\r\\nThird\nFourth'
    const normalizedText = 'First\nSecond\nThird\nFourth'
    const plainText = 'Plain text'
    const textBox = { id: 'caption', box_px: [10, 10, 200, 100], font_size: 12 }
    const shape = { id: 'card', type: 'rect', fill: '#1E293B', box_px: [10, 120, 200, 100] }
    const runs = [{ text, bold: true }, { text: plainText }]

    await expect(f.stage({ action: 'manifest', manifest: {
      schema_version: 2, visual_inventory: [],
      text_boxes: [{ ...textBox, text, runs }],
      shapes: [{ ...shape, text, runs }],
    } })).resolves.toMatchObject({ status: 'manifest_staged' })

    const normalizedRuns = [{ text: normalizedText, bold: true }, { text: plainText }]
    expect(f.writePageManifest).toHaveBeenCalledExactlyOnceWith('image-run', f.pageId, 'alpha-session',
      expect.objectContaining({
        text_boxes: [{ ...textBox, text: normalizedText, runs: normalizedRuns }],
        shapes: [expect.objectContaining({ ...shape, text: normalizedText, runs: normalizedRuns })],
      }))
  })

  it.each([
    ['mid', 'middle'], ['center', 'middle'], ['bot', 'bottom'],
    [' MID ', 'middle'], ['Center', 'middle'], ['BOT', 'bottom'], [' Top ', 'top'],
  ])('normalizes vertical alignment %j to %j on text boxes and shapes', async (valign, expected) => {
    const f = await assignedPage()
    await expect(f.stage({ action: 'manifest', manifest: {
      schema_version: 2, visual_inventory: [],
      text_boxes: [{ id: 'label', text: 'Label', box_px: [0, 0, 100, 24], valign }],
      shapes: [{ id: 'panel', type: 'rect', fill: '#1E293B', box_px: [0, 30, 100, 24], text: 'Panel', valign }],
    } })).resolves.toMatchObject({ status: 'manifest_staged' })
    expect(f.writePageManifest).toHaveBeenCalledExactlyOnceWith('image-run', f.pageId, 'alpha-session',
      expect.objectContaining({
        text_boxes: [expect.objectContaining({ valign: expected })],
        shapes: [expect.objectContaining({ valign: expected })],
      }))
  })

  it.each([560, 240])('accepts a composite KPI chart card of height %i without images', async (height) => {
    const f = await assignedPage()
    await expect(f.stage({ action: 'manifest', manifest: {
      ...compositeKpiManifest(height), images: [],
    } })).resolves.toMatchObject({ status: 'manifest_staged' })
  })

  it('accepts a wide composite KPI chart card with an extracted image', async () => {
    const f = await assignedPage()
    const sheet = await f.stage({ action: 'edit_image', role: 'asset_sheet', prompt: 'Extract the foreground icon.' }) as {
      jobId: string
    }
    const processed = await f.stage({ action: 'process_sheet', jobId: sheet.jobId, despill: true }) as {
      assets: Array<{ assetToken: string; sourceToken: string }>
    }
    const { assetToken, sourceToken } = processed.assets[0]!
    await expect(f.stage({ action: 'manifest', manifest: {
      ...compositeKpiManifest(560),
      images: [{ id: 'extracted', path: assetToken, box_px: [850, 280, 32, 32] }],
      asset_provenance: [{ path: assetToken, source: sourceToken, source_type: 'asset-sheet-separated', provenance_note: 'Extracted from the asset sheet.' }],
      visual_inventory: [{ kind: 'foreground-asset', representation: 'asset-sheet-separated', path: assetToken }],
    } })).resolves.toMatchObject({ status: 'manifest_staged' })
  })

  it('counts two left-indented labels in a single card as only one missing icon', async () => {
    const f = await assignedPage()
    await expect(f.stage({ action: 'manifest', manifest: {
      schema_version: 2, visual_inventory: [], images: [],
      shapes: [{ id: 'card', type: 'rect', fill: '#1E293B', box_px: [0, 0, 300, 170] }],
      text_boxes: [
        { id: 'title', text: 'Title', align: 'left', box_px: [90, 28, 190, 32] },
        { id: 'subtitle', text: 'Subtitle', align: 'left', box_px: [90, 86, 190, 32] },
      ],
    } })).resolves.toMatchObject({ status: 'manifest_staged' })
  })

  it('requires icons in repeated left gutters but exempts centered text', async () => {
    const f = await assignedPage()
    const rows = [0, 110, 220]
    const manifest = {
      schema_version: 2, visual_inventory: [], images: [],
      shapes: rows.map((y, index) => ({
        id: `card-${index + 1}`, type: 'rect', fill: '#1E293B', box_px: [0, y, 300, 90],
      })),
      text_boxes: rows.map((y, index) => ({
        id: ` label-${index + 1} `, text: 'Label', align: 'left', box_px: [90, y + 28, 190, 32],
      })),
    }
    await expect(f.stage({ action: 'manifest', manifest })).rejects.toMatchObject({
      code: 'INVALID_ARGUMENT',
      message: expect.stringContaining('Cards with left-indented text ([label-1, label-2, label-3])'),
    })
    expect(f.writePageManifest).not.toHaveBeenCalled()

    await expect(f.stage({ action: 'manifest', manifest: {
      ...manifest, text_boxes: manifest.text_boxes.map((box) => ({ ...box, align: 'center' })),
    } })).resolves.toMatchObject({ status: 'manifest_staged' })

    const sheet = await f.stage({ action: 'edit_image', role: 'asset_sheet', prompt: 'Extract the foreground icons.' }) as {
      jobId: string
    }
    const processed = await f.stage({ action: 'process_sheet', jobId: sheet.jobId, despill: true }) as {
      assets: Array<{ assetToken: string; sourceToken: string }>
    }
    const { assetToken, sourceToken } = processed.assets[0]!
    await expect(f.stage({ action: 'manifest', manifest: {
      ...manifest,
      images: rows.map((y, index) => ({ id: `extracted-${index + 1}`, path: assetToken, box_px: [28, y + 28, 32, 32] })),
      asset_provenance: [{ path: assetToken, source: sourceToken, source_type: 'asset-sheet-separated', provenance_note: 'Extracted from the asset sheet.' }],
      visual_inventory: [{ kind: 'foreground-asset', representation: 'asset-sheet-separated', path: assetToken }],
    } })).resolves.toMatchObject({ status: 'manifest_staged' })
    expect(f.writePageManifest).toHaveBeenCalledTimes(2)
  })

  it('exempts text centered by its bounds in wide cards without explicit alignment', async () => {
    const f = await assignedPage()
    const rows = [0, 160, 320]
    await expect(f.stage({ action: 'manifest', manifest: {
      schema_version: 2, visual_inventory: [], images: [],
      shapes: rows.map((offset, index) => ({
        id: `card-${index + 1}`, type: 'rect', fill: '#1E293B', box_px: [432, 409 + offset, 502, 140],
      })),
      text_boxes: rows.map((offset, index) => ({
        id: `label-${index + 1}`, text: 'Label', box_px: [580, 448 + offset, 200, 60],
      })),
    } })).resolves.toMatchObject({ status: 'manifest_staged' })
  })

  it('keeps soft warnings for omitted decomposition and icon inventory', async () => {
    const f = await assignedPage()
    await expect(f.stage({ action: 'manifest', manifest: { schema_version: 2,
      visual_inventory: [{ id: 'kpi-badge', kind: 'native-structure', representation: 'native' }],
    } })).resolves.toMatchObject({ status: 'manifest_staged', warnings: expect.arrayContaining([
      expect.stringContaining('Top-level image2ppt_region_decomposition is missing'),
      expect.stringContaining('Missing icon evidence for visual_inventory'),
    ]) })
  })

  it.each([
    { declared: 'structured', regionCount: 2, expected: 'simple' },
    { declared: 'simple', regionCount: 3, expected: 'structured' },
  ])('stages $regionCount regions as $expected when declared $declared', async ({ declared, regionCount, expected }) => {
    const f = await assignedPage()
    const shapes = Array.from({ length: regionCount }, (_, index) => ({
      id: `block-${index + 1}`, type: 'rect', fill: '#1E293B', box_px: [10 + index * 40, 10, 24, 24],
    }))
    await expect(f.stage({ action: 'manifest', manifest: {
      schema_version: 2, visual_inventory: [], shapes,
      image2ppt_region_decomposition: {
        schema_version: 'image2ppt-region-decomposition-v1',
        page_complexity: declared,
        regions: shapes.map(({ id, box_px }) => ({
          id: `region-${id}`, source_bbox_px: box_px, risk_level: 'low',
          strategy: 'native-object-decomposition', manifest_ids: { shapes: [id] },
        })),
      },
    } })).resolves.toMatchObject({ status: 'manifest_staged' })
    expect(f.writePageManifest).toHaveBeenCalledExactlyOnceWith('image-run', f.pageId, 'alpha-session',
      expect.objectContaining({
        image2ppt_region_decomposition: expect.objectContaining({ page_complexity: expected }),
      }))
  })

  it('drops empty negative space only when other regions remain', async () => {
    const f = await assignedPage()
    const shapes = [
      { id: 'left-card', type: 'rect', fill: '#1E293B', box_px: [10, 10, 24, 24] },
      { id: 'right-card', type: 'rect', fill: '#1E293B', box_px: [50, 10, 24, 24] },
    ]
    const validRegions = shapes.map(({ id, box_px }) => ({
      id: `region-${id}`, source_bbox_px: box_px, risk_level: 'low',
      strategy: 'native-object-decomposition', manifest_ids: { shapes: [id] },
    }))
    const negativeSpace = {
      id: 'negative-space', source_bbox_px: [34, 10, 16, 24],
      manifest_ids: { shapes: [], text_boxes: [], images: [] },
    }
    const stage = (regions: (typeof validRegions[number] | typeof negativeSpace)[]) =>
      f.stage({ action: 'manifest', manifest: {
        schema_version: 2, visual_inventory: [], shapes,
        image2ppt_region_decomposition: {
          schema_version: 'image2ppt-region-decomposition-v1', page_complexity: 'structured', regions,
        },
      } })

    await expect(stage([negativeSpace])).rejects.toThrow('must reference at least one existing object')
    expect(f.writePageManifest).not.toHaveBeenCalled()

    await expect(stage([validRegions[0]!, negativeSpace, validRegions[1]!]))
      .resolves.toMatchObject({ status: 'manifest_staged' })
    expect(f.writePageManifest).toHaveBeenCalledExactlyOnceWith('image-run', f.pageId, 'alpha-session',
      expect.objectContaining({
        image2ppt_region_decomposition: expect.objectContaining({ page_complexity: 'simple', regions: validRegions }),
      }))
  })

  it('does not warn for a high-risk region with a bound vector and protected visual anchor', async () => {

    const f = await assignedPage()
    const result = await f.stage({ action: 'manifest', manifest: {
      schema_version: 2,
      visual_inventory: [{ id: 'status-icon', kind: 'native-structure', representation: 'native' }],
      images: [],
      shapes: [{ id: 'node', type: 'ellipse', box_px: [10, 10, 30, 30] }],
      text_boxes: [{ id: 'caption', text: 'Footer', box_px: [10, 100, 90, 55], font_size: 12 }],
      image2ppt_region_decomposition: { schema_version: 'image2ppt-region-decomposition-v1', regions: [
        { id: 'diagram', risk_level: 'high', manifest_ids: { shapes: ['node'], text_boxes: ['caption'], images: [] },
          protected_visual_anchors: [{ id: 'a1', kind: 'circle-node', manifest_id: 'node', source_bbox_px: [10, 10, 30, 30] }] },
      ] },
    } }) as { status: string; warnings?: string[] }
    expect(result.status).toBe('manifest_staged')
    expect(result.warnings).toBeUndefined()
  })

  it.each([
    { entry: undefined, field: 'visual_inventory must be an array' },
    { entry: {}, field: 'visual_inventory must be an array' },
    { entry: [null], field: 'visual_inventory[0]' },
    { entry: [{ kind: 'shape', representation: 'native' }], field: 'visual_inventory[0].kind' },
    { entry: [{ kind: 'background', representation: 'raster' }], field: 'visual_inventory[0].representation' },
    { entry: [{ kind: 'background', representation: 'asset-sheet-separated' }], field: 'visual_inventory[0].representation' },
    { entry: [{ kind: 'native-structure', representation: 'imagegen' }], field: 'visual_inventory[0].representation' },
    { entry: [{ kind: 'formula', representation: 'native' }], field: 'visual_inventory[0].representation' },
    { entry: [{ kind: 'foreground-asset', representation: 'native' }], field: 'visual_inventory[0].representation' },
    { entry: [{ kind: 'foreground-asset', representation: 'asset-sheet-separated', path: '  ' }], field: 'visual_inventory[0].path' },
  ])('rejects invalid visual inventory before writing: $field', async ({ entry, field }) => {
    const f = await assignedPage()
    await expect(f.stage({ action: 'manifest', manifest: { schema_version: 2, visual_inventory: entry } }))
      .rejects.toMatchObject({ code: 'INVALID_ARGUMENT', message: expect.stringContaining(field) })
    expect(f.writePageManifest).not.toHaveBeenCalled()
    expect(f.pageBuild).not.toHaveBeenCalled()
  })

  it.each([undefined, null, '', '  ', 123])('rejects invalid provenance_note %j before staging', async (provenance_note) => {
    const f = await assignedPage()
    await expect(f.stage({ action: 'manifest', manifest: {
      schema_version: 2, visual_inventory: [], asset_provenance: [{ provenance_note }],
    } })).rejects.toMatchObject({ code: 'INVALID_ARGUMENT', message: expect.stringContaining('asset_provenance[0].provenance_note') })
    expect(f.writePageManifest).not.toHaveBeenCalled()
  })

  it('checks matching foreground provenance and accepts valid inventory without an asset list', async () => {
    const f = await assignedPage()
    await expect(f.stage({ action: 'manifest', manifest: {
      schema_version: 2,
      visual_inventory: [{ kind: 'foreground-asset', representation: 'asset-sheet-separated', path: 'icon-token' }],
      asset_provenance: [{ path: 'icon-token', source_type: 'imagegen', provenance_note: 'Edited asset sheet' }],
    } })).rejects.toMatchObject({ code: 'INVALID_ARGUMENT', message: expect.stringContaining('source_type="asset-sheet-separated"') })
    const visual_inventory = [
      ...['native', 'imagegen', 'source-preserving-local-cleanup'].map((representation) => ({ kind: 'background', representation })),
      { kind: 'native-structure', representation: 'native' },
      { kind: 'formula', representation: 'latex-rendered-formula' },
    ]
    await expect(f.stage({ action: 'manifest', manifest: { schema_version: 2, visual_inventory } }))
      .resolves.toMatchObject({ status: 'manifest_staged' })
    expect(f.writePageManifest).toHaveBeenCalledExactlyOnceWith('image-run', f.pageId, 'alpha-session',
      expect.objectContaining({ visual_inventory }))
  })

  it('rejects hand-drawn icons before writing but accepts the same shapes with an extracted asset', async () => {
    const f = await assignedPage()
    const shapes = [
      { id: 'edit-pencil', type: 'polygon', box_px: [10, 10, 20, 20], polygon_px: [[10, 10], [20, 10], [20, 20]] },
      { id: 'icon-box1', type: 'line', points_px: [0, 0, 20, 20] },
      { id: 'icon-layer-1', type: 'polygon', box_px: [30, 10, 20, 20], polygon_px: [[30, 10], [50, 10], [40, 30]] },
    ]
    await expect(f.stage({ action: 'manifest', manifest: { schema_version: 2, visual_inventory: [], images: [], shapes } }))
      .rejects.toMatchObject({
        code: 'INVALID_ARGUMENT',
        message: expect.stringMatching(/\[edit-pencil, icon-box1, icon-layer-1\].*edit_image\(role="asset_sheet"\) \+ process_sheet/),
      })
    expect(f.writePageManifest).not.toHaveBeenCalled()

    const sheet = await f.stage({ action: 'edit_image', role: 'asset_sheet', prompt: 'Extract the foreground icons.' }) as {
      jobId: string
    }
    const processed = await f.stage({ action: 'process_sheet', jobId: sheet.jobId, despill: true }) as {
      assets: Array<{ assetToken: string; sourceToken: string }>
    }
    const { assetToken, sourceToken } = processed.assets[0]!
    await expect(f.stage({ action: 'manifest', manifest: {
      schema_version: 2, shapes,
      images: [{ id: 'extracted-icon', path: assetToken, box_px: [0, 0, 16, 16] }],
      asset_provenance: [{ path: assetToken, source: sourceToken, source_type: 'asset-sheet-separated', provenance_note: 'Extracted from the asset sheet.' }],
      visual_inventory: [{ kind: 'foreground-asset', representation: 'asset-sheet-separated', path: assetToken }],
    } })).resolves.toMatchObject({ status: 'manifest_staged' })
    expect(f.writePageManifest).toHaveBeenCalledOnce()
  })

  it('rejects multiple small polylines even when their IDs do not name icons', async () => {
    const f = await assignedPage()
    await expect(f.stage({ action: 'manifest', manifest: {
      schema_version: 2, visual_inventory: [], images: [],
      shapes: [
        { id: 'foo1', type: 'polyline', box_px: [10, 10, 20, 20], polygon_px: [[10, 10], [30, 10], [30, 30]] },
        { id: 'foo2', type: 'polyline', box_px: [40, 10, 20, 20], polygon_px: [[40, 10], [60, 10], [60, 30]] },
      ],
    } })).rejects.toMatchObject({
      code: 'INVALID_ARGUMENT',
      message: expect.stringContaining('Do not hand-draw icons or illustrations using native shapes ([foo1, foo2])'),
    })
    expect(f.writePageManifest).not.toHaveBeenCalled()
  })

  it('accepts solid circular status badges without image assets', async () => {
    const f = await assignedPage()
    await expect(f.stage({ action: 'manifest', manifest: {
      schema_version: 2, visual_inventory: [], images: [],
      shapes: [
        { id: 'status-badge', type: 'ellipse', fill: '#2563EB', box_px: [0, 0, 16, 16] },
        { id: 'ok-icon', type: 'circle', fill: '#16A34A', box_px: [20, 0, 16, 16] },
      ],
    } })).resolves.toMatchObject({ status: 'manifest_staged' })
  })

  it('rejects an empty image list after separating foreground assets', async () => {
    const f = await assignedPage()
    await writeFile(join(f.directory, 'badge.png'), 'mock PNG bytes')
    const sheet = await f.stage({ action: 'edit_image', role: 'asset_sheet', prompt: 'Extract the foreground badge.' }) as {
      status: string; jobId: string; assetToken: string
    }
    expect(sheet.status).toBe('staged')
    const processed = await f.stage({ action: 'process_sheet', jobId: sheet.jobId, despill: true }) as {
      status: string; sourceToken: string; assets: Array<{ assetToken: string; sourceToken: string }>
    }
    expect(processed.status).toBe('processed')
    const { assetToken, sourceToken } = processed.assets[0]!
    expect(processed.assets[0]).toMatchObject({ index: 1 })
    expect(processed.assets[0]).not.toHaveProperty('width')
    expect(processed.sourceToken).toBe(sheet.assetToken)
    expect(sourceToken).toBe(processed.sourceToken)
    for (const token of [sourceToken, assetToken]) {
      expect(token).toMatch(/^asset:[a-z]+\d+$/)
      expect(token.length).toBeLessThanOrEqual(20)
    }
    await expect(f.stage({ action: 'manifest', manifest: { schema_version: 2, visual_inventory: [], images: [] } }))
      .rejects.toMatchObject({
        code: 'INVALID_ARGUMENT',
        message: expect.stringContaining(`process_sheet extracted foreground icons or badges with these asset tokens: ${assetToken}`),
      })
    expect(f.writePageManifest).not.toHaveBeenCalled()
  })

  it.each(['worker manifest', 'collaborative assembly'] as const)('requires numbered split-asset inspection for %s', async (mode) => {
    const f = await image2pptFixture('valid')
    const { pageId, pageDir } = f.pages[0]!
    const collaborative = mode === 'collaborative assembly'
    if (collaborative) {
      await f.call({ action: 'collaborate', pageId, workers: [{ target: 'alpha', partId: 'assets', role: 'assets' }] })
    } else {
      await f.call({ action: 'assign', pageId, target: 'alpha' })
    }
    const readGrid = () => f.view(pageId, 'split_assets', collaborative ? undefined : 'alpha')
    await expect(readGrid()).rejects.toMatchObject({
      code: 'INVALID_STATE', message: 'No split assets have been extracted via process_sheet yet.',
    })
    const icons = [
      { width: 7, height: 5, rgb: [0x64, 0x74, 0x8b], dominantHex: '#64748B' },
      { width: 5, height: 7, rgb: [0x00, 0x9f, 0x91], dominantHex: '#009F91' },
    ].map(({ width, height, rgb, dominantHex }, index) => {
      const image = new PNG({ width, height })
      for (let i = 0; i < image.data.length; i += 4) image.data.set([...rgb, 255], i)
      image.data.set([255, 255, 255, 255, 255, 0, 0, 40])
      const bytes = PNG.sync.write(image)
      return { width, height, rgb, dominantHex, bytes, path: `assets/icon-${index + 1}.png` }
    })
    await mkdir(join(pageDir, 'assets'))
    const derivedAssets = await Promise.all(icons.map(async ({ path, bytes }) => {
      await writeFile(join(pageDir, path), bytes)
      return { path, sha256: createHash('sha256').update(bytes).digest('hex') }
    }))
    const sheetPath = join(f.directory, 'sheet.png')
    const sheetBytes = PNG.sync.write(new PNG({ width: 47, height: 27 }))
    await writeFile(sheetPath, sheetBytes)
    f.processAssetSheet.mockResolvedValue({
      result: { status: 'succeeded', exitCode: 0, stdout: '', stderr: '' },
      jobId: 'sheet-job', sourcePaths: [sheetPath], derivedAssets,
    })
    const stage = (input: Record<string, unknown>) => f.worker('alpha', pageId, input)
    const { jobId, assetToken: sourceToken } = await stage({
      action: 'edit_image', role: 'asset_sheet', prompt: 'Extract the gray and green foreground icons.',
    }) as { jobId: string; assetToken: string }
    const processed = await stage({ action: 'process_sheet', jobId })
    const assetTokens = ['asset:item1', 'asset:item2']
    expect(processed).toMatchObject({
      status: 'processed',
      assets: icons.map(({ width, height, dominantHex }, index) => ({
        assetToken: assetTokens[index], index: index + 1, width, height, dominantHex,
        sha256: derivedAssets[index]!.sha256, provenance: 'asset-sheet-separated', sourceToken,
      })),
      instruction: expect.stringContaining('MUST call image2ppt_read_page_image(view="split_assets")'),
    })
    const part = {
      images: assetTokens.map((path, index) => ({ id: `icon-${index + 1}`, path, box_px: [4 + index * 20, 4, 8, 8] })),
      visual_inventory: assetTokens.map((path) => ({ kind: 'foreground-asset', representation: 'asset-sheet-separated', path })),
      asset_provenance: assetTokens.map((path) => ({ path, source: sourceToken, source_type: 'asset-sheet-separated', provenance_note: 'Separated from the generated sheet.' })),
    }
    if (collaborative) await expect(stage({ action: 'stage_part', part })).resolves.toMatchObject({ status: 'part_staged' })
    const submit = () => collaborative
      ? f.call({ action: 'assemble_manifest', pageId })
      : stage({ action: 'manifest', manifest: { schema_version: 2, ...part } })
    const needsGrid = {
      code: 'INVALID_STATE', message: expect.stringContaining('image2ppt_read_page_image(view="split_assets")'),
    }
    await expect(submit()).rejects.toMatchObject(needsGrid)
    await expect(f.view(pageId, 'asset', 'alpha', assetTokens[0])).resolves.toEqual({
      data: icons[0]!.bytes, mediaType: 'image/png',
    })
    await expect(f.view(pageId, 'asset', 'alpha', sourceToken)).resolves.toEqual({
      data: sheetBytes, mediaType: 'image/png',
    })
    await expect(submit()).rejects.toMatchObject(needsGrid)
    expect(f.writePageManifest).not.toHaveBeenCalled()
    const attachment = await readGrid() as { data: Buffer; mediaType: string }
    expect(attachment.mediaType).toBe('image/png')
    const grid = PNG.sync.read(attachment.data)
    expect(grid).toMatchObject({ width: 368, height: 192 })
    const rgbAt = (x: number, y: number) => [...grid.data.subarray((y * grid.width + x) * 4, (y * grid.width + x) * 4 + 3)]
    expect(rgbAt(96, 96)).toEqual(icons[0]!.rgb)
    expect(rgbAt(272, 96)).toEqual(icons[1]!.rgb)
    expect(rgbAt(16, 16)).toEqual([0xcb, 0xd5, 0xe1])
    expect(rgbAt(28, 26)).toEqual([0x1e, 0x29, 0x3b])
    expect(rgbAt(30, 26)).toEqual([255, 255, 255])
    expect(rgbAt(204, 26)).toEqual([255, 255, 255])
    await expect(submit()).resolves.toMatchObject({ status: collaborative ? 'review_required' : 'manifest_staged' })
  })

  it.each([undefined, null, [], 'stale'])('blocks review when page QA has no usable template (%j)', async (template) => {
    const f = await assignedPage()
    f.readPageQa.mockResolvedValue({ 'image2ppt_qa.json': { errors: [] }, 'visual-review-evidence.template.json': template })
    await expect(f.stage({ action: 'build' })).resolves.toMatchObject({
      status: 'page_qa_failed', diagnostic: { stderr: 'Page contract violations' },
      instruction: expect.stringContaining('Do NOT call action="review" until build returns status="review_required"'),
    })
    await expect(f.stage({ action: 'review' })).rejects.toMatchObject({
      code: 'INVALID_STATE', message: expect.stringContaining('fix validation/QA errors in manifest -> build until status="review_required"'),
    })
  })

  it('includes repair instructions when the QA profile reports errors', async () => {
    const f = await assignedPage()
    f.readPageQa.mockResolvedValue({ 'image2ppt_qa.json': { errors: ['invalid_asset_provenance'] }, 'visual-review-evidence.template.json': {} })
    await expect(f.stage({ action: 'build' })).resolves.toMatchObject({
      status: 'page_qa_failed', instruction: expect.stringContaining('fix the manifest, and rerun manifest -> build'),
    })
  })

  it('validates supplied part fields but accepts omitted ones, and explains how to unblock complete_page', async () => {
    const f = await image2pptFixture()
    const pageId = f.pages[0]!.pageId
    await f.call({ action: 'collaborate', pageId, workers: [{ target: 'alpha', partId: 'geometry', role: 'geometry' }] })
    const stagePart = (part: Record<string, unknown>) => f.worker('alpha', pageId, { action: 'stage_part', part })
    await expect(stagePart({ visual_inventory: [{ kind: 'native-structure', representation: 'imagegen' }] }))
      .rejects.toMatchObject({ code: 'INVALID_ARGUMENT', message: expect.stringContaining('visual_inventory[0].representation') })
    await expect(stagePart({ asset_provenance: [{ provenance_note: null }] }))
      .rejects.toMatchObject({ code: 'INVALID_ARGUMENT', message: expect.stringContaining('provenance_note') })
    await expect(stagePart({ shapes: [] })).resolves.toMatchObject({ status: 'part_staged' })
    for (const template of [undefined, []]) {
      f.readPageQa.mockResolvedValue({ 'visual-review-evidence.template.json': template })
      await expect(f.call({ action: 'complete_page', pageId })).rejects.toMatchObject({
        code: 'INVALID_STATE', message: expect.stringContaining('fix validation/QA errors in assemble_manifest'),
      })
    }
  })
})

describe('Route B host-rendered visual QA', () => {
  const existingRendered = 'render/host-rendered/slide_01.png'
  const approval = { reviewed: true, checks: { layout: 'The headline and card alignment match the source.' } }

  it('explains how to stage a manifest when the build reports it missing', async () => {
    const f = await assignedPage()
    const manifestPath = join(f.pages[0]!.pageDir, 'manifest.json')
    await expect(readFile(manifestPath)).rejects.toMatchObject({ code: 'ENOENT' })
    f.pageBuild.mockResolvedValueOnce({
      status: 'failed', exitCode: 1, stdout: '',
      stderr: `Traceback (most recent call last):\nFileNotFoundError: [Errno 2] No such file or directory: '${manifestPath}'`,
    })
    await expect(f.stage({ action: 'build' })).rejects.toMatchObject({
      code: 'INVALID_STATE',
      message: `build: no valid manifest has been staged for ${f.pageId} yet. Fix any manifest errors and resubmit action="manifest" first before calling action="build".`,
    })
    expect(f.pageBuild).toHaveBeenCalledTimes(1)
  })

  it('renders before build QA, reuses unchanged reviewed pixels, and includes inline manifest guardrails', async () => {
    const f = await assignedPage('valid')
    const context = await f.stage({ action: 'context' }) as { instructions: string }
    for (const guidance of ['positive numeric source_corner_radius_px', 'only 1-2 regions', 'at least 3',
      'rebuilt in an editable text_box above it', '13-15pt', '20% extra horizontal room',
      'background_strategy.mode="solid"', 'only for indivisible illustrations/icons']) {
      expect(context.instructions).toContain(guidance)
    }
    await expect(f.stage({ action: 'build' })).resolves.toMatchObject({ status: 'review_required' })
    expect(f.renderPptxToPngs.mock.invocationCallOrder[0]).toBeLessThan(f.pageQa.mock.invocationCallOrder[0]!)
    expect(f.pageQa).toHaveBeenNthCalledWith(1, 'image-run', f.pageId, 'alpha-session', expect.objectContaining({ existingRendered }))
    await f.view(f.pageId, 'source', 'alpha')
    await f.view(f.pageId, 'rendered', 'alpha')
    await expect(f.stage({ action: 'review', ...approval })).resolves.toMatchObject({ status: 'page_qa_passed' })
    expect(f.pageQa).toHaveBeenNthCalledWith(2, 'image-run', f.pageId, 'alpha-session',
      expect.objectContaining({ existingRendered, status: 'reviewed' }))
    expect(f.renderPptxToPngs).toHaveBeenCalledTimes(1)
  })

  it('uses host PNGs for collaborative assembly and regenerates a missing PNG before page completion', async () => {
    const f = await image2pptFixture('valid')
    const { pageId, pageDir } = f.pages[0]!
    await f.call({ action: 'collaborate', pageId, workers: [{ target: 'alpha', partId: 'geometry', role: 'geometry' }] })
    await f.worker('alpha', pageId, { action: 'stage_part', part: { shapes: [] } })
    await expect(f.call({ action: 'assemble_manifest', pageId })).resolves.toMatchObject({ status: 'review_required' })
    expect(f.pageQa).toHaveBeenNthCalledWith(1, 'image-run', pageId, 'alpha-session', expect.objectContaining({ existingRendered }))
    await f.view(pageId, 'source')
    await f.view(pageId, 'rendered')
    await unlink(join(pageDir, existingRendered))
    await expect(f.call({ action: 'status' })).resolves.toMatchObject({ collaborators: [expect.objectContaining({
      pageId, leaseWorkerId: 'alpha-session', members: [expect.objectContaining({ target: 'alpha', partId: 'geometry' })],
    })] })
    await expect(f.call({ action: 'complete_page', pageId, ...approval })).resolves.toMatchObject({
      status: 'recorded', releasedTargets: ['alpha'], remainingPages: f.pages.slice(1).map((page) => page.pageId),
    })
    await expect(f.call({ action: 'status' })).resolves.toMatchObject({ collaborators: [] })
    expect(f.renderPptxToPngs).toHaveBeenCalledTimes(2)
    expect(f.pageQa).toHaveBeenNthCalledWith(2, 'image-run', pageId, 'alpha-session',
      expect.objectContaining({ existingRendered, status: 'reviewed' }))
  })

  it('passes the final host render directory to finalize QA and final review', async () => {
    const f = await image2pptFixture('valid')
    await expect(f.call({ action: 'finalize' })).resolves.toMatchObject({ status: 'final_review_required' })
    expect(f.renderPptxToPngs).toHaveBeenCalledWith(join(f.finalDir, 'deck_edited.pptx'), join(f.finalDir, 'host-rendered'))
    const existingRenderedDir = 'host-rendered'
    expect(f.finalQa).toHaveBeenNthCalledWith(1, 'image-run', expect.objectContaining({ existingRenderedDir }))
    for (const { pageId } of f.pages) {
      await f.view(pageId, 'source')
      await f.view(pageId, 'final-render')
    }
    await expect(f.call({ action: 'final_review', reviews: f.pages.map(({ pageId }) => ({ pageId, ...approval })) }))
      .resolves.toMatchObject({ status: 'final_qa_passed' })
    expect(f.finalQa).toHaveBeenNthCalledWith(2, 'image-run', expect.objectContaining({ existingRenderedDir, status: 'reviewed' }))
    expect(f.renderPptxToPngs).toHaveBeenCalledTimes(2)
  })

  it('returns the receipt and completion instruction after publishing a reviewed deck', async () => {
    const f = await image2pptFixture('valid')
    const receipt = { id: 'published-deck' }
    f.publish.mockResolvedValueOnce({ status: 'published', receipt })
    await expect(f.call({ action: 'finalize' })).resolves.toMatchObject({ status: 'final_review_required' })
    for (const { pageId } of f.pages) {
      await f.view(pageId, 'source')
      await f.view(pageId, 'final-render')
    }
    await expect(f.call({ action: 'final_review', reviews: f.pages.map(({ pageId }) => ({ pageId, ...approval })) }))
      .resolves.toMatchObject({ status: 'final_qa_passed' })

    const published = await f.call({ action: 'publish' })
    expect(published).toMatchObject({
      status: 'published', receipt,
      nextStep: expect.stringContaining('Immediately mark all todo items as completed'),
    })
    expect(published).toMatchObject({
      nextStep: expect.stringContaining('do NOT call extra read, inspect, or verification tools'),
    })
    expect(f.publish).toHaveBeenCalledOnce()
  })

  it.each(['missing', 'empty'] as const)('rejects %s page and final PNGs before Python QA', async (render) => {
    const f = await assignedPage(render)
    await expect(f.stage({ action: 'build' })).rejects.toMatchObject({ code: 'RENDER_FAILED', message: expect.stringContaining('non-empty slide_01.png') })
    await expect(f.call({ action: 'finalize' })).rejects.toMatchObject({ code: 'RENDER_FAILED' })
    expect(f.pageQa).not.toHaveBeenCalled()
    expect(f.finalQa).not.toHaveBeenCalled()
  })

  it('keeps page and final QA fallback when no host hook is supplied', async () => {
    const f = await assignedPage()
    await f.stage({ action: 'build' })
    await f.call({ action: 'finalize' })
    expect(f.prepareQaPptx).not.toHaveBeenCalled()
    expect(f.pageQa).toHaveBeenCalledExactlyOnceWith('image-run', f.pageId, 'alpha-session', { signal: expect.any(AbortSignal) })
    expect(f.finalQa).toHaveBeenCalledExactlyOnceWith('image-run', { signal: expect.any(AbortSignal) })
  })
})
