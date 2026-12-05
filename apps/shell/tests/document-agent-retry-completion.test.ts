import { EventEmitter } from 'node:events'
import { mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve, sep } from 'node:path'
import type { WebContents } from 'electron'
import { afterEach, describe, expect, it, vi } from 'vitest'
import type { DshRuntimeAdapterOptions } from '../../../packages/agent-runtime/src/dsh-adapter'
import type { ResolvedScope, RuntimeToolContext } from '../../../packages/agent-runtime/src/types'
import { AgentWorkspaceCheckpointStore } from '../../../packages/electron-utils/src/agent-workspace-checkpoint'
import { createLiveAuthorityHandler } from '../../../packages/electron-utils/src/agent-workspace-live'
import type { AgentWorkspaceOperationRecord } from '../../../packages/electron-utils/src/agent-workspace-journal'
import {
  agentWorkspaceTools,
  bindAgentWorkspace,
  configureAgentWorkspaceCheckpoints,
} from '../../../packages/electron-utils/src/agent-workspace-main'
import { PNG } from 'pngjs'
import { existsSync, readFileSync } from 'node:fs'
import { installDocumentAgentRuntime } from '../src/main/document-agent-runtime'

const captured = vi.hoisted(() => ({ options: undefined as DshRuntimeAdapterOptions | undefined, vision: true }))
vi.mock('../../../packages/agent-runtime/src/dsh-adapter', () => ({
  DshRuntimeAdapter: class {
    constructor(options: DshRuntimeAdapterOptions) {
      captured.options = options
    }
    workspaceDirectoryFor() { return join(captured.options!.dataDirectory,'test-workspace') }
    modelForRun() { return { id: 'fixture-model', vision: captured.vision } }
    async start() {
      return { sessionId: 'controlled-session', upstreamMessageId: 'controlled-message' }
    }
    async history() {
      return { messages: [] }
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

let serial = 26000
const cleanup: Array<() => Promise<void>> = []
afterEach(async () => {
  configureAgentWorkspaceCheckpoints(undefined)
  for (const dispose of cleanup.splice(0).reverse()) await dispose()
  captured.options = undefined
  captured.vision = true
})

async function fixture(overrideContext = false, restrictVisuals = false) {
  const directory = mkdtempSync(join(tmpdir(), 'agent-factory-retry-'))
  const editor = Object.assign(new EventEmitter(), {
    id: serial++,
    mainFrame: {},
    destroyed: false,
    send: vi.fn(),
    isDestroyed() {
      return this.destroyed
    },
  })
  const wc = editor as unknown as WebContents
  let revision = 1,
    state = { text: 'Original text', comments: ['Retained comment'] }
  const commit = vi.fn((input: unknown) => {
    state.text = (input as { text: string }).text
    revision++
    return { applied: true }
  })
  const native = createLiveAuthorityHandler({
    kind: 'docs',
    currentRevision: () => String(revision),
    snapshot: () => ({ title: 'Native document' }),
    checkpoint: {
      adapterVersion: 'native-factory-test/1',
      components: ['text', 'comments'],
      capture: () => ({ state, fingerprint: state, complete: true }),
      restore: (value) => {
        state = structuredClone(value) as typeof state
        revision++
      },
    },
    readTools: [
      {
        definition: {
          name: 'native_read',
          description: 'Native document content',
          effect: 'read',
          capturesLiveState: true,
          inputSchema: { type: 'object' },
        },
        read: () => ({ text: state.text }),
      },
      {
        definition: {
          name: 'native_guide',
          description: 'Static guide',
          effect: 'read',
          inputSchema: { type: 'object' },
        },
        read: () => ({ text: 'Static guide', capturesLiveState: true }),
      },
      {
        definition: {
          name: 'office_get_context',
          description: 'Native context',
          effect: 'read',
          capturesLiveState: true,
          inputSchema: { type: 'object' },
        },
        read: () => ({ text: state.text }),
      },
    ],
    writeTools: [
      { definition: { name:'insert_content', description:'插入内容', effect:'write', inputSchema:{type:'object',additionalProperties:false,properties:{text:{type:'string'}},required:['text']} }, commit },
      {
        definition: {
          name: 'native_edit',
          description: 'Native write',
          effect: 'write',
          inputSchema: { type: 'object' },
        },
        commit,
      },
    ],
  })
  const host = installDocumentAgentRuntime({
    userData: directory,
    runtimeDirectory: join(directory, 'unused-runtime'),
    builtinSkillsDirectory: join(directory, 'skills'),
    describe: () => ({ kind: 'docs', title: 'Native document' }),
    approveScriptSource: async req => req.entryRuntime === 'python' && req.scriptFile === 'run.py',
    findByPath: () => wc,
    bindWorkspace: (contents, binding) => {
      bindAgentWorkspace(contents, binding, req => {
        if (req.method === 'visual-capture') return Promise.resolve({ revision:'current',value:{documentKind:'docs',revision:'current',pageCount:1,pages:[{pageNumber:1,widthPx:1,heightPx:1,pngBase64:PNG.sync.write(new PNG({width:1,height:1})).toString('base64')}]}})
        return native(req)
      })
      return true
    },
    ...(overrideContext
      ? {
          extraTools: () => [
            {
              name: 'office_get_context',
              description: 'Specialized context',
              effect: 'read' as const,
              inputSchema: { type: 'object' },

              execute: async (input: unknown, context: RuntimeToolContext) => {
                const issued = await agentWorkspaceTools(wc, context)
                return issued
                  .find((tool) => tool.name === 'office_get_context')!
                  .execute(input, context)
              },
            },
          ],
        }
      : {}),
  })
  cleanup.push(async () => {
    await host.close()
    editor.destroyed = true
    editor.emit('destroyed')
    const absolute = resolve(directory)
    if (!absolute.startsWith(`${resolve(tmpdir())}${sep}agent-factory-retry-`))
      throw new Error('Unexpected test cleanup directory')
    rmSync(absolute, { recursive: true, force: true })
  })
  const binding = await host.service.binding(wc)
  if (!binding.scope || !captured.options) throw new Error('Factory did not bind its test scope')
  const scope = binding.scope
  const target: ResolvedScope = {
    ...scope,
    documentKind: 'docs',
    segmentId: 'test-segment',
    sessionId: 'test-session',
  }
  const { run } = host.ledger.admit(
    {
      scope,
      requestId: 'native-retry',
      prompt: 'Edit the native document', ...(restrictVisuals ? {scopeQuote:{label:'选区',excerpt:'段落'}} : {}),
      entryChannel: 'sidebar',
    },
    'docs',
  )
  host.ledger.update(scope, run.runId, { status: 'running', dispatch: 'acknowledged' })
  const tools = await captured.options.tools(target, run)
  const context: RuntimeToolContext = {
    ...target,
    scope,
    runId: run.runId,
    toolCallId: 'unused',
    signal: new AbortController().signal,
    sessionId: 'test-session', actor:'root-coordinator', rootSessionId:'test-session', isActiveChild:()=>false, resolveActiveChild:async()=>undefined,
  }
  const execute = (name: string, toolCallId: string, input: Record<string, unknown> = {}) =>
    tools.find((tool) => tool.name === name)!.execute(input, { ...context, toolCallId })

  await execute('native_read', 'initial-read')
  revision++
  const input = { text: 'Requested text' }
  await expect(execute('native_edit', 'rejected', input)).rejects.toThrow('REVISION_CONFLICT')
  expect(commit).not.toHaveBeenCalled()
  const operation = (toolCallId: string) =>
    host.ledger.getControl<AgentWorkspaceOperationRecord>(
      'workspace-operations',
      `${run.runId}:${toolCallId}`,
    )!
  expect(operation('rejected').state).toBe('rejected')
  const verify = async () => {
    host.ledger.update(scope, run.runId, { status: 'verifying' })
    return captured.options!.verifyCompletion!(host.ledger.get(scope, run.runId))
  }
  return { host, directory, run, scope, execute, verify, input, operation, commit, tools, context, target, startFocus:()=>captured.options!.beforeRunStart!(run,target,context.signal) }
}

describe('document factory native retry completion hooks', () => {
  it('completes the real outer tool flow after a fresh native read and identical checkpoint commit', async () => {
    const f = await fixture()
    const originalRejection = f.operation('rejected')
    await f.execute('native_read', 'fresh-read')
    await f.execute('native_edit', 'retry', f.input)
    expect(f.commit).toHaveBeenCalledTimes(1)
    const committed = f.operation('retry')
    expect(committed.canonical).toBe(originalRejection.canonical)
    const receipt = committed.result!.checkpointReceipt!
    const checkpoint = await new AgentWorkspaceCheckpointStore(
      join(f.directory, 'agent-native-checkpoints'),
    ).get({ ...f.scope, workspaceId: committed.binding.workspaceId }, receipt.checkpointId)
    expect(checkpoint.capture.state).toEqual({
      text: 'Requested text',
      comments: ['Retained comment'],
    })
    await expect(f.verify()).resolves.toEqual({ status: 'completed' })
    expect(f.operation('rejected')).toEqual(originalRejection)
    expect(f.host.ledger.getControl('run-failure-audit', f.run.runId)).toMatchObject({
      failures: [
        {
          code: 'REVISION_CONFLICT',
          resolvedBy: { operationId: committed.operationId, readToolCallId: 'fresh-read' },
        },
      ],
    })
  })

  it('keeps stale writes partial after an ordinary read whose returned value claims a content capture', async () => {
    const f = await fixture()
    await f.execute('native_guide', 'guide-read')
    await expect(f.execute('native_edit', 'retry', f.input)).rejects.toThrow('REVISION_CONFLICT')
    expect(f.commit).not.toHaveBeenCalled()
    await expect(f.verify()).resolves.toMatchObject({ status: 'partial' })
    const audit = f.host.ledger.getControl<{ nativeReads: { ticket: { toolCallId: string } }[] }>(
      'run-failure-audit',
      f.run.runId,
    )!
    expect(audit.nativeReads.map((read) => read.ticket.toolCallId)).toEqual(['initial-read'])
  })

  it('does not attribute a same-name extension read to the original native definition', async () => {
    const f = await fixture(true)
    await f.execute('office_get_context', 'specialized-context')

    await f.execute('native_edit', 'retry', f.input)
    expect(f.commit).toHaveBeenCalledTimes(1)
    expect(f.operation('retry').result!.checkpointReceipt!.durability).toBe('native-checkpoint')
    await expect(f.verify()).resolves.toMatchObject({ status: 'partial' })
    expect(f.host.ledger.getControl('run-checks', f.run.runId)).toMatchObject({
      failures: ['REVISION_CONFLICT'],
    })
    const audit = f.host.ledger.getControl<{ nativeReads: { ticket: { toolCallId: string } }[] }>(
      'run-failure-audit',
      f.run.runId,
    )!
    expect(audit.nativeReads.map((read) => read.ticket.toolCallId)).toEqual(['initial-read'])
  })
})


describe('宿主自建工具：当轮分发与权限', () => {
  it('当轮新建后，经当前原生工具及真实检查点依次执行；不存在的可选字段不转发', async () => {
    const f = await fixture()
    await f.execute('native_read','refresh-before-macro')
    const macro = { toolId:'insert_summary', name:'记录概况',description:'读取两次后记录标题',kind:'macro',effect:'write',inputSchema:{type:'object',properties:{}},steps:[
      {tool:'office_get_context',input:{}}, {tool:'office_get_context',input:{}},
      {tool:'insert_content',input:{ text:'${steps.0.documentKind}/${prev.documentKind}', optional:'${input.missing}' }},
    ] }
    expect(f.tools.some(t=>t.name===macro.toolId)).toBe(false)
    await expect(f.execute('tool_create','create',macro)).resolves.toMatchObject({created:true})
    await expect(f.execute('tool_run','run-macro',{toolId:macro.toolId,input:{}})).resolves.toMatchObject({stepsExecuted:3})
    expect(f.commit.mock.calls[0]?.[0]).toEqual({text:'docs/docs'})
    expect(f.operation('run-macro:step:3').state).toBe('committed')
    await f.execute('tool_set_enabled','disable',{toolId:'insert_content',enabled:false})
    await expect(f.execute('tool_run','after-disable',{toolId:macro.toolId})).rejects.toThrow('TOOL_DISABLED')
    expect(f.commit).toHaveBeenCalledTimes(1)
  })
  it('子任务、只读宏、外壳及脚本不能通过管理工具间接执行',async()=>{
    const f = await fixture()
    const macro = {toolId:'read_macro',name:'只读宏',description:'测试',kind:'macro',effect:'read',inputSchema:{type:'object'},steps:[{tool:'insert_content',input:{text:'禁止'}}]}
    await f.execute('tool_create','create-read',macro)
    await expect(f.execute('tool_run','deny-write',{toolId:'read_macro'})).rejects.toThrow(/只读/)
    await expect(f.tools.find(t=>t.name==='tool_run')!.execute({toolId:'read_macro'},{...f.context,actor:'subagent'})).rejects.toThrow(/子任务/)
    await expect(f.execute('tool_create','deny-shell',{...macro,toolId:'bad_macro',steps:[{tool:'run_python',input:{code:'print(1)'}}]})).rejects.toThrow(/UNAVAILABLE/)
    const script = {toolId:'approved_script',name:'脚本',description:'测试',kind:'script',effect:'read',inputSchema:{type:'object'},scriptCode:'print(1)'}
    await expect(f.execute('tool_create','create-script',script)).resolves.toMatchObject({created:true,tool:{entryRuntime:'python'}})
    await expect(f.execute('tool_run','no-host',{toolId:script.toolId})).rejects.toThrow(/下一轮/)
    const nextTools = await captured.options!.tools(f.target,f.run)
    await expect(nextTools.find(t=>t.name==='tool_run')!.execute({toolId:script.toolId},f.context)).rejects.toThrow(/直接调用 approved_script/)
    const registered = nextTools.find(t=>t.name===script.toolId)!
    expect(registered.sandboxRunner?.entryRuntime).toBe('python')
    await expect(registered.execute({},f.context)).rejects.toThrow(/never in the host/)
    expect(f.commit).not.toHaveBeenCalled()
  })
})

it('宿主拒绝未签发、子任务及选区限定的页面请求；经绑定后写入真正 PNG',async()=>{
  const f=await fixture(), params={pages:[1]}; await expect(f.execute('office_capture_page_images','no-focus',params)).rejects.toThrow(/无权/)
  await f.startFocus(); const result=await f.execute('office_capture_page_images','bound',params) as {visionSupported: boolean; pages:{imagePath:string}[]};const output=result.pages[0]!.imagePath
  expect(result.visionSupported).toBe(true)
  expect(PNG.sync.read(readFileSync(output)).width).toBe(1)
  await expect(f.tools.find(t=>t.name==='office_capture_page_images')!.execute(params,{...f.context,actor:'subagent'})).rejects.toThrow(/无权/)
  expect(existsSync(output)).toBe(true)
  captured.vision = false
  await expect(f.execute('office_capture_page_images', 'text-only', params)).resolves.toMatchObject({
    visionSupported: false,
    visionNote: expect.stringContaining('当前模型不支持看图'),
  })
})
it('显式选区引用不可扩大为整页图',async()=>{
  const f=await fixture(false,true); await f.startFocus(); await expect(f.execute('office_capture_page_images','quoted')).rejects.toThrow(/无权/)
})
