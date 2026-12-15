import { expect, it, vi } from 'vitest'
import { EventEmitter } from 'node:events'
import { createServer } from 'node:http'
import { existsSync, mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { ControlLedger, DshRuntimeAdapter, RuntimeError, RuntimeRouter, scopeKey, type ConversationScope, type ResolvedScope, type RuntimeToolContext } from '../src/index'
import { auditRuntimeWorkerProcesses, WindowsRuntimeWorkerOwnership, type RuntimeWorkerProcessSpec } from '../src/windows-process-ownership'

const runtimeDirectory = resolve(import.meta.dirname, '../../../tools/runtime')

type FixtureWorker = NonNullable<ReturnType<DshRuntimeAdapter['workers']['get']>>
type FixtureDriver = WindowsRuntimeWorkerOwnership['driver']

// Never forward native error text. Match known categories; unexpected detail is opaque.
function ownershipFailureCategory(reason: string): string {
  switch (reason) {
    case 'native-identity-verification-failed: Cannot determine native process state':
      return 'native-wait-state-unavailable'
    case 'native-identity-verification-failed: No command-line identity is available':
      return 'native-command-line-unavailable'
    case 'native-identity-verification-failed: Snapshot parent identity changed before native handle capture':
      return 'native-parent-changed-before-capture'
    case 'invalid-launch-evidence':
    case 'root-identity-changed-or-unproven':
    case 'root-never-authenticated':
    case 'captured-process-identity-changed':
    case 'not-the-authenticated-direct-sdk-child':
    case 'system-console-parent-is-not-authenticated':
    case 'multiple-sdk-children-are-not-authenticated':
    case 'missing-native-identity-unavailable':
    case 'live-process-missing-from-inventory':
    case 'native-handle-unavailable':
    case 'native-identity-changed':
    case 'native-termination-failed':
    case 'native-exit-not-confirmed':
    case 'predates-launch':
    case 'predates-parent':
      return reason
    default:
      return reason.startsWith('native-identity-verification-failed:') ? 'native-identity-unavailable' : 'unclassified'
  }
}

// Fixture-local. Keep original promises and timings; evaluate the audit snapshot only if a test fails.
function observeWorkerLifecycle(adapter: DshRuntimeAdapter) {
  const internal = adapter as unknown as {
    workers: DshRuntimeAdapter['workers']
    closeWorker: DshRuntimeAdapter['closeWorker']
  }
  const events: Array<() => { generation: number; stage: string; category: string | string[] }> = []
  const generations = new WeakMap<FixtureWorker, number>()
  const observe = (generation: number, stage: string, category: string | (() => string[])) => {
    // Keep the latest events: an early capacity wave must not hide the retirement
    // of the last history worker that decides whether a continuation can start.
    if (events.length >= 96) events.shift()
    events.push(() => ({ generation, stage, category: typeof category === 'string' ? category : category() }))
  }
  const watch = <T>(g: number, stage: string, invoke: () => Promise<T>, result: (value: T) => string = () => 'fulfilled') => {
    observe(g, stage, 'started')
    try {
      const pending = invoke()
      void pending.then(value => observe(g, stage, result(value)), () => observe(g, stage, 'rejected'))
      return pending
    } catch (error) {
      observe(g, stage, 'threw')
      throw error
    }
  }
  const observeOwnership = (g: number, ownership: WindowsRuntimeWorkerOwnership) => {
    const field = ownership as unknown as { driver: FixtureDriver }
    const driver = field.driver
    field.driver = function(request) {
      const stage = request.mode === 'inspect' ? 'driver.inspect' : 'driver.terminate'
      observe(g, stage, 'started')
      const pending = driver.call(ownership, request)
      void pending.then(reply => {
        observe(g, stage, 'returned')
        if (request.mode === 'inspect') {
          observe(g, 'audit', () => {
            const { rejected } = auditRuntimeWorkerProcesses(request.spec, reply, request.candidates)
            return rejected.length === 0 ? ['accepted'] : [...new Set(rejected.map(row => ownershipFailureCategory(row.reason)))]
          })
        } else {
          observe(g, 'native.termination', reply.confirmed && !reply.failures.length ? 'confirmed' : 'unconfirmed')
          observe(g, 'native.termination.failures', () => [...new Set(reply.failures.map(row => ownershipFailureCategory(row.reason)))])
        }
      }, (error: unknown) => {
        const category = error instanceof RuntimeError && error.code === 'PROTOCOL_MISMATCH' ? 'integrity-check-failed'
          : error instanceof RuntimeError && error.code === 'HOST_UNAVAILABLE' ? 'driver-unavailable'
          : 'driver-exception'
        observe(g, stage, category)
      }).catch(() => observe(g, stage, 'diagnostic-unavailable'))
      return pending
    }
    const { capture, confirmExited, terminateRemaining } = ownership
    ownership.capture = () => watch(g, 'capture', () => capture.call(ownership))
    ownership.confirmExited = () => watch(g, 'confirmExited', () => confirmExited.call(ownership),
      confirmed => confirmed ? 'exited' : 'still-running')
    ownership.terminateRemaining = () => watch(g, 'terminateRemaining', () => terminateRemaining.call(ownership))
  }
  let generation = 0
  const set = internal.workers.set
  internal.workers.set = function(key, worker) {
    if (!generations.has(worker)) {
      const g = ++generation
      generations.set(worker, g)
      observe(g, 'worker', 'registered')
      const request = worker.request
      worker.request = function(method, ...params) {
        const invoke = () => request.call(this, method, ...params)
        return method === 'host.initialize' || method === 'host.close' ? watch(g, method, invoke) : invoke()
      }
      const child = worker.child
      child.once('exit', () => observe(g, 'child', 'exit-observed'))
      child.stdin.once('finish', () => observe(g, 'stdin', 'finish-observed'))
      let ownership = worker.ownership
      if (ownership) observeOwnership(g, ownership)
      Object.defineProperty(worker, 'ownership', {
        configurable: true,
        get: () => ownership,
        set(next: FixtureWorker['ownership']) {
          ownership = next
          if (next) observeOwnership(g, next)
        },
      })
    }
    return set.call(this, key, worker)
  }
  const close = internal.closeWorker
  internal.closeWorker = function(worker) {
    const g = generations.get(worker)
    if (g === undefined) return close.call(this, worker)
    observe(g, 'child.before-close', worker.child.exitCode !== null || worker.child.signalCode !== null ? 'exit-already-observed' : 'exit-not-yet-observed')
    observe(g, 'ownership.before-close', worker.ownership ? 'available' : 'missing')
    return watch(g, 'closeWorker', () => close.call(this, worker))
  }
  return {
    snapshot: () => events.map(read => read()),
  }
}

it.skipIf(process.platform !== 'win32' || !existsSync(join(runtimeDirectory, 'node.exe')))(
  'runs the real fixed SDK with a bounded worker queue, a shared pre-request budget and cold history',
  async ({ onTestFailed }) => {
    const directory = mkdtempSync(join(tmpdir(), 'neuprose-real-dsh-'))
    let requests = 0, maximumWorkers = 0, providerReads = 0, toolReads = 0, configured = true, sharedAdmissionSignal = false
    const admissionSignals = new Map<string, AbortSignal>()
    const server = createServer(async (request, response) => {
      for await (const _chunk of request) { /* Consume the stream to completion. */ }
      requests++
      response.writeHead(200, { 'Content-Type': 'text/event-stream' })
      const chunk = (delta: unknown, finish_reason: string | null = null) => response.write(`data: ${JSON.stringify({ id: 'synthetic-model', object: 'chat.completion.chunk', created: 1, model: 'probe-model', choices: [{ index: 0, delta, finish_reason }] })}\n\n`)
      chunk({ role: 'assistant' })
      if (requests === 1) {
        chunk({ tool_calls: [{ index: 0, id: 'fixture-native-call', type: 'function', function: { name: 'probe_read', arguments: '{}' } }] }); chunk({}, 'tool_calls'); response.end('data: [DONE]\n\n'); return
      }
      await new Promise(resolve => setTimeout(resolve, 75))
      chunk({ content: 'Synthetic local ' })
      await new Promise(resolve => setTimeout(resolve, 75))
      chunk({ content: 'response completed.' }); chunk({}, 'stop'); response.end('data: [DONE]\n\n')
    })
    await new Promise<void>(resolve => server.listen(0, '127.0.0.1', resolve))
    const address = server.address() as { port: number }
    const ledger = new ControlLedger(join(directory, 'ledger.json'))
    const sessions = new Map<string, string>()
    const adapter = new DshRuntimeAdapter({ runtimeDirectory, dataDirectory: join(directory, 'dsh'), beforeRunStart: async(run,_target,signal)=>{admissionSignals.set(run.runId,signal)}, provider: () => { providerReads++; if (!configured) throw new Error('MODEL_UNAVAILABLE: original model and key were removed'); return { model: 'probe-model', baseURL: `http://127.0.0.1:${address.port}/v1`, apiKey: 'synthetic-local-key' } }, tools: () => { toolReads++; if (!configured) throw new Error('Document is archived and live tools are unavailable'); return [{name:'probe_read',description:'Read the synthetic native fixture',inputSchema:{type:'object',properties:{},additionalProperties:false},effect:'read' as const,execute:async(_input:Record<string,unknown>,context:RuntimeToolContext)=>{sharedAdmissionSignal=context.signal===admissionSignals.get(context.runId)&&!context.signal.aborted;return{read:true}}}] }, controlStore: ledger, maxWorkers: 1, maxModelRequests: 2 })
    const router = new RuntimeRouter({ ledger, adapter, resolveScope: scope => ({ ...scope, documentKind: 'docs', segmentId: `segment-${scope.documentId}`, sessionId: sessions.get(scopeKey(scope)) }), bindSession: (scope, sessionId) => { sessions.set(scopeKey(scope), sessionId) }, fenceTargets: async () => ({ state: 'revoked' }) })
    const diagnostic = observeWorkerLifecycle(adapter)
    onTestFailed(() => console.error('[windows-worker-lifecycle]', JSON.stringify(diagnostic.snapshot())))
    const sample = setInterval(() => { maximumWorkers = Math.max(maximumWorkers, (adapter as any).workers.size) }, 10)
    const scopes: ConversationScope[] = [0, 1, 2].map(index => ({ accountScope: 'local', documentId: `document-${index}`, workspaceId: `workspace-${index}`, conversationId: `conversation-${index}` }))
    const streams = new Map<string, Array<{ chunkSeq: number; text: string }>>()
    const streamSettlements = new Map<string, string>()
    const streamSubscriptions = scopes.map(scope => router.subscribe(scope, event => {
      if (event.kind === 'message') {
        const settled = event.payload as { kind?: string; streamMessageId?: string; committedMessageId?: string }
        if (settled.kind === 'stream-settled' && settled.streamMessageId && settled.committedMessageId) streamSettlements.set(settled.streamMessageId, settled.committedMessageId)
      }
      if (event.kind !== 'delta') return
      const delta = event.payload as { messageId: string; chunkSeq: number; text: string }
      const chunks = streams.get(delta.messageId) ?? []; chunks.push({ chunkSeq: delta.chunkSeq, text: delta.text }); streams.set(delta.messageId, chunks)
    }))
    const wait = (scope: ConversationScope, runId: string) => new Promise<string>(resolve => {
      const check = () => { const status = router.getRun(scope, runId).status; if (['completed', 'partial', 'failed', 'unknown', 'interrupted', 'cancelled'].includes(status)) { unsubscribe(); resolve(status) } }
      const unsubscribe = router.subscribe(scope, check); check()
    })
    try {
      const runs = await Promise.all(scopes.map((scope, index) => router.start({ scope, requestId: `request-${index}`, prompt: `Synthetic task ${index}`, entryChannel: 'sidebar', options: { budgetGroupId: 'shared-source-and-target-budget' } })))
      const statuses = await Promise.all(runs.map((run, index) => wait(scopes[index]!, run.runId)))
      const runErrors = runs.map((run, index) => router.getRun(scopes[index]!, run.runId).error)
      expect(statuses, JSON.stringify(runErrors)).toEqual(['completed', 'failed', 'failed'])
      expect(sharedAdmissionSignal).toBe(true)
      expect(requests).toBe(2)
      expect(maximumWorkers).toBe(1)
      expect(ledger.getControl<{ attemptIds: string[] }>('model-request-budgets', 'shared-source-and-target-budget')?.attemptIds).toHaveLength(2)
      configured = false
      const readsBeforeHistory = { provider: providerReads, tools: toolReads }
      const history = await router.history(scopes[0]!) as { messages: Array<{ role: string; text: string; toolName?:string;toolCallId?:string;toolArguments?:string;toolCalls?:Array<{toolCallId:string;toolName:string;arguments:string}> }> }
      expect(history.messages.some(message => message.role === 'assistant' && message.text.includes('Synthetic local response'))).toBe(true)
      expect(history.messages.find(message => message.role === 'tool')).toMatchObject({toolName:'probe_read',toolCallId:'fixture-native-call',toolArguments:'{}'})
      expect(history.messages.some(message => message.role === 'assistant' && message.toolCalls?.some(call => call.toolCallId === 'fixture-native-call' && call.toolName === 'probe_read' && call.arguments === '{}'))).toBe(true)
      expect(requests).toBe(2)
      expect({ provider: providerReads, tools: toolReads }).toEqual(readsBeforeHistory)
      const historyWorker = (adapter as any).workers.get(scopeKey(scopes[0]!))
      expect(historyWorker.historyOnly).toBe(true)
      expect(historyWorker.resumed).toBe(false)
      await expect(historyWorker.request('host.start', { runId: 'forbidden-read-only-prompt', sessionId: historyWorker.sessionId, prompt: 'must not infer' })).rejects.toThrow('read-only')

      configured = true
      const continuation = await router.start({ scope: scopes[0]!, requestId: 'after-read-only-history', prompt: 'Synthetic continuation', entryChannel: 'sidebar' })
      expect(await wait(scopes[0]!, continuation.runId)).toBe('completed')
      expect(sessions.get(scopeKey(scopes[0]!))).toBe(historyWorker.sessionId)
      expect(requests).toBe(3)
      expect(streams.size).toBe(2)
      for (const chunks of streams.values()) {
        expect(chunks.map(chunk => chunk.chunkSeq)).toEqual([1, 2])
        expect(chunks.map(chunk => chunk.text).join('')).toBe('Synthetic local response completed.')
      }
      const settledHistory = await router.history(scopes[0]!) as { messages: Array<{ messageId: string }> }
      for (const streamId of streams.keys()) expect(settledHistory.messages.some(message => message.messageId === streamSettlements.get(streamId))).toBe(true)
    } finally {
      clearInterval(sample)
      for (const unsubscribe of streamSubscriptions) unsubscribe()
      await router.close()
      server.closeAllConnections(); await new Promise<void>(resolve => server.close(() => resolve()))
      rmSync(directory, { recursive: true, force: true })
    }
  },
  // This scenario cold-starts several authenticated SDK processes and resumes history.
  180000,
)

it.skipIf(process.platform !== 'win32' || !existsSync(join(runtimeDirectory, 'node.exe')))(
  'reads a live session from a related editor and resumes it with the new edit target',
  async ({ onTestFailed }) => {
    const directory = mkdtempSync(join(tmpdir(), 'neuprose-dsh-history-admission-'))
    let received!: () => void, finish!: () => void, requests = 0, sessionId: string | undefined
    const modelBodies: string[] = []
    const toolTargets: unknown[] = []
    const modelReceived = new Promise<void>(resolve => { received = resolve })
    const finishModel = new Promise<void>(resolve => { finish = resolve })
    const server = createServer(async (request, response) => {
      const body: Buffer[] = []
      for await (const chunk of request) body.push(Buffer.from(chunk))
      modelBodies.push(Buffer.concat(body).toString('utf8'))
      requests++
      response.writeHead(200, { 'Content-Type': 'text/event-stream' })
      const send = (delta: unknown, finish_reason: string | null = null) => response.write('data: '+JSON.stringify({ id:'history-admission',object:'chat.completion.chunk',model:'history-model',choices:[{index:0,delta,finish_reason}] })+'\n\n')
      send({ role:'assistant' }); received()
      await finishModel
      send({ content:'The native history admission fixture completed.' }); send({},'stop'); response.end('data: [DONE]\n\n')
    })
    await new Promise<void>(resolve => server.listen(0, '127.0.0.1', resolve))
    const address = server.address() as { port: number }
    const scope: ConversationScope = { accountScope:'local',documentId:'history-admission-document',workspaceId:'history-admission-workspace',conversationId:'history-admission-conversation' }
    const related: ConversationScope = {
      ...scope, documentId: 'related-slides', workspaceId: 'related-edit-authority',
      conversationDocumentId: scope.documentId, conversationWorkspaceId: scope.workspaceId,
      projectWorkspaceId: 'shared-project',
    }
    const nextTarget = { ...related, editTargetPath: join(directory,'related.pptx') }
    const ledger = new ControlLedger(join(directory,'ledger.json'))
    const adapter = new DshRuntimeAdapter({ runtimeDirectory,dataDirectory:join(directory,'dsh'),provider:{model:'history-model',baseURL:'http://127.0.0.1:'+address.port+'/v1',apiKey:'synthetic-local-key'},tools:target=>{toolTargets.push(target);return []},maxWorkers:1 })
    const router = new RuntimeRouter({ ledger,adapter,resolveScope:value=>({...value,documentKind:value.documentId===scope.documentId?'docs':'slides',segmentId:'history-admission-segment',sessionId}),bindSession:(_scope,id)=>{sessionId=id},fenceTargets:async()=>({state:'revoked'}) })
    const workers = (adapter as any).workers
    const diagnostic = observeWorkerLifecycle(adapter)
    onTestFailed(() => console.error('[windows-worker-lifecycle]', JSON.stringify(diagnostic.snapshot())))
    const wait = (runId: string) => new Promise<string>(resolve => {
      const check = () => { const status=router.getRun(related,runId).status;if(['completed','partial','failed','unknown','interrupted','cancelled'].includes(status)){unsubscribe();resolve(status)} }
      const unsubscribe=router.subscribe(related,check);check()
    })
    try {
      const run = await router.start({scope,requestId:'history-admission',prompt:'Read the native history admission fixture.',entryChannel:'sidebar'})
      expect(router.hasPendingNewSessionAdmission(related)).toBe(true)
      const pendingHistory = router.history(related)
      await modelReceived
      const sourceWorker = workers.get(scopeKey(scope))
      const during = await pendingHistory as { messages:Array<{role:string;text:string}> }
      expect(Array.isArray(during.messages)).toBe(true)
      expect(during.messages.some(message=>message.role==='assistant')).toBe(false)
      expect(router.getRun(scope,run.runId).status).toBe('running')

      const visibleDuring = await router.history(related) as { messages:Array<{role:string;text:string}> }
      expect(visibleDuring.messages.some(message=>message.role==='user'&&message.text==='Read the native history admission fixture.')).toBe(true)
      expect(workers.get(scopeKey(related))).toBe(sourceWorker)
      expect(sourceWorker.target.documentId).toBe(scope.documentId)
      expect(toolTargets).toHaveLength(1)
      const completed = wait(run.runId)
      finish()
      expect(await completed).toBe('completed')
      const after = await router.history(related) as { messages:Array<{role:string;text:string}> }
      expect(after.messages.some(message=>message.role==='assistant'&&message.text==='The native history admission fixture completed.')).toBe(true)
      expect(requests).toBe(1)
      expect(sessionId).toBeTruthy()

      const originalSessionId = sessionId
      const next = await router.start({scope:nextTarget,requestId:'related-admission',prompt:'Continue on the related presentation.',entryChannel:'sidebar'})
      expect(await wait(next.runId)).toBe('completed')
      const relatedWorker = workers.get(scopeKey(scope))
      expect(relatedWorker).not.toBe(sourceWorker)
      expect(relatedWorker.target).toMatchObject({...nextTarget,documentKind:'slides'})
      expect(toolTargets).toMatchObject([{documentId:scope.documentId,documentKind:'docs'},{...nextTarget,documentKind:'slides'}])
      expect(adapter.workspaceDirectory(related)).toBe(adapter.workspaceDirectory(scope))
      expect(sessionId).toBe(originalSessionId)
      expect(requests).toBe(2)
      expect(modelBodies[1]).toContain('Read the native history admission fixture.')
      expect(modelBodies[1]).toContain('Continue on the related presentation.')
    } finally {
      finish()
      try { await router.close() } finally {
        server.closeAllConnections()
        await new Promise<void>(resolve => server.close(() => resolve()))
      }
      rmSync(directory,{recursive:true,force:true})
    }
  },
  60000,
)

it.skipIf(process.platform !== 'win32' || !existsSync(join(runtimeDirectory, 'node.exe')))(
  'reuses a stable tool catalogue, replaces a changed catalogue without losing SDK history, and cleans failed admission',
  async () => {
    const directory = mkdtempSync(join(tmpdir(), 'neuprose-dsh-catalogue-'))
    const scope: ConversationScope = { accountScope: 'local', documentId: 'catalogue-document', workspaceId: 'catalogue-workspace', conversationId: 'catalogue-conversation' }
    const toolSnapshots: string[] = [], requests: Array<Record<string, unknown>> = []
    const pins = new Map<string, string>()
    const calls: Array<{ closureRunId: string; runId: string; pin: string | undefined; callId: string }> = []
    const failures: Array<{ runId: string; reason: string }> = []
    const errors: unknown[] = []
    let catalogVersion = 'server-generation-1:catalogue-1', unavailable = false, sessionId: string | undefined
    const server = createServer(async (request, response) => {
      const chunks: Buffer[] = []
      for await (const chunk of request) chunks.push(Buffer.from(chunk))
      requests.push(JSON.parse(Buffer.concat(chunks).toString('utf8')))
      response.writeHead(200, { 'Content-Type': 'text/event-stream' })
      const send = (delta: unknown, finish_reason: string | null = null) => response.write(`data: ${JSON.stringify({ id: 'catalogue-model', object: 'chat.completion.chunk', created: 1, model: 'catalogue-model', choices: [{ index: 0, delta, finish_reason }] })}\n\n`)
      send({ role: 'assistant' })
      if (requests.length % 2 === 1) {
        send({ tool_calls: [{ index: 0, id: `catalogue-call-${requests.length}`, type: 'function', function: { name: 'catalogue_read', arguments: '{}' } }] })
        send({}, 'tool_calls')
      } else {
        send({ content: `Catalogue run ${requests.length / 2} completed.` })
        send({}, 'stop')
      }
      response.end('data: [DONE]\n\n')
    })
    await new Promise<void>(resolve => server.listen(0, '127.0.0.1', resolve))
    const address = server.address() as { port: number }
    const ledger = new ControlLedger(join(directory, 'ledger.json'))
    const adapter = new DshRuntimeAdapter({
      runtimeDirectory, dataDirectory: join(directory, 'dsh'), maxWorkers: 1,
      beforeRunStart: async run => { pins.set(run.runId, `pin:${run.runId}`) },
      provider: () => {
        if (unavailable) throw new Error('MODEL_UNAVAILABLE: synthetic provider removed after host admission')
        return { model: 'catalogue-model', baseURL: `http://127.0.0.1:${address.port}/v1`, apiKey: 'synthetic-local-key' }
      },
      tools: (_target, run) => {
        if (!run) throw new Error('The active run must select the pinned tool catalogue')
        toolSnapshots.push(run.runId)
        const closureRunId = run.runId
        return [{ name: 'catalogue_read', description: 'Read a run-pinned synthetic catalogue', inputSchema: { type: 'object', properties: {}, additionalProperties: false }, effect: 'read', catalogVersion,
          execute: async (_input, context) => {
            calls.push({ closureRunId, runId: context.runId, pin: pins.get(context.runId), callId: context.toolCallId })
            return { pin: pins.get(context.runId) }
          },
        }]
      },
      settleFailure: async (run, reason) => { failures.push({ runId: run.runId, reason }); pins.delete(run.runId); return { state: 'revoked' } },
    })
    const router = new RuntimeRouter({ ledger, adapter,
      resolveScope: value => ({ ...value, documentKind: 'docs', segmentId: 'stable-catalogue-segment', sessionId }),
      bindSession: (_target, value) => { sessionId = value }, fenceTargets: async () => ({ state: 'revoked' }),
    })
    const unsubscribeErrors = router.subscribe(scope, event => { if (event.kind === 'error') errors.push(event.payload) })
    const wait = (runId: string) => new Promise<string>(resolve => {
      const check = () => { const status = router.getRun(scope, runId).status; if (['completed', 'partial', 'failed', 'unknown', 'interrupted', 'cancelled'].includes(status)) { unsubscribe(); resolve(status) } }
      const unsubscribe = router.subscribe(scope, check); check()
    })
    try {
      const first = await router.start({ scope, requestId: 'catalogue-first', prompt: 'Catalogue fixture first turn.', entryChannel: 'sidebar' })
      expect(await wait(first.runId)).toBe('completed')
      const firstWorker = (adapter as any).workers.get(scopeKey(scope))
      const originalSessionId = sessionId
      expect(firstWorker.child.pid).toBeGreaterThan(0)

      const second = await router.start({ scope, requestId: 'catalogue-second', prompt: 'Catalogue fixture second turn.', entryChannel: 'sidebar' })
      expect(await wait(second.runId), JSON.stringify({ errors, calls, requestCount: requests.length, run: router.getRun(scope, second.runId) })).toBe('completed')
      expect((adapter as any).workers.get(scopeKey(scope))).toBe(firstWorker)
      expect(calls[1]).toMatchObject({ closureRunId: second.runId, runId: second.runId, pin: `pin:${second.runId}` })

      catalogVersion = 'server-generation-2:catalogue-2'
      const third = await router.start({ scope, requestId: 'catalogue-third', prompt: 'Catalogue fixture third turn.', entryChannel: 'sidebar' })
      expect(await wait(third.runId)).toBe('completed')
      const replacementWorker = (adapter as any).workers.get(scopeKey(scope))
      expect(replacementWorker).not.toBe(firstWorker)
      expect(replacementWorker.child.pid).not.toBe(firstWorker.child.pid)
      expect(firstWorker.child.exitCode !== null || firstWorker.child.signalCode !== null).toBe(true)
      expect(sessionId).toBe(originalSessionId)
      expect(replacementWorker.sessionId).toBe(originalSessionId)
      expect(toolSnapshots).toEqual([first.runId, second.runId, third.runId])
      expect(calls).toEqual([
        { closureRunId: first.runId, runId: first.runId, pin: `pin:${first.runId}`, callId: 'catalogue-call-1' },
        { closureRunId: second.runId, runId: second.runId, pin: `pin:${second.runId}`, callId: 'catalogue-call-3' },
        { closureRunId: third.runId, runId: third.runId, pin: `pin:${third.runId}`, callId: 'catalogue-call-5' },
      ])
      expect(requests).toHaveLength(6)
      expect(JSON.stringify(requests[4])).toContain('Catalogue fixture first turn.')
      expect(JSON.stringify(requests[4])).toContain('Catalogue fixture second turn.')
      const history = await router.history(scope) as { messages: Array<{ role: string; text: string; toolCallId?: string }> }
      for (let ordinal = 1; ordinal <= 3; ordinal++) expect(history.messages.some(message => message.role === 'assistant' && message.text.includes(`Catalogue run ${ordinal} completed.`))).toBe(true)
      expect(history.messages.filter(message => message.role === 'tool').map(message => message.toolCallId)).toEqual(['catalogue-call-1', 'catalogue-call-3', 'catalogue-call-5'])

      unavailable = true
      const failed = await router.start({ scope, requestId: 'catalogue-failed-admission', prompt: 'Must fail before inference.', entryChannel: 'sidebar' })
      expect(await wait(failed.runId)).toBe('failed')
      expect(failures).toEqual([{ runId: failed.runId, reason: 'failed' }])
      expect(pins.has(failed.runId)).toBe(false)
      expect(requests).toHaveLength(6)
      expect(calls).toHaveLength(3)
      expect((adapter as any).workers.get(scopeKey(scope))).toBe(replacementWorker)
    } finally {
      unsubscribeErrors()
      await router.close()
      server.closeAllConnections(); await new Promise<void>(resolve => server.close(() => resolve()))
      rmSync(directory, { recursive: true, force: true })
    }
  },
  60000,
)

it.skipIf(process.platform !== 'win32' || !existsSync(join(runtimeDirectory, 'node.exe')))(
  'runs full-access Python and Node via literal argv alongside filesystem and host document tools, without shell or terminal',
  async () => {
    const directory = mkdtempSync(join(tmpdir(), 'neuprose-dsh-full-capabilities-'))
    const scope: ConversationScope = { accountScope: 'local', documentId: 'full-cap-doc', workspaceId: 'full-cap-ws', conversationId: 'full-cap-conv' }
    const capturedBodies: Array<Record<string, unknown>> = []
    const hostCalls: Array<Record<string, unknown>> = []
    let step = 0
    let sessionId: string | undefined

    const server = createServer(async (request, response) => {
      const chunks: Buffer[] = []
      for await (const chunk of request) chunks.push(Buffer.from(chunk))
      const body = JSON.parse(Buffer.concat(chunks).toString('utf8')) as Record<string, unknown>
      capturedBodies.push(body)
      step++
      response.writeHead(200, { 'Content-Type': 'text/event-stream' })
      const send = (delta: unknown, finish_reason: string | null = null) =>
        response.write(
          `data: ${JSON.stringify({ id: 'full-cap', object: 'chat.completion.chunk', created: 1, model: 'full-cap-model', choices: [{ index: 0, delta, finish_reason }] })}\n\n`,
        )
      send({ role: 'assistant' })
      if (step === 1) {
        send({
          tool_calls: [
            {
              index: 0,
              id: 'call-write',
              type: 'function',
              function: {
                name: 'write',
                arguments: JSON.stringify({ file_path: 'calc.py', content: 'import PIL, pypdfium2, numpy\nprint("PY_SCRIPT_OK", 6 * 7)\n' }),
              },
            },
          ],
        })
        send({}, 'tool_calls')
      } else if (step === 2 || step === 3) {
        const args = step === 2 ? {program:'python',args:['calc.py']} : {program:'node',args:['-v']}
        send({tool_calls:[{index:0,id:'argv-step-'+step,type:'function',function:{name:'exec_command',arguments:JSON.stringify(args)}}]})
        send({}, 'tool_calls')
      } else if (step === 4) {
        send({
          tool_calls: [
            {
              index: 0,
              id: 'call-custom-doc',
              type: 'function',
              function: { name: 'office_custom_apply', arguments: JSON.stringify({ value: 42 }) },
            },
          ],
        })
        send({}, 'tool_calls')
      } else {
        send({ content: '已完成脚本计算与文档写入。' })
        send({}, 'stop')
      }
      response.end('data: [DONE]\n\n')
    })

    await new Promise<void>(resolve => server.listen(0, '127.0.0.1', resolve))
    const address = server.address() as { port: number }
    const ledger = new ControlLedger(join(directory, 'ledger.json'))
    const adapter = new DshRuntimeAdapter({
      runtimeDirectory,
      dataDirectory: join(directory, 'dsh'),
      commandMode: () => 'full',
      provider: { model: 'full-cap-model', baseURL: `http://127.0.0.1:${address.port}/v1`, apiKey: 'synthetic-local-key' },
      tools: () => [
        {
          name: 'office_custom_apply',
          description: 'Apply computed data directly to the live active document.',
          inputSchema: { type: 'object', properties: { value: { type: 'number' } }, required: ['value'], additionalProperties: false },
          effect: 'write',
          execute: async input => {
            hostCalls.push(input)
            return { applied: true, value: input.value, receiptId: 'doc-receipt-42' }
          },
        },
      ],
      controlStore: ledger,
      maxWorkers: 1,
    })
    const router = new RuntimeRouter({
      ledger,
      adapter,
      resolveScope: value => ({ ...value, documentKind: 'docs', segmentId: 'full-cap-seg', sessionId }),
      bindSession: (_scope, id) => { sessionId = id },
      fenceTargets: async () => ({ state: 'revoked' }),
    })
    const wait = (runId: string) =>
      new Promise<string>(resolve => {
        const check = () => {
          const status = router.getRun(scope, runId).status
          if (['completed', 'partial', 'failed', 'unknown', 'interrupted', 'cancelled'].includes(status)) {
            unsubscribe()
            resolve(status)
          }
        }
        const unsubscribe = router.subscribe(scope, check)
        check()
      })

    try {
      const run = await router.start({ scope, requestId: 'full-cap-1', prompt: 'Write script, run Python and Node directly, apply to doc', entryChannel: 'sidebar' })
      expect(await wait(run.runId)).toBe('completed')

      const registeredTools = ((capturedBodies[0]?.tools as Array<{ function: { name: string } }>) ?? []).map(t => t.function.name)
      for (const expectedTool of ['run_python', 'exec_command', 'read', 'write', 'edit', 'glob', 'grep', 'office_custom_apply', 'workflow', 'todo_write']) {
        expect(registeredTools).toContain(expectedTool)
      }

      const history = (await router.history(scope)) as { messages: Array<{ role: string; toolName?: string; text: string }> }
      for (const old of ['pwsh','bash','terminal_open','terminal_send','terminal_read','terminal_close']) expect(registeredTools).not.toContain(old)
      const result = history.messages.filter(m => m.role === 'tool' && m.toolName === 'exec_command').map(m => m.text)
      expect(result).toHaveLength(2)
      expect(result[0]).toContain('PY_SCRIPT_OK 42')
      expect(result[1]).toContain('v24.')

      expect(hostCalls).toEqual([{ value: 42 }])

      await router.close()
      expect((adapter as any).workers.size).toBe(0)
    } finally {
      await router.close().catch(() => {})
      server.closeAllConnections()
      await new Promise<void>(resolve => server.close(() => resolve()))
      rmSync(directory, { recursive: true, force: true })
    }
  },
  90000,
)

it.each(['confirmed', 'audit-rejected', 'driver-rejected', 'native-unconfirmed'] as const)(
  'holds the same-key Word-to-Slides replacement until old-generation ownership is %s',
  async outcome => {
    const source: ResolvedScope = {
      accountScope: 'fixture', documentId: 'word', workspaceId: 'word-workspace',
      conversationId: 'shared-conversation', documentKind: 'docs', segmentId: 'shared-segment',
      sessionId: 'shared-session',
    }
    const destination: ResolvedScope = {
      ...source, documentId: 'slides', workspaceId: 'slides-workspace', documentKind: 'slides',
      conversationDocumentId: source.documentId, conversationWorkspaceId: source.workspaceId,
    }
    const key = scopeKey(source)
    expect(scopeKey(destination)).toBe(key)
    const adapter = new DshRuntimeAdapter({
      runtimeDirectory: join(runtimeDirectory, 'not-a-runtime-fixture'),
      dataDirectory: 'unused',
      provider: { model: 'fixture', baseURL: 'http://127.0.0.1:9', apiKey: 'fixture' },
      tools: () => [],
    })
    const internal = adapter as unknown as {
      workers: DshRuntimeAdapter['workers']
      createWorker: DshRuntimeAdapter['createWorker']
      validateRuntime: DshRuntimeAdapter['validateRuntime']
    }
    const diagnostic = observeWorkerLifecycle(adapter)
    const spec: RuntimeWorkerProcessSpec = {
      runtimeDirectory, dataDirectory: 'unused', rootPid: 741, parentPid: 123,
      nonce: 'test-only-value-not-for-diagnostics', launchedAfterFileTime: '134000000000000000',
    }
    const image = join(runtimeDirectory, 'node.exe')
    const root = {
      pid: spec.rootPid, parentPid: spec.parentPid, executable: image,
      arguments: [image, join(runtimeDirectory, 'host.mjs'), '--neuprose-worker', spec.nonce],
      creationFileTime: spec.launchedAfterFileTime, running: true,
    }
    const deferred = <T>() => {
      let resolve!: (value: T) => void, reject!: (reason?: unknown) => void
      const promise = new Promise<T>((done, fail) => { resolve = done; reject = fail })
      return { resolve, reject, promise }
    }
    const started = deferred<void>()
    const confirmation = deferred<Awaited<ReturnType<FixtureDriver>>>()
    const driver = vi.fn<FixtureDriver>()
      .mockResolvedValueOnce({ processes: [root], failures: [] })
      .mockImplementationOnce(() => { started.resolve(undefined); return confirmation.promise })
      .mockRejectedValue(new Error('Unexpected fixture driver request'))
    if (outcome === 'native-unconfirmed') {
      driver.mockResolvedValueOnce({ processes: [root], failures: [] })
        .mockResolvedValueOnce({ processes: [root], failures: [{ pid: root.pid, reason: 'native-exit-not-confirmed' }], confirmed: false })
    }
    const ownership = new WindowsRuntimeWorkerOwnership(spec, driver)
    await ownership.capture()
    const child = Object.assign(new EventEmitter(), { exitCode: 0, signalCode: null, pid: spec.rootPid, stdin: new EventEmitter() })
    const original = {
      child, ownership, target: source, sessionId: source.sessionId, ready: Promise.resolve(),
      reservations: 0, historyOnly: false, request: vi.fn(),
    } as unknown as FixtureWorker
    internal.workers.set(key, original)
    // Trap the first new-generation step before any process or network access.
    const barrier = new Error('fixture reached replacement launch gate')
    const reachedLaunch = vi.spyOn(internal, 'validateRuntime').mockRejectedValue(barrier)
    const replacement = internal.createWorker(destination, false).catch((error: unknown) => error)
    try {
      await Promise.race([
        started.promise,
        replacement.then(() => { throw new Error('Replacement settled before ownership inspection began') }),
      ])
      expect(internal.workers.get(key) === original).toBe(true)
      expect(reachedLaunch).not.toHaveBeenCalled()
    } finally {
      if (outcome === 'driver-rejected') confirmation.reject(new RuntimeError('HOST_UNAVAILABLE', spec.nonce))
      else confirmation.resolve({
        processes: outcome === 'native-unconfirmed' ? [root] : [],
        failures: outcome === 'audit-rejected'
          ? [{ pid: spec.rootPid, reason: 'native-identity-verification-failed: '+spec.nonce }]
          : [],
      })
    }
    const result = await replacement
    if (outcome === 'confirmed') {
      expect(result).toBe(barrier)
      expect(reachedLaunch).toHaveBeenCalledOnce()
      expect(internal.workers.has(key)).toBe(false)
      expect(diagnostic.snapshot()).toContainEqual({ generation: 1, stage: 'confirmExited', category: 'exited' })
    } else {
      expect(result).toMatchObject({ code: 'HOST_UNAVAILABLE', sideEffect: 'may-have-occurred' })
      expect(reachedLaunch).not.toHaveBeenCalled()
      expect(internal.workers.get(key) === original).toBe(true)
      const snapshot = diagnostic.snapshot()
      if (outcome === 'audit-rejected') {
        expect(snapshot).toContainEqual({ generation: 1, stage: 'audit', category: ['native-identity-unavailable'] })
      } else if (outcome === 'driver-rejected') {
        expect(snapshot).toContainEqual({ generation: 1, stage: 'driver.inspect', category: 'driver-unavailable' })
      } else {
        expect(snapshot).toContainEqual({ generation: 1, stage: 'confirmExited', category: 'still-running' })
        expect(snapshot).toContainEqual({ generation: 1, stage: 'native.termination', category: 'unconfirmed' })
        expect(snapshot).toContainEqual({ generation: 1, stage: 'native.termination.failures', category: ['native-exit-not-confirmed'] })
        expect(snapshot).toContainEqual({ generation: 1, stage: 'terminateRemaining', category: 'rejected' })
      }
      expect(JSON.stringify(snapshot)).not.toContain(spec.nonce)
      expect(JSON.stringify(snapshot)).not.toContain(JSON.stringify(runtimeDirectory).slice(1, -1))
    }
    expect(driver.mock.calls.map(([request]) => request.mode)).toEqual(outcome === 'native-unconfirmed'
      ? ['inspect', 'inspect', 'inspect', 'terminate']
      : ['inspect', 'inspect'])
  },
)
