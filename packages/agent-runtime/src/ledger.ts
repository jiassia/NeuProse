import { closeSync, existsSync, fsyncSync, mkdirSync, openSync, readFileSync, renameSync, unlinkSync, writeFileSync } from 'node:fs'
import { dirname } from 'node:path'
import { createHash, randomUUID } from 'node:crypto'
import { assertScope, RuntimeError, sameConversationScope, sameRunScope, scopeKey, type ConversationScope, type DocumentKind, type RuntimeEvent, type RuntimeRun, type RuntimeStartInput } from './types'
import { isAgentSelectionQuote } from './ui-contracts'

export function requestHash(value: unknown): string {
  const canonical = (item: unknown): string => {
    if (item === null || typeof item === 'boolean' || typeof item === 'string') return JSON.stringify(item)
    if (typeof item === 'number' && Number.isFinite(item)) return JSON.stringify(item)
    if (Array.isArray(item)) return `[${item.map(canonical).join(',')}]`
    if (typeof item === 'object' && item !== null) return `{${Object.keys(item).sort().map(key => `${JSON.stringify(key)}:${canonical((item as Record<string, unknown>)[key])}`).join(',')}}`
    throw new RuntimeError('INVALID_ARGUMENT', 'Request contains unsupported JSON values')
  }
  return createHash('sha256').update(canonical(value)).digest('hex')
}
interface RuntimeInput {prompt:string;userPrompt?:string;options?:RuntimeStartInput['options'];scopeQuote?:RuntimeStartInput['scopeQuote'];source:'host-request-outbox';capturedAt:string}
interface SteeringInput {runId:string;messageId:string;text:string;scopeQuote?:RuntimeStartInput['scopeQuote']}
interface LedgerState { version: 1; streamId: string; sequence: number; generations: Partial<Record<DocumentKind, number>>; runs: Record<string, RuntimeRun>; keys: Record<string, string>; events: RuntimeEvent[]; inputs?:Record<string,RuntimeInput>;steeringInputs?:SteeringInput[];control?: Record<string,Record<string,unknown>> }

const windowsRenameDelays = [10, 25, 50, 100, 150, 250]
function replaceLedgerFile(temporary: string, destination: string): void {
  for (let attempt = 0; ; attempt++) {
    try { renameSync(temporary, destination); return } catch (error) {
      const code = (error as NodeJS.ErrnoException).code
      if (process.platform !== 'win32' || (code !== 'EPERM' && code !== 'EBUSY') || attempt >= windowsRenameDelays.length) throw error
      Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, windowsRenameDelays[attempt]!)
    }
  }
}

export class ControlLedger {
  // Committed branches are immutable. Copy only the path being changed and
  // clone caller-owned data at the boundary so a failed write needs no undo.
  private state: LedgerState
  private lockFd: number
  private closed=false
  private flushFailed = false

  private flushTimer:ReturnType<typeof setTimeout>|undefined
  constructor(private readonly filePath: string, private readonly retainedEvents = 2000) {
    mkdirSync(dirname(filePath), { recursive: true })
    if(existsSync(`${filePath}.lock`)){
      let owner: { pid?: number } | null
      try { owner = JSON.parse(readFileSync(`${filePath}.lock`, 'utf8')) }
      catch { throw new RuntimeError('HOST_UNAVAILABLE', 'Control ledger lock is unreadable; reconciliation is required') }
      if (!owner?.pid || !Number.isSafeInteger(owner.pid) || owner.pid < 1)
        throw new RuntimeError('HOST_UNAVAILABLE', 'Control ledger lock has an unknown owner; reconciliation is required')
      try { process.kill(owner.pid, 0) } catch (error) {
        if ((error as NodeJS.ErrnoException).code === 'ESRCH')
          renameSync(`${filePath}.lock`,`${filePath}.abandoned-${Date.now()}-${randomUUID()}.lock`)
      }
    }
    try { this.lockFd = openSync(`${filePath}.lock`, 'wx', 0o600) } catch { throw new RuntimeError('HOST_UNAVAILABLE', 'Control ledger already has an owner or needs crash-lock reconciliation') }
    try {
      writeFileSync(this.lockFd,JSON.stringify({pid:process.pid,createdAt:new Date().toISOString()}));fsyncSync(this.lockFd)
      this.state = existsSync(filePath) ? JSON.parse(readFileSync(filePath, 'utf8')) as LedgerState : { version: 1, streamId: randomUUID(), sequence: 0, generations: {}, runs: {}, keys: {}, events: [] }
      if (this.state.version !== 1 || !this.state.runs || !this.state.keys || !Array.isArray(this.state.events)) throw new Error('Invalid control ledger')
    } catch (error) { closeSync(this.lockFd); unlinkSync(`${filePath}.lock`); throw error }
  }
  private commit(next: LedgerState): void {
    if(this.closed)throw new RuntimeError('HOST_UNAVAILABLE','Control ledger is closed')
    if(this.flushTimer)this.flushFailed=true
    this.cancelFlush()
    this.write(next)
  }

  private commitDeferred(next: LedgerState): void {
    if(this.closed)throw new RuntimeError('HOST_UNAVAILABLE','Control ledger is closed')
    if (this.flushFailed) { this.commit(next); return }
    this.state = next
    if(this.flushTimer)return
    this.flushTimer=setTimeout(()=>{this.flushTimer=undefined;if(this.closed)return;try{this.write(this.state)}catch{this.flushFailed=true;console.error('[agent-runtime] Deferred control ledger write failed; the next mutation must persist synchronously')}},250)
    this.flushTimer.unref?.()
  }
  private cancelFlush(): void { if(this.flushTimer){clearTimeout(this.flushTimer);this.flushTimer=undefined} }
  private write(next: LedgerState): void {
    const temporary = `${this.filePath}.${randomUUID()}.tmp`
    const fd = openSync(temporary, 'wx', 0o600)
    try {
      try { writeFileSync(fd, JSON.stringify(next)); fsyncSync(fd) } finally { closeSync(fd) }
      replaceLedgerFile(temporary, this.filePath)
      this.state = next
      this.flushFailed = false
    } catch (error) {
      try { unlinkSync(temporary) } catch (cleanupError) {
        if ((cleanupError as NodeJS.ErrnoException).code !== 'ENOENT') throw new AggregateError([error, cleanupError], 'Control ledger commit failed and its temporary file could not be removed', { cause: cleanupError })
      }
      throw error
    }
  }
  generation(kind: DocumentKind): number { return this.state.generations[kind] ?? 1 }
  private cursorPrefix(scope:ConversationScope):string{return `${this.state.streamId}.${createHash('sha256').update(scopeKey(scope)).digest('hex').slice(0,24)}`}
  watermark(scope:ConversationScope):string{return `${this.cursorPrefix(scope)}:${this.state.sequence}`}
  admit(input: RuntimeStartInput, kind: DocumentKind): { run: RuntimeRun; duplicate: boolean } {
    assertScope(input.scope)
    if (typeof input.requestId !== 'string' || !input.requestId || input.requestId.length > 512 || typeof input.prompt !== 'string' || !input.prompt.trim() || input.prompt.length > 2_000_000) throw new RuntimeError('INVALID_ARGUMENT', 'Invalid request or prompt size')
    if (input.scopeQuote !== undefined && !isAgentSelectionQuote(input.scopeQuote)) throw new RuntimeError('INVALID_ARGUMENT', 'Invalid selection reference')
    const key = JSON.stringify([scopeKey(input.scope), input.requestId])
    const digestForKind = (documentKind: DocumentKind) => requestHash({
      prompt: input.prompt, documentKind, workspaceId: input.scope.workspaceId,
      ...(input.scope.conversationDocumentId !== undefined && input.scope.conversationDocumentId !== input.scope.documentId ? { documentId: input.scope.documentId } : {}),
      ...(input.scope.editTargetPath !== undefined ? { editTargetPath: input.scope.editTargetPath } : {}),
      options: input.options ?? {}, ...(input.scopeQuote ? { scopeQuote: input.scopeQuote } : {}),
    })
    const digest = digestForKind(kind)
    const existingId = this.state.keys[key]
    if (existingId) {
      const run = this.state.runs[existingId]!

      if (!sameRunScope(run.scope, input.scope) || (run.requestDigest !== digest && !(kind === 'workspace' && run.requestDigest === digestForKind('markdown'))))
        throw new RuntimeError('IDEMPOTENCY_MISMATCH', 'Request key already belongs to different content')
      return { run: structuredClone(run), duplicate: true }
    }
    const generation = this.generation(kind)
    if (input.expectedGeneration !== undefined && input.expectedGeneration !== generation) throw new RuntimeError('STALE_ROUTE', 'Runtime route generation changed')
    const active = Object.values(this.state.runs).find(run => sameConversationScope(run.scope, input.scope) && (run.dispatch==='unknown'||!['completed','partial','cancelled','interrupted','failed'].includes(run.status)))
    if (active) throw new RuntimeError('CONVERSATION_BUSY', 'Conversation already has an active or unresolved run')
    const run: RuntimeRun = { runId: randomUUID(), scope: structuredClone(input.scope), requestId: input.requestId, requestDigest: digest, engine: 'dsh', generation, entryChannel: input.entryChannel, admittedAt: new Date().toISOString(), outboxId: randomUUID(), dispatch: 'pending', status: 'queued',...(input.options?{options:structuredClone(input.options)}:{}) }
    const admitted: RuntimeInput = {
      prompt: input.prompt,
      ...(input.userPrompt !== undefined ? { userPrompt: input.userPrompt } : {}),
      ...(run.options ? { options: run.options } : {}),
      ...(input.scopeQuote ? { scopeQuote: structuredClone(input.scopeQuote) } : {}),
      source: 'host-request-outbox',
      capturedAt: run.admittedAt,
    }
    this.commit({
      ...this.state,
      runs: { ...this.state.runs, [run.runId]: run },
      keys: { ...this.state.keys, [key]: run.runId },
      inputs: { ...this.state.inputs, [run.runId]: admitted },
    })
    return { run: structuredClone(run), duplicate: false }
  }
  private requireRun(scope: ConversationScope, runId: string): Readonly<RuntimeRun> {
    const run = this.state.runs[runId]
    if (!run || !sameConversationScope(run.scope, scope)) throw new RuntimeError('RUN_NOT_FOUND', 'Run does not belong to this conversation')
    return run
  }
  get(scope: ConversationScope, runId: string): RuntimeRun {
    return structuredClone(this.requireRun(scope, runId))
  }
  update(scope: ConversationScope, runId: string, patch: Partial<Pick<RuntimeRun, 'dispatch' | 'status' | 'sessionId' | 'upstreamMessageId' | 'error'>>): RuntimeRun {
    const run = { ...this.requireRun(scope, runId), ...structuredClone(patch) }
    this.commit({ ...this.state, runs: { ...this.state.runs, [runId]: run } })
    return structuredClone(run)
  }
  append(scope: ConversationScope, runId: string, kind: RuntimeEvent['kind'], payload: unknown): RuntimeEvent {
    const run = this.requireRun(scope, runId)
    const sequence = this.state.sequence + 1
    const event: RuntimeEvent = { eventId: randomUUID(), cursor: `${this.cursorPrefix(scope)}:${sequence}`, scope: structuredClone(run.scope), runId, kind, payload: structuredClone(payload), createdAt: new Date().toISOString() }

    const events = [...this.state.events, event]
    if (events.length > this.retainedEvents) events.splice(0, events.length - this.retainedEvents)
    const next = { ...this.state, sequence, events }
    // A completed write must survive process loss before the tool caller receives its acknowledgement.
    const tool = kind === 'tool' ? payload as { stage?: string; effect?: string } | null : null
    if (tool?.stage === 'completed' && tool.effect === 'write') this.commit(next)
    else this.commitDeferred(next)
    return structuredClone(event)
  }
  replay(scope: ConversationScope, cursor?: string, limit = 200): { events: RuntimeEvent[]; highWater: string; reset: boolean; runs: RuntimeRun[] } {
    assertScope(scope)
    if (!Number.isInteger(limit) || limit < 1 || limit > 500) throw new RuntimeError('INVALID_ARGUMENT', 'Event limit must be 1 through 500')
    let after = 0
    if (cursor) {
      const index = cursor.lastIndexOf(':')
      if (cursor.slice(0, index) !== this.cursorPrefix(scope) || !/^\d+$/.test(cursor.slice(index + 1))) throw new RuntimeError('CURSOR_WRONG_STREAM', 'Cursor belongs to another conversation stream')
      after = Number(cursor.slice(index + 1))
      if (after > this.state.sequence) throw new RuntimeError('INVALID_ARGUMENT', 'Cursor is beyond the stream watermark')
    }
    const earliest = this.state.events.length ? Number(this.state.events[0]!.cursor.split(':').at(-1)) : this.state.sequence + 1
    const reset = Boolean(cursor && after < earliest - 1)
    const events = reset ? [] : this.state.events.filter(event => sameConversationScope(event.scope, scope) && Number(event.cursor.split(':').at(-1)) > after).slice(0, limit)
    return { events: structuredClone(events), highWater: this.watermark(scope), reset, runs: structuredClone(Object.values(this.state.runs).filter(run => sameConversationScope(run.scope, scope))) }
  }
  markInterrupted(): void {
    let runs = this.state.runs
    for (const [id, run] of Object.entries(this.state.runs)) {
      if (['completed','partial','cancelled','interrupted','failed'].includes(run.status)) continue
      if (runs === this.state.runs) runs = { ...runs }
      runs[id] = {
        ...run,
        status: 'interrupted',
        dispatch: run.dispatch === 'terminal' ? 'terminal' : 'unknown',
        error: 'Host restarted; reconcile runtime acceptance and document receipts before continuing',
      }
    }
    this.commit({ ...this.state, runs })
  }
  getControl<T>(collection:string,key:string):T|undefined{return structuredClone(this.state.control?.[collection]?.[key]) as T|undefined}
  getInput(scope:ConversationScope,runId:string):RuntimeInput{
    this.requireRun(scope,runId)
    const input=this.state.inputs?.[runId]
    if(!input)throw new RuntimeError('UNKNOWN_RESOURCE','Original task input is unavailable')
    return structuredClone(input)
  }
  getInputByRequest(scope:ConversationScope,requestId:string):RuntimeInput|undefined{
    assertScope(scope)
    const runId=this.state.keys[JSON.stringify([scopeKey(scope),requestId])]
    const run = runId ? this.state.runs[runId] : undefined
    if (!run || !sameConversationScope(run.scope, scope) || run.scope.documentId !== scope.documentId || run.scope.workspaceId !== scope.workspaceId) return undefined
    return this.getInput(scope,run.runId)
  }
  recordSteering(scope:ConversationScope,runId:string,messageId:string,text:string,scopeQuote?:RuntimeStartInput['scopeQuote']):void{
    this.requireRun(scope, runId)
    const input = { runId, messageId, text, ...(scopeQuote ? { scopeQuote: structuredClone(scopeQuote) } : {}) }
    this.commit({ ...this.state, steeringInputs: [...(this.state.steeringInputs ?? []), input] })
  }
  messageInputs(scope:ConversationScope):SteeringInput[]{
    assertScope(scope)
    const runs=Object.values(this.state.runs).filter(run=>sameConversationScope(run.scope,scope))
    const byId=new Set(runs.map(run=>run.runId))
    const initial=runs.flatMap(run=>{
      const input=this.state.inputs?.[run.runId]
      return run.upstreamMessageId&&input?[{runId:run.runId,messageId:run.upstreamMessageId,text:input.prompt,...(input.scopeQuote?{scopeQuote:input.scopeQuote}:{})}]:[]
    })
    return structuredClone([...initial,...(this.state.steeringInputs??[]).filter(input=>byId.has(input.runId))])
  }
  latestActiveRun(scope:ConversationScope,requestId?:string):RuntimeRun|undefined{
    assertScope(scope)
    const key=scopeKey(scope)
    const matches=(run:RuntimeRun)=>sameConversationScope(run.scope,scope)&&!['completed','partial','cancelled','interrupted','failed'].includes(run.status)
    const id=requestId===undefined?undefined:this.state.keys[JSON.stringify([key,requestId])]
    const run=requestId===undefined?Object.values(this.state.runs).reverse().find(matches):id?this.state.runs[id]:undefined
    return run&&matches(run)?structuredClone(run):undefined
  }
  listRuns():RuntimeRun[]{return structuredClone(Object.values(this.state.runs))}
  putControl<T>(collection:string,key:string,value:T):void{
    if(!collection||!key||['__proto__','constructor','prototype'].includes(collection)||['__proto__','constructor','prototype'].includes(key))throw new RuntimeError('INVALID_ARGUMENT','Invalid control bucket key')
    requestHash(value)
    const bucket = { ...this.state.control?.[collection], [key]: structuredClone(value) }
    this.commit({ ...this.state, control: { ...this.state.control, [collection]: bucket } })
  }
  close(): void {
    if(this.closed)return
    if(this.flushTimer || this.flushFailed){this.cancelFlush();this.flushFailed=true;this.write(this.state)}
    this.closed=true; closeSync(this.lockFd); unlinkSync(`${this.filePath}.lock`)
  }
}
