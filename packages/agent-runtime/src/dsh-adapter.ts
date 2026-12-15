import { cancelledStart, runtimeRequester, STOP_TIMEOUT_MS, waitForRuntime, type RpcPending, type RuntimeStartControl, type WorkerPhase, type WorkerRequestOptions } from './runtime-start-control'
import { spawn, type ChildProcessWithoutNullStreams } from 'node:child_process'
import { randomUUID, createHash } from 'node:crypto'
import { createReadStream, existsSync, promises as fs, readFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, delimiter, isAbsolute, parse } from 'node:path'
import { conversationWorkspaceKey, RuntimeError, sameConversationScope, sameRunScope, scopeKey, type ConversationScope, type ResolvedScope, type RuntimeAdapter, type RuntimeEvent, type RuntimeRun, type RuntimeToolContext, type RuntimeToolDefinition,type RuntimeInteractionProjection,type RuntimeToolArgumentProjection,type RuntimeToolArgumentEvent,type RuntimeHostQuestion,type RuntimeHostQuestionResult,type RuntimeCompletionContext,type RuntimeCompletionReport } from './types'
import { reverseRpcErrorMessage, toolCatalogDigest } from './tool-catalog-identity'
import type { HostSandboxScriptRequest, HostSandboxScriptResult } from './types'
import type { AgentSubtaskTranscript, AgentTokenUsage, AgentToolCallItem, AgentToolCallPhase } from './ui-contracts'
import { WindowsRuntimeWorkerOwnership, prewarmWindowsRuntimeProcessDriver, windowsFileTime } from './windows-process-ownership'
import { normalizeUsageModel, RuntimeUsageLedger } from './usage-ledger'
import { RuntimeToolArgumentStreams } from './tool-argument-streams'

export interface DshProviderConfiguration {
  accountSession?: string;
  connection?: string;
  model: string; baseURL: string; apiKey: string; protocol?: string; contextWindow?: number; maxTokens?: number; vision?: boolean;
  headers?:Record<string,string>;bodyExtras?:Record<string,unknown>;omitTemperature?:boolean;useMaxCompletionTokens?:boolean;echoReasoning?:boolean;idleTimeoutMs?:number;
}
/** Private start payload only. Never add this to RuntimeRun, options or event projections. */
export interface RunAttachments {
  entries: Array<{
    referenceId: string; name: string; size: number; kind: 'file' | 'image'
    status?: string; textLength?: number; text?: string
  }>
  omitted: number
  canDisclose?(): boolean
  readImage?(referenceId: string): Promise<{ mime: string; data: string } | undefined>
}
export interface DshRuntimeAdapterOptions {
  runtimeDirectory: string; dataDirectory: string;
  workerIdleMs?: number
  deepseekAccount?: {
    getToken(session: string): Promise<string | undefined>;
    rejectToken(session: string, token: string): Promise<unknown>;
  };
  provider: DshProviderConfiguration | ((scope: ResolvedScope, run?: RuntimeRun) => DshProviderConfiguration | Promise<DshProviderConfiguration>);
  tools: (context: ResolvedScope, run?:RuntimeRun) => RuntimeToolDefinition[] | Promise<RuntimeToolDefinition[]>;
  systemPrompt?: string | ((commandMode?: 'ask' | 'auto' | 'full', run?: RuntimeRun) => string); maxWorkers?: number;
  verifyCompletion?: (run: RuntimeRun, context:RuntimeCompletionContext) => Promise<RuntimeCompletionReport>;
  controlStore?: {getControl<T>(collection:string,key:string):T|undefined;putControl<T>(collection:string,key:string,value:T):void};
  maxModelRequests?:number;

  maxTransientProviderRetries?:number;

  transientRetryBackoffMs?:number;
  settleFailure?(run:RuntimeRun,reason:'failed'|'interrupted'|'cancelled'):Promise<{state:'revoked'|'unknown'}>;
  beforeRunStart?(run:RuntimeRun,target:ResolvedScope,signal:AbortSignal):Promise<void>;
  selectionOnly?(run: RuntimeRun): boolean | 'explain';
  // Per-turn hints travel with host.start and never participate in worker identity.
  turnHints?(run: RuntimeRun): { compact: boolean; project?: boolean; facts?: string; lowEffort?: boolean } | undefined;
  enrichStartPrompt?(run: RuntimeRun, prompt: string): string;
  runAttachments?(run: RuntimeRun, vision: boolean, signal: AbortSignal): Promise<RunAttachments | undefined>

  writableRoots?(scope: ResolvedScope): readonly string[];

  maxActiveSubagents?(): number;

  commandMode?(): 'ask' | 'auto' | 'full';
}
interface ChildToolEntry {
  toolCallId: string
  toolName: string
  phase: AgentToolCallPhase
  argsSummary?: string
  resultSummary?: string
  error?: string
  startedAt?: string
  endedAt?: string
}
interface ChildProfile {
  title?: string
  role?: string
  goal?: string
  progressText?: string
  error?: string
  startedAt?: string
  endedAt?: string
  activeTurnStartedAt?: string
  lastTurnCompleted?: boolean
  finalSummary?: string
  tokenUsage?: AgentTokenUsage
  toolCalls?: Map<string, string>
  toolOrder?: string[]
  toolEntries?: Map<string, ChildToolEntry>
}
interface ChildPreparing {
  timer?: ReturnType<typeof setTimeout>
  calls: Map<string, Pick<RuntimeToolArgumentEvent, 'runId' | 'sessionId' | 'streamMessageId' | 'attemptId' | 'toolCallId' | 'blockIndex'>>
}
interface Worker {
  accountSession?: string;
  attachmentVision?: boolean;
  usageModel?: ReturnType<typeof normalizeUsageModel>;
  lastRun?:RuntimeRun;lastEmit?:(kind:RuntimeEvent['kind'],payload:unknown)=>void;
  childSignals:Map<string,AbortController>;blockedChildren:Set<string>;readyChildren:Set<string>;idleChildren?:Set<string>;admittedChildren?:Set<string>;stoppedChildren:Set<string>;childCancellationTasks:Map<string,Promise<{childSessionIds:string[];confirmed:true}>>;toolArguments:RuntimeToolArgumentStreams;
  childProfiles?:Map<string,ChildProfile>;
  childPreparing?:Map<string,ChildPreparing>;
  idleSince?: number
  startup?: Partial<Record<WorkerPhase, number>>
  readyAt?: number
  child: ChildProcessWithoutNullStreams; request(method: string, params: unknown, options?: WorkerRequestOptions): Promise<any>;
  target: ResolvedScope; sessionId: string; tools: Map<string, RuntimeToolDefinition>; active?: { attachments?: RunAttachments; run: RuntimeRun; emit: (kind:RuntimeEvent['kind'],payload:unknown)=>void; abort: AbortController;settling?:Promise<void>;turnSettlement?:Promise<void>;turnRevision:number;processedRevision:number;continuationCount:number;transientRetryCount:number }; ready: Promise<unknown>; resumed: boolean; children: Map<string,string>; streamSequences:Map<string,number>;streamAttempts:Map<string,{messageId:string;lastRevision:number}>;providerDigest:string; toolDigest:string;reservations:number;historyOnly:boolean;redact(message:string):string;shutdownTask?:Promise<void>;ownership?:WindowsRuntimeWorkerOwnership;retiring?:boolean;retirementTask?:Promise<void>;
}
interface PendingInteraction { runId: string; scopeKey: string; conversationWorkspaceId:string; expiresAt: number; kind: string; request: any; projection:RuntimeInteractionProjection;resolve(value:unknown):void; timer:ReturnType<typeof setTimeout>; source?:'host';isActive?():boolean;cleanup?():void }
type SessionAdmissionOutcome={state:'accepted';sessionId:string}|{state:'not-accepted'}|{state:'unknown'}
interface SessionAdmission {runId:string;target:ResolvedScope;result:Promise<SessionAdmissionOutcome>;outcome?:SessionAdmissionOutcome;settle(outcome:SessionAdmissionOutcome):void}
const textOf = (value:any):string => typeof value === 'string' ? value : Array.isArray(value) ? value.filter(block=>block?.type==='text').map(block=>block.text??'').join('\n') : ''
const summarizeText = (value: string, maxLen = 160): string | undefined => {
  const normalized = value.replace(/\s+/g, ' ').trim()
  if (!normalized) return undefined
  return normalized.length > maxLen ? `${normalized.slice(0, maxLen - 1)}…` : normalized
}
function hasWorkerSession(worker: Worker, target: ResolvedScope): boolean {
  return worker.target.segmentId === target.segmentId && (target.sessionId === undefined || worker.sessionId === target.sessionId)
}
function hasWorkerTarget(worker: Worker, target: ResolvedScope): boolean {
  return sameRunScope(worker.target,target) && worker.target.documentKind === target.documentKind
}
function assertWorkerScope(worker: Worker, target: ResolvedScope): void {
  if (!sameConversationScope(worker.target,target)) throw new RuntimeError('CAPABILITY_DENIED','The runtime session belongs to another conversation workspace')
}
function assertActiveWorkerTarget(worker: Worker, target: ResolvedScope, historyOnly: boolean, run?: RuntimeRun): void {
  const sameResearchPolicy = !run ||
    Boolean(worker.active?.run.options?.researchPresentation) === Boolean(run.options?.researchPresentation)
  if (!hasWorkerSession(worker,target) || (!historyOnly && (!hasWorkerTarget(worker,target) || !sameResearchPolicy)))
    throw new RuntimeError('CONVERSATION_BUSY','The active runtime must finish before the session can change target')
  if (run && !historyOnly) throw new RuntimeError('CONVERSATION_BUSY','Worker already owns a run')
}

const providerFailureCodes=new Set([
  'AUTH','ACCOUNT_SIGN_IN_REQUIRED','ACCOUNT_TOKEN_INVALID','ACCOUNT_QUOTA_EXCEEDED','INVALID_CREDENTIAL','QUOTA','QUOTA_EXCEEDED','RATE_LIMIT','INVALID_REQUEST',
  'SERVER','TIMEOUT','TRANSPORT','PI_AI_ERROR','CONTEXT_WINDOW_EXCEEDED',
  'EMPTY_RESPONSE','MALFORMED_RESPONSE','STREAM_CLOSED','TOOL_ACTIVATION_FAILED',
  'UNKNOWN_MODEL','IMAGE_OFFLOAD_REQUIRED','UNKNOWN',
])
const turnEndKinds=new Set(['completed','error','max-tokens','blocked','aborted','interrupted','forked','unknown'])
const providerFailureCode=(value:unknown):string|undefined=>typeof value==='string'&&providerFailureCodes.has(value)?value:undefined
const defaultHostQuestionTimeout=10*60*1000,maxHostQuestionTimeout=24*60*60*1000

const FETCH_BAD_PORTS = new Set([
  '1','7','9','11','13','15','17','19','20','21','22','23','25','37','42','43','53','69','77','79',
  '87','95','101','102','103','104','109','110','111','113','115','117','119','123','135','137',
  '139','143','161','179','389','427','465','512','513','514','515','526','530','531','532',
  '540','548','554','556','563','587','601','636','989','990','993','995','1719','1720','1723',
  '2049','3659','4045','4190','5060','5061','6000','6566','6665','6666','6667','6668','6669','6679',
  '6697','10080',
])
function readAssignedBridgePort(dataDirectory: string): string | undefined {
  try {
    const patchPath = join(dataDirectory, 'product.patch.json')
    if (!existsSync(patchPath)) return undefined
    const patch = JSON.parse(readFileSync(patchPath, 'utf8'))
    if (!Array.isArray(patch)) return undefined
    const pi = patch.find((entry: any) => entry?.id === 'llm-pi-ai')
    const baseURL = pi?.config?.providers?.neuprose?.baseURL
    if (typeof baseURL !== 'string') return undefined
    const parsed = new URL(baseURL)
    return parsed.hostname === '127.0.0.1' && parsed.port ? parsed.port : undefined
  } catch {
    return undefined
  }
}

export function isFetchBadPort(port: number | string): boolean {
  return FETCH_BAD_PORTS.has(String(port))
}
export function isFetchBadBridgePort(dataDirectory: string): string | undefined {
  const port = readAssignedBridgePort(dataDirectory)
  return port && isFetchBadPort(port) ? port : undefined
}
const pageProposalTool='image2ppt_stage_page_proposal', pageImageTool='image2ppt_read_page_image'
const docsFormatImageTool = 'docs_format_view_page'
const nativeScenePageTool='ppt_stage_scene_page'
const pageIdentifier = (value: unknown): value is string =>
  typeof value === 'string' && /^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$/.test(value)
function scenePageSummary(input: unknown): string | undefined {
  if (!input || typeof input !== 'object') return
  const { planId, slideId } = input as Record<string, unknown>
  if (pageIdentifier(planId) && pageIdentifier(slideId)) return JSON.stringify({ planId, slideId })
}
function stagedPageSummary(result: unknown): string | undefined {
  if (!result || typeof result !== 'object') return
  const { status, pageRevision, reused } = result as Record<string, unknown>
  if (status === 'staged' && Number.isSafeInteger(pageRevision) && typeof reused === 'boolean')
    return JSON.stringify({ status, pageRevision, reused })
}
function scenePageHistory(value: string, summarize: (data: unknown) => string | undefined): string {
  try { return summarize(JSON.parse(value)) ?? '{}' } catch { return '{}' }
}
const isPageProposal = (tool: Pick<RuntimeToolDefinition,'name'|'effect'|'childAccess'>) =>
  tool.effect==='write'&&tool.childAccess==='page-proposal'&&[pageProposalTool,nativeScenePageTool].includes(tool.name)

const maxPageImageBytes=32*1024*1024, pageImageChunkBytes=512*1024
const maxContinuations=2, maxContinuationPromptLength=16*1024
type PageImageType='image/png'|'image/jpeg'|'image/webp'|'image/gif'
const pageImages=new WeakMap<object,{context:RuntimeToolContext;data:Buffer;mediaType:PageImageType;label?:string;onDelivered?:()=>undefined}>()

export function createRuntimeImageResult(context:RuntimeToolContext,input:{data:Uint8Array;mediaType:PageImageType;label?:string;onDelivered?:()=>undefined}):object{
  if(context.signal.aborted)throw new RuntimeError('CANCELLED','The image request has stopped')
  if(input?.onDelivered!==undefined&&typeof input.onDelivered!=='function')throw new RuntimeError('INVALID_ARGUMENT','Invalid image delivery callback')
  if(input.label!==undefined&&(typeof input.label!=='string'||input.label.length>500))throw new RuntimeError('INVALID_ARGUMENT','Invalid page image label')
  if(!(input?.data instanceof Uint8Array)||input.data.byteLength<12||input.data.byteLength>maxPageImageBytes)throw new RuntimeError('INVALID_ARGUMENT','Page image byte length is invalid')
  const data=Buffer.from(input.data)
  const actual=data.subarray(0,8).equals(Buffer.from([0x89,0x50,0x4e,0x47,0x0d,0x0a,0x1a,0x0a]))?'image/png':
    data[0]===0xff&&data[1]===0xd8&&data[2]===0xff?'image/jpeg':
    data.subarray(0,4).toString('ascii')==='RIFF'&&data.subarray(8,12).toString('ascii')==='WEBP'?'image/webp':
    ['GIF87a','GIF89a'].includes(data.subarray(0,6).toString('ascii'))?'image/gif':undefined
  if(!actual||actual!==input.mediaType)throw new RuntimeError('INVALID_ARGUMENT','Page image content and media type do not match')
  const result=Object.freeze({})
  pageImages.set(result,{context,data,mediaType:actual,label:input.label,onDelivered:input.onDelivered})
  return result
}

interface PageImageTransfer {
  toolName: string;
  label?: string;
  runId:string;rootSessionId:string;sessionId:string;toolCallId:string;data:Buffer;size:number;offset:number;
  awaitingConfirmation:boolean;onDelivered?:()=>undefined;
  isActive():boolean;dispose():void;
}

export class DshRuntimeAdapter implements RuntimeAdapter {
  private imageTransfers=new Map<string,PageImageTransfer>()
  private workers = new Map<string,Worker>()
  private workerCreations=new Map<string,Promise<Worker>>()
  private prewarmAborts=new Map<string,AbortController>()
  private interactions = new Map<string,PendingInteraction>()
  private closedInteractions=new Map<string,'consumed'|'expired'|'invalidated'>()
  private cancelledRuns=new Set<string>()
  private pendingAdmissions=new Map<string,AbortController>()
  private sessionAdmissions=new Map<string,SessionAdmission>()
  private modelBudgets=new Map<string,{attemptIds:string[]}>()
  private readonly usageLedger:RuntimeUsageLedger
  private workerGate:Promise<void>=Promise.resolve()
  private readonly historyWorkers = new Set<Worker>()
  private readonly limit: number
  private readonly idleMs: number
  private idleTimer?: ReturnType<typeof setTimeout>
  private get occupied() { return this.workers.size + this.historyWorkers.size }

  private capacityWaiters=new Set<()=>void>()
  private terminalSettlements=new Set<Promise<void>>()
  private spareHost?:{child:ChildProcessWithoutNullStreams;nonce:string;launchedAfterFileTime:string}
  private closing = false
  constructor(private readonly options:DshRuntimeAdapterOptions) {
    const max = options.maxWorkers ?? 3
    this.limit = Number.isFinite(max) ? Math.max(1, Math.min(6, Math.trunc(max))) : 3
    this.idleMs = Math.max(1000, options.workerIdleMs ?? 5 * 60_000)
    this.usageLedger=new RuntimeUsageLedger(options.controlStore,group=>(options.controlStore?.getControl<{attemptIds:string[]}>('model-request-budgets',group)??this.modelBudgets.get(group))?.attemptIds.length)

    if(process.platform==='win32')prewarmWindowsRuntimeProcessDriver(options.runtimeDirectory)
  }
  private buildRuntimeEnv():NodeJS.ProcessEnv{
    const env:NodeJS.ProcessEnv={}
    const windows=process.platform==='win32'
    const windowsEnv=windows?new Map(Object.entries(process.env).map(([name,value])=>[name.toUpperCase(),value])):undefined
    const readEnv=(name:string)=>process.env[name]??windowsEnv?.get(name.toUpperCase())
    for(const name of ['SystemRoot','WINDIR','COMSPEC','TEMP','TMP','PATHEXT','ProgramFiles','ProgramFiles(x86)','ProgramW6432','SystemDrive','PYTHONUTF8','PYTHONIOENCODING']){const value=readEnv(name);if(value)env[name]=value}

    for(const name of ['HTTP_PROXY','HTTPS_PROXY','NO_PROXY','ALL_PROXY']){
      for(const key of windows?[name]:[name,name.toLowerCase()]){
        const value=readEnv(key);if(value!==undefined)env[key]=value
      }
    }

    const pathEntries=[this.options.runtimeDirectory]
    const bundledPython=join(this.options.runtimeDirectory,'..','image2ppt-runtime','python')
    if(existsSync(bundledPython)){
      pathEntries.push(bundledPython)
      const bundledScripts=join(bundledPython,'Scripts')
      if(existsSync(bundledScripts))pathEntries.push(bundledScripts)
    }
    if(windows){

      const sysRoot=env.SystemRoot||env.WINDIR||join(env.SystemDrive||'C:', '\\', 'Windows')
      env.SystemRoot=sysRoot
      env.WINDIR??=sysRoot
      env.SystemDrive??=parse(sysRoot).root.replace(/[\\/]+$/, '')
      env.COMSPEC??=join(sysRoot,'System32','cmd.exe')
      env.PATHEXT??='.COM;.EXE;.BAT;.CMD'
      const temp=env.TEMP??env.TMP??tmpdir()
      env.TEMP??=temp
      env.TMP??=temp
      for(const candidate of [join(sysRoot,'System32'),sysRoot,join(sysRoot,'System32','Wbem')]){
        if(existsSync(candidate))pathEntries.push(candidate)
      }
    }
    for(const entry of (readEnv('PATH')??'').split(delimiter)){
      const trimmed=entry.trim()
      if(trimmed&&!pathEntries.includes(trimmed))pathEntries.push(trimmed)
    }
    env.PATH=pathEntries.join(delimiter)
    env.PYTHONUTF8??='1'
    env.PYTHONIOENCODING??='utf-8'
    return env
  }

  workspaceDirectory(scope:ConversationScope):string{return this.workspaceDirectoryFor(scope)}
  workspaceDirectoryFor(scope:ConversationScope|string):string {
    const key = typeof scope === 'string' ? scope : scopeKey(scope)
    return join(this.options.dataDirectory, createHash('sha256').update(key).digest('hex'), 'workspace')
  }
  async retireIdleWorkers():Promise<void> {
    this.cancelBackgroundPrewarms()
    const idle = [...this.workers].filter(([key,worker]) => !worker.active && worker.reservations === 0 && !this.workerCreations.has(key))
    await Promise.all([this.closeSpareHost(), ...idle.map(([key,worker]) => this.retireWorker(key, worker))])
  }
  async runHostSandboxScript({context}: HostSandboxScriptRequest):Promise<HostSandboxScriptResult> {
    if (context.signal.aborted) throw new RuntimeError('CANCELLED', 'The tool call has stopped')
    // 宿主不能伪造 carrier 的执行上下文；脚本必须以已注册的工具名通过原有审批与沙箱分发。
    throw new RuntimeError('SANDBOX_UNAVAILABLE', 'Run the registered script tool by its own name in the next turn; direct host script execution is unavailable')
  }
  private hostPrewarm?: Promise<void>
  private spareEpoch = 0
  private spareExpiry?: ReturnType<typeof setTimeout>
  private spareClosing?: Promise<void>
  // One unbound transport, never an initialized session. It occupies a worker slot.
  private canWarmHost(): boolean {
    return !this.closing && !this.spareHost && !this.spareClosing &&
      this.occupied < this.limit
  }
  prewarmHost():void{
    if(this.hostPrewarm || !this.canWarmHost())return
    this.hostPrewarm=this.spawnSpareHost().finally(()=>{this.hostPrewarm=undefined})
  }
  private async spawnSpareHost():Promise<void>{
    const epoch = this.spareEpoch
    try{
      await this.validateRuntime()
      if(epoch !== this.spareEpoch || !this.canWarmHost())return
      const nonce=randomUUID(),launchedAfterFileTime=windowsFileTime(Date.now()-200)
      const child=spawn(join(this.options.runtimeDirectory,process.platform==='win32'?'node.exe':'node'),[join(this.options.runtimeDirectory,'host.mjs'),'--neuprose-worker',nonce],{shell:false,windowsHide:true,stdio:['pipe','pipe','pipe'],env:this.buildRuntimeEnv()})
      const spare={child,nonce,launchedAfterFileTime}
      const release=()=>{
        if(this.spareHost===spare)void this.closeSpareHost().catch(()=>{})
      }
      child.once('error',release)
      child.once('exit',release)
      child.stdin.once('error',release)
      this.spareHost=spare
      this.spareExpiry = setTimeout(release, 60_000)
      this.spareExpiry.unref?.()
    }catch{

    }
  }
  private spareUnusable():boolean {
    const child=this.spareHost?.child
    return !!child && (child.exitCode!==null || child.signalCode!==null || !child.stdin.writable)
  }
  private takeSpareHost(){
    if(this.spareUnusable()){
      void this.closeSpareHost().catch(()=>{})
      return undefined
    }
    return this.detachSpareHost()
  }
  private detachSpareHost(){
    const spare=this.spareHost
    if(!spare)return undefined
    this.spareHost=undefined
    clearTimeout(this.spareExpiry)
    this.spareExpiry=undefined
    spare.child.removeAllListeners('error')
    spare.child.removeAllListeners('exit')
    spare.child.stdin.removeAllListeners('error')
    return spare
  }
  private closeSpareHost():Promise<void>{
    this.spareEpoch++
    if (this.spareClosing) return this.spareClosing
    if (!this.spareHost) return Promise.resolve()
    const { child } = this.spareHost
    const releaseSlot = () => { this.spareClosing = undefined; this.capacityChanged() }
    return this.spareClosing = this.shutdownSpareHost().finally(() => {
      // A timeout is not proof of exit. Keep charging this slot until the OS confirms it.
      if (child.pid && child.exitCode === null && child.signalCode === null) child.once('exit', releaseSlot)
      else releaseSlot()
    })
  }
  private async shutdownSpareHost():Promise<void>{
    const spare=this.detachSpareHost()
    if(!spare)return
    const {child,nonce,launchedAfterFileTime}=spare
    child.on('error', () => {})
    child.stdin.on('error', () => {})
    const exited=()=>child.exitCode!==null||child.signalCode!==null
    if(!child.pid||exited())return
    const ownership=process.platform==='win32'?new WindowsRuntimeWorkerOwnership({runtimeDirectory:this.options.runtimeDirectory,dataDirectory:join(this.options.dataDirectory,'spare-host'),rootPid:child.pid,parentPid:process.pid,nonce,launchedAfterFileTime}):undefined
    try{await ownership?.capture()}catch{ }
    if(exited())return
    const waitExit=new Promise<void>(resolve=>child.once('exit',()=>resolve()))
    try{child.stdin.end()}catch{ }
    let timer:ReturnType<typeof setTimeout>|undefined
    const graceful=await Promise.race([waitExit.then(()=>true),new Promise<false>(resolve=>{timer=setTimeout(()=>resolve(false),1500)})])
    if(timer)clearTimeout(timer)
    if(!graceful&&!exited()){
      if(ownership){try{await ownership.terminateRemaining()}catch{child.kill()}}
      else child.kill()
      await Promise.race([waitExit,new Promise<void>(resolve=>{timer=setTimeout(resolve,2000)})])
      if(timer)clearTimeout(timer)
      if(!exited())throw new RuntimeError('HOST_UNAVAILABLE','Spare host exit was not confirmed')
    }
  }
  private validatedRuntime?:string
  private validationInFlight?:Promise<void>
  private validateRuntime():Promise<void>{
    return this.validationInFlight??=this.verifyRuntimeFiles().finally(()=>{this.validationInFlight=undefined})
  }
  private async verifyRuntimeFiles():Promise<void>{
    const manifestPath=join(this.options.runtimeDirectory,'manifest.json')
    const files=[process.platform==='win32'?'node.exe':'node','host.mjs','carrier.mjs','provider-compat.mjs',...(process.platform==='win32'?['owned-process-driver.ps1']:[]),'package-lock.json']
    const signatureOf=async()=>JSON.stringify(await Promise.all(['manifest.json',...files].map(async file=>{
      try {
        const stat=await fs.stat(join(this.options.runtimeDirectory,file))
        return [file,stat.size,stat.mtimeMs,stat.ctimeMs,stat.ino]
      } catch(error) {
        if((error as NodeJS.ErrnoException).code==='ENOENT')throw new RuntimeError('HOST_UNAVAILABLE',`Fixed DSH runtime file is missing: ${file}`)
        throw error
      }
    })))
    const signature=await signatureOf()
    if(this.validatedRuntime===signature)return
    const manifest=JSON.parse(await fs.readFile(manifestPath,'utf8'))
    if(manifest.sdk?.version!=='0.2.2-rc.1'||manifest.runtime?.version!==manifest.sdk?.version)throw new RuntimeError('PROTOCOL_MISMATCH','DSH SDK/runtime versions do not match the product lock')
    for(const file of files){
      const hash=createHash('sha256')
      for await(const chunk of createReadStream(join(this.options.runtimeDirectory,file)))hash.update(chunk)
      if(manifest.files?.[file]!==hash.digest('hex'))throw new RuntimeError('PROTOCOL_MISMATCH',`DSH runtime integrity mismatch: ${file}`)
    }
    if(signature!==await signatureOf())throw new RuntimeError('PROTOCOL_MISMATCH','DSH runtime files changed during verification')
    this.validatedRuntime=signature
  }
  private waitForWorker<T>(task:PromiseLike<T>|T,run?:RuntimeRun,signal?:AbortSignal):Promise<T>{
    return waitForRuntime(task,{signal,abortError:run?cancelledStart:()=>new RuntimeError('PREWARM_CANCELLED','Runtime prewarm cancelled')})
  }
  private async waitForCapacity(run?:RuntimeRun,signal?:AbortSignal):Promise<void>{
    let wake!:()=>void
    const task=new Promise<void>(resolve=>{wake=resolve;this.capacityWaiters.add(wake)})
    try{await this.waitForWorker(task,run,signal)}finally{this.capacityWaiters.delete(wake)}
  }
  private cancelBackgroundPrewarms(exceptKey?:string):void{
    for(const [k,controller] of this.prewarmAborts){if(k!==exceptKey)controller.abort()}
  }
  private async worker(target:ResolvedScope,historyOnly=false,run?:RuntimeRun,signal?:AbortSignal,control?:RuntimeStartControl,retryPrewarm=true):Promise<Worker>{
    if(this.closing)throw new RuntimeError('HOST_UNAVAILABLE','Runtime is closing')
    if(signal?.aborted)await this.waitForWorker(undefined,run,signal)
    const key=scopeKey(target)

    if ((run || !signal) && !this.workers.has(key) && this.occupied >= this.limit)
      this.cancelBackgroundPrewarms(key)
    const pending=this.workerCreations.get(key)
    if(pending){
      const joined = performance.now()
      const joiningPrewarm = this.prewarmAborts.has(key)
      try {
        await this.waitForWorker(pending,run,signal)
      } catch (error) {
        if (signal?.aborted || this.closing || !run || !(error instanceof RuntimeError)) throw error
        if (error.code !== 'CANCELLED' && error.code !== 'PREWARM_CANCELLED') {
          if (!joiningPrewarm || !retryPrewarm || error.sideEffect !== 'none' ||
              !['HOST_UNAVAILABLE','WORKER_REQUEST_TIMEOUT','RUNTIME_TIMEOUT','PROVIDER_FAILURE'].includes(error.code)) throw error
          retryPrewarm = false
        }
      }
      finally { control?.mark('workerJoinMs', performance.now() - joined) }
      return this.worker(target,historyOnly,run,signal,control,retryPrewarm)
    }
    const live=this.workers.get(key)
    if(live)assertWorkerScope(live,target)
    if(live?.retiring){await this.waitForWorker(live.retirementTask,run,signal);if(this.workers.get(key)===live)throw new RuntimeError('HOST_UNAVAILABLE','The prior runtime process still requires authenticated shutdown','may-have-occurred');return this.worker(target,historyOnly,run,signal,control,retryPrewarm)}
    if(live?.active){assertActiveWorkerTarget(live,target,historyOnly,run);await this.waitForWorker(live.ready,run,signal);live.reservations++;return live}
    // A hit must bypass a blocked cold launch (the last slot may be in use).
    // Keep the per-scope promise until ready, but release the launch gate as
    // soon as the child is accounted for, before either ownership probe.
    const queued = performance.now()
    const previous = live ? Promise.resolve() : this.workerGate
    let release = () => {}
    if (!live) this.workerGate = new Promise<void>(resolve => { release = resolve })
    const creation = (async () => {
      try {
        await this.waitForWorker(previous, run, signal)
        control?.mark('workerQueueMs', performance.now() - queued)
        if (this.closing) throw new RuntimeError('HOST_UNAVAILABLE','Runtime is closing')
        if (signal?.aborted) await this.waitForWorker(undefined,run,signal)
        return await this.createWorker(target,historyOnly,run,0,signal,control,release)
      } finally {
        void previous.then(release)
      }
    })()
    this.workerCreations.set(key,creation)
    try { return await creation } finally {
      if (this.workerCreations.get(key) === creation) this.workerCreations.delete(key)
      this.capacityChanged()
    }
  }
  private idle(key: string, worker: Worker): boolean {
    return !worker.active && !worker.retiring && worker.reservations === 0 && !this.workerCreations.has(key)
  }
  private capacityChanged() {
    for (const wake of this.capacityWaiters) wake()
    this.capacityWaiters.clear()
    clearTimeout(this.idleTimer)
    if (this.closing) return
    const now = performance.now()
    let delay = Infinity
    for (const [key, worker] of this.workers) {
      if (!this.idle(key, worker)) {
        worker.idleSince = undefined
        continue
      }
      worker.idleSince ??= now
      const left = worker.idleSince + this.idleMs - now
      if (left <= 0) void this.retireWorker(key,worker).catch(() => {})
      else delay = Math.min(delay,left)
    }
    if (Number.isFinite(delay)) {
      this.idleTimer = setTimeout(() => this.capacityChanged(), Math.ceil(delay))
      this.idleTimer.unref?.()
    }
  }

  // No await between a successful check and registering the child. This
  // includes dedicated, read-only transcript readers and bad-port retries.
  private slotWait(run?: RuntimeRun, signal?: AbortSignal, fresh = false): Promise<void> | undefined {
    if (this.closing) throw new RuntimeError('HOST_UNAVAILABLE','Runtime is closing')
    if (this.occupied < this.limit) {
      if (this.occupied + 1 === this.limit && (this.spareClosing || this.spareUnusable() || (fresh && this.spareHost)))
        return this.waitForWorker(this.closeSpareHost(),run,signal)
      return
    }
    if (signal && !run) throw new RuntimeError('PREWARM_CANCELLED','Background prewarm cannot evict a worker')
    const retiring = [...this.workers.values()].find(w => w.retiring && w.retirementTask)
    if (retiring) return this.waitForWorker(retiring.retirementTask!,run,signal).then(() => {
      if (this.workers.get(scopeKey(retiring.target)) === retiring)
        throw new RuntimeError('HOST_UNAVAILABLE','Worker shutdown was not confirmed')
    })
    const idle = [...this.workers].filter(([key,w]) => this.idle(key,w))
      .sort(([,a],[,b]) => (a.idleSince ?? 0) - (b.idleSince ?? 0))[0]
    if (idle) return this.waitForWorker(this.retireWorker(...idle),run,signal)
    return this.waitForCapacity(run,signal)
  }
  private retireWorker(key:string,worker:Worker):Promise<void>{
    if(worker.retirementTask)return worker.retirementTask
    worker.retiring=true
    const retirement=this.closeWorker(worker).then(()=>{
      if(this.workers.get(key)===worker)this.workers.delete(key)
    }).finally(()=>this.capacityChanged())
    worker.retirementTask=retirement
    this.terminalSettlements.add(retirement)
    const untrack=()=>this.terminalSettlements.delete(retirement)
    void retirement.then(untrack,untrack)
    return retirement
  }
  private async createWorker(target:ResolvedScope,historyOnly:boolean,run?:RuntimeRun,badPortAttempt=0,signal?:AbortSignal,control?:RuntimeStartControl,registered?:()=>void):Promise<Worker>{
    const key=scopeKey(target),existing=this.workers.get(key)
    if(existing){assertWorkerScope(existing,target);existing.idleSince=undefined}
    if(existing?.retiring){await this.waitForWorker(existing.retirementTask,run,signal);if(this.workers.get(key)===existing)throw new RuntimeError('HOST_UNAVAILABLE','The prior runtime process still requires authenticated shutdown','may-have-occurred');return this.createWorker(target,historyOnly,run,badPortAttempt,signal,control,registered)}
    if(existing?.active){assertActiveWorkerTarget(existing,target,historyOnly,run);await this.waitForWorker(existing.ready,run,signal);existing.reservations++;return existing}
    // History queries the bound session and preserves the worker's edit target.
    if(historyOnly&&existing&&hasWorkerSession(existing,target)){await this.waitForWorker(existing.ready,run,signal);existing.reservations++;return existing}

    const provider=historyOnly?{model:'history-read-only',baseURL:'http://127.0.0.1:9/v1',apiKey:'history-placeholder'}:typeof this.options.provider==='function'?await this.waitForWorker(this.options.provider(target,run),run,signal):this.options.provider
    const sensitive=[provider.apiKey,...Object.values(provider.headers??{}),...Object.values(provider.headers??{}).filter(value=>/^Bearer\s+/i.test(value)).map(value=>value.replace(/^Bearer\s+/i,''))].filter(Boolean)
    const usageModel = !historyOnly && !sensitive.some(value => provider.model === value || (value.length >= 8 && provider.model.includes(value)))
      ? normalizeUsageModel({ id: provider.model, connection: provider.connection, vision: provider.vision === true }) : undefined
    const redact=(message:string)=>sensitive.reduce((text,value)=>text.split(value).join('[redacted]'),message).replace(/Bearer\s+[^\s"'<>]+/gi,'Bearer [redacted]').slice(0,8192)
    const subagentLimit=historyOnly?undefined:this.options.maxActiveSubagents?.()
    const maxActiveSubagents=Number.isSafeInteger(subagentLimit)&&(subagentLimit as number)>=1&&(subagentLimit as number)<=16?subagentLimit as number:undefined
    const researchSourcesOnly = !historyOnly && Boolean(run?.options?.researchPresentation)
    const requestedMode=historyOnly?undefined:researchSourcesOnly?'auto':this.options.commandMode?.()
    const commandMode=requestedMode==='ask'||requestedMode==='auto'||requestedMode==='full'?requestedMode:undefined
    const providerDigest=createHash('sha256').update(JSON.stringify(maxActiveSubagents===undefined&&commandMode===undefined&&!researchSourcesOnly?provider:{provider,maxActiveSubagents,commandMode,...(researchSourcesOnly?{researchSourcesOnly:true}:{})})).digest('hex')
    if(!historyOnly&&!existing&&badPortAttempt===0&&existsSync(join(this.options.runtimeDirectory,'manifest.json'))&&existsSync(join(this.options.runtimeDirectory,process.platform==='win32'?'node.exe':'node'))){
      this.prewarmHost()
    }
    const tools=historyOnly?[]:await this.waitForWorker(this.options.tools(target,run),run,signal)
    const systemPrompt = historyOnly ? undefined : typeof this.options.systemPrompt === 'function'
      ? this.options.systemPrompt(commandMode, run) : this.options.systemPrompt
    const selectionOnly = run ? this.options.selectionOnly?.(run) ?? false : false
    const toolTable = new Map<string, RuntimeToolDefinition>()
    for(const tool of tools){
      if(!/^[a-zA-Z][\w.-]{0,127}$/.test(tool.name)||toolTable.has(tool.name))throw new RuntimeError('INVALID_ARGUMENT','Duplicate or invalid runtime tool name')
      if((tool.childAccess!==undefined||tool.name===nativeScenePageTool)&&(!isPageProposal(tool)||target.documentKind!=='slides'||tool.sandboxRunner))throw new RuntimeError('CAPABILITY_DENIED','Invalid page proposal tool authority')
      if(tool.imageOutput!==undefined&&(tool.imageOutput!=='page-image'||tool.effect!=='read'||!((tool.name===pageImageTool&&target.documentKind==='slides')||(tool.name===docsFormatImageTool&&target.documentKind==='docs'))))throw new RuntimeError('CAPABILITY_DENIED','Invalid page image tool authority')
      toolTable.set(tool.name, tool)
    }
    const writableRoots = historyOnly || researchSourcesOnly ? [] : [...new Set(
      (this.options.writableRoots?.(target) ?? []).filter(root =>
        typeof root === 'string' && isAbsolute(root) && !root.includes('\0') && existsSync(root))
    )].sort()
    const toolDigest = createHash('sha256').update(selectionOnly === 'explain' ? 'explain' : selectionOnly ? 'selection' : 'general')
      .update(toolCatalogDigest(tools)).update(JSON.stringify(writableRoots)).update(systemPrompt ?? '').digest('hex')
    if(existing){
      await this.waitForWorker(existing.ready,run,signal)
      while(this.workers.get(key)===existing&&existing.reservations>0){await this.waitForCapacity(run,signal);if(this.closing)throw new RuntimeError('HOST_UNAVAILABLE','Runtime is closing')}
      if(this.workers.get(key)!==existing)return this.createWorker(target,historyOnly,run,badPortAttempt,signal,control,registered)
      if(existing.active){assertActiveWorkerTarget(existing,target,historyOnly,run);existing.reservations++;return existing}
      if(existing.historyOnly===historyOnly && existing.providerDigest===providerDigest && existing.toolDigest===toolDigest &&
          hasWorkerSession(existing,target) && hasWorkerTarget(existing,target)){
        // Catalog identity describes the host schema, not the run-bound executors.
        // A prior admission may still be preparing attachments until it releases its reservation.
        if (run) existing.tools = toolTable
        existing.reservations++
        return existing
      }
      if(!target.sessionId&&hasWorkerSession(existing,target)&&(existing.resumed||existing.target.sessionId))
        target={...target,sessionId:existing.sessionId}
      // Load the unbound host while the previous session shuts down. Binding and
      // initialization still wait for authenticated retirement of the old worker.
      if (!historyOnly && !badPortAttempt && existsSync(join(this.options.runtimeDirectory,'manifest.json')))
        this.prewarmHost()
      await this.waitForWorker(this.retireWorker(key,existing),run,signal)}
    if(this.closing)throw new RuntimeError('HOST_UNAVAILABLE','Runtime is closing')
    if(signal?.aborted)await this.waitForWorker(undefined,run,signal)
    const validating = performance.now()
    await this.waitForWorker(this.validateRuntime(),run,signal)
    control?.mark('runtimeCheckMs', performance.now() - validating)
    for (;;) {
      if (signal?.aborted) await this.waitForWorker(undefined,run,signal)
      const wait = this.slotWait(run,signal,badPortAttempt > 0)
      if (!wait) break
      await wait
    }
    const env=this.buildRuntimeEnv()
    const workerDataDirectory=join(this.options.dataDirectory,createHash('sha256').update(key).digest('hex'))

    const spare=badPortAttempt===0?this.takeSpareHost():undefined
    const workerNonce=spare?.nonce??randomUUID()
    const launchedAfterFileTime=spare?.launchedAfterFileTime??windowsFileTime(Date.now()-200)
    const child=spare?.child??spawn(join(this.options.runtimeDirectory,process.platform==='win32'?'node.exe':'node'),[join(this.options.runtimeDirectory,'host.mjs'),'--neuprose-worker',workerNonce],{shell:false,windowsHide:true,stdio:['pipe','pipe','pipe'],env})
    const pending: RpcPending = new Map()
    let buffer='',stderr=''
    const write=(frame:unknown)=>{if(!child.stdin.writable)throw new RuntimeError('HOST_UNAVAILABLE','Runtime transport closed');child.stdin.write(`${JSON.stringify(frame)}\n`)}
    const worker:Worker={child,target,usageModel,accountSession:provider.protocol==='deepseek-account'?provider.accountSession:undefined,sessionId:target.sessionId??(existing?.target.segmentId===target.segmentId?existing.sessionId:undefined)??randomUUID(),tools:toolTable,resumed:false,children:new Map(),childSignals:new Map(),blockedChildren:new Set(),readyChildren:new Set(),stoppedChildren:new Set(),childCancellationTasks:new Map(),toolArguments:new RuntimeToolArgumentStreams(),streamSequences:new Map(),streamAttempts:new Map(),providerDigest,toolDigest,reservations:1,historyOnly,redact,ready:Promise.resolve(),request:runtimeRequester(write,pending)}
    // Usage reporting filters model names. Input capability follows the actual endpoint.
    worker.attachmentVision = provider.vision === true || provider.protocol === 'deepseek-account'
    const fail=(error:Error)=>{
      for(const waiter of pending.values())waiter.reject(error);pending.clear()
      if(worker.retiring)return
      worker.retiring=true
      worker.active?.abort.abort()
      this.abandonToolArguments(worker)
      const retirement=(async()=>{
        let cleanupUnknown=false
        try{await this.closeWorker(worker)}catch{cleanupUnknown=true}
        if(worker.active)await this.settleFailedWorker(worker,'interrupted',{code:'HOST_UNAVAILABLE',message:error.message},cleanupUnknown)
        if(!cleanupUnknown&&this.workers.get(key)===worker)this.workers.delete(key)
        this.capacityChanged()
      })().catch(()=>{this.capacityChanged()})
      worker.retirementTask=retirement;this.terminalSettlements.add(retirement)
      void retirement.finally(()=>this.terminalSettlements.delete(retirement))
    }
    child.stderr.on('data',chunk=>{stderr=(stderr+String(chunk)).slice(-8192)})
    child.stdin.on('error',()=>fail(new RuntimeError('HOST_UNAVAILABLE','Runtime input transport closed')))
    child.on('error',()=>fail(new RuntimeError('HOST_UNAVAILABLE','Unable to launch the packaged Node runtime')))
    child.on('exit',code=>fail(new RuntimeError('HOST_UNAVAILABLE',`DSH worker exited (${code ?? 'signal'})${stderr ? '; see local runtime diagnostics' : ''}`)))
    child.stdout.setEncoding('utf8')
    child.stdout.on('data',chunk=>{
      buffer+=chunk
      if(Buffer.byteLength(buffer)>8*1024*1024){child.kill();fail(new RuntimeError('PAYLOAD_LIMIT','Runtime frame exceeds product limit'));return}
      for(;;){const end=buffer.indexOf('\n');if(end<0)break;const line=buffer.slice(0,end);buffer=buffer.slice(end+1);if(!line.trim())continue
        let frame:any;try{frame=JSON.parse(line)}catch{fail(new RuntimeError('PROTOCOL_MISMATCH','Invalid runtime protocol frame'));continue}
        if(frame.method&&frame.id!==undefined){void this.reverse(worker,frame.method,frame.params).then(result=>{try{write({jsonrpc:'2.0',id:frame.id,result})}catch{ }},error=>{try{write({jsonrpc:'2.0',id:frame.id,error:{code:-32603,message:reverseRpcErrorMessage(error,worker.redact)}})}catch{ }});continue}
        if (frame.id !== undefined) {
          const waiter = pending.get(String(frame.id))
          if (!waiter) continue
          pending.delete(String(frame.id))
          if (frame.error) {
            const message = worker.redact(String(frame.error.message))
            const code = /initialize timed out.*dsh profile/i.test(message) ? 'WORKER_REQUEST_TIMEOUT' : 'PROVIDER_FAILURE'
            waiter.reject(new RuntimeError(code, message))
          } else waiter.resolve(frame.result)
          continue
        }
        if(frame.method)void this.notification(worker,frame.method,frame.params).catch(async error=>{
          const message=worker.redact(error instanceof Error?error.message:'Runtime notification handling failed')
          try{await this.settleFailedWorker(worker,'failed',{code:'RUNTIME_FAILED',message})}catch{

            if(worker.active){worker.active=undefined;this.capacityChanged()}
          }
        })
      }
    })
    this.workers.set(key,worker)
    registered?.()
    const startup: Partial<Record<WorkerPhase, number>> = {}
    worker.startup = startup
    const mark = (phase: WorkerPhase, since: number) => {
      startup[phase] = performance.now() - since
      control?.mark(phase, startup[phase]!)
    }
    const initializing=performance.now()
    worker.ready=(async()=>{
      if(process.platform==='win32'&&child.pid){
        const ownership=new WindowsRuntimeWorkerOwnership({runtimeDirectory:this.options.runtimeDirectory,dataDirectory:workerDataDirectory,rootPid:child.pid,parentPid:process.pid,nonce:workerNonce,launchedAfterFileTime})
        worker.ownership=ownership
        try { await ownership.capture() } finally { mark('ownershipBeforeMs', initializing) }
      }
      const rpcStart = performance.now()
      const initialized=await worker.request('host.initialize',{dataDirectory:workerDataDirectory,provider,readOnly:historyOnly,selectionOnly,writableRoots,...(researchSourcesOnly?{researchSourcesOnly:true}:{}),...(maxActiveSubagents!==undefined?{maxActiveSubagents}:{}),...(commandMode?{commandMode}:{}),tools:tools.map(({name,description,inputSchema,effect,childAccess,imageOutput,sandboxRunner})=>({name,description,inputSchema,effect,childAccess,imageOutput,...(sandboxRunner?{sandboxRunner}:{})})),systemPrompt:tools.length === 1 && tools[0]?.name === 'folder_read_selected'
        ? 'You answer questions using only the files selected for this read-only conversation. Read the relevant sources and cite their relative paths. Explain when the selected material does not support an answer.'
        : researchSourcesOnly ? (systemPrompt ?? '') + '\nFor this research task, use only the listed host tools and this run’s issued preview images. Local file browsing, scripts and commands are unavailable.' : systemPrompt},{signal}).finally(() => mark('hostInitializeMs', rpcStart))
      if (worker.ownership) {
        const started = performance.now()
        try { await worker.ownership.capture() } finally { mark('ownershipAfterMs', started) }
      }
      worker.readyAt = performance.now()
      return initialized
    })()
    try{
      try{await this.waitForWorker(worker.ready,run,signal)}finally{control?.mark('initializeMs',performance.now()-initializing)}
      if(!historyOnly&&isFetchBadBridgePort(workerDataDirectory)&&badPortAttempt<4){

        await this.waitForWorker(this.retireWorker(key,worker),run,signal)
        return this.createWorker(target,historyOnly,run,badPortAttempt+1,signal,control)
      }
      return worker
    }catch(error){

      void this.retireWorker(key,worker).catch(()=>{})
      throw error
    }
  }
  private async settleFailedWorker(worker:Worker,reason:'failed'|'interrupted',error:{code:string;message:string},cleanupUnknown=false):Promise<void>{
    const active=worker.active
    if(!active)return
    if(active.settling)return active.settling
    active.abort.abort()
    this.abandonToolArguments(worker)
    try{active.emit('error',error)}catch{ }

    active.settling=(async()=>{
      let state:'revoked'|'unknown'='unknown'
      try{state=(await waitForRuntime(this.options.settleFailure?.(active.run,reason),{timeoutMs:STOP_TIMEOUT_MS}))?.state??([...worker.tools.values()].some(tool=>tool.effect==='write')?'unknown':'revoked')}catch{ }
      if(cleanupUnknown)state='unknown'
      try{
        if(!cleanupUnknown)this.completeUsageSessions(worker,new Set([worker.sessionId,...worker.children.keys()]),reason)
      }finally{
        try{
          if(worker.active===active&&!this.cancelledRuns.has(active.run.runId))active.emit('status',{status:state==='revoked'?reason:'unknown'})
        }finally{
          if(worker.active===active)worker.active=undefined
          this.capacityChanged()
        }
      }
    })()
    this.terminalSettlements.add(active.settling)
    try{await active.settling}finally{this.terminalSettlements.delete(active.settling)}
  }
  private ownsChild(worker:Worker,sessionId:string):boolean{
    if(sessionId===worker.sessionId)return false
    const seen=new Set<string>()
    for(let current=sessionId;current&&!seen.has(current);){
      seen.add(current)
      const parent=worker.children?.get(current)
      if(parent===worker.sessionId)return true
      if(!parent)return false
      current=parent
    }
    return false
  }
  private sessionSignal(worker:Worker,sessionId:string):AbortSignal{
    const active=worker.active
    if(!active||active.abort.signal.aborted)throw new RuntimeError('CAPABILITY_DENIED','No active document run')
    if(sessionId===worker.sessionId)return active.abort.signal
    if(!this.ownsChild(worker,sessionId)||worker.blockedChildren?.has(sessionId))throw new RuntimeError('CAPABILITY_DENIED','The child session is not admitted by this run')
    worker.childSignals??=new Map()
    let controller=worker.childSignals.get(sessionId)
    if(!controller){controller=new AbortController();worker.childSignals.set(sessionId,controller)}
    return AbortSignal.any([active.abort.signal,controller.signal])
  }
  private childSubtree(worker:Worker,childSessionId:string):Set<string>{
    const ids=new Set([childSessionId])
    for(let changed=true;changed;){changed=false;for(const[id,parent]of worker.children)if(ids.has(parent)&&!ids.has(id)){ids.add(id);changed=true}}
    return ids
  }
  private abandonToolArguments(worker:Worker,sessionIds?:ReadonlySet<string>):void{
    this.clearChildPreparing(worker,sessionIds)
    if(!worker.active||!worker.toolArguments)return
    const streams=new Set(worker.toolArguments.snapshot().filter(item=>!sessionIds||sessionIds.has(item.sessionId)).map(item=>item.streamMessageId))
    for(const stream of streams)for(const event of worker.toolArguments.settle(stream,'abandoned'))worker.active.emit('tool-arguments',event)
    if(sessionIds)worker.toolArguments.clearSessions(sessionIds);else worker.toolArguments.clear()
  }
  private completeUsageSessions(worker:Worker,sessionIds:ReadonlySet<string>,outcome:string):void{
    const run=worker.active?.run
    if(run)this.usageLedger.completeSessions(run.options?.budgetGroupId??run.runId,run.runId,sessionIds,outcome)
  }
  private closeChildAdmission(worker:Worker,ids:ReadonlySet<string>):void{
    for(const id of ids){worker.blockedChildren.add(id);worker.idleChildren?.delete(id);let controller=worker.childSignals.get(id);if(!controller){controller=new AbortController();worker.childSignals.set(id,controller)}controller.abort()}
    this.abandonToolArguments(worker,ids)
    const run=worker.active?.run
    for(const[id,item]of this.interactions)if(item.runId===run?.runId&&ids.has(item.request.sessionId))this.consumeInteraction(id,'invalidated',item.kind==='approval'?{outcome:'cancelled'}:{cancelled:true})
    if(run&&!worker.active!.abort.signal.aborted&&!([...this.interactions.values()].some(item=>item.runId===run.runId)))worker.active!.emit('status',{status:'running'})
  }
  private childProfile(worker:Worker,childSessionId:string):ChildProfile{
    worker.childProfiles??=new Map()
    let profile=worker.childProfiles.get(childSessionId)
    if(!profile){profile={toolCalls:new Map(),toolOrder:[],toolEntries:new Map()};worker.childProfiles.set(childSessionId,profile)}
    return profile
  }
  private recordChildTool(
    worker: Worker,
    childSessionId: string,
    toolCallId: string,
    toolName: string,
    patch: Partial<Omit<ChildToolEntry, 'toolCallId' | 'toolName'>>,
  ): void {
    const profile = this.childProfile(worker, childSessionId)
    profile.toolCalls ??= new Map()
    profile.toolOrder ??= []
    profile.toolEntries ??= new Map()
    profile.toolCalls.set(toolCallId, toolName)
    let entry = profile.toolEntries.get(toolCallId)
    if (!entry) {
      entry = { toolCallId, toolName, phase: patch.phase ?? 'running' }
      profile.toolEntries.set(toolCallId, entry)
      profile.toolOrder.push(toolCallId)
      while (profile.toolOrder.length > 32) {
        const dropped = profile.toolOrder.shift()
        if (dropped) profile.toolEntries.delete(dropped)
      }
    } else if (toolName) {
      entry.toolName = toolName
    }
    if (patch.phase) entry.phase = patch.phase
    if (patch.argsSummary !== undefined) entry.argsSummary = patch.argsSummary
    if (patch.resultSummary !== undefined) entry.resultSummary = patch.resultSummary
    if (patch.error !== undefined) entry.error = patch.error
    if (patch.startedAt !== undefined && !entry.startedAt) entry.startedAt = patch.startedAt
    if (patch.endedAt !== undefined) entry.endedAt = patch.endedAt
  }
  private clearChildPreparing(worker: Worker, sessionIds?: ReadonlySet<string>): void {
    for (const [sessionId, pending] of worker.childPreparing ?? []) {
      if (sessionIds && !sessionIds.has(sessionId)) continue
      if (pending.timer) clearTimeout(pending.timer)
      worker.childPreparing?.delete(sessionId)
    }
  }
  private flushChildPreparing(worker: Worker, sessionId: string): boolean {
    const pending = worker.childPreparing?.get(sessionId)
    if (!pending) return false
    if (pending.timer) clearTimeout(pending.timer)
    worker.childPreparing?.delete(sessionId)
    if (!worker.active || worker.active.abort.signal.aborted || worker.blockedChildren.has(sessionId)) return false
    const entries = this.childProfile(worker, sessionId).toolEntries
    const streams = worker.toolArguments.snapshot()
    let changed = false
    for (const identity of pending.calls.values()) {
      const entry = entries?.get(identity.toolCallId)
      if (!entry || entry.phase !== 'preparing' || entry.toolName === nativeScenePageTool) continue
      const stream = streams.find((item) =>
        item.runId === identity.runId && item.sessionId === identity.sessionId &&
        item.streamMessageId === identity.streamMessageId && item.attemptId === identity.attemptId &&
        item.toolCallId === identity.toolCallId && item.blockIndex === identity.blockIndex,
      )
      const summary = stream && summarizeText(stream.argumentsText, 180)
      if (summary && entry.argsSummary !== summary) {
        entry.argsSummary = summary
        changed = true
      }
    }
    return changed
  }
  private publishChildPreparing(worker: Worker, sessionId: string): void {
    if (!this.flushChildPreparing(worker, sessionId)) return
    const status = this.childStatusForEmit(worker, sessionId)
    this.emitChildTask(worker, sessionId, status, { cancellable: status === 'running' && worker.readyChildren.has(sessionId) })
  }
  private queueChildPreparing(worker: Worker, sessionId: string, event: RuntimeToolArgumentEvent, toolName: string): void {
    const active = worker.active
    if (!active) return
    const previous = this.childProfile(worker, sessionId).toolEntries?.get(event.toolCallId)
    if (worker.stoppedChildren.has(sessionId) ||
      (previous && (previous.phase !== 'preparing' || worker.idleChildren?.has(sessionId)))) return
    const first = !previous || previous.toolName !== toolName
    const woken = worker.idleChildren?.delete(sessionId) === true
    if (first) this.recordChildTool(worker, sessionId, event.toolCallId, toolName, { phase: 'preparing', startedAt: new Date().toISOString() })
    worker.childPreparing ??= new Map()
    let pending = worker.childPreparing.get(sessionId)
    if (!pending) {
      pending = { calls: new Map() }
      worker.childPreparing.set(sessionId, pending)
    }
    pending.calls.set(event.toolCallId, {
      runId: event.runId, sessionId: event.sessionId, streamMessageId: event.streamMessageId,
      attemptId: event.attemptId, toolCallId: event.toolCallId, blockIndex: event.blockIndex,
    })
    if (first || woken || event.kind === 'complete') {
      const changed = this.flushChildPreparing(worker, sessionId)
      if (first || woken || changed) this.emitChildTask(worker, sessionId, 'running', { cancellable: worker.readyChildren.has(sessionId) })
    } else if (!pending.timer) {
      pending.timer = setTimeout(() => {
        if (worker.active !== active) {
          this.clearChildPreparing(worker, new Set([sessionId]))
          return
        }
        this.publishChildPreparing(worker, sessionId)
      }, 150)
      pending.timer.unref?.()
    }
  }
  private childToolSnapshot(profile: ChildProfile): AgentToolCallItem[] | undefined {
    if (!profile.toolOrder?.length || !profile.toolEntries) return undefined
    const items: AgentToolCallItem[] = []
    for (const id of profile.toolOrder) {
      const entry = profile.toolEntries.get(id)
      if (entry) items.push({ ...entry })
    }
    return items.length ? items : undefined
  }
  private childStatusForEmit(worker: Worker, childSessionId: string): string {
    if (worker.stoppedChildren.has(childSessionId)) return 'cancelled'
    if (worker.blockedChildren.has(childSessionId)) return 'cancelling'
    if (worker.idleChildren?.has(childSessionId)) return 'completed'
    return 'running'
  }
  private emitChildTask(worker:Worker,childSessionId:string,status:string,overrides:Partial<{cancellable:boolean;detail:string;progressText:string;error:string;lastTurnCompleted:boolean;finalSummary:string}>={}){
    const active=worker.active;if(!active)return
    this.flushChildPreparing(worker,childSessionId)
    const profile=this.childProfile(worker,childSessionId)
    const parentId=worker.children.get(childSessionId)

    const title=profile.title||profile.role||summarizeText(profile.goal??'',48)||childSessionId
    const goal=profile.goal
    const progressText=overrides.progressText??profile.progressText
    const detail=overrides.detail??progressText??goal
    const errorText=overrides.error??profile.error
    const finalSummary=overrides.finalSummary??profile.finalSummary
    const lastTurnCompleted=overrides.lastTurnCompleted??profile.lastTurnCompleted
    const toolCalls=this.childToolSnapshot(profile)
    active.emit('task',{
      taskId:childSessionId,
      childSessionId,
      parentTaskId:parentId===worker.sessionId?active.run.runId:parentId,
      title,
      ...(profile.role?{role:profile.role}:{}),
      ...(goal?{goal}:{}),
      ...(progressText?{progressText}:{}),
      ...(errorText?{error:errorText}:{}),
      ...(detail?{detail}:{}),
      ...(profile.startedAt?{startedAt:profile.startedAt}:{}),
      ...(profile.endedAt?{endedAt:profile.endedAt}:{}),
      ...(profile.activeTurnStartedAt?{activeTurnStartedAt:profile.activeTurnStartedAt}:{}),
      ...(lastTurnCompleted!==undefined?{lastTurnCompleted}:{}),
      ...(finalSummary?{finalSummary}:{}),
      ...(profile.tokenUsage?{tokenUsage:{...profile.tokenUsage}}:{}),
      ...(toolCalls?{toolCalls}:{}),
      status,
      cancellable:overrides.cancellable??false,
      receiptIds:[]
    })
  }
  private settleChildTools(profile: ChildProfile, reason: string, endedAt: string): void {
    if (!profile.toolEntries) return
    for (const entry of profile.toolEntries.values()) {
      if (entry.phase === 'preparing' || entry.phase === 'running') {
        entry.phase = 'failed'
        entry.error = reason
        entry.endedAt ??= endedAt
      }
    }
  }
  private confirmStoppedChildren(worker:Worker,ids:readonly string[]):void{
    const active=worker.active;if(!active)return
    const endedAt=new Date().toISOString()
    for(const id of ids){
      if(!this.ownsChild(worker,id)||!worker.blockedChildren.has(id)||worker.stoppedChildren.has(id))continue
      worker.stoppedChildren.add(id);worker.readyChildren.delete(id);worker.idleChildren?.delete(id)
      const profile=this.childProfile(worker,id)
      this.settleChildTools(profile,'已停止',endedAt)
      profile.progressText='已停止'
      profile.endedAt=endedAt
      profile.activeTurnStartedAt=undefined
      profile.lastTurnCompleted=false
      this.emitChildTask(worker,id,'cancelled',{cancellable:false,progressText:'已停止',lastTurnCompleted:false})
    }
    this.completeUsageSessions(worker,new Set(ids),'cancelled')
  }
  private recordUsage(worker:Worker,notification:any):boolean{
    if(notification?.method!=='app/usage')return false
    const sample=notification.params
    const active=worker.active
    const run=active&&active.run.runId===sample?.runId?active.run:worker.lastRun?.runId===sample?.runId?worker.lastRun:undefined
    if(!run||notification.runId!==run.runId||sample.rootSessionId!==worker.sessionId||(sample.sessionId!==worker.sessionId&&!this.ownsChild(worker,sample.sessionId)))return true
    const emit=active&&active.run.runId===run.runId?active.emit:worker.lastEmit
    try{
      const groupId=run.options?.budgetGroupId??run.runId
      const accepted=this.usageLedger.report({groupId,runId:run.runId,rootSessionId:worker.sessionId,sessionId:sample.sessionId,requestId:sample.requestId,revision:sample.revision,complete:sample.complete,...(sample.usage!==undefined?{usage:sample.usage}:{}),...(typeof sample.outcome==='string'?{outcome:sample.outcome}:{}),...(typeof sample.assistantAttemptId==='string'?{assistantAttemptId:sample.assistantAttemptId}:{})})
      if(accepted){
        emit?.('usage',{kind:'sdk-usage',requestId:sample.requestId,sessionId:sample.sessionId,...this.usageLedger.summary(run),billing:'unknown'})
        if(sample.sessionId!==worker.sessionId&&this.ownsChild(worker,sample.sessionId)&&active&&active.run.runId===run.runId){
          const profile=this.childProfile(worker,sample.sessionId)
          const childUsage=this.usageLedger.sessionSummary(groupId,run.runId,sample.sessionId)
          if(childUsage){
            profile.tokenUsage=childUsage
            const status=this.childStatusForEmit(worker,sample.sessionId)
            this.emitChildTask(worker,sample.sessionId,status,{cancellable:status==='running'&&worker.readyChildren.has(sample.sessionId)})
          }
        }
      }
    }catch{if(worker.active&&!this.closing)worker.active.emit('error',{code:'USAGE_REPORT_REJECTED',message:'SDK usage did not match its admitted request identity or token fields'})}
    return true
  }
  private async reverse(worker:Worker,method:string,params:any):Promise<unknown>{
    if (method === 'app/deepseek-account.resolve' || method === 'app/deepseek-account.reject') {
      const session = worker.accountSession
      const account = this.options.deepseekAccount
      if (!session || !account || worker.historyOnly || worker.retiring)
        throw new RuntimeError('CAPABILITY_DENIED', 'No DeepSeek account bound to this runtime')
      if (method === 'app/deepseek-account.resolve') return { token: await account.getToken(session) }
      if (typeof params?.token !== 'string' || !params.token || params.token.length > 16384)
        throw new RuntimeError('INVALID_ARGUMENT', 'Invalid DeepSeek account rejection')
      await account.rejectToken(session, params.token)
      return { accepted: true }
    }
    const active=worker.active
    if(!active||active.abort.signal.aborted)throw new RuntimeError('CAPABILITY_DENIED','No active document run')
    if (method === 'app/attachment.read') {
      if (params?.runId !== active.run.runId || params.sessionId !== worker.sessionId ||
          typeof params.referenceId !== 'string' || !active.attachments?.readImage)
        throw new RuntimeError('CAPABILITY_DENIED', 'Invalid attachment request')
      const image = await active.attachments.readImage(params.referenceId)
      if (active.abort.signal.aborted || worker.active !== active) throw cancelledStart()
      return image ?? null
    }
    if(method==='app/budget.reserve'){
      if (active.attachments?.canDisclose?.() === false)
        throw new RuntimeError('CAPABILITY_DENIED', 'Attachment access was revoked before dispatch')
      if(params.runId!==active.run.runId||params.rootSessionId!==worker.sessionId||typeof params.attemptId!=='string'||!params.attemptId)throw new RuntimeError('CAPABILITY_DENIED','Model budget ownership mismatch')
      this.sessionSignal(worker,params.sessionId)
      const group=active.run.options?.budgetGroupId??active.run.runId
      const budget=this.options.controlStore?.getControl<{attemptIds:string[]}>('model-request-budgets',group)??this.modelBudgets.get(group)??{attemptIds:[]}
      if(!budget.attemptIds.includes(params.attemptId)){
        if(budget.attemptIds.length>=(this.options.maxModelRequests??128))throw new RuntimeError('BUDGET_EXCEEDED','The shared parent, subagent and workflow model-request budget is exhausted')
        budget.attemptIds.push(params.attemptId)
        if(this.options.controlStore)this.options.controlStore.putControl('model-request-budgets',group,budget)
        else this.modelBudgets.set(group,budget)
      }
      this.usageLedger.register({groupId:group,runId:active.run.runId,rootSessionId:worker.sessionId,sessionId:params.sessionId,requestId:params.attemptId,
        ...(worker.usageModel ? { model: worker.usageModel } : {}),...(typeof params.purpose==='string'?{purpose:params.purpose}:{}),...(typeof params.assistantAttemptId==='string'?{assistantAttemptId:params.assistantAttemptId}:{})})
      active.emit('usage',{attemptId:params.attemptId,category:params.purpose??'conversation',modelRequests:budget.attemptIds.length,tokenUsage:'unknown-until-provider-reports',billing:'unknown'})
      return{reserved:true,attemptId:params.attemptId}
    }
    if(method==='app/tool.execute'){
      if(params.runId!==active.run.runId||params.rootSessionId!==worker.sessionId||typeof params.toolCallId!=='string'||!params.toolCallId||params.toolCallId.includes('\0'))throw new RuntimeError('CAPABILITY_DENIED','Tool ownership mismatch')
      const signal=this.sessionSignal(worker,params.sessionId)
      if(params.imageChunk!==undefined){
        const chunk=params.imageChunk,transfer=typeof chunk?.id==='string'?this.imageTransfers.get(chunk.id):undefined
        if(!transfer||params.name!==transfer.toolName||transfer.runId!==params.runId||transfer.rootSessionId!==params.rootSessionId||transfer.sessionId!==params.sessionId||transfer.toolCallId!==params.toolCallId||!transfer.isActive()||signal.aborted||transfer.awaitingConfirmation||chunk.offset!==transfer.offset){
          throw new RuntimeError('CAPABILITY_DENIED','Page image transfer is unavailable')
        }
        const end=Math.min(transfer.offset+pageImageChunkBytes,transfer.data.length)
        const data=transfer.data.subarray(transfer.offset,end).toString('base64')
        transfer.offset=end
        const done=end===transfer.size
        if(done){transfer.awaitingConfirmation=true;transfer.data.fill(0);transfer.data=Buffer.alloc(0)}
        return{data,done}
      }
      if(params.imageDelivered!==undefined){
        const receipt=params.imageDelivered,transfer=typeof receipt?.id==='string'?this.imageTransfers.get(receipt.id):undefined
        if(!transfer||params.name!==transfer.toolName||transfer.runId!==params.runId||transfer.rootSessionId!==params.rootSessionId||transfer.sessionId!==params.sessionId||transfer.toolCallId!==params.toolCallId||!transfer.isActive()||signal.aborted||!transfer.awaitingConfirmation)throw new RuntimeError('CAPABILITY_DENIED','Page image delivery is unavailable')

        transfer.awaitingConfirmation=false
        try{
          const outcome=transfer.onDelivered?.() as unknown
          if(outcome&&typeof outcome==='object'&&typeof (outcome as {then?:unknown}).then==='function')throw new RuntimeError('INVALID_ARGUMENT','Image delivery callback must be synchronous')
          if(!transfer.isActive()||signal.aborted)throw new RuntimeError('CANCELLED','The image request has stopped')
          if(transfer.toolName===docsFormatImageTool)active.emit('task',{kind:'format-image-delivered',toolCallId:transfer.toolCallId,label:transfer.label})
          return{delivered:true}
        }catch(error){
          throw new RuntimeError(error instanceof RuntimeError&&error.code==='CANCELLED'?'CANCELLED':'HOST_OPERATION_FAILED','Page image delivery failed')
        }finally{transfer.dispose()}
      }
      const tool=worker.tools.get(params.name)
      if(!tool)throw new RuntimeError('CAPABILITY_UNSUPPORTED','Document tool is unavailable')

      if((tool.effect==='write'||tool.name===nativeScenePageTool)&&params.sessionId!==worker.sessionId&&!isPageProposal(tool))throw new RuntimeError('CAPABILITY_DENIED','Only the root coordinator can publish')
      if(params.resolveRunner===true){
        if(!tool.sandboxRunner||!tool.resolveSandboxRunner)throw new RuntimeError('CAPABILITY_DENIED','Tool has no sandbox runner')
        const resolveSignal=this.sessionSignal(worker,params.sessionId)
        const resolveContext:RuntimeToolContext={...worker.target,projectWorkspaceId:active.run.scope.projectWorkspaceId,scope:active.run.scope,runId:active.run.runId,sessionId:params.sessionId,rootSessionId:worker.sessionId,actor:params.sessionId===worker.sessionId?'root-coordinator':'subagent',toolCallId:params.toolCallId,signal:resolveSignal,options:active.run.options,isActiveChild:()=>false,resolveActiveChild:async()=>{throw new RuntimeError('CAPABILITY_DENIED','Not available while resolving a runner')}}
        const bound=tool.sandboxRunner
        const resolved=await tool.resolveSandboxRunner(resolveContext)
        if(resolveSignal.aborted||worker.active!==active)throw new RuntimeError('CANCELLED','The tool call has stopped')
        if(!resolved||resolved.kind!==bound.kind||resolved.toolId!==bound.toolId||resolved.sha256!==bound.sha256||resolved.scriptPath!==bound.scriptPath||resolved.entryRuntime!==bound.entryRuntime)
          throw new RuntimeError('CAPABILITY_DENIED','The registered script changed during the active turn; refresh the tool catalog before running it')
        return resolved
      }
      if(!params.input||typeof params.input!=='object'||Array.isArray(params.input))throw new RuntimeError('INVALID_ARGUMENT','Tool arguments must be an object')

      if(params.sessionId!==worker.sessionId&&this.ownsChild(worker,params.sessionId)&&worker.admittedChildren?.has(params.sessionId)&&!worker.blockedChildren.has(params.sessionId)&&!worker.stoppedChildren.has(params.sessionId)){
        worker.readyChildren.add(params.sessionId);worker.idleChildren?.delete(params.sessionId)
      }
      const admittedScope={...active.run.scope},admittedRunId=active.run.runId,admittedSessionId=worker.sessionId,toolSessionId=params.sessionId,questionIds=new Set<string>()
      let toolOpen=true
      const isActiveSession=()=>!signal.aborted&&worker.active===active&&this.workers.get(scopeKey(admittedScope))===worker&&active.run.runId===admittedRunId&&worker.sessionId===admittedSessionId&&sameRunScope(active.run.scope,admittedScope)&&sameRunScope(worker.target,admittedScope)
      const isActiveTool=()=>toolOpen&&isActiveSession()
      const isActiveRootTool=()=>isActiveTool()&&toolSessionId===admittedSessionId

      const isActiveChild=(sessionId:string)=>isActiveTool()&&typeof sessionId==='string'&&this.ownsChild(worker,sessionId)&&(worker.readyChildren.has(sessionId)||Boolean(worker.idleChildren?.has(sessionId)))&&!worker.blockedChildren.has(sessionId)&&!worker.stoppedChildren.has(sessionId)&&!worker.childSignals.get(sessionId)?.signal.aborted
      // A batch of page assignments shares one in-flight roster lookup. Never
      // cache across calls or polling attempts, and recheck liveness below.
      type TeamRoster = {members?:Array<{name?:unknown;sessionId?:unknown;status?:unknown}>}
      let inspecting: Promise<TeamRoster> | undefined
      const activeTeamMembers=async()=>{
        if(!isActiveRootTool())throw new RuntimeError('CAPABILITY_DENIED','Only the active root can inspect teammates')
        inspecting ??= worker.request('app/team.inspect',{sessionId:admittedSessionId,runId:admittedRunId})
          .finally(()=>{ inspecting=undefined }) as Promise<TeamRoster>
        const team=await inspecting
        if(!isActiveRootTool())throw new RuntimeError('CANCELLED','The root tool call has stopped')
        const members=Array.isArray(team.members)?team.members:[]
        const active=members.filter(member=>typeof member.name==='string'&&member.name.length>0&&typeof member.sessionId==='string'&&member.status!=='stopped'&&member.status!=='terminated'&&member.status!=='killed'&&isActiveChild(member.sessionId))
        return {members,active}
      }
      const listActiveChildren=async():Promise<string[]>=>{
        const {active}=await activeTeamMembers()
        if(!isActiveRootTool())throw new RuntimeError('CANCELLED','The root tool call has stopped')
        return [...new Set(active.map((m)=>m.name as string))]
      }
      const resolveActiveChild=async(target:string):Promise<string|undefined>=>{
        if(!isActiveRootTool()||typeof target!=='string'||!target||target.length>256)throw new RuntimeError('CAPABILITY_DENIED','Only the active root can resolve a teammate')
        const {members,active}=await activeTeamMembers()
        if(!isActiveRootTool())throw new RuntimeError('CANCELLED','The root tool call has stopped')
        const matches=active.filter(member=>member.name===target)
        if(matches.length>1 && tool.name===nativeScenePageTool)
          throw new RuntimeError('CAPABILITY_DENIED','Choose a unique active teammate name')
        if(matches.length)return matches[matches.length-1]!.sessionId as string

        const redactName=(name:string)=>worker.redact(name.replace(/-----BEGIN [A-Z0-9 ]*PRIVATE KEY-----[\s\S]*/gi,'[redacted]'))
        console.warn('[dsh-adapter] resolveActiveChild miss',{
          target:redactName(target),
          members:members.map(m=>({
            name:typeof m.name==='string'?redactName(m.name):undefined,
            status:typeof m.status==='string'&&['running','inactive','stopped','terminated','killed','failed'].includes(m.status)?m.status:undefined,
            active:typeof m.sessionId==='string'?isActiveChild(m.sessionId):false,
          })),
        })
        return undefined
      }
      const closeTool=()=>{if(!toolOpen)return;toolOpen=false;const hadQuestions=questionIds.size>0;for(const id of questionIds)this.consumeInteraction(id,'invalidated',{cancelled:true,reason:'invalidated'});if(hadQuestions)this.emitInteractionStatus(worker,active)}
      const askUser=async(question:RuntimeHostQuestion):Promise<RuntimeHostQuestionResult>=>{
        if(!isActiveRootTool())throw new RuntimeError('CAPABILITY_DENIED','Only the active root coordinator may request host interaction')
        const timeout=question?.expiresInMs===undefined?defaultHostQuestionTimeout:question.expiresInMs
        if(typeof question?.prompt!=='string'||!question.prompt.trim()||(question.options!==undefined&&(!Array.isArray(question.options)||question.options.some(option=>typeof option!=='string'||!option.trim())))||!Number.isSafeInteger(timeout)||timeout<1||timeout>maxHostQuestionTimeout)throw new RuntimeError('INVALID_ARGUMENT','Invalid host question or expiration')
        return new Promise<RuntimeHostQuestionResult>((resolve,reject)=>{
          const interactionId=randomUUID(),expiresAt=Date.now()+timeout
          const hostKind=question.kind==='approval'?'approval':'question'
          const projection:RuntimeInteractionProjection={interactionId,runId:admittedRunId,sessionId:admittedSessionId,kind:hostKind,prompt:question.prompt,...(question.options?{options:[...question.options]}:{}),...(Array.isArray(question.questions)&&question.questions.length?{questions:question.questions}:{}),expiresAt:new Date(expiresAt).toISOString()}
          const invalidate=()=>this.consumeInteraction(interactionId,'invalidated',{cancelled:true,reason:'invalidated'})
          const entry:PendingInteraction={runId:admittedRunId,scopeKey:scopeKey(admittedScope),conversationWorkspaceId:conversationWorkspaceKey(admittedScope),kind:hostKind,source:'host',isActive:isActiveRootTool,request:{sessionId:admittedSessionId},projection,expiresAt,resolve:value=>resolve(value as RuntimeHostQuestionResult),cleanup:()=>{signal.removeEventListener('abort',invalidate);questionIds.delete(interactionId)},timer:setTimeout(()=>{this.consumeInteraction(interactionId,'expired',{cancelled:true,reason:'expired'});this.emitInteractionStatus(worker,active)},timeout)}
          questionIds.add(interactionId);this.interactions.set(interactionId,entry);signal.addEventListener('abort',invalidate,{once:true})
          try{active.emit('interaction',projection);if(this.interactions.has(interactionId))active.emit('status',{status:'waiting_user'})}catch(error){this.consumeInteraction(interactionId,'invalidated',{cancelled:true,reason:'invalidated'});reject(error)}
        })
      }
      const context:RuntimeToolContext={...worker.target,projectWorkspaceId:active.run.scope.projectWorkspaceId,scope:active.run.scope,runId:active.run.runId,sessionId:params.sessionId,rootSessionId:worker.sessionId,actor:params.sessionId===worker.sessionId?'root-coordinator':'subagent',toolCallId:params.toolCallId,signal,options:active.run.options,askUser,isActiveChild,resolveActiveChild,listActiveChildren}
      const pageCall = isPageProposal(tool) || tool.name==='ppt_assemble_scene_pages' ||
        tool.name==='image2ppt_control' || tool.name===pageImageTool
      const identity = {
        toolName:tool.name,toolCallId:params.toolCallId,
        ...(pageCall ? {
          actor:context.actor,
          ...(context.actor==='subagent'?{childSessionId:toolSessionId}:{}),
          ...Object.fromEntries(['planId','slideId','pageId'].flatMap(key=>{
            const value=params.input[key]
            return pageIdentifier(value)?[[key,value]]:[]
          })),
        } : {}),
      }
      // The SDK's tool/call often contains the entire slide and may arrive
      // before or after reverse RPC. Only project the admitted host call.
      const projectPage = (phase: 'running' | 'done' | 'failed', result?: unknown) => {
        if (tool.name !== nativeScenePageTool || context.actor !== 'subagent' || !isActiveSession()) return
        const now = new Date().toISOString()
        this.recordChildTool(worker, toolSessionId, params.toolCallId, tool.name, {
          phase, argsSummary: scenePageSummary(params.input),
          ...(phase === 'running' ? { startedAt: now } : { endedAt: now }),
          ...(phase === 'done' ? { resultSummary: stagedPageSummary(result) } : {}),
        })
        const status = this.childStatusForEmit(worker, toolSessionId)
        this.emitChildTask(worker, toolSessionId, status, { cancellable: status === 'running' && worker.readyChildren.has(toolSessionId) })
      }
      active.emit('tool',{stage:'started',...identity})
      projectPage('running')
      try{
        const result=await tool.execute(params.input,context)
        if(!isActiveTool())throw new RuntimeError('CANCELLED','The admitted session stopped before its tool result returned')
        if(tool.imageOutput==='page-image'){
          const image=result&&typeof result==='object'?pageImages.get(result):undefined
          if(!image||image.context!==context)throw new RuntimeError('CAPABILITY_DENIED','The page image result is not authorized for this call')
          pageImages.delete(result as object)
          if(this.imageTransfers.size>=16)throw new RuntimeError('PAYLOAD_LIMIT','Too many active page image transfers')
          const id=randomUUID()
          let timer:ReturnType<typeof setTimeout>
          const dispose=()=>{const current=this.imageTransfers.get(id);if(!current)return;this.imageTransfers.delete(id);clearTimeout(timer);signal.removeEventListener('abort',dispose);current.data.fill(0)}
          const transfer:PageImageTransfer={toolName:tool.name,label:image.label,runId:admittedRunId,rootSessionId:admittedSessionId,sessionId:toolSessionId,toolCallId:params.toolCallId,data:image.data,size:image.data.length,offset:0,awaitingConfirmation:false,onDelivered:image.onDelivered,isActive:isActiveSession,dispose}
          this.imageTransfers.set(id,transfer)
          timer=setTimeout(dispose,60000)
          signal.addEventListener('abort',dispose,{once:true})
          if(!isActiveSession()){dispose();throw new RuntimeError('CANCELLED','The image request has stopped')}
          closeTool()
          active.emit('tool',{stage:'completed',...identity,result:{kind:'page-image',mediaType:image.mediaType,bytes:image.data.length}})
          return{kind:'page-image-transfer',id,bytes:image.data.length,mediaType:image.mediaType,label:image.label}
        }
        closeTool()
        active.emit('tool',{stage:'completed',...identity,effect:tool.effect,result})
        projectPage('done', result)
        return result
      }catch(error){
        projectPage('failed')
        const originalCode=error&&typeof error==='object'&&'code'in error&&typeof error.code==='string'?error.code:'HOST_OPERATION_FAILED'
        const failure=tool.imageOutput==='page-image'?new RuntimeError(['CANCELLED','CAPABILITY_DENIED','INVALID_ARGUMENT','PAYLOAD_LIMIT'].includes(originalCode)?originalCode:'HOST_OPERATION_FAILED','Page image is unavailable'):error
        active.emit('tool',{stage:'failed',...identity,error:{code:failure&&typeof failure==='object'&&'code'in failure&&typeof failure.code==='string'?failure.code:'HOST_OPERATION_FAILED',message:worker.redact(failure instanceof Error?failure.message:'Host operation failed')}})
        throw failure
      }finally{closeTool()}
    }
    if(method==='app/interaction'){
      this.sessionSignal(worker,params.request?.sessionId)
      return new Promise(resolve=>{
      const interactionId=randomUUID(),expiresAt=Date.now()+10*60*1000
      const approvalPrompt = params.kind === 'approval'
        ? [params.request?.toolName ? `[${String(params.request.toolName)}]` : '', String(params.request?.displayReason ?? params.request?.reason ?? '请求执行外部或终端权限操作')].filter(Boolean).join(' ')
        : undefined
      const structuredQuestions = Array.isArray(params.request.questions)
        ? params.request.questions.map((question: any, index: number) => ({
            id: typeof question?.id === 'string' && question.id ? question.id : `q_${index + 1}`,
            ...(typeof question?.header === 'string' && question.header.trim()
              ? { header: question.header.trim() }
              : {}),
            label: String(question?.question ?? ''),
            multi: Boolean(question?.multiSelect),
            options: Array.isArray(question?.options)
              ? question.options
                  .filter((option: any) => typeof option?.label === 'string' && option.label.trim())
                  .map((option: any) => ({
                    label: String(option.label),
                    ...(typeof option?.description === 'string' && option.description.trim()
                      ? { description: option.description.trim() }
                      : {}),
                  }))
              : [],
          }))
        : undefined
      const allowTask=params.kind==='approval'&&typeof params.request?.reason==='string'&&params.request.reason.startsWith('Run command (')
      const projection:RuntimeInteractionProjection={interactionId,runId:active.run.runId,sessionId:params.request.sessionId,kind:params.kind==='approval'?'approval':'question',prompt:Array.isArray(params.request.questions)?params.request.questions.map((question:any)=>String(question.question)).join('\n'):(approvalPrompt??String(params.request.reason??params.request.toolName??'External tool permission')),...(params.request.questions?.length===1?{options:params.request.questions[0].options?.map((option:any)=>option.label)}:{}),...(structuredQuestions?.length?{questions:structuredQuestions}:{}),...(allowTask?{allowTask:true}:{}),expiresAt:new Date(expiresAt).toISOString()}
      const entry:PendingInteraction={runId:active.run.runId,scopeKey:scopeKey(active.run.scope),conversationWorkspaceId:conversationWorkspaceKey(active.run.scope),kind:params.kind,request:params.request,projection,expiresAt,resolve,timer:setTimeout(()=>this.consumeInteraction(interactionId,'expired',params.kind==='approval'?{outcome:'cancelled'}:{cancelled:true}),10*60*1000)}
      this.interactions.set(interactionId,entry)
      active.emit('interaction',projection)
      active.emit('status',{status:'waiting_user'})
      })
    }
    throw new RuntimeError('CAPABILITY_DENIED','Unsupported runtime reverse method')
  }
  private modelBudgetAvailable(run:RuntimeRun):boolean{
    const group=run.options?.budgetGroupId??run.runId
    const budget=this.options.controlStore?.getControl<{attemptIds:string[]}>('model-request-budgets',group)??this.modelBudgets.get(group)
    return (budget?.attemptIds.length??0)<(this.options.maxModelRequests??128)
  }
  private async rejectContinuation(worker:Worker,active:NonNullable<Worker['active']>,message:string,needsFinalVerification:boolean,cancelNative:boolean,code='CONTINUATION_FAILED'){
    if(worker.active!==active||this.cancelledRuns.has(active.run.runId))return
    let cancelled=true
    if(cancelNative){
      active.abort.abort()
      try{await worker.request('app/run.cancel',{runId:active.run.runId,sessionId:worker.sessionId},{timeoutMs:STOP_TIMEOUT_MS})}catch{cancelled=false}
    }
    if(worker.active!==active||this.cancelledRuns.has(active.run.runId))return
    let cleanupFailed=false
    if(needsFinalVerification){
      try{await this.options.verifyCompletion?.(active.run,{allowContinuation:false,continuationCount:active.continuationCount})}catch{cleanupFailed=true}
    }
    if(worker.active!==active||this.cancelledRuns.has(active.run.runId))return
    if(!cancelled||cleanupFailed){
      await this.settleFailedWorker(worker,'failed',{code,message},!cancelled)
      return
    }
    active.emit('error',{code,message})
    active.emit('status',{status:'partial',detail:message})
    this.clearChildPreparing(worker)
    worker.active=undefined
    this.capacityChanged()
  }
  private async retryTransientProviderFailure(worker:Worker,active:NonNullable<Worker['active']>):Promise<boolean>{
    const signal=active.abort.signal
    const isCurrent=()=>worker.active===active&&!signal.aborted&&!this.cancelledRuns.has(active.run.runId)
    if(!isCurrent())return true
    const backoffMs=this.options.transientRetryBackoffMs??Math.min(1500*((active.transientRetryCount??0)+1),3000)
    if(backoffMs>0){
      let timer:ReturnType<typeof setTimeout>|undefined
      let onAbort:(()=>void)|undefined
      try{
        await new Promise<void>(resolve=>{
          onAbort=()=>resolve()
          timer=setTimeout(onAbort,backoffMs)
          signal.addEventListener('abort',onAbort,{once:true})
        })
      }finally{
        clearTimeout(timer)
        if(onAbort)signal.removeEventListener('abort',onAbort)
      }
    }
    if(!isCurrent())return true

    const revision=active.turnRevision
    active.transientRetryCount=(active.transientRetryCount??0)+1
    active.turnRevision++
    active.emit('status',{status:'running'})
    try{
      const receipt=await worker.request('host.continue',{
        runId:active.run.runId,
        sessionId:worker.sessionId,
        revision,
        nonce:randomUUID(),
        prompt:'The previous model connection was interrupted by a transient network or timeout error. Continue the current task directly from the existing state without repeating completed work.',
      })
      if(receipt?.accepted===true&&receipt.revision===active.turnRevision&&typeof receipt.messageId==='string'&&receipt.messageId)return true
    }catch{

    }
    return !isCurrent()
  }
  private async settleTurn(worker:Worker,active:NonNullable<Worker['active']>,params:any){
    if(worker.active!==active||active.abort.signal.aborted||params.sessionId!==worker.sessionId||params.revision!==active.turnRevision||params.revision<=active.processedRevision)return
    active.processedRevision=params.revision
    const runtimeStatus=params.completion?.runtimeStatus
    if(!['completed','partial'].includes(runtimeStatus)){
      const finishReason=typeof params.completion?.finishReason==='string'&&turnEndKinds.has(params.completion.finishReason)?params.completion.finishReason:'unknown outcome'
      const failureCode=runtimeStatus==='failed'&&finishReason==='error'?providerFailureCode(params.completion?.failureCode):undefined
      if((failureCode==='TRANSPORT'||failureCode==='TIMEOUT')
        &&(active.transientRetryCount??0)<(this.options.maxTransientProviderRetries??0)
        &&active.turnRevision<2
        &&this.modelBudgetAvailable(active.run)
        &&![...this.interactions.values()].some(item=>item.source==='host'&&item.runId===active.run.runId)
        &&await this.retryTransientProviderFailure(worker,active))return
      await this.settleFailedWorker(worker,runtimeStatus==='failed'?'failed':'interrupted',{code:runtimeStatus==='failed'?'PROVIDER_FAILURE':'RUNTIME_INTERRUPTED',message:`Runtime finished with ${finishReason}${failureCode?` (${failureCode})`:''}`});return
    }
    if([...this.interactions.values()].some(item=>item.source==='host'&&item.runId===active.run.runId)){
      await this.settleFailedWorker(worker,'failed',{code:'RUNTIME_INTERRUPTED',message:'Runtime settled while a host interaction remained pending'});return
    }
    active.emit('status',{status:'verifying'})
    this.completeUsageSessions(worker,new Set([worker.sessionId,...worker.children.keys()]),'settled')
    for(const transfer of this.imageTransfers.values())if(transfer.runId===active.run.runId)transfer.dispose()
    const allowContinuation=runtimeStatus==='completed'&&!params.completion?.pendingTeamTasks&&active.continuationCount<maxContinuations&&this.modelBudgetAvailable(active.run)
    let report:RuntimeCompletionReport
    try{
      report=await this.options.verifyCompletion?.(active.run,{allowContinuation,continuationCount:active.continuationCount})??{status:'completed'}
      if(!report||!['completed','partial'].includes(report.status))throw new Error('Invalid completion verification result')
    }catch(error){
      if(worker.active!==active||active.abort.signal.aborted)return
      await this.rejectContinuation(worker,active,worker.redact(error instanceof Error?error.message:'Completion verification failed'),allowContinuation,false,'QA_FAILED')
      return
    }
    if(worker.active!==active||active.abort.signal.aborted)return
    if(report.continuation!==undefined){
      const prompt=report.continuation?.prompt
      if(!allowContinuation||!this.modelBudgetAvailable(active.run)||report.status!=='partial'||typeof prompt!=='string'||!prompt.trim()||prompt.length>maxContinuationPromptLength){
        await this.rejectContinuation(worker,active,'Continuation was rejected by the runtime limits or verification contract',allowContinuation,false)
        return
      }
      const revision=active.turnRevision,nonce=randomUUID()
      active.turnRevision++;active.continuationCount++
      active.emit('status',{status:'running'})
      try{
        const receipt=await worker.request('host.continue',{runId:active.run.runId,sessionId:worker.sessionId,revision,nonce,prompt})
        if(receipt?.accepted!==true||receipt.revision!==active.turnRevision||typeof receipt.messageId!=='string'||!receipt.messageId)throw new Error('Invalid continuation receipt')
      }catch(error){
        if(worker.active!==active||this.cancelledRuns.has(active.run.runId))return
        await this.rejectContinuation(worker,active,worker.redact(`Continuation dispatch failed: ${error instanceof Error?error.message:'unknown error'}`),true,true)
      }
      return
    }

    const onlyStaleRootTodos = runtimeStatus === 'partial' && params.completion?.finishReason === 'completed' && worker.children.size === 0 && report.status === 'completed' && this.options.verifyCompletion !== undefined
    let detail = params.completion?.pendingTeamTasks && !onlyStaleRootTodos ? 'Team tasks remain unresolved' : report.detail

    if (runtimeStatus === 'partial' && !onlyStaleRootTodos && !detail) {
      const reason=params.completion?.finishReason??params.completion?.reason
      detail=`Runtime reported partial completion${reason?` (${worker.redact(String(reason)).slice(0,160)})`:''}`
    }
    if(report.status==='partial'&&!allowContinuation&&runtimeStatus==='completed'&&!params.completion?.pendingTeamTasks){
      const reason=active.continuationCount>=maxContinuations?'Continuation limit reached':!this.modelBudgetAvailable(active.run)?'Shared model request budget exhausted':undefined
      if(reason)detail=detail?`${detail} (${reason})`:reason
    }

    for(const childSessionId of worker.children.keys()){
      if(worker.stoppedChildren.has(childSessionId)||worker.blockedChildren.has(childSessionId))continue
      const profile=worker.childProfiles?.get(childSessionId)
      if(profile?.lastTurnCompleted===true){
        profile.endedAt??=new Date().toISOString()
        profile.activeTurnStartedAt=undefined
        this.emitChildTask(worker,childSessionId,'completed',{cancellable:false})
      }
    }
    this.clearChildPreparing(worker)
    active.emit('status',{status: runtimeStatus === 'partial' && !onlyStaleRootTodos ? 'partial' : report.status,...(detail?{detail}:{})})
    worker.active=undefined
    this.capacityChanged()
  }
  private async notification(worker:Worker,method:string,params:any){
    if(method==='host.event'&&this.recordUsage(worker,params))return
    const active=worker.active;if(!active)return
    if(method==='host.event'){
      if(params?.runId!==active.run.runId)return
      const notification=params
      if(notification.method==='app/stream'){
        if(notification.params.rootSessionId!==worker.sessionId)return
        const sessionId=notification.params.sessionId
        if(sessionId!==worker.sessionId&&!this.ownsChild(worker,sessionId))return
        const frame=notification.params.frame
        if((active.abort.signal.aborted||worker.blockedChildren?.has(sessionId))&&frame?.type!=='end')return
        const attemptKey=active.run.runId+':'+sessionId+':'+String(frame?.attemptId)
        if(frame?.type==='start'){

          if(typeof frame.attemptId!=='string'||!frame.attemptId||!Number.isSafeInteger(frame.revision))return
          if(!worker.streamAttempts.has(attemptKey))worker.streamAttempts.set(attemptKey,{messageId:active.run.runId+':'+sessionId+':'+frame.attemptId+':'+String(frame.revision)+':'+randomUUID(),lastRevision:frame.revision})
          return
        }
        const attempt=worker.streamAttempts.get(attemptKey)
        if(!attempt||!Number.isSafeInteger(frame?.revision)||frame.revision<=attempt.lastRevision)return
        attempt.lastRevision=frame.revision
        const streamMessageId=attempt.messageId
        const identity={runId:active.run.runId,sessionId,streamMessageId,attemptId:String(frame.attemptId)}
        if(frame?.type==='chunk'&&frame.chunk?.type==='tool-call-delta'&&typeof frame.chunk.id==='string'&&typeof frame.chunk.argumentsDelta==='string'){
          const event=worker.toolArguments?.delta(identity,frame.chunk)
          if(event){
            if(sessionId===worker.sessionId){
              active.emit('tool-arguments',event)
            }else if(!worker.blockedChildren.has(sessionId)&&event.toolName){
              this.queueChildPreparing(worker,sessionId,event,event.toolName)
            }
          }
        }
        if(frame?.type==='chunk'&&frame.chunk?.type==='block-end'&&frame.chunk.block?.type==='tool-call'&&typeof frame.chunk.block.arguments==='string'){
          const event=worker.toolArguments?.complete(identity,frame.chunk)
          if(event){
            if(sessionId===worker.sessionId){
              active.emit('tool-arguments',event)
            }else if(!worker.blockedChildren.has(sessionId)&&event.toolName){
              this.queueChildPreparing(worker,sessionId,event,event.toolName)
            }
          }
        }
        if(sessionId===worker.sessionId&&frame?.type==='chunk'&&frame.chunk?.type==='text-delta'){
          const chunkSeq=(worker.streamSequences.get(streamMessageId)??0)+1
          worker.streamSequences.set(streamMessageId,chunkSeq)
          active.emit('delta',{messageId:streamMessageId,chunkSeq,text:String(frame.chunk.text)})
        }
        if(frame?.type==='end'){
          if(sessionId!==worker.sessionId)this.publishChildPreparing(worker,sessionId)
          const committedMessageId=typeof notification.params.committedMessageId==='string'?notification.params.committedMessageId:undefined
          const settledArgs=worker.toolArguments?.settle(streamMessageId,frame.outcome?.kind==='committed'?'committed':'abandoned',committedMessageId)??[]
          if(sessionId===worker.sessionId){
            for(const event of settledArgs)active.emit('tool-arguments',event)
            active.emit('message',{kind:'stream-settled',streamMessageId,...(committedMessageId?{committedMessageId}:{}),outcome:frame.outcome?.kind==='committed'?frame.outcome.eventType:'abandoned'})
          }
          worker.streamSequences.delete(streamMessageId)
          worker.streamAttempts.delete(attemptKey)
        }
      }else if(notification.method==='app/subtask.ready'){
        const child=notification.params
        if(child?.runId!==active.run.runId||child.rootSessionId!==worker.sessionId||worker.children.get(child.childSessionId)!==child.parentSessionId)return
        worker.readyChildren.add(child.childSessionId)
        worker.admittedChildren??=new Set()
        worker.admittedChildren.add(child.childSessionId)
        const nowIso=new Date().toISOString()
        const profile=this.childProfile(worker,child.childSessionId)

        const settled=worker.idleChildren?.has(child.childSessionId)===true&&profile.lastTurnCompleted===true&&!!profile.endedAt
        if(!settled){
          worker.idleChildren?.delete(child.childSessionId)
          profile.startedAt??=nowIso
          profile.activeTurnStartedAt??=nowIso
          profile.endedAt=undefined
        }
        if(typeof child.title==='string'&&child.title.trim())profile.title=child.title.trim()
        if(typeof child.role==='string'&&child.role.trim())profile.role=child.role.trim()
        if(typeof child.goal==='string'&&child.goal.trim())profile.goal=child.goal.trim()
        if(!profile.role&&typeof child.provider==='string'&&child.provider.trim())profile.role=child.provider.trim()
        if(!worker.blockedChildren.has(child.childSessionId))this.emitChildTask(worker,child.childSessionId,settled?'completed':'running',{cancellable:!settled})
      }else if(notification.method==='app/subtask.cancelled'){
        const child=notification.params
        if(child?.runId!==active.run.runId||child.rootSessionId!==worker.sessionId||child.confirmed!==true||!Array.isArray(child.childSessionIds))return
        this.confirmStoppedChildren(worker,child.childSessionIds)
      } else if(notification.method==='session.event'){
        const eventSessionId=notification.params?.sessionId
        if(eventSessionId===worker.sessionId){
          // Match history projection. Product blocks are private model input.
          const { event } = notification.params
          const user = event?.type === 'user/message' && event.data?.source?.kind === 'user' && event.data.content?.length > 1
          active.emit('message', user ? {
            ...notification.params, event: { ...event, data: { ...event.data, content: event.data.content.slice(0, 1) } },
          } : notification.params)
          return
        }
        if(typeof eventSessionId!=='string'||!this.ownsChild(worker,eventSessionId)||worker.stoppedChildren.has(eventSessionId))return

        const ev=notification.params?.event
        if(!ev||typeof ev!=='object')return
        if(!worker.blockedChildren.has(eventSessionId)&&(ev.type==='user/message'||ev.type==='assistant/message'||ev.type==='tool/call'||ev.type==='tool/result'||ev.type==='turn/start')){
          worker.readyChildren.add(eventSessionId)
          worker.idleChildren?.delete(eventSessionId)
        }
        const profile=this.childProfile(worker,eventSessionId)
        const nowIso=typeof ev.time==='number'&&Number.isFinite(ev.time)?new Date(ev.time).toISOString():new Date().toISOString()
        profile.startedAt??=nowIso
        let changed=false
        if(ev.type==='subagent/descriptor'&&typeof ev.data?.label==='string'&&ev.data.label.trim()){
          const nextTitle=ev.data.label.trim()
          if(profile.title!==nextTitle){profile.title=nextTitle;changed=true}
        }else if(ev.type==='turn/start'){

          worker.idleChildren?.delete(eventSessionId)
          profile.activeTurnStartedAt=nowIso
          profile.endedAt=undefined
          profile.lastTurnCompleted=false
          changed=true
        }else if(ev.type==='turn/end'){
          profile.lastTurnCompleted=ev.data?.reason?.kind==='completed'
          profile.activeTurnStartedAt=undefined
          profile.endedAt=nowIso
          changed=true
        }else if(ev.type==='user/message'){
          const goal=summarizeText(textOf(ev.data?.content),240)
          if(goal&&!profile.goal){profile.goal=goal;changed=true}
        }else if(ev.type==='tool/call'&&typeof ev.data?.name==='string'){
          const callId=typeof ev.data.callId==='string'?ev.data.callId:`${ev.data.name}-${Date.now()}`
          if(ev.data.name===nativeScenePageTool){
            profile.toolCalls?.set(callId,nativeScenePageTool)
            return
          }
          const argsSummary=typeof ev.data.arguments==='string'?summarizeText(ev.data.arguments,200):undefined
          this.recordChildTool(worker,eventSessionId,callId,ev.data.name,{phase:'running',...(argsSummary?{argsSummary}:{}),startedAt:nowIso})
          profile.progressText=`正在调用工具: ${ev.data.name}`
          changed=true
        }else if(ev.type==='tool/result'&&ev.data?.message){
          const msg=ev.data.message
          const callId=typeof msg.source?.callId==='string'?msg.source.callId:typeof msg.toolCallId==='string'?msg.toolCallId:undefined
          const toolName=(typeof msg.toolName==='string'&&msg.toolName)||(callId?profile.toolCalls?.get(callId):undefined)||'工具'
          if (toolName === nativeScenePageTool || (callId && profile.toolCalls?.get(callId) === nativeScenePageTool)) {
            // A carrier denial never reaches app/tool.execute. Keep its phase
            // without copying SDK validation messages or the rejected payload.
            if (callId && msg.isError && !profile.toolEntries?.get(callId)?.endedAt) {
              this.recordChildTool(worker,eventSessionId,callId,nativeScenePageTool,{phase:'failed',endedAt:nowIso})
              this.emitChildTask(worker,eventSessionId,this.childStatusForEmit(worker,eventSessionId))
            }
            return
          }
          const resultText=summarizeText(textOf(msg.content),200)
          const rawErr=typeof ev.data?.error?.reason==='string'?ev.data.error.reason:typeof ev.data?.error?.name==='string'?ev.data.error.name:msg.isError?resultText:undefined
          const errText=rawErr?worker.redact(rawErr):undefined
          if(callId){
            this.recordChildTool(worker,eventSessionId,callId,toolName,{phase:msg.isError?'failed':'done',...(resultText?{resultSummary:worker.redact(resultText)}:{}),...(msg.isError&&errText?{error:errText}:{}),endedAt:nowIso})
          }
          profile.progressText=msg.isError?`${toolName} 执行失败`:`${toolName} 已完成`
          changed=true
        }else if(ev.type==='assistant/message'&&ev.data?.message){
          const summary=summarizeText(textOf(ev.data.message.content??ev.data.message.text),240)
          if(summary){profile.progressText=summarizeText(summary,120);profile.finalSummary=summary;changed=true}
        }
        if(changed&&!worker.blockedChildren.has(eventSessionId)){

          const status=this.childStatusForEmit(worker,eventSessionId)
          this.emitChildTask(worker,eventSessionId,status,{cancellable:status==='running'&&worker.readyChildren.has(eventSessionId)})
        }
      } else if(notification.method==='subagent.started'){
        const {parentSessionId,childSessionId,label,name,provider,prompt}=notification.params
        if(parentSessionId!==worker.sessionId&&!worker.children.has(parentSessionId))return
        worker.children.set(childSessionId,parentSessionId)
        worker.stoppedChildren.delete(childSessionId);worker.readyChildren.delete(childSessionId);worker.idleChildren?.delete(childSessionId)
        const nowIso=new Date().toISOString()
        const profile=this.childProfile(worker,childSessionId)
        profile.startedAt??=nowIso
        profile.activeTurnStartedAt??=nowIso
        profile.endedAt=undefined
        const rawTitle=[label,name].find(v=>typeof v==='string'&&v.trim())
        if(typeof rawTitle==='string')profile.title=rawTitle.trim()
        if(typeof provider==='string'&&provider.trim()&&!profile.role)profile.role=provider.trim()
        if(!profile.goal){const goal=summarizeText(textOf(prompt),240);if(goal)profile.goal=goal}
        if(active.abort.signal.aborted||worker.blockedChildren.has(parentSessionId))this.closeChildAdmission(worker,new Set([childSessionId]))
        this.emitChildTask(worker,childSessionId,worker.blockedChildren.has(childSessionId)?'cancelling':'running',{cancellable:false})
      }else if(notification.method==='subagent.finished'){
        const {parentSessionId,childSessionId,status,stopReason,lastAssistantMessage,error}=notification.params
        if(worker.children.get(childSessionId)!==parentSessionId)return
        worker.readyChildren.delete(childSessionId)
        if(!worker.blockedChildren.has(childSessionId)&&!worker.stoppedChildren.has(childSessionId)&&status==='ok'&&stopReason!=='interrupted'&&!worker.childSignals.get(childSessionId)?.signal.aborted){
          worker.idleChildren??=new Set()
          worker.idleChildren.add(childSessionId)
        }else{
          worker.idleChildren?.delete(childSessionId)
        }
        this.completeUsageSessions(worker,new Set([childSessionId]),String(stopReason??'settled'))
        if(worker.stoppedChildren.has(childSessionId))return
        const endedAt=new Date().toISOString()
        const profile=this.childProfile(worker,childSessionId)
        const finalStatus=worker.blockedChildren.has(childSessionId)?'cancelling':status==='ok'?'completed':stopReason==='interrupted'?'interrupted':'failed'
        const outputSummary=summarizeText(textOf(lastAssistantMessage),240)
        const errorDetail=typeof error==='string'&&error.trim()?worker.redact(error.trim()):undefined
        const progressText=outputSummary||(finalStatus==='completed'?'已完成':finalStatus==='interrupted'?'已中断':errorDetail||`执行失败 (${String(stopReason??'error')})`)
        profile.progressText=progressText
        profile.endedAt=endedAt
        profile.activeTurnStartedAt=undefined
        profile.lastTurnCompleted=finalStatus==='completed'
        if(finalStatus==='failed'||finalStatus==='interrupted'){
          this.settleChildTools(profile,errorDetail||progressText,endedAt)
        }
        if(outputSummary)profile.finalSummary=outputSummary
        const groupId=active.run.options?.budgetGroupId??active.run.runId
        const childUsage=this.usageLedger.sessionSummary(groupId,active.run.runId,childSessionId)
        if(childUsage)profile.tokenUsage=childUsage
        if(finalStatus==='failed'){profile.error=errorDetail||progressText}
        this.emitChildTask(worker,childSessionId,finalStatus,{cancellable:false,progressText,detail:progressText,...(profile.error?{error:profile.error}:{}),...(outputSummary?{finalSummary:outputSummary}:{})})
      }else if(notification.method==='user-question.cancelled'){
        for(const[id,item]of this.interactions)if(item.source!=='host'&&item.runId===active.run.runId&&item.request.requestId===notification.params.requestId&&item.request.sessionId===notification.params.sessionId)this.consumeInteraction(id,'invalidated',{cancelled:true})
      }
      return
    }
    if(method==='host.settled'&&params.runId===active.run.runId){
      if(active.turnSettlement)await active.turnSettlement
      if(worker.active!==active)return
      if (params.performance) console.info('[agent-runtime] run.performance', params.performance)
      const settlement=this.settleTurn(worker,active,params)
      active.turnSettlement=settlement
      try{await settlement}finally{if(active.turnSettlement===settlement)active.turnSettlement=undefined}
    }
    if(method==='host.error'&&params?.runId===active.run.runId&&(params.revision===undefined||params.revision===active.turnRevision))await this.settleFailedWorker(worker,'failed',{code:'PROVIDER_FAILURE',message:worker.redact(String(params.message??'Runtime request failed'))})
  }
  async start(run:RuntimeRun,target:ResolvedScope,prompt:string,emit:(kind:RuntimeEvent['kind'],payload:unknown)=>void,control?:RuntimeStartControl){
    if(control?.signal.aborted)throw cancelledStart()
    if(this.cancelledRuns.has(run.runId))throw new RuntimeError('CANCELLED','Run was cancelled before runtime admission')
    if(this.closing)throw new RuntimeError('HOST_UNAVAILABLE','Runtime is closing','none')
    if(!sameRunScope(run.scope,target))throw new RuntimeError('CAPABILITY_DENIED','The runtime target differs from the admitted run')
    const abort=new AbortController()
    const key=scopeKey(target)
    const priorAdmission=this.sessionAdmissions.get(key)
    if(priorAdmission&&!sameConversationScope(priorAdmission.target,target))throw new RuntimeError('CAPABILITY_DENIED','The runtime session belongs to another conversation workspace')
    let resolveAdmission!:(outcome:SessionAdmissionOutcome)=>void
    const admission:SessionAdmission={runId:run.runId,target,result:new Promise(resolve=>{resolveAdmission=resolve}),settle(outcome){if(this.outcome)return;this.outcome=outcome;resolveAdmission(outcome)}}
    this.sessionAdmissions.set(key,admission)
    let activated=false
    const abortStart=()=>abort.abort()
    control?.signal.addEventListener('abort',abortStart,{once:true})
    this.pendingAdmissions.set(run.runId,abort)
    try{
      const preparing=performance.now()
      try {
        const preflight=this.options.beforeRunStart?.(run,target,abort.signal)
        await (preflight && waitForRuntime(preflight,{signal:abort.signal}))
      }
      catch(error){if(abort.signal.aborted)throw cancelledStart();throw error}
      finally { control?.mark('beforeRunMs',performance.now()-preparing) }
      if(abort.signal.aborted||this.cancelledRuns.has(run.runId))throw new RuntimeError('CANCELLED','Run was cancelled before runtime admission','none')
      const warmCandidate=this.workers.get(key)
      if(!warmCandidate||warmCandidate.retiring||warmCandidate.historyOnly){
        emit('status',{status:'queued',detail:'正在初始化 Agent 运行环境…'})
      }
      const waiting=performance.now()
      let initializeMs=0
      let worker:Worker
      try { worker=await this.worker(target,false,run,abort.signal,control&&{...control,mark:(phase,ms)=>{if(phase==='initializeMs')initializeMs+=ms;else control.mark(phase,ms)}}) }
      finally { control?.mark('initializeMs',initializeMs);control?.mark('workerWaitMs',Math.max(0,performance.now()-waiting-initializeMs)) }
      if (control && !initializeMs && worker.readyAt !== undefined) {
        control.mark('warmWorkerAgeMs', performance.now() - worker.readyAt)
        for (const [phase, ms] of Object.entries(worker.startup ?? {})) control.mark(phase as WorkerPhase, ms)
      }
      let attachments: RunAttachments | undefined
      try {
        if (this.options.runAttachments && !abort.signal.aborted && !worker.active) {
          attachments = await waitForRuntime(this.options.runAttachments(run, worker.attachmentVision === true, abort.signal), { signal: abort.signal })
        }
      } catch (error) {
        worker.reservations--
        this.capacityChanged()
        throw error
      }
      if(abort.signal.aborted||this.cancelledRuns.has(run.runId)){worker.reservations--;this.capacityChanged();throw new RuntimeError('CANCELLED','Run was cancelled before runtime admission','none')}
      if(worker.active){worker.reservations--;this.capacityChanged();throw new RuntimeError('CONVERSATION_BUSY','Worker already owns a run')}
      this.clearChildPreparing(worker)
      worker.streamSequences.clear();worker.streamAttempts.clear()
      worker.children??=new Map();worker.children.clear()
      worker.childProfiles??=new Map();worker.childProfiles.clear()
      for(const controller of worker.childSignals?.values()??[])controller.abort()
      worker.childSignals=new Map();worker.blockedChildren=new Set();worker.readyChildren=new Set();worker.idleChildren=new Set();worker.admittedChildren=new Set();worker.stoppedChildren=new Set();worker.childCancellationTasks=new Map()
      worker.toolArguments??=new RuntimeToolArgumentStreams();worker.toolArguments.clear()
      worker.active={run,emit,abort,attachments,turnRevision:0,processedRevision:-1,continuationCount:0,transientRetryCount:0};activated=true;this.pendingAdmissions.delete(run.runId);worker.reservations--;this.capacityChanged();emit('status',{status:'running',detail:'正在准备运行环境…'})
      worker.lastRun=run;worker.lastEmit=emit
      const submitting=performance.now()
      try {
        const receipt = await worker.request('host.start', {
          runId: run.runId, sessionId: worker.sessionId, digest: run.requestDigest,
          turnHints: this.options.turnHints?.(run),
          prompt: this.options.enrichStartPrompt?.(run, prompt) ?? prompt,
          options: run.options, resume: Boolean((target.sessionId ?? worker.target.sessionId) && !worker.resumed),
          ...(attachments ? { attachments: { entries: attachments.entries, omitted: attachments.omitted } } : {}),
        }, { signal: abort.signal })
        if (abort.signal.aborted) throw cancelledStart()
        worker.resumed = true
        admission.settle({ state: 'accepted', sessionId: worker.sessionId })
        return { sessionId: worker.sessionId, upstreamMessageId: String(receipt.messageId) }
      }
      catch(error){
        if(abort.signal.aborted)throw cancelledStart()
        const timedOut=error instanceof RuntimeError&&error.code==='HOST_START_TIMEOUT'
        if(worker.active?.run.runId===run.runId)void this.cancel(run).catch(()=>{})
        throw new RuntimeError(timedOut?'HOST_START_TIMEOUT':'COMMIT_OUTCOME_UNKNOWN',error instanceof Error?error.message:'DSH acceptance unknown','may-have-occurred')
      }
      finally { control?.mark('hostStartMs',performance.now()-submitting) }
    }catch(error){
      admission.settle({state:activated?'unknown':'not-accepted'})
      if(!activated){
        if(abort.signal.aborted){
          void Promise.resolve().then(()=>this.options.settleFailure?.(run,'cancelled')).catch(()=>{})
          throw error
        }
        let settled:'revoked'|'unknown'
        try{settled=(await waitForRuntime(this.options.settleFailure?.(run,'failed'),{timeoutMs:STOP_TIMEOUT_MS,signal:abort.signal}))?.state??'revoked'}catch{settled='unknown'}
        if(settled==='unknown')throw new RuntimeError('COMMIT_OUTCOME_UNKNOWN','Runtime admission failed and a host resource barrier still requires reconciliation','may-have-occurred')
      }
      throw error
    }finally{control?.signal.removeEventListener('abort',abortStart);if(admission.outcome?.state!=='unknown'&&this.sessionAdmissions.get(key)===admission)this.sessionAdmissions.delete(key);if(this.pendingAdmissions.get(run.runId)===abort){this.pendingAdmissions.delete(run.runId);abort.abort()}}
  }
  async cancel(run:RuntimeRun){
    this.closeAdmission(run)
    const worker=this.workers.get(scopeKey(run.scope));if(!worker?.active)return
    if(worker.active.run.runId!==run.runId||!sameRunScope(worker.active.run.scope,run.scope)||!sameRunScope(worker.target,run.scope))throw new RuntimeError('CAPABILITY_DENIED','Run cancellation ownership mismatch')
    const active=worker.active
    const [receipt, barrier]=await Promise.allSettled([
      waitForRuntime(worker.request('app/run.cancel',{runId:run.runId,sessionId:worker.sessionId},{timeoutMs:STOP_TIMEOUT_MS}),{timeoutMs:STOP_TIMEOUT_MS}),
      waitForRuntime(Promise.resolve().then(()=>this.options.settleFailure?.(run,'cancelled')),{timeoutMs:STOP_TIMEOUT_MS}),
    ])
    if(worker.active===active){
      try{this.completeUsageSessions(worker,new Set([worker.sessionId,...worker.children.keys()]),'cancelled')}catch{ }
      worker.active=undefined
    }
    this.capacityChanged()
    if(receipt.status==='rejected'){

      void this.retireWorker(scopeKey(run.scope),worker).catch(()=>{})
      throw new RuntimeError('WORKER_CANCEL_TIMEOUT','DSH cancellation acknowledgement was not received; worker is retiring')
    }
    if(barrier.status==='rejected'||barrier.value?.state==='unknown')throw new RuntimeError('FENCE_PENDING','Generation stopped; host write outcomes remain unconfirmed')
  }
  async cancelSubtask(run:RuntimeRun,childSessionId:string):Promise<{childSessionIds:string[];confirmed:true}>{
    const worker=this.workers.get(scopeKey(run.scope)),active=worker?.active
    if(!worker||!active||active.run.runId!==run.runId||!sameRunScope(active.run.scope,run.scope)||!sameRunScope(worker.target,run.scope)||active.abort.signal.aborted)throw new RuntimeError('CAPABILITY_DENIED','The requested root run does not own an active worker')
    if(childSessionId===worker.sessionId||!this.ownsChild(worker,childSessionId))throw new RuntimeError('CAPABILITY_DENIED','Only a registered child of this run can be cancelled')
    const ids=this.childSubtree(worker,childSessionId)
    if([...ids].every(id=>worker.stoppedChildren.has(id)))return{childSessionIds:[...ids],confirmed:true}
    const previous=worker.childCancellationTasks.get(childSessionId);if(previous)return previous
    this.closeChildAdmission(worker,ids)
    for(const id of ids)if(!worker.stoppedChildren.has(id)){
      const profile=this.childProfile(worker,id)
      profile.progressText='正在停止'
      this.emitChildTask(worker,id,'cancelling',{cancellable:false,progressText:'正在停止'})
    }
    const task=(async()=>{
      try{
        const result=await worker.request('app/subtask.cancel',{runId:run.runId,sessionId:worker.sessionId,childSessionId})
        if(result?.confirmed!==true||!Array.isArray(result.childSessionIds)||[...ids].some(id=>!result.childSessionIds.includes(id))||result.childSessionIds.some((id:unknown)=>typeof id!=='string'||!this.ownsChild(worker,id)||!worker.blockedChildren.has(id)))throw new Error('The native child barrier is pending')
        this.confirmStoppedChildren(worker,result.childSessionIds)
        return{childSessionIds:[...new Set<string>(result.childSessionIds)],confirmed:true as const}
      }catch{
        if([...ids].every(id=>worker.stoppedChildren.has(id)))return{childSessionIds:[...ids],confirmed:true as const}
        throw new RuntimeError('SUBTASK_CANCELLATION_PENDING','The selected native child subtree has not confirmed shutdown','may-have-occurred')
      }
    })()
    worker.childCancellationTasks.set(childSessionId,task)
    void task.finally(()=>{if(worker.childCancellationTasks.get(childSessionId)===task)worker.childCancellationTasks.delete(childSessionId)}).catch(()=>{})
    return task
  }
  async steer(run:RuntimeRun,text:string){
    const worker=this.workers.get(scopeKey(run.scope)),active=worker?.active
    if(!worker||!active||active.run.runId!==run.runId||!sameRunScope(active.run.scope,run.scope)||!sameRunScope(worker.target,run.scope))throw new RuntimeError('RUN_NOT_FOUND','Runtime run is not active')
    const result=await worker.request('app/run.steer',{runId:run.runId,sessionId:worker.sessionId,text})
    return typeof result?.messageId==='string'&&result.messageId?{messageId:result.messageId}:undefined
  }
  private consumeInteraction(id:string,reason:'consumed'|'expired'|'invalidated',result:unknown){
    const item=this.interactions.get(id);if(!item)return
    this.interactions.delete(id);clearTimeout(item.timer);item.cleanup?.();this.closedInteractions.set(id,reason)
    while(this.closedInteractions.size>2000)this.closedInteractions.delete(this.closedInteractions.keys().next().value!)
    const active=this.workers.get(item.scopeKey)?.active
    if(active?.run.runId===item.runId)active.emit('interaction',{interactionId:id,consumed:true,reason})
    item.resolve(item.source==='host'&&reason!=='consumed'?{cancelled:true,reason}:result)
  }
  private emitInteractionStatus(worker:Worker,active:NonNullable<Worker['active']>){if(worker.active===active&&!active.abort.signal.aborted)active.emit('status',{status:[...this.interactions.values()].some(item=>item.runId===active.run.runId)?'waiting_user':'running'})}
  pendingInteractions(scope:ConversationScope):RuntimeInteractionProjection[]{return[...this.interactions.values()].filter(item=>item.scopeKey===scopeKey(scope)&&item.conversationWorkspaceId===conversationWorkspaceKey(scope)&&item.expiresAt>Date.now()).map(item=>structuredClone(item.projection))}
  hasPendingNewSessionAdmission(scope:ConversationScope):boolean{
    const admission=this.sessionAdmissions.get(scopeKey(scope))
    return Boolean(admission&&sameConversationScope(admission.target,scope)&&!admission.outcome)
  }
  toolArgumentStreams(scope:ConversationScope):RuntimeToolArgumentProjection[]{
    const worker=this.workers.get(scopeKey(scope))
    if(worker&&!sameConversationScope(worker.target,scope))throw new RuntimeError('CAPABILITY_DENIED','Tool arguments belong to another workspace')
    return worker?.active?worker.toolArguments?.snapshot()
      .filter(item => item.sessionId === worker.sessionId || item.toolName !== nativeScenePageTool)
      .map(item => item.sessionId !== worker.sessionId && !item.toolName ? { ...item, argumentsText: '' } : item)??[]:[]
  }
  usage(run:RuntimeRun){return this.usageLedger.summary(run)}
  modelForRun(runId: string) {
    return [...this.workers.values()].find(worker => worker.active?.run.runId === runId)?.usageModel
  }
  closeAdmission(run:RuntimeRun):void{
    this.cancelledRuns.add(run.runId)
    const pending=this.pendingAdmissions.get(run.runId);pending?.abort()
    const admission=this.sessionAdmissions.get(scopeKey(run.scope))
    if(pending&&admission?.runId===run.runId)admission.settle({state:'not-accepted'})
    this.capacityChanged()
    const worker=this.workers.get(scopeKey(run.scope))
    if(worker?.active?.run.runId===run.runId&&sameRunScope(worker.active.run.scope,run.scope)&&sameRunScope(worker.target,run.scope)){worker.active.abort.abort();for(const controller of worker.childSignals?.values()??[])controller.abort();this.abandonToolArguments(worker)}
    for(const[id,item]of this.interactions)if(item.runId===run.runId&&item.scopeKey===scopeKey(run.scope)&&item.conversationWorkspaceId===conversationWorkspaceKey(run.scope))this.consumeInteraction(id,'invalidated',item.kind==='approval'?{outcome:'cancelled'}:{cancelled:true})
  }
  async answer(input:{scope:ConversationScope;runId:string;interactionId:string;answer:string;decision?:'allow'|'allow-task'|'deny'|'cancel'}){
    const item=this.interactions.get(input.interactionId)
    if(!item){const reason=this.closedInteractions.get(input.interactionId);throw new RuntimeError(reason==='expired'?'INTERACTION_EXPIRED':reason==='invalidated'?'INTERACTION_INVALIDATED':'INTERACTION_CONSUMED','Interaction is absent or no longer accepts an answer')}
    if(item.scopeKey!==scopeKey(input.scope)||item.conversationWorkspaceId!==conversationWorkspaceKey(input.scope)||item.runId!==input.runId)throw new RuntimeError('CAPABILITY_DENIED','Interaction ownership mismatch')
    const worker=this.workers.get(item.scopeKey),active=worker?.active
    if(item.source==='host'&&(!worker||!active||!item.isActive?.()||active.run.runId!==item.runId||worker.sessionId!==item.request.sessionId||!sameConversationScope(active.run.scope,input.scope)||!sameRunScope(worker.target,active.run.scope))){this.consumeInteraction(input.interactionId,'invalidated',{cancelled:true,reason:'invalidated'});throw new RuntimeError('INTERACTION_INVALIDATED','The host interaction no longer belongs to an active run')}
    if(Date.now()>=item.expiresAt){this.consumeInteraction(input.interactionId,'expired',item.kind==='approval'?{outcome:'cancelled'}:{cancelled:true});if(item.source==='host'&&worker&&active)this.emitInteractionStatus(worker,active);throw new RuntimeError('INTERACTION_EXPIRED','Interaction expired')}
    if(item.source==='host'){
      if(typeof input.answer!=='string'||(input.decision!==undefined&&input.decision!=='cancel'&&item.kind!=='approval'))throw new RuntimeError('INVALID_ARGUMENT','Invalid host question response')

      this.consumeInteraction(input.interactionId,'consumed',input.decision==='cancel'?{cancelled:true,reason:'cancelled'}:item.kind==='approval'?{answer:input.decision==='allow'?'allow':'deny'}:{answer:input.answer})
    }else{
      let structuredPayload: { __clarifyAnswers?: Array<{ id: string; selected?: string[]; custom?: string }> } | undefined
      if (item.kind !== 'approval' && input.decision !== 'cancel' && input.answer.startsWith('{')) {
        try {
          const parsed = JSON.parse(input.answer)
          if (parsed && typeof parsed === 'object' && Array.isArray(parsed.__clarifyAnswers)) {
            structuredPayload = parsed
          }
        } catch {

        }
      }
      if (item.kind === 'approval' && input.decision === 'allow-task' && worker && active && active.run.runId === item.runId) {
        await worker.request('app/approval.allowTask', {
          runId: item.runId,
          callId: item.request?.callId,
          toolName: item.request?.toolName,
        }).catch(() => undefined)
        if (this.interactions.get(input.interactionId) !== item) return
      }
      this.consumeInteraction(
        input.interactionId,
        'consumed',
        item.kind === 'approval'
          ? { outcome: input.decision === 'allow' || input.decision === 'allow-task' ? 'allowed-once' : input.decision === 'deny' ? 'rejected' : 'cancelled' }
          : input.decision === 'cancel'
            ? { cancelled: true }
            : {
                answers: (item.request.questions ?? []).map((question: any, index: number) => {
                  const qid = typeof question?.id === 'string' && question.id ? question.id : `q_${index + 1}`
                  if (structuredPayload?.__clarifyAnswers) {
                    const matched = structuredPayload.__clarifyAnswers.find((entry) => entry.id === qid)
                    const selected = Array.isArray(matched?.selected) ? matched!.selected.filter((s) => typeof s === 'string') : []
                    const custom = typeof matched?.custom === 'string' && matched.custom.trim() ? matched.custom.trim() : undefined
                    return { id: qid, selected, ...(custom !== undefined ? { custom } : {}) }
                  }
                  const selected = question.options?.some((option: any) => option.label === input.answer) ? [input.answer] : []
                  return { id: qid, selected, ...(selected.length ? {} : { custom: input.answer }) }
                }),
              },
      )
    }
    if(worker&&active)this.emitInteractionStatus(worker,active)
  }
  async history(scope:ResolvedScope,options:{cursor?:string;limit:number}){
    const key=scopeKey(scope),live=this.workers.get(key)
    if(live)assertWorkerScope(live,scope)
    const compatible=live&&hasWorkerSession(live,scope)?live:undefined
    let sessionId=scope.sessionId??(compatible?.resumed?compatible.sessionId:undefined)
    if(!sessionId){
      const admission=this.sessionAdmissions.get(key)
      if(admission&&sameConversationScope(admission.target,scope)&&admission.target.segmentId===scope.segmentId){
        const outcome=await admission.result
        if(outcome.state==='not-accepted')return{messages:[],highWater:0}
        if(outcome.state==='unknown')throw new RuntimeError('COMMIT_OUTCOME_UNKNOWN','The new native session admission is unresolved; reconcile the task before reading its history','may-have-occurred')
        sessionId=outcome.sessionId
      }else if(!compatible?.active)return{messages:[],highWater:0}
      else throw new RuntimeError('SESSION_NEEDS_RECONCILIATION','The new native session has no confirmed admission')
    }
    const worker=await this.worker({...scope,...(sessionId?{sessionId}:{})},true)
    try{
      const result=await worker.request('host.history',{sessionId:worker.sessionId,...options})
      return{messages:(result.items??[]).map((message:any)=>{
        const toolCalls=Array.isArray(message.content)?message.content.filter((block:any)=>block?.type==='tool-call'&&typeof block.id==='string'&&typeof block.name==='string'&&typeof block.arguments==='string').map((block:any)=>({toolCallId:block.id,toolName:block.name,arguments:block.arguments})):[]
        return{messageId:String(message.id),role:message.role,text:textOf(message.content??message.text),completed:true,
          ...(typeof message.toolName==='string'?{toolName:message.toolName}:{}),...(typeof message.toolCallId==='string'?{toolCallId:message.toolCallId}:{}),
          ...(typeof message.toolArguments==='string'?{toolArguments:message.toolArguments}:{}),...(typeof message.isError==='boolean'?{isError:message.isError}:{}),...(toolCalls.length?{toolCalls}:{})}
      }),nextCursor:result.nextCursor??undefined,highWater:result.highWater}
    }finally{worker.reservations--;this.capacityChanged()}
  }
  private async withReadOnlyHistoryWorker<T>(
    target: ResolvedScope,
    action: (worker: Worker) => Promise<T>,
  ): Promise<T> {
    await this.validateRuntime()
    const key = scopeKey(target)
    const workerDataDirectory = join(
      this.options.dataDirectory,
      createHash('sha256').update(key).digest('hex'),
    )
    const env = this.buildRuntimeEnv()
    for (;;) {
      const wait = this.slotWait()
      if (!wait) break
      await wait
    }
    const spare = this.takeSpareHost()
    const workerNonce = spare?.nonce ?? randomUUID()
    const launchedAfterFileTime = spare?.launchedAfterFileTime ?? windowsFileTime(Date.now() - 200)
    const child =
      spare?.child ??
      spawn(
        join(this.options.runtimeDirectory, process.platform === 'win32' ? 'node.exe' : 'node'),
        [join(this.options.runtimeDirectory, 'host.mjs'), '--neuprose-worker', workerNonce],
        { shell: false, windowsHide: true, stdio: ['pipe', 'pipe', 'pipe'], env },
      )
    const pending: RpcPending = new Map()
    let buffer = ''
    let stderr = ''
    const write = (frame: unknown) => {
      if (!child.stdin.writable) throw new RuntimeError('HOST_UNAVAILABLE', 'Runtime transport closed')
      child.stdin.write(`${JSON.stringify(frame)}\n`)
    }
    const worker: Worker = {
      child,
      target,
      sessionId: target.sessionId ?? randomUUID(),
      tools: new Map(),
      resumed: false,
      children: new Map(),
      childSignals: new Map(),
      blockedChildren: new Set(),
      readyChildren: new Set(),
      stoppedChildren: new Set(),
      childCancellationTasks: new Map(),
      toolArguments: new RuntimeToolArgumentStreams(),
      streamSequences: new Map(),
      streamAttempts: new Map(),
      providerDigest: 'history-read-only',
      toolDigest: 'history-read-only',
      reservations: 1,
      historyOnly: true,
      redact: (message: string) => message.replace(/Bearer\s+[^\s"'<>]+/gi, 'Bearer [redacted]').slice(0, 8192),
      ready: Promise.resolve(),
      request: runtimeRequester(write, pending),
    }
    this.historyWorkers.add(worker)
    const rejectAll = (error: Error) => {
      for (const waiter of pending.values()) waiter.reject(error)
      pending.clear()
    }
    child.stderr.on('data', (chunk) => {
      stderr = (stderr + String(chunk)).slice(-4096)
    })
    child.stdin.on('error', () => rejectAll(new RuntimeError('HOST_UNAVAILABLE', 'Runtime input transport closed')))
    child.on('error', () => rejectAll(new RuntimeError('HOST_UNAVAILABLE', 'Unable to launch history worker')))
    child.on('exit', (code) =>
      rejectAll(
        new RuntimeError(
          'HOST_UNAVAILABLE',
          `DSH history worker exited (${code ?? 'signal'})${stderr ? '; see local runtime diagnostics' : ''}`,
        ),
      ),
    )
    child.stdout.setEncoding('utf8')
    child.stdout.on('data', (chunk) => {
      buffer += chunk
      if (Buffer.byteLength(buffer) > 8 * 1024 * 1024) {
        child.kill()
        rejectAll(new RuntimeError('PAYLOAD_LIMIT', 'Runtime frame exceeds product limit'))
        return
      }
      for (;;) {
        const end = buffer.indexOf('\n')
        if (end < 0) break
        const line = buffer.slice(0, end)
        buffer = buffer.slice(end + 1)
        if (!line.trim()) continue
        let frame: any
        try {
          frame = JSON.parse(line)
        } catch {
          continue
        }
        if (frame.id !== undefined) {
          const waiter = pending.get(String(frame.id))
          if (!waiter) continue
          pending.delete(String(frame.id))
          if (frame.error) {
            waiter.reject(
              new RuntimeError('HOST_UNAVAILABLE', worker.redact(String(frame.error.message ?? 'History query failed'))),
            )
          } else {
            waiter.resolve(frame.result)
          }
        }
      }
    })
    try {
      if (process.platform === 'win32' && child.pid) {
        const ownership = new WindowsRuntimeWorkerOwnership({
          runtimeDirectory: this.options.runtimeDirectory,
          dataDirectory: workerDataDirectory,
          rootPid: child.pid,
          parentPid: process.pid,
          nonce: workerNonce,
          launchedAfterFileTime,
        })
        worker.ownership = ownership
        await ownership.capture()
      }
      await worker.request('host.initialize', {
        dataDirectory: workerDataDirectory,
        provider: { model: 'history-read-only', baseURL: 'http://127.0.0.1:9/v1', apiKey: 'history-placeholder' },
        readOnly: true,
        tools: [],
        systemPrompt: typeof this.options.systemPrompt === 'function' ? this.options.systemPrompt(undefined) : this.options.systemPrompt,
      })
      await worker.ownership?.capture()
      return await action(worker)
    } finally {
      await this.closeWorker(worker)
      this.historyWorkers.delete(worker)
      this.capacityChanged()
    }
  }
  async subtaskHistory(scope:ResolvedScope,childSessionId:string,options:{cursor?:string;limit:number}):Promise<AgentSubtaskTranscript>{
    const limit=Math.max(1,Math.min(500,Math.trunc(options.limit||100)))
    return this.withReadOnlyHistoryWorker(scope,async(worker)=>{
      const result=await worker.request('host.history',{sessionId:childSessionId,...(options.cursor?{cursor:options.cursor}:{}),limit})
      return{
        childSessionId,
        messages:(result?.items??[]).map((message:any)=>{
          const page = message.toolName === nativeScenePageTool
          const toolCalls=Array.isArray(message.content)?message.content.filter((block:any)=>block?.type==='tool-call'&&typeof block.id==='string'&&typeof block.name==='string'&&typeof block.arguments==='string').map((block:any)=>({
            toolCallId:block.id,toolName:block.name,
            arguments:block.name === nativeScenePageTool ? scenePageHistory(block.arguments, scenePageSummary) : block.arguments,
          })):[]
          const text = textOf(message.content??message.text)
          return{messageId:String(message.id),role:message.role,text:page ? scenePageHistory(text, stagedPageSummary) : worker.redact(text),completed:true,
            ...(typeof message.toolName==='string'?{toolName:message.toolName}:{}),...(typeof message.toolCallId==='string'?{toolCallId:message.toolCallId}:{}),
            ...(typeof message.toolArguments==='string'?{toolArguments:page ? scenePageHistory(message.toolArguments, scenePageSummary) : worker.redact(message.toolArguments)}:{}),...(typeof message.isError==='boolean'?{isError:message.isError}:{}),...(toolCalls.length?{toolCalls}:{})}
        }),
        ...(result?.nextCursor?{nextCursor:String(result.nextCursor)}:{}),
        ...(result?.highWater!==undefined?{highWater:String(result.highWater)}:{}),
      }
    })
  }
  private async closeWorker(worker:Worker):Promise<void>{
    this.clearChildPreparing(worker)
    if(worker.shutdownTask)return worker.shutdownTask
    worker.shutdownTask=(async()=>{
      const exited=()=>worker.child.exitCode!==null||worker.child.signalCode!==null
      if(!worker.child.pid)return
      if(exited()){
        try{if(worker.ownership&&!(await worker.ownership.confirmExited()))await worker.ownership.terminateRemaining()}
        catch{throw new RuntimeError('HOST_UNAVAILABLE','The original runtime host exited but descendant identity or shutdown remains unconfirmed','may-have-occurred')}
        return
      }
      const exit=new Promise<void>(resolve=>worker.child.once('exit',()=>resolve()))
      let timer:ReturnType<typeof setTimeout>|undefined
      const graceful=(async()=>{try{await worker.request('host.close',{})}catch{ }worker.child.stdin.end();await exit;return true})()
      const rpcFinished=await Promise.race([graceful,new Promise<false>(resolve=>{timer=setTimeout(()=>resolve(false),2000)})])
      if(timer)clearTimeout(timer)
      if(!rpcFinished&&!exited())worker.child.stdin.end()
      const finished=rpcFinished||exited()||await Promise.race([exit.then(()=>true),new Promise<false>(resolve=>{timer=setTimeout(()=>resolve(false),4000)})])
      if(timer)clearTimeout(timer)
      if(process.platform==='win32'){
        try{
          if(worker.ownership){
            if(!(await worker.ownership.confirmExited()))await worker.ownership.terminateRemaining()
          }else if(!exited())throw new Error('The original runtime process was never authenticated')
        }catch{
          if(worker.active){worker.active.abort.abort();worker.active.emit('error',{code:'HOST_UNAVAILABLE',message:'Runtime shutdown could not authenticate and confirm every owned process'});worker.active.emit('status',{status:'unknown'})}
          throw new RuntimeError('HOST_UNAVAILABLE','Runtime process identity or native handle termination remains unconfirmed','may-have-occurred')
        }
      }else if(!finished&&!exited())worker.child.kill('SIGKILL')
      if(finished||exited())return
      let killTimer:ReturnType<typeof setTimeout>|undefined
      try{await Promise.race([exit,new Promise<never>((_,reject)=>{killTimer=setTimeout(()=>reject(new RuntimeError('HOST_UNAVAILABLE','Worker exit was not confirmed')),5000)})])}finally{if(killTimer)clearTimeout(killTimer)}
    })()
    return worker.shutdownTask
  }

  async prewarm(target:ResolvedScope):Promise<void>{
    if(this.closing)return
    const key=scopeKey(target),existing=this.workers.get(key)
    // Background warming must not evict a ready, task-specific catalog.
    // Foreground admission always validates the provider and tool digests.
    if (existing && !existing.historyOnly && hasWorkerTarget(existing,target) && hasWorkerSession(existing,target)) return
    if(existing?.retiring||existing?.active||this.workerCreations.has(key)||this.prewarmAborts.has(key))return
    if (!existing && this.occupied >= this.limit) return
    const controller=new AbortController()
    this.prewarmAborts.set(key,controller)
    try{
      const worker=await this.worker(target,false,undefined,controller.signal)
      worker.reservations=Math.max(0,worker.reservations-1)
      this.capacityChanged()
    }catch{

    }finally{
      if(this.prewarmAborts.get(key)===controller)this.prewarmAborts.delete(key)
    }
  }
  async close(){
    this.closing=true
    this.cancelBackgroundPrewarms()
    const spareClose=this.closeSpareHost()
    for(const transfer of this.imageTransfers.values())transfer.dispose()
    for(const [runId,controller]of this.pendingAdmissions){controller.abort();for(const admission of this.sessionAdmissions.values())if(admission.runId===runId)admission.settle({state:'not-accepted'})}
    this.capacityChanged()
    const [spareResult]=await Promise.allSettled([spareClose,...this.workerCreations.values()])
    for(const worker of this.workers.values())if(worker.active)this.closeAdmission(worker.active.run)
    const results=await Promise.allSettled([...this.workers.values(), ...this.historyWorkers].map(worker=>this.closeWorker(worker)))
    await Promise.allSettled([...this.terminalSettlements])
    const failed=results.find(result=>result.status==='rejected')
    if(failed?.status==='rejected')throw failed.reason
    this.workers.clear()
    this.historyWorkers.clear()
    if(spareResult.status==='rejected')throw spareResult.reason
  }
}
