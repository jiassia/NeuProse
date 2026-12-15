import { createHash } from 'node:crypto'
import { homeDraftKind } from './agent-authoring'
import { randomUUID } from 'node:crypto'
import { closeSync, existsSync, fsyncSync, mkdirSync, openSync, readFileSync, renameSync, statSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import type { ConversationIndex, DocumentKind } from '@neuprose/project-store'
import {
  RuntimeError,
  requestHash,
  scopeKey,
  type ConversationScope,
  type ResolvedScope,
  type RuntimeEvent,
  type RuntimeRun,
  type RuntimeRunOptions,
  type RuntimeStartInput,
  type RuntimeToolContext,
  type RuntimeToolDefinition,
} from '../../../../packages/agent-runtime/src/index'
import type { AgentWorkspaceBinding } from '../../../../packages/electron-utils/src/agent-workspace-wire'
import type { PresentationSourceSnapshot } from './agent-presentation-service'
import { readResearchSourceSelection, type ResearchSourceSelection } from './research-source-roles'

interface WorkflowLedger {
  getControl<T>(collection: string, key: string): T | undefined
  putControl<T>(collection: string, key: string, value: T): void
  getInput(scope: ConversationScope, runId: string): { prompt: string; options?: RuntimeRunOptions }
  get(scope: ConversationScope, runId: string): RuntimeRun
}
interface WorkflowRouter {
  start(input: RuntimeStartInput): Promise<RuntimeRun>
  getRun(scope: ConversationScope, runId: string): RuntimeRun
  cancel(input: { scope: ConversationScope; runId: string }): Promise<RuntimeRun>
  subscribe(scope: ConversationScope, listener: (event: RuntimeEvent) => void): () => void
}
export interface AgentWorkflowOptions {
  ledger: WorkflowLedger
  index: ConversationIndex

  resourceDirectory: string
  router(): WorkflowRouter
  readSource(scope: ConversationScope, runId: string): PresentationSourceSnapshot | Promise<PresentationSourceSnapshot>

  createTarget(input: {
    kind: DocumentKind
    title: string
    workflowId: string
    targetCreationKey: string
    sourceScope: ConversationScope
    targetScope: ConversationScope
  }): Promise<{ scope: ConversationScope; binding?: AgentWorkspaceBinding }>
  authorizeRun(runId: string): boolean
  receiptIds?(run: RuntimeRun): string[]
  maxTargets?: number
}
export interface WorkflowTargetRecord {
  targetId: string
  creationKey: string
  requestDigest: string
  targetKind: DocumentKind
  title: string
  targetScope: ConversationScope
  targetRequestId: string
  targetRunId?: string
  // A self-contained Home request is already the first user message.
  // It has no external source to attach or expose in the target editor.
  referenceId: string | null
  phase: 'admitted' | 'provisioning' | 'ready' | 'running' | 'terminal' | 'unknown'
  state: 'created' | 'running' | 'completed' | 'partial' | 'cancelled' | 'failed' | 'unknown'
  receiptIds: string[]
  error?: string
}
export interface WorkflowRecord {
  workflowId: string
  sourceRunId: string
  sourceScope: ConversationScope
  originalPrompt: string
  sourceResourceId: string
  sourceHash: string
  source: Pick<PresentationSourceSnapshot, 'binding' | 'title' | 'revision' | 'complete'>
  snapshotResourceId: string
  snapshotHash: string
  targets: WorkflowTargetRecord[]
  createdAt: string
}
const terminalStates = new Set(['completed', 'partial', 'cancelled', 'failed', 'unknown'])
const sha = (text: string) => createHash('sha256').update(text).digest('hex')
const sameScope = (a: ConversationScope, b: ConversationScope) => scopeKey(a) === scopeKey(b) && a.workspaceId === b.workspaceId
const clean = <T>(value: T): T => JSON.parse(JSON.stringify(value)) as T
function inputObject(input: Record<string, unknown>, allowed: string[]): void {
  if (!input || typeof input !== 'object' || Array.isArray(input) || Object.keys(input).some(key => !allowed.includes(key))) throw new RuntimeError('INVALID_ARGUMENT', 'Unexpected workflow argument')
}
function boundedText(value: unknown, name: string, max: number): string {
  if (typeof value !== 'string' || !value.trim() || value.length > max || value.includes('\0')) throw new RuntimeError('INVALID_ARGUMENT', `Invalid workflow ${name}`)
  return value.trim()
}
const kindTokens = /(?:pptx?|powerpoint|presentation|slide\s*deck|幻灯片|幻燈片|演示文稿|簡報|学术演示|word|docx|文字文档|xlsx|excel|spreadsheet|工作簿|电子表格|markdown|\.md\b|pdf)/giu
function tokenKind(token: string): DocumentKind {
  if (/ppt|powerpoint|presentation|slide|幻灯片|幻燈片|演示文稿|簡報|学术演示/i.test(token)) return 'slides'
  if (/word|docx|文字文档/i.test(token)) return 'docs'
  if (/xlsx|excel|spreadsheet|工作簿|电子表格/i.test(token)) return 'sheets'
  if (/markdown|\.md/i.test(token)) return 'markdown'
  return 'pdf'
}

export function requestedWorkflowKinds(prompt: string): Set<DocumentKind> {
  const result = new Set<DocumentKind>()
  const action = /(?:生成|制作|製作|创建|建立|創建|新建|做成|做|转换成|转成|导出(?:为|成)?|另存为|create|generate|make|produce|export\s+(?:as|to)|convert\s+(?:to|into)|turn[\s\S]{0,50}?\s+into)\s*/giu
  const explicitSlides = /^(?:一?[份个套]\s*)?(?:(?:基于|根据|依据|结合|参考|使用)[^，,。；;：:\n]{1,64}?的\s*)?(?:(?:[0-9一二两三四五六七八九十百]+\s*(?:页|张)|原生|可编辑|学术|科研|完整|中文)(?:的)?\s*)*(?:pptx?|powerpoint|幻灯片|幻燈片|演示文稿|簡報|学术演示)(?:\s*(?:文件|文稿))?(?=\s*(?:$|[，,。！？!?；;]))/iu
  for (const match of prompt.matchAll(action)) {
    const before = prompt.slice(Math.max(0, (match.index ?? 0) - 32), match.index ?? 0).split(/[，,。；;\n]/u).at(-1) ?? ''
    if (/(?:不|别|未|没(?:有)?)\s*$/u.test(before) ||
        /(?:不(?:要|需(?:要)?|必|允许|允許)|禁止|无需|無需|請勿|勿|never|do\s+not|don't)[^，,。；;\n]{0,16}$/iu.test(before)) continue
    const tail = prompt.slice((match.index ?? 0) + match[0].length, (match.index ?? 0) + match[0].length + 80).split(/[。；;\n]/u)[0] ?? ''
    const verb = match[0].trim()
    // A source qualification can name several input formats before the requested deck.
    if (/^(?:生成|制作|製作|创建|建立|創建|新建|做成|做)$/u.test(verb) && explicitSlides.test(tail)) {
      result.add('slides')
      continue
    }
    if (verb === '做') continue
    const token = [...tail.matchAll(kindTokens)][0]?.[0]
    if (token) result.add(tokenKind(token))
  }
  return result
}
function explicitNewFile(prompt: string): boolean { return /新(?:建|的)?(?:一个|一份|一套)?(?:文件|文稿|ppt|演示文稿|幻灯片)|另(?:一|外|存)|副本|new\s+(?:file|deck|presentation|document)|another\s+(?:file|deck|presentation|document)/iu.test(prompt) }
function targetState(run: RuntimeRun): WorkflowTargetRecord['state'] {
  if (run.dispatch === 'unknown' || run.status === 'unknown' || run.status === 'interrupted') return 'unknown'
  if (run.status === 'completed' || run.status === 'partial' || run.status === 'cancelled' || run.status === 'failed') return run.status
  return 'running'
}

export function createAgentWorkflowService(options: AgentWorkflowOptions) {
  mkdirSync(options.resourceDirectory, { recursive: true })
  const pins = new Map<string, Promise<WorkflowRecord>>()
  const creations = new Map<string, Promise<WorkflowTargetRecord>>()
  const listeners = new Map<string, () => void>()
  const sourceCache = new Map<string, { source: PresentationSourceSnapshot; size: number; modified: number; changed: number }>()
  const budgetGroupId = (record: WorkflowRecord) => options.ledger.getInput(record.sourceScope, record.sourceRunId).options?.budgetGroupId ?? record.sourceRunId
  const get = (runId: string) => options.ledger.getControl<WorkflowRecord>('document-workflows', runId)
  const save = (record: WorkflowRecord) => options.ledger.putControl('document-workflows', record.sourceRunId, clean(record))
  function loadSnapshot(record: WorkflowRecord, clone = true): PresentationSourceSnapshot {
    if (!/^[a-f0-9]{64}$/.test(record.snapshotHash) || record.snapshotResourceId !== `workflow-snapshot:${record.snapshotHash}`) throw new RuntimeError('REFERENCE_REVOKED', 'Workflow snapshot identity is invalid')
    const file = join(options.resourceDirectory, `${record.snapshotHash}.snapshot.json`)
    const stat = statSync(file)
    if (!stat.isFile() || stat.size > 256 * 1024 * 1024) throw new RuntimeError('PAYLOAD_LIMIT', 'Workflow source snapshot exceeds its resource budget')
    const cached = sourceCache.get(record.snapshotHash)
    if (cached && cached.size === stat.size && cached.modified === stat.mtimeMs && cached.changed === stat.ctimeMs) return clone ? clean(cached.source) : cached.source
    const bytes = readFileSync(file)
    if (createHash('sha256').update(bytes).digest('hex') !== record.snapshotHash) throw new RuntimeError('REFERENCE_REVOKED', 'Workflow source snapshot no longer matches its pinned content hash')
    const source = JSON.parse(bytes.toString('utf8')) as PresentationSourceSnapshot
    if (source.complete !== true || source.revision !== record.source.revision || source.binding.documentId !== record.source.binding.documentId || source.binding.workspaceId !== record.source.binding.workspaceId || sha(source.text) !== record.sourceHash) throw new RuntimeError('REFERENCE_REVOKED', 'Workflow source provenance no longer matches its pinned descriptor')
    sourceCache.delete(record.snapshotHash)
    sourceCache.set(record.snapshotHash, { source, size: stat.size, modified: stat.mtimeMs, changed: stat.ctimeMs })
    while (sourceCache.size > 2) sourceCache.delete(sourceCache.keys().next().value!)
    return clone ? clean(source) : source
  }
  const replaceTarget = (sourceRunId: string, targetId: string, update: (target: WorkflowTargetRecord) => void): WorkflowTargetRecord => {
    const record = get(sourceRunId)
    const target = record?.targets.find(item => item.targetId === targetId)
    if (!record || !target) throw new RuntimeError('UNKNOWN_RESOURCE', 'Workflow target is unavailable')
    const before = JSON.stringify(target)
    update(target)
    if (before === JSON.stringify(target)) return clean(target)
    save(record)
    const state = target.state === 'unknown' ? 'partial' : target.state
    options.index.updateWorkflowTarget(record.sourceScope.accountScope, record.workflowId, target.creationKey, state, target.receiptIds)
    return clean(target)
  }
  function parentOf(scope: ConversationScope): { record: WorkflowRecord; target: WorkflowTargetRecord } | undefined {
    const link = options.ledger.getControl<{ sourceRunId: string; targetId: string }>('workflow-target-index', scopeKey(scope))
    const record = link && get(link.sourceRunId)
    const target = record?.targets.find(item => item.targetId === link?.targetId && sameScope(item.targetScope, scope))
    return record && target ? { record, target } : undefined
  }
  function verifyPinnedReference(targetScope: ConversationScope, parent: NonNullable<ReturnType<typeof parentOf>>) {
    const reference = options.index.listReferences(targetScope).find(ref => ref.referenceId === parent.target.referenceId && ref.status === 'active' && ref.canWrite === false && ref.providerDisclosure === 'allowed-by-task-policy')
    const resource = options.ledger.getControl<{ contentHash: string }>('context-resources', parent.record.sourceResourceId)
    if (!reference || !resource || reference.source.contentHash !== parent.record.sourceHash || resource.contentHash !== parent.record.sourceHash)
      throw new RuntimeError('REFERENCE_REVOKED', 'The pinned source reference was revoked or no longer matches its authorized snapshot')
  }
  function pinnedSelection(record: WorkflowRecord, source: PresentationSourceSnapshot) {
    return source.researchSourceSelection ?? (record.sourceScope.projectWorkspaceId
      ? { mainManuscript: null, references: [] } : undefined)
  }
  async function pin(context: RuntimeToolContext): Promise<WorkflowRecord> {
    const existing = get(context.runId)
    if (existing) { if (!sameScope(existing.sourceScope, context.scope)) throw new RuntimeError('CAPABILITY_DENIED', 'Workflow source ownership mismatch'); return existing }
    const pending = pins.get(context.runId)
    if (pending) return pending
    const promise = (async () => {
      const input = options.ledger.getInput(context.scope, context.runId)
      const source = clean(await options.readSource(context.scope, context.runId))
      if (source.complete !== true || typeof source.text !== 'string') throw new RuntimeError('DATA_INVALID', 'Workflow source must be a complete live snapshot')
      if (source.binding.documentId !== context.documentId || source.binding.workspaceId !== context.workspaceId) throw new RuntimeError('CAPABILITY_DENIED', 'Workflow source snapshot belongs to another document')
      if (context.scope.projectWorkspaceId) {
        source.researchSourceSelection = readResearchSourceSelection(options.ledger, context.scope, context.runId)
          ?? source.researchSourceSelection ?? { mainManuscript: null, references: [] }
      }
      const serialized = JSON.stringify(source)
      if (Buffer.byteLength(serialized) > 256 * 1024 * 1024) throw new RuntimeError('PAYLOAD_LIMIT', 'Workflow source exceeds its snapshot budget')
      const resourceId = `workflow-source:${sha(`${scopeKey(context.scope)}:${context.runId}`)}`
      const sourceHash = sha(source.text)
      const snapshotHash = sha(serialized)
      const snapshotFile = join(options.resourceDirectory, `${snapshotHash}.snapshot.json`)
      if (!existsSync(snapshotFile)) {
        const temporary = join(options.resourceDirectory, `${snapshotHash}.${randomUUID()}.tmp`)
        const fd = openSync(temporary, 'wx', 0o600)
        try { writeFileSync(fd, serialized); fsyncSync(fd) } finally { closeSync(fd) }
        renameSync(temporary, snapshotFile)
      } else if (createHash('sha256').update(readFileSync(snapshotFile)).digest('hex') !== snapshotHash) throw new RuntimeError('REFERENCE_REVOKED', 'An existing immutable workflow resource has changed')
      const record: WorkflowRecord = { workflowId: `workflow:${context.runId}`, sourceRunId: context.runId, sourceScope: clean(context.scope), originalPrompt: input.prompt, sourceResourceId: resourceId, sourceHash, source: { binding: source.binding, title: source.title, revision: source.revision, complete: true }, snapshotResourceId: `workflow-snapshot:${snapshotHash}`, snapshotHash, targets: [], createdAt: new Date().toISOString() }

      options.ledger.putControl('context-resources', resourceId, { sourceScope: context.scope, contentHash: sourceHash, version: source.revision, readOnly: true, storage: { kind: 'host-workflow-snapshot', resourceId: record.snapshotResourceId, snapshotHash }, createdAt: record.createdAt })
      save(record)
      return record
    })()
    pins.set(context.runId, promise)
    try { return await promise } finally { pins.delete(context.runId) }
  }
  const authorize = (context: RuntimeToolContext) => {
    if (context.signal.aborted || !options.authorizeRun(context.runId)) throw new RuntimeError('CAPABILITY_DENIED', 'Workflow run no longer accepts operations')
    const run = options.ledger.get(context.scope, context.runId)
    if (!sameScope(run.scope, context.scope)) throw new RuntimeError('CAPABILITY_DENIED', 'Workflow run ownership mismatch')
    return run
  }
  function project(target: WorkflowTargetRecord) {
    return { targetId: target.targetId, documentId: target.targetScope.documentId, conversationId: target.targetScope.conversationId, title: target.title, kind: target.targetKind, runId: target.targetRunId, state: target.state, receiptIds: target.receiptIds, ...(target.referenceId ? { sourceReferenceId: target.referenceId } : {}), ...(target.error ? { error: target.error } : {}) }
  }
  function synchronize(sourceRunId: string, targetId: string): WorkflowTargetRecord {
    const record = get(sourceRunId), target = record?.targets.find(item => item.targetId === targetId)
    if (!record || !target) throw new RuntimeError('UNKNOWN_RESOURCE', 'Workflow target is unavailable')
    if (!target.targetRunId) return target
    const run = options.router().getRun(target.targetScope, target.targetRunId)
    const state = targetState(run)
    const receiptIds = options.receiptIds?.(run) ?? target.receiptIds
    return replaceTarget(sourceRunId, targetId, entry => { entry.state = state; entry.phase = terminalStates.has(state) ? 'terminal' : 'running'; entry.receiptIds = [...new Set([...entry.receiptIds, ...receiptIds])] })
  }
  function subscribeTarget(sourceRunId: string, target: WorkflowTargetRecord): void {
    if (listeners.has(target.targetId)) return
    const unsubscribe = options.router().subscribe(target.targetScope, event => {
      if (event.kind !== 'status' && event.kind !== 'tool') return
      const run = options.router().getRun(target.targetScope, event.runId)
      if (run.requestId !== target.targetRequestId) return
      const current = replaceTarget(sourceRunId, target.targetId, entry => { entry.targetRunId = run.runId; entry.state = targetState(run); entry.phase = terminalStates.has(entry.state) ? 'terminal' : 'running'; entry.receiptIds = [...new Set([...entry.receiptIds, ...(options.receiptIds?.(run) ?? [])])] })
      if (terminalStates.has(current.state)) { listeners.get(target.targetId)?.(); listeners.delete(target.targetId) }
    })
    listeners.set(target.targetId, unsubscribe)
  }
  async function waitTarget(sourceRunId: string, targetId: string, signal?: AbortSignal): Promise<WorkflowTargetRecord> {
    const first = synchronize(sourceRunId, targetId)
    if (terminalStates.has(first.state) || !first.targetRunId) return first
    if (signal?.aborted) throw new RuntimeError('CANCELLED', 'Workflow wait was cancelled')
    return new Promise((resolve, reject) => {
      const finish = () => {
        try { const current = synchronize(sourceRunId, targetId); if (terminalStates.has(current.state)) { dispose(); resolve(current) } }
        catch (error) { dispose(); reject(error) }
      }
      const abort = () => { dispose(); reject(new RuntimeError('CANCELLED', 'Workflow wait was cancelled')) }
      const unsubscribe = options.router().subscribe(first.targetScope, event => { if (event.kind === 'status') finish() })
      const dispose = () => { unsubscribe(); signal?.removeEventListener('abort', abort) }
      signal?.addEventListener('abort', abort, { once: true })
      finish()
    })
  }
  async function ensureTarget(input: Record<string, unknown>, context: RuntimeToolContext): Promise<WorkflowTargetRecord> {
    inputObject(input, ['targetKind', 'title', 'creationKey', 'wait'])
    const run = authorize(context)
    const targetKind = input.targetKind as DocumentKind
    if (!['docs', 'slides', 'sheets', 'markdown', 'pdf'].includes(targetKind)) throw new RuntimeError('INVALID_ARGUMENT', 'Invalid workflow target kind')
    const title = boundedText(input.title, 'title', 200)
    const requestedKey = boundedText(input.creationKey ?? 'primary', 'creation key', 128)
    if (input.wait !== undefined && typeof input.wait !== 'boolean') throw new RuntimeError('INVALID_ARGUMENT', 'Invalid workflow wait flag')
    const parent = parentOf(context.scope)
    if (parent?.target.targetRunId === context.runId) throw new RuntimeError('CAPABILITY_DENIED', 'A generated target run cannot recursively create more workflow targets')
    const original = options.ledger.getInput(context.scope, context.runId).prompt
    const requested = requestedWorkflowKinds(original)
    const draft = requested.size <= 1 && context.documentKind === 'workspace' && !context.scope.projectWorkspaceId &&
      run.entryChannel === 'sidebar' && homeDraftKind(original)
    const creationKey = draft ? 'primary' : requestedKey
    if (draft ? draft !== targetKind : !requested.has(targetKind)) throw new RuntimeError('TARGET_REQUIRED', '原始请求未授权创建此格式的目标文件。加载 Skill 不授予跨文件创建权限。')
    const creationId = `${context.runId}:${creationKey}`
    const pending = creations.get(creationId)
    if (pending) return pending
    const create = (async () => {
      const pinned = await pin(context)
      if (pinned.targets.some(target => target.referenceId !== null && !options.index.listReferences(target.targetScope).some(ref => ref.referenceId === target.referenceId && ref.status === 'active' && ref.providerDisclosure === 'allowed-by-task-policy'))) throw new RuntimeError('REFERENCE_REVOKED', 'A workflow source reference was explicitly revoked; this older run cannot grant it again to a new target')
      if (context.documentKind === targetKind && !explicitNewFile(original)) {
        let populated = false
        if (targetKind === 'slides') {
          const source = loadSnapshot(pinned, false)
          try { const native = JSON.parse(source.text) as { slides?: Array<{ elements?: unknown[]; notes?: string }> }; populated = Array.isArray(native.slides) ? native.slides.some(slide => (slide.elements?.length ?? 0) > 0 || Boolean(slide.notes?.trim())) || Boolean(source.assets?.length) : Boolean(source.text.trim()) }
          catch { populated = Boolean(source.text.trim()) }
        }
        if (!populated) throw new RuntimeError('TARGET_REQUIRED', '当前空白文档可直接生成；原始请求未要求另建同格式文件。')
      }
      const digest = requestHash({ targetKind, title })
      let target = pinned.targets.find(item => item.creationKey === creationKey)
      if (target && target.requestDigest !== digest) throw new RuntimeError('IDEMPOTENCY_MISMATCH', 'Workflow creation key already names another target')
      if (!target) {
        if (pinned.targets.length >= (options.maxTargets ?? 3)) throw new RuntimeError('BUDGET_EXCEEDED', 'Workflow target budget is exhausted')
        const metadata = options.index.ensureWorkflowTarget(context.scope, { workflowId: pinned.workflowId, targetCreationKey: creationKey, targetKind, title, sourceResourceIds: [pinned.sourceResourceId], userIntentEvidenceRef: `host-request:${run.runId}` })
        const targetScope: ConversationScope = { ...metadata.target, workspaceId: metadata.targetWorkspaceId }
        if (context.scope.projectWorkspaceId) {
          options.index.associateConversation({ scope: targetScope, documentId: targetScope.documentId, projectWorkspaceId: context.scope.projectWorkspaceId })
          targetScope.projectWorkspaceId = context.scope.projectWorkspaceId
          if (context.scope.projectLocationVersion) targetScope.projectLocationVersion = context.scope.projectLocationVersion
        }
        const existingRef = options.index.listReferences(targetScope).find(ref => ref.source.resourceId === pinned.sourceResourceId && ref.source.contentHash === pinned.sourceHash && ref.status === 'active')
        const promptOnly = draft && pinned.sourceHash === sha(original)
        const reference = promptOnly ? null : existingRef ?? options.index.attachReference(targetScope, { source: { kind: 'document-snapshot', resourceId: pinned.sourceResourceId, contentHash: pinned.sourceHash, version: pinned.source.revision }, purpose: 'Generate the explicitly requested target from the pinned source', scopeDescription: 'Complete source snapshot; read-only; source editor closure does not change this snapshot', providerDisclosure: 'allowed-by-task-policy' })
        target = { targetId: `workflow-target:${sha(creationId)}`, creationKey, requestDigest: digest, targetKind, title, targetScope, targetRequestId: `workflow-request:${sha(creationId)}`, referenceId: reference?.referenceId ?? null, phase: 'admitted', state: 'created', receiptIds: [] }
        const latest = get(context.runId)!
        latest.targets.push(target); save(latest)
      }
      options.ledger.putControl('workflow-target-index', scopeKey(target.targetScope), { sourceRunId: context.runId, targetId: target.targetId })
      if (target.phase === 'unknown' || target.phase === 'provisioning') throw new RuntimeError('COMMIT_OUTCOME_UNKNOWN', 'Target creation needs host reconciliation before another attempt', 'may-have-occurred')
      if (target.phase === 'admitted') {
        target = replaceTarget(context.runId, target.targetId, entry => { entry.phase = 'provisioning' })
        try {
          const opened = await options.createTarget({ kind: targetKind, title, workflowId: pinned.workflowId, targetCreationKey: creationKey, sourceScope: context.scope, targetScope: target.targetScope })
          if (!sameScope(opened.scope, target.targetScope) || sameScope(opened.scope, context.scope)) throw new RuntimeError('CAPABILITY_DENIED', 'Host target did not preserve the admitted independent identity')
          authorize(context)
          target = replaceTarget(context.runId, target.targetId, entry => { entry.phase = 'ready' })
        } catch (error) {
          replaceTarget(context.runId, target.targetId, entry => { entry.phase = 'unknown'; entry.state = 'unknown'; entry.error = error instanceof RuntimeError ? error.code : 'TARGET_CREATION_UNKNOWN' })
          throw new RuntimeError('COMMIT_OUTCOME_UNKNOWN', 'Target creation did not finish with a verified host binding', 'may-have-occurred')
        }
      }
      if (!target.targetRunId && target.phase === 'ready') {
        subscribeTarget(context.runId, target)
        const roles = target.targetScope.projectWorkspaceId
          ? ' Read the user-confirmed project source roles from that reference. Attribute the author’s contributions only to the designated manuscript, if one is present.'
          : ''
        const prompt = target.referenceId === null ? original : `${pinned.originalPrompt}\n\nRequested output: ${title}. Work in this target document and conversation. Authorized source snapshot available via context_reference_read using referenceId ${target.referenceId}; its pinned revision is ${pinned.source.revision}. Keep the source read-only.${roles} Choose tools for the requested ${targetKind} result. Report only actual host receipts. Do not create another target from this document.`
        const child = await options.router().start({
          scope: target.targetScope, requestId: target.targetRequestId, prompt, entryChannel: 'workflow',
          options: {
            ...(run.options?.presentationMode ? { presentationMode: run.options.presentationMode } : {}),
            ...(run.options?.skillIds ? { skillIds: run.options.skillIds } : {}),
            ...(run.options?.taskModel ? { taskModel: run.options.taskModel } : {}),
            ...(run.options?.researchPresentation && context.scope.projectWorkspaceId &&
              context.scope.projectWorkspaceId === target.targetScope.projectWorkspaceId
              ? { researchPresentation: structuredClone(run.options.researchPresentation) } : {}),
            budgetGroupId: budgetGroupId(pinned),
          },
        })
        target = replaceTarget(context.runId, target.targetId, entry => { entry.targetRunId = child.runId; entry.phase = 'running'; entry.state = targetState(child) })
      }
      if (target.targetRunId) { subscribeTarget(context.runId, target); target = synchronize(context.runId, target.targetId) }
      return input.wait === false ? target : waitTarget(context.runId, target.targetId, context.signal)
    })()
    creations.set(creationId, create)
    try { return await create } finally { creations.delete(creationId) }
  }
  async function cancelSource(run: RuntimeRun): Promise<{ state: 'revoked' | 'unknown' }> {
    const record = get(run.runId)
    if (!record) return { state: 'revoked' }
    if (!sameScope(record.sourceScope, run.scope)) throw new RuntimeError('CAPABILITY_DENIED', 'Workflow cancellation ownership mismatch')
    let unknown = false
    for (const target of record.targets) {
      if (!target.targetRunId) { if (target.phase === 'provisioning' || target.phase === 'unknown') unknown = true; continue }
      try { const stopped = await options.router().cancel({ scope: target.targetScope, runId: target.targetRunId }); const state = targetState(stopped); replaceTarget(run.runId, target.targetId, item => { item.state = state; item.phase = terminalStates.has(state) ? 'terminal' : 'running' }); if (!terminalStates.has(state) || state === 'unknown') unknown = true }
      catch { unknown = true }
    }
    return { state: unknown ? 'unknown' : 'revoked' }
  }
  function tools(_target?: ResolvedScope): RuntimeToolDefinition[] {
    return [
      { name: 'workflow_create_target', effect: 'write', description: 'Create a separately bound target document and conversation for an explicitly requested format or a standalone creation request from Home (letters and prose use docs). Pin the authorized source read-only and start an independent DSH root through the same router. The returned sourceReferenceId is readable only in the returned target documentId and conversationId. The source coordinator reads its own document through its existing document tools and checks target results through workflow_inspect. Ordinary generation in an existing Slides document uses its current native target. Waits for target receipts by default.', inputSchema: { type: 'object', additionalProperties: false, required: ['targetKind', 'title'], properties: { targetKind: { enum: ['docs', 'slides', 'sheets', 'markdown', 'pdf'] }, title: { type: 'string', minLength: 1, maxLength: 200 }, creationKey: { type: 'string', minLength: 1, maxLength: 128 }, wait: { type: 'boolean' } } }, execute: async (input, context) => project(await ensureTarget(input, context)) },
      { name: 'workflow_inspect', effect: 'read', description: 'Inspect only this run’s workflow targets, their real root statuses and actual native receipts. Independent target chat history stays in the target conversation.', inputSchema: { type: 'object', additionalProperties: false, properties: {} }, async execute(input, context) { inputObject(input, []); authorize(context); const record = get(context.runId); if (record) return { workflowId: record.workflowId, targets: record.targets.map(target => project(synchronize(record.sourceRunId, target.targetId))) }; const parent = parentOf(context.scope); return { targets: parent?.target.targetRunId === context.runId ? [project(synchronize(parent.record.sourceRunId, parent.target.targetId))] : [] } } },
      { name: 'workflow_cancel', effect: 'write', description: 'Cancel every target owned by the current source workflow, waiting for each target authority cancellation barrier. Already committed target work and receipts remain.', inputSchema: { type: 'object', additionalProperties: false, properties: {} }, async execute(input, context) { inputObject(input, []); const run = authorize(context); return cancelSource(run) } },
    ]
  }
  return {
    tools, ensureTarget,
    inspectSourceRun(run: RuntimeRun) { const record = get(run.runId); return record && sameScope(record.sourceScope, run.scope) ? record : undefined },

    sourceReadOnlyContinuationAllowed(run: RuntimeRun): boolean {
      const record = get(run.runId)
      if (!record || !sameScope(record.sourceScope, run.scope) || !record.source.complete || !record.targets.length || record.targets.some(target => target.phase === 'unknown')) return false
      try {
        loadSnapshot(record, false)
        return record.targets.every(target => target.referenceId === null
          ? !record.sourceScope.projectWorkspaceId && homeDraftKind(record.originalPrompt) === target.targetKind &&
            record.sourceHash === sha(record.originalPrompt)
          : options.index.listReferences(target.targetScope).some(ref => ref.referenceId === target.referenceId && ref.status === 'active' && ref.canWrite === false && ref.providerDisclosure === 'allowed-by-task-policy' && ref.source.contentHash === record.sourceHash))
      } catch { return false }
    },
    readReference(targetScope: ConversationScope): PresentationSourceSnapshot | undefined {
      const parent = parentOf(targetScope)
      if (!parent?.target.referenceId) return undefined
      verifyPinnedReference(targetScope, parent)
      const source = loadSnapshot(parent.record)
      const selection = pinnedSelection(parent.record, source)
      return { ...source, authorizedTargetScope: clean(targetScope), sourceReferenceId: parent.target.referenceId,
        ...(selection ? { researchSourceSelection: selection } : {}) }
    },
    readReferenceSelection(targetScope: ConversationScope): ResearchSourceSelection | undefined {
      const parent = parentOf(targetScope)
      if (!parent?.target.referenceId) return undefined
      if (parent.target.targetScope.projectWorkspaceId !== targetScope.projectWorkspaceId ||
          parent.target.targetScope.projectLocationVersion !== targetScope.projectLocationVersion)
        throw new RuntimeError('REFERENCE_REVOKED', 'Project source roles belong to a different folder binding')
      verifyPinnedReference(targetScope, parent)
      const selection = pinnedSelection(parent.record, loadSnapshot(parent.record, false))
      return selection && structuredClone(selection)
    },
    readContextResource(targetScope: ConversationScope, resourceId: string): {
      text: string; contentHash: string; researchSourceSelection?: ResearchSourceSelection
    } | undefined {
      const parent = parentOf(targetScope)
      if (!parent?.target.referenceId || parent.record.sourceResourceId !== resourceId) return undefined
      verifyPinnedReference(targetScope, parent)
      const source = loadSnapshot(parent.record, false)
      const selection = pinnedSelection(parent.record, source)
      return { text: source.text, contentHash: parent.record.sourceHash,
        ...(selection ? { researchSourceSelection: structuredClone(selection) } : {}) }
    },
    async verifyCompletion(run: RuntimeRun): Promise<{ status: 'completed' | 'partial'; detail?: string }> {
      const record = get(run.runId)
      if (!record) return { status: 'completed' }
      if (!sameScope(record.sourceScope, run.scope)) throw new RuntimeError('CAPABILITY_DENIED', 'Workflow completion ownership mismatch')
      const targets = await Promise.all(record.targets.map(target => waitTarget(run.runId, target.targetId)))
      return targets.every(target => target.state === 'completed') ? { status: 'completed' } : { status: 'partial', detail: '跨文件任务存在未完成目标或尚待核对的收据。' }
    },
    fenceRun: cancelSource,
    close() { for (const unsubscribe of listeners.values()) unsubscribe(); listeners.clear(); sourceCache.clear() },
  }
}
