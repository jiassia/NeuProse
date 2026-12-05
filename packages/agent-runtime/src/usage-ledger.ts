import { RuntimeError } from './types'
import type { AgentTokenUsage, AgentUsageModel, AgentUsageProjection } from './ui-contracts'

type RequestModel = Omit<AgentUsageModel, 'requests'>

export interface RuntimeUsageStore {
  getControl<T>(collection: string, key: string): T | undefined
  putControl<T>(collection: string, key: string, value: T): void
}
export interface RuntimeUsageIdentity {
  groupId: string
  runId: string
  rootSessionId: string
  sessionId: string
  requestId: string
  purpose?: string
  assistantAttemptId?: string
  model?: RequestModel
}
export interface RuntimeUsageReport extends Omit<RuntimeUsageIdentity, 'purpose' | 'model'> {
  revision: number
  complete: boolean
  outcome?: string
  usage?: AgentTokenUsage
}
interface UsageRequest extends RuntimeUsageIdentity {
  revision: number
  complete: boolean
  outcome?: string
  usage?: AgentTokenUsage
}
interface UsageGroup {
  schemaVersion: 1
  requests: UsageRequest[]
}

const COLLECTION = 'model-request-usage'
const FIELDS = ['inputTokens', 'outputTokens', 'totalTokens', 'cacheReadTokens', 'cacheWriteTokens', 'reasoningTokens'] as const
const IDENTITIES = ['groupId', 'runId', 'rootSessionId', 'sessionId', 'requestId'] as const
const count = (value: unknown): value is number => typeof value === 'number' && Number.isSafeInteger(value) && value >= 0
export function normalizeUsageModel(value: unknown): RequestModel | undefined {
  if (!value || typeof value !== 'object') return undefined
  const { id, connection, vision } = value as Partial<RequestModel>
  if (typeof id !== 'string' || !/^[a-z0-9][a-z0-9._:/-]{0,255}$/i.test(id) || id.includes('://') ||
      /^(?:sk-|pk-|hf_|github_pat_|ghp_|AIza|eyJ|www\.|[a-z]:\/|(?:\d{1,3}\.){3}\d{1,3}(?:[:/]|$)|(?:https?|ftp|file|data|ssh|wss?):)/i.test(id) ||
      /^[a-z0-9.-]+\.(?:com|org|net|io|ai|dev|cloud|local|example)(?:[:/]|$)/i.test(id)) return undefined
  return { id, ...(typeof connection === 'string' && /^[a-z][a-z0-9-]{0,63}$/.test(connection) ? { connection } : {}),
    ...(typeof vision === 'boolean' ? { vision } : {}) }
}
function identity(input: RuntimeUsageIdentity): void {
  for (const field of IDENTITIES)
    if (typeof input?.[field] !== 'string' || !input[field].length || input[field].length > 2048)
      throw new RuntimeError('INVALID_ARGUMENT', 'A bounded runtime usage identity is required')
}
function optionalText(value: unknown): void {
  if (value !== undefined && (typeof value !== 'string' || value.length > 512))
    throw new RuntimeError('INVALID_ARGUMENT', 'Runtime usage metadata must be a bounded string')
}
function normalizedUsage(input: AgentTokenUsage | undefined): AgentTokenUsage | undefined {
  if (input === undefined) return undefined
  if (!input || typeof input !== 'object' || Array.isArray(input))
    throw new RuntimeError('INVALID_ARGUMENT', 'SDK usage must contain token counters')
  const result: AgentTokenUsage = {}
  for (const field of FIELDS) {
    const value = input[field]
    if (value === undefined) continue
    if (!count(value)) throw new RuntimeError('INVALID_ARGUMENT', 'SDK token counters must be nonnegative safe integers')
    result[field] = value
  }
  return Object.keys(result).length ? result : undefined
}
function sameIdentity(left: RuntimeUsageIdentity, right: RuntimeUsageIdentity): boolean {
  return IDENTITIES.every(field => left[field] === right[field])
}

export class RuntimeUsageLedger {
  private readonly groups = new Map<string, UsageGroup>()
  constructor(
    private readonly store?: RuntimeUsageStore,
    private readonly budgetRequests?: (groupId: string) => number | undefined,
  ) {}

  private read(groupId: string): UsageGroup {
    const source = this.store
      ? this.store.getControl<UsageGroup>(COLLECTION, groupId)
      : this.groups.get(groupId)
    if (source === undefined) return { schemaVersion: 1, requests: [] }
    if (source.schemaVersion !== 1 || !Array.isArray(source.requests))
      throw new RuntimeError('PROTOCOL_MISMATCH', 'Stored runtime usage has an unsupported schema')
    const requests: UsageRequest[] = []
    const ids = new Set<string>()
    for (const entry of source.requests) {
      identity(entry)
      optionalText(entry.purpose); optionalText(entry.outcome); optionalText(entry.assistantAttemptId)
      if (entry.groupId !== groupId || ids.has(entry.requestId) || !Number.isSafeInteger(entry.revision) || entry.revision < -1 || typeof entry.complete !== 'boolean')
        throw new RuntimeError('PROTOCOL_MISMATCH', 'Stored runtime usage contains an invalid request identity')
      ids.add(entry.requestId)
      const usage = normalizedUsage(entry.usage)
      const model = normalizeUsageModel(entry.model)
      requests.push({
        groupId: entry.groupId, runId: entry.runId, rootSessionId: entry.rootSessionId,
        sessionId: entry.sessionId, requestId: entry.requestId,
        revision: entry.revision, complete: entry.complete,
        ...(entry.purpose !== undefined ? { purpose: entry.purpose } : {}),
        ...(entry.assistantAttemptId !== undefined ? { assistantAttemptId: entry.assistantAttemptId } : {}),
        ...(entry.outcome !== undefined ? { outcome: entry.outcome } : {}),
        ...(usage ? { usage } : {}),
        ...(model ? { model } : {}),
      })
    }
    return { schemaVersion: 1, requests }
  }
  private write(groupId: string, group: UsageGroup): void {
    if (this.store) this.store.putControl(COLLECTION, groupId, group)
    else this.groups.set(groupId, structuredClone(group))
  }

  register(input: RuntimeUsageIdentity): void {
    identity(input); optionalText(input.purpose); optionalText(input.assistantAttemptId)
    const model = normalizeUsageModel(input.model)
    const group = this.read(input.groupId)
    const existing = group.requests.find(request => request.requestId === input.requestId)
    if (existing) {
      if (!sameIdentity(existing, input))
        throw new RuntimeError('CAPABILITY_DENIED', 'A model usage request cannot change its admitted run or session identity')
      return
    }
    group.requests.push({
      groupId: input.groupId, runId: input.runId, rootSessionId: input.rootSessionId,
      sessionId: input.sessionId, requestId: input.requestId,
      ...(input.purpose !== undefined ? { purpose: input.purpose } : {}),
      ...(input.assistantAttemptId !== undefined ? { assistantAttemptId: input.assistantAttemptId } : {}),
      ...(model ? { model } : {}),
      revision: -1, complete: false,
    })
    this.write(input.groupId, group)
  }

  report(input: RuntimeUsageReport): boolean {
    identity(input); optionalText(input.outcome); optionalText(input.assistantAttemptId)
    if (!count(input.revision) || typeof input.complete !== 'boolean')
      throw new RuntimeError('INVALID_ARGUMENT', 'A usage update needs a valid revision and completion state')
    const group = this.read(input.groupId)
    const index = group.requests.findIndex(request => request.requestId === input.requestId)
    const existing = group.requests[index]
    if (!existing || !sameIdentity(existing, input))
      throw new RuntimeError('CAPABILITY_DENIED', 'Usage must match a previously admitted model request')
    if(input.assistantAttemptId!==undefined&&existing.assistantAttemptId!==undefined&&input.assistantAttemptId!==existing.assistantAttemptId)
      throw new RuntimeError('CAPABILITY_DENIED','Usage cannot change its observed SDK assistant attempt')
    if (input.revision <= existing.revision) return false
    const usage = normalizedUsage(input.usage)
    group.requests[index] = {
      ...existing,
      revision: input.revision,
      complete: existing.complete || input.complete,
      ...(input.outcome !== undefined ? { outcome: input.outcome } : {}),
      ...(input.assistantAttemptId !== undefined ? { assistantAttemptId: input.assistantAttemptId } : {}),
      ...(usage ? { usage } : {}),
    }
    this.write(input.groupId, group)
    return true
  }

  completeSessions(groupId:string,runId:string,sessionIds:ReadonlySet<string>,outcome:string):void{
    const group=this.read(groupId)
    let changed=false
    for(const request of group.requests)if(request.runId===runId&&sessionIds.has(request.sessionId)&&!request.complete){request.complete=true;request.outcome=outcome;changed=true}
    if(changed)this.write(groupId,group)
  }

  summary(run: { runId: string; options?: { budgetGroupId?: string } }): AgentUsageProjection {
    const groupId = run.options?.budgetGroupId ?? run.runId
    if (typeof run.runId !== 'string' || !run.runId.length || typeof groupId !== 'string' || !groupId.length)
      throw new RuntimeError('INVALID_ARGUMENT', 'A run and its shared model budget group are required')
    const group = this.read(groupId)
    const budget = this.budgetRequests?.(groupId)
    if (budget !== undefined && !count(budget))
      throw new RuntimeError('INVALID_ARGUMENT', 'The shared model request budget must be an absolute nonnegative count')
    const modelRequests = budget ?? group.requests.length
    const reported: AgentTokenUsage = {}
    const fieldReportedRequests: AgentUsageProjection['fieldReportedRequests'] = {}
    const models = new Map<string, AgentUsageModel>()
    let reportedRequests = 0
    for (const request of group.requests) {
      if (request.model) {
        const key = JSON.stringify(request.model)
        const entry = models.get(key) ?? { ...request.model, requests: 0 }
        entry.requests++
        models.set(key, entry)
      }
      if (request.usage === undefined) continue
      reportedRequests++
      for (const field of FIELDS) {
        const value = request.usage[field]
        if (value === undefined) continue
        const total = (reported[field] ?? 0) + value
        if (!count(total)) throw new RuntimeError('PAYLOAD_LIMIT', 'Reported SDK token totals exceed the safe integer range')
        reported[field] = total
        fieldReportedRequests[field] = (fieldReportedRequests[field] ?? 0) + 1
      }
    }
    return {
      runId: run.runId,
      budgetGroupId: groupId,
      source: 'sdk',
      modelRequests,
      reportedRequests,
      unknownRequests: Math.max(modelRequests, group.requests.length) - reportedRequests,
      pendingRequests: group.requests.filter(request => !request.complete).length,
      ...(models.size ? { models: [...models.values()] } : {}),
      reported,
      fieldReportedRequests,
    }
  }

  sessionSummary(groupId: string, runId: string, sessionId: string): AgentTokenUsage | undefined {
    const group = this.read(groupId)
    const reported: AgentTokenUsage = {}
    let hasUsage = false
    for (const request of group.requests) {
      if (request.runId !== runId || request.sessionId !== sessionId || request.usage === undefined) continue
      hasUsage = true
      for (const field of FIELDS) {
        const value = request.usage[field]
        if (value === undefined) continue
        const total = (reported[field] ?? 0) + value
        if (count(total)) reported[field] = total
      }
    }
    return hasUsage ? reported : undefined
  }
}
