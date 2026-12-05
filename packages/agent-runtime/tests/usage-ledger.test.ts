import { afterEach, expect, it } from 'vitest'
import { mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { ControlLedger } from '../src/ledger'
import { RuntimeUsageLedger, type RuntimeUsageIdentity } from '../src/usage-ledger'

const identity: RuntimeUsageIdentity = { groupId: 'shared-source-run', runId: 'source-run', rootSessionId: 'root-session', sessionId: 'root-session', requestId: 'root-request', purpose: 'conversation' }
const summaryRun = { runId: 'source-run', options: { budgetGroupId: identity.groupId } }
const temporary: string[] = []
afterEach(() => { for (const directory of temporary.splice(0)) rmSync(directory, { recursive: true, force: true }) })

it('aggregates parent, child and workflow requests under one absolute shared budget without double-counting reasoning or cache', () => {
  const ledger = new RuntimeUsageLedger(undefined, groupId => groupId === identity.groupId ? 5 : undefined)
  const child = { ...identity, sessionId: 'child-session', requestId: 'child-request' }
  const workflow = { ...identity, runId: 'workflow-target-run', rootSessionId: 'workflow-root', sessionId: 'workflow-root', requestId: 'workflow-request' }
  ledger.register(identity); ledger.register(child); ledger.register(workflow); ledger.register(child)
  ledger.report({ ...identity, revision: 1, complete: true, usage: { inputTokens: 10, outputTokens: 4, totalTokens: 20, cacheReadTokens: 6, reasoningTokens: 3 } })
  ledger.report({ ...child, revision: 1, complete: true, usage: { inputTokens: 5, outputTokens: 2, cacheWriteTokens: 8 } })
  expect(ledger.summary(summaryRun)).toEqual({
    runId: summaryRun.runId, budgetGroupId: identity.groupId, source: 'sdk', modelRequests: 5,
    reportedRequests: 2, unknownRequests: 3, pendingRequests: 1,
    reported: { inputTokens: 15, outputTokens: 6, totalTokens: 20, cacheReadTokens: 6, cacheWriteTokens: 8, reasoningTokens: 3 },
    fieldReportedRequests: { inputTokens: 2, outputTokens: 2, totalTokens: 1, cacheReadTokens: 1, cacheWriteTokens: 1, reasoningTokens: 1 },
  })
  const fromTarget = ledger.summary({ runId: workflow.runId, options: { budgetGroupId: identity.groupId } })
  expect(fromTarget.modelRequests).toBe(5)
  expect(fromTarget.reported).toEqual(ledger.summary(summaryRun).reported)
})

it('uses the latest revision per request and preserves a sample when completion carries no usage', () => {
  const ledger = new RuntimeUsageLedger()
  ledger.register(identity)
  expect(ledger.report({ ...identity, revision: 0, complete: false, usage: { inputTokens: 9, outputTokens: 2, cacheReadTokens: 4 } })).toBe(true)
  expect(ledger.report({ ...identity, revision: 0, complete: false, usage: { inputTokens: 900 } })).toBe(false)
  expect(ledger.report({ ...identity, revision: 2, complete: false, usage: { inputTokens: 11, outputTokens: 3 } })).toBe(true)
  expect(ledger.report({ ...identity, revision: 1, complete: true, usage: { totalTokens: 999 } })).toBe(false)
  expect(ledger.report({ ...identity, revision: 3, complete: true, outcome: 'completed' })).toBe(true)
  const summary = ledger.summary(summaryRun)
  expect(summary).toMatchObject({ modelRequests: 1, reportedRequests: 1, unknownRequests: 0, pendingRequests: 0, reported: { inputTokens: 11, outputTokens: 3 }, fieldReportedRequests: { inputTokens: 1, outputTokens: 1 } })
  expect(summary.reported).not.toHaveProperty('cacheReadTokens')
  expect(summary.reported).not.toHaveProperty('totalTokens')
  expect(summary.fieldReportedRequests).not.toHaveProperty('cacheReadTokens')
})

it('keeps missing fields and no-usage completed requests unknown while retaining explicit SDK zero samples', () => {
  const ledger = new RuntimeUsageLedger(undefined, () => 4)
  const unknown = { ...identity, requestId: 'unknown-request' }
  ledger.register(identity); ledger.register(unknown)
  ledger.report({ ...identity, revision: 1, complete: true, usage: { inputTokens: 0, outputTokens: 0 } })
  ledger.report({ ...unknown, revision: 1, complete: true })
  expect(ledger.summary(summaryRun)).toMatchObject({ modelRequests: 4, reportedRequests: 1, unknownRequests: 3, pendingRequests: 0, reported: { inputTokens: 0, outputTokens: 0 }, fieldReportedRequests: { inputTokens: 1, outputTokens: 1 } })
  expect(ledger.summary(summaryRun).reported).not.toHaveProperty('totalTokens')
  expect(new RuntimeUsageLedger(undefined, () => 2).summary(summaryRun)).toMatchObject({ modelRequests: 2, reportedRequests: 0, unknownRequests: 2, pendingRequests: 0, reported: {}, fieldReportedRequests: {} })
})

it('restores unique requests and the last accepted revisions from the actual durable control store', () => {
  const directory = mkdtempSync(join(tmpdir(), 'neuprose-usage-ledger-')); temporary.push(directory)
  const path = join(directory, 'ledger.json')
  const firstStore = new ControlLedger(path)
  try {
    const ledger = new RuntimeUsageLedger(firstStore, () => 2)
    ledger.register(identity)
    ledger.report({ ...identity, revision: 4, complete: false, usage: { inputTokens: 12, outputTokens: 3, totalTokens: 15 } })
  } finally { firstStore.close() }
  const reopened = new ControlLedger(path)
  try {
    const ledger = new RuntimeUsageLedger(reopened, () => 2)
    expect(ledger.report({ ...identity, revision: 4, complete: false, usage: { inputTokens: 999 } })).toBe(false)
    expect(ledger.report({ ...identity, revision: 5, complete: true })).toBe(true)
    ledger.register(identity)
    expect(ledger.summary(summaryRun)).toMatchObject({ modelRequests: 2, reportedRequests: 1, unknownRequests: 1, pendingRequests: 0, reported: { inputTokens: 12, outputTokens: 3, totalTokens: 15 } })
  } finally { reopened.close() }
})

it('persists only the admitted model and connection while leaving unreported tokens and historical models unknown', () => {
  const directory = mkdtempSync(join(tmpdir(), 'neuprose-model-usage-')); temporary.push(directory)
  const path = join(directory, 'ledger.json')
  const first = new ControlLedger(path)
  try {
    const usage = new RuntimeUsageLedger(first)
    const writer = { ...identity, requestId: 'writing', model: { id: 'scope/writer-v2', connection: 'custom', vision: true,
      url: 'https://private.example.com/v1', apiKey: 'fixture-secret' } }
    const planner = { ...identity, requestId: 'planning', model: { id: 'long-plan:latest', connection: 'custom', vision: false } }
    usage.register(writer)
    usage.register(planner)
    usage.register({ ...identity, requestId: 'legacy' })
    usage.register({ ...identity, requestId: 'invalid', model: { id: 'https://user:password@example.com/endpoint' } })
    usage.register({ ...identity, requestId: 'secret', model: { id: 'sk-fixture-secret' } })
    usage.report({ ...writer, revision: 0, complete: true, usage: { outputTokens: 0 } })
    usage.report({ ...planner, revision: 0, complete: true })
    const persisted = JSON.stringify(first.getControl('model-request-usage', identity.groupId))
    expect(persisted).not.toMatch(/private\.example|\/v1|password|fixture-secret|apiKey/)
  } finally { first.close() }
  const reopened = new ControlLedger(path)
  try {
    expect(new RuntimeUsageLedger(reopened).summary(summaryRun)).toMatchObject({ modelRequests: 5, reportedRequests: 1, unknownRequests: 4,
      reported: { outputTokens: 0 }, models: [{ id: 'scope/writer-v2', connection: 'custom', vision: true, requests: 1 },
        { id: 'long-plan:latest', connection: 'custom', vision: false, requests: 1 }] })
  } finally { reopened.close() }
})

it('rejects unregistered or changed request ownership and invalid counters before mutating accounting', () => {
  const ledger = new RuntimeUsageLedger()
  ledger.register(identity)
  for (const changed of [{ runId: 'other-run' }, { rootSessionId: 'other-root' }, { sessionId: 'other-session' }]) {
    expect(() => ledger.register({ ...identity, ...changed })).toThrowError(expect.objectContaining({ code: 'CAPABILITY_DENIED' }))
    expect(() => ledger.report({ ...identity, ...changed, revision: 0, complete: true, usage: { inputTokens: 100 } })).toThrowError(expect.objectContaining({ code: 'CAPABILITY_DENIED' }))
  }
  expect(() => ledger.report({ ...identity, groupId: 'foreign-group', revision: 0, complete: true })).toThrowError(expect.objectContaining({ code: 'CAPABILITY_DENIED' }))
  expect(() => ledger.report({ ...identity, requestId: 'not-admitted', revision: 0, complete: true })).toThrowError(expect.objectContaining({ code: 'CAPABILITY_DENIED' }))
  expect(() => ledger.report({ ...identity, revision: 0, complete: true, usage: { outputTokens: -1 } })).toThrowError(expect.objectContaining({ code: 'INVALID_ARGUMENT' }))
  expect(ledger.summary(summaryRun)).toMatchObject({ modelRequests: 1, reportedRequests: 0, unknownRequests: 1, pendingRequests: 1, reported: {} })
})
