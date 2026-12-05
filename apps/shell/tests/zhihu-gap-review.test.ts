import { EventEmitter } from 'node:events'
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { createServer, type ServerResponse } from 'node:http'
import type { AddressInfo } from 'node:net'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { WebContents } from 'electron'
import { afterEach, describe, expect, it, vi } from 'vitest'
import {
  markdownPassages, orderedWritingReviews, updateWritingReviewsAfterDecision,
  type GapReviewRequest, type GapReviewResult, type WritingContext, type WritingReview, type WritingTask,
} from '../../../packages/ui/src/zhihu-writing'
import { candidateMaterialMatch, priorityGapPassages } from '../../../packages/ui/src/zhihu-material-match'
import { checkedGapRequest, checkedGapResult, gapModelSources, installZhihuWriting } from '../src/main/zhihu-writing-ipc'

const harness = vi.hoisted(() => ({
  directory: '',
  handlers: new Map<string, (event: unknown, ...args: unknown[]) => unknown>(),
}))
vi.mock('electron', () => ({
  app: { getPath: () => harness.directory },
  dialog: {},
  shell: {},
  ipcMain: { handle: (channel: string, handler: (event: unknown, ...args: unknown[]) => unknown) => harness.handlers.set(channel, handler) },
}))

const question = { title: 'How should battery dependability be tested?', url: 'https://www.zhihu.com/question/421', origin: 'manual' } as const
const original = ['Battery performance depends on temperature.',
  'Battery dependability needs a baseline.', 'Battery charging conditions should be recorded.']
const sourceA = { id: 'selected', title: 'Reported discussion', excerpt: 'Reviewers asked about the control condition.',
  origin: 'official' as const, coverage: 'summary', fetchedAt: '2026-12-06T03:00:00Z' }
const sourceB = { ...sourceA, id: 'unselected', title: 'Private user source', excerpt: 'DO-NOT-SEND THIS PRIVATE MATERIAL' }
const task: WritingTask = { question, sources: [sourceA, sourceB], reviews: [] }
const revision = 'ab'.repeat(32)
const nextVersion = 'cd'.repeat(32)
const request = (value: number, overrides: Partial<GapReviewRequest> = {}): GapReviewRequest => ({
  requestId: 'local-model-request', revision: value, version: revision, passages: [...original],
  sourceIds: [sourceA.id], evidence: '', ...overrides,
})
const cleanups: Array<() => Promise<void> | void> = []
afterEach(async () => {
  for (const cleanup of cleanups.splice(0).reverse()) await cleanup()
  harness.handlers.clear()
})

function context(): WritingContext {
  return { id: 'main-manuscript', revision: 3, mirror: false, title: 'Battery notes', directory: 'local-only', task }
}

function finding(paragraph = 1, after = 'Explain how temperature affects the comparison before choosing a benchmark.', source = 1) {
  return { paragraph, after, reason: 'The question asks how to test dependability and the control condition remains unclear.', sources: [source] }
}

describe('priority gap selection, evidence and review snapshots', () => {
  it('ranks actual, unique prose and marks unmatched terms in a search candidate', () => {
    const passages = markdownPassages([
      '# Report', original[0], original[1], 'Incidental line.', '~~~', original[0], '~~~', original[2],
    ].join('\n'))
    expect(passages).not.toContain(original[0])
    expect(priorityGapPassages(question.title, passages)).toEqual([original[1], original[2], 'Incidental line.'])
    expect(priorityGapPassages(question.title, [...original, original[0]], new Set([original[2]]))).toEqual([original[1]])
    expect(candidateMaterialMatch('battery dependability versus humidity', passages)).toMatchObject({
      passage: original[1], toVerify: expect.arrayContaining(['humidity']),
    })
  })

  it('rejects oversized, stale and out-of-task model inputs and preserves unknown evidence boundaries', () => {
    const current = context()
    expect(() => checkedGapRequest(current, request(2))).toThrow('Invalid priority review')
    expect(() => checkedGapRequest(current, request(3, { passages: [...original, 'extra'] }))).toThrow('Invalid priority review')
    expect(() => checkedGapRequest(current, request(3, { passages: ['x'.repeat(2401)] }))).toThrow('Invalid priority review')
    expect(() => checkedGapRequest(current, request(3, { passages: ['x'.repeat(2399), 'a'.repeat(2399), 'b'.repeat(2399)] }))).toThrow('Invalid priority review')
    expect(() => checkedGapRequest(current, request(3, { sourceIds: ['foreign'] }))).toThrow('Invalid priority review')
    expect(() => checkedGapRequest(current, request(3, { passages: [original[0]!, original[0]!] }))).toThrow('Invalid priority review')
    const allowed = checkedGapRequest(current, request(3))
    const sources = gapModelSources(current, allowed.sourceIds)
    const checked = checkedGapResult({ findings: [
      { ...finding(), before: 'should never be taken from the model', fakeEvidence: 'untrusted' },
      finding(2, 'We personally measured a 99% improvement.'),
      finding(3, '# Structural change'),
    ] }, allowed, sources, question.url)
    expect(checked).toMatchObject({ withheld: 2, reviews: [{
      before: original[0], basis: [sourceA.id], evidenceState: 'summary', origin: 'model',
      questionUrl: question.url, batchId: allowed.requestId, version: allowed.version, status: 'pending',
    }] })
    expect(JSON.stringify(checked)).not.toContain('should never')
    expect(() => checkedGapResult({ findings: [finding(4)] }, allowed, sources, question.url)).toThrow('valid paragraph or source')
    expect(() => checkedGapResult({ findings: [finding(1), finding(1)] }, allowed, sources, question.url)).toThrow('valid paragraph or source')
    expect(() => checkedGapResult({ findings: [finding(1, 'Known change.', 2)] }, allowed, sources, question.url)).toThrow('valid paragraph or source')
  })

  it('rebases only exact, uniquely locatable siblings and prioritizes recent pending history', () => {
    const input = request(3)
    const batch = checkedGapResult({ findings: [finding(1), finding(2), finding(3)] }, input, [sourceA], question.url).reviews
    const old = { ...batch[1]!, id: 'old', batchId: 'prior' }
    const wrongVersion = { ...batch[1]!, id: 'manually-edited', version: 'ff'.repeat(32) }
    const updated = updateWritingReviewsAfterDecision([old, ...batch, wrongVersion], batch[0]!, 'accepted', {
      previousVersion: revision, currentVersion: nextVersion, currentPassages: [original[1]!, original[2]!, original[2]!],
    })
    expect(updated.map(item => [item.status, item.version])).toEqual([
      ['pending', revision], ['accepted', revision], ['pending', nextVersion], ['pending', revision], ['pending', 'ff'.repeat(32)],
    ])
    const reviewHistory = orderedWritingReviews(updated, question.url)
    expect(reviewHistory.slice(0, 2).map(item => item.before)).toEqual([original[1], original[1]])
    expect(reviewHistory.at(-1)?.status).toBe('accepted')
  })
})

type Payload = { model: string; messages: { role: string; content: string }[] }
function answer(res: ServerResponse, payload: unknown) {
  res.setHeader('content-type', 'application/json')
  res.end(JSON.stringify({ choices: [{ message: { content: JSON.stringify(payload) } }] }))
}
async function liveFixture(onModel: (payload: Payload, response: ServerResponse) => void) {
  harness.directory = mkdtempSync(join(tmpdir(), 'neuprose-gap-review-'))
  cleanups.push(() => rmSync(harness.directory, { recursive: true, force: true }))
  const server = createServer(async (req, res) => {
    const body: Buffer[] = []
    for await (const chunk of req) body.push(Buffer.from(chunk))
    if (req.url !== '/v1/chat/completions') { res.writeHead(404).end(); return }
    onModel(JSON.parse(Buffer.concat(body).toString('utf8')) as Payload, res)
  })
  await new Promise<void>(resolve => server.listen(0, '127.0.0.1', resolve))
  cleanups.push(async () => {
    server.closeAllConnections()
    await new Promise<void>(resolve => server.close(() => resolve()))
  })
  const baseUrl = 'http://127.0.0.1:' + (server.address() as AddressInfo).port + '/v1'
  const configuration = { baseUrl, apiKey: 'fixture-local-gap-secret', model: 'fixture-writer' }
  writeFileSync(join(harness.directory, 'ai-settings.json'), JSON.stringify({
    provider: 'custom', customEndpoint: 'fixture', customEndpoints: [{ id: 'fixture', name: 'Fixture', ...configuration }],
    providers: { custom: configuration },
  }))
  const wc = Object.assign(new EventEmitter(), { mainFrame: {}, isDestroyed: () => false })
  const other = Object.assign(new EventEmitter(), { mainFrame: {}, isDestroyed: () => false })
  let manuscriptId = 'battery-doc'
  let gate: Promise<void> | undefined
  installZhihuWriting({
    fallback: harness.directory,
    async bound(sender: WebContents) {
      if (sender === (other as unknown as WebContents))
        return { kind: 'docs', documentId: 'other-doc', workspaceId: 'other-workspace', title: 'Other doc' }
      await gate
      return { kind: 'markdown', documentId: manuscriptId, workspaceId: 'battery-workspace', title: 'Battery notes' }
    },
    async open() { return false },
    async locate() { return false },
  })
  const route = harness.handlers.get('neuprose:zhihu-writing')!
  const invoke = (action: string, ...args: unknown[]) => route({ sender: wc, senderFrame: wc.mainFrame }, action, ...args) as Promise<unknown>
  const invokeOther = (action: string, ...args: unknown[]) => route({ sender: other, senderFrame: other.mainFrame }, action, ...args) as Promise<unknown>
  const initial = await invoke('load') as WritingContext
  const stored = await invoke('store', initial.id, initial.revision, task) as WritingContext
  return {
    invoke, invokeOther, stored, changeManuscript: () => { manuscriptId = 'new-doc' },
    deferBinding: (pending?: Promise<void>) => { gate = pending },
  }
}

describe('real local model request through the writing IPC', () => {
  it('sends one bounded request with only selected passages, question and authorized source excerpts', async () => {
    const observed: Payload[] = []
    const fixture = await liveFixture((payload, response) => {
      observed.push(payload)
      answer(response, { findings: [finding()] })
    })
    const { stored, invoke } = fixture
    const result = await invoke('reviewGaps', stored.id, request(stored.revision, { passages: original.slice(0, 2) })) as GapReviewResult
    expect(observed).toHaveLength(1)
    expect(observed[0]?.model).toBe('fixture-writer')
    const input = JSON.parse(observed[0]!.messages.find(message => message.role === 'user')!.content)
    expect(input).toEqual({
      question: question.title, passages: original.slice(0, 2).map((text, index) => ({ paragraph: index + 1, text })),
      authorEvidence: '', sources: [{ source: 1, title: sourceA.title, excerpt: sourceA.excerpt, coverage: 'summary', origin: 'official' }],
    })
    expect(JSON.stringify(observed)).not.toContain(sourceB.excerpt)
    expect(result.reviews).toMatchObject([{ before: original[0], status: 'pending' }])
    expect((await invoke('load') as WritingContext).task.reviews).toEqual([])
    const saved = await invoke('store', stored.id, stored.revision, { ...task, reviews: result.reviews }) as WritingContext
    expect(saved.task.reviews).toMatchObject([{ batchId: 'local-model-request', priority: 1, status: 'pending' }])
  })

  it('cancels before binding completes and rejects late responses from a changed manuscript', async () => {
    const observed: ServerResponse[] = []
    const fixture = await liveFixture((_payload, response) => { observed.push(response) })
    let release!: () => void
    fixture.deferBinding(new Promise(resolve => { release = resolve }))
    const cancelled = fixture.invoke('reviewGaps', fixture.stored.id, request(fixture.stored.revision))
    const rejection = expect(cancelled).rejects.toThrow(/abort/i)
    expect(await fixture.invokeOther('cancelModelRequest', fixture.stored.id, 'local-model-request')).toBe(false)
    expect(await fixture.invoke('cancelModelRequest', fixture.stored.id, 'local-model-request')).toBe(true)
    release()
    await rejection
    expect(observed).toHaveLength(0)

    const pending = fixture.invoke('reviewGaps', fixture.stored.id, request(fixture.stored.revision))
    const stale = expect(pending).rejects.toThrow('target manuscript')
    await vi.waitFor(() => expect(observed).toHaveLength(1))
    fixture.changeManuscript()
    answer(observed[0]!, { findings: [finding()] })
    await stale
  })

  it('cancels one-paragraph reviews and answer composition without changing saved sources or cards', async () => {
    const observed: ServerResponse[] = []
    const fixture = await liveFixture((_payload, response) => { observed.push(response) })
    const { stored, invoke } = fixture
    for (const [action, args, requestId] of [
      ['suggest', [original[0], question.title, [sourceA], ''], 'single-request'],
      ['compose', [stored.revision, original.slice(0, 1)], 'compose-request'],
    ] as const) {
      const pending = invoke(action, stored.id, ...args, requestId)
      const cancelled = expect(pending).rejects.toThrow(/abort/i)
      const callCount = action === 'suggest' ? 1 : 2
      await vi.waitFor(() => expect(observed).toHaveLength(callCount))
      expect(await invoke('cancelModelRequest', stored.id, requestId)).toBe(true)
      await cancelled
      expect((await invoke('load') as WritingContext).task).toEqual(task)
    }
  })
})
