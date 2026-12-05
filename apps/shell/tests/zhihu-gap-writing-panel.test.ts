// @vitest-environment jsdom
import { webcrypto } from 'node:crypto'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { ZhihuWriting } from '../../../packages/ui/src/ZhihuWriting'
import type {
  GapReviewRequest, GapReviewResult, WritingBridge, WritingContext, WritingSource, WritingTask,
} from '../../../packages/ui/src/zhihu-writing'

const COLD = 'Battery dependability changes in cold conditions.'
const BASELINE = 'Battery baseline measurements use the same instrument.'
const SCHEDULE = 'Battery charging times provide a consistent schedule.'
const EXTRA = 'This unrelated passage should never be selected automatically.'
const QUESTION = { title: 'Battery dependability baseline and charging conditions',
  url: 'https://www.zhihu.com/question/419', origin: 'manual' } as const
const SOURCES: WritingSource[] = [{
  id: 'one', title: 'Analysis notes', excerpt: 'Record the comparison condition.',
  origin: 'manual', coverage: 'excerpt', fetchedAt: '2026-12-06T00:00:00Z',
}, {
  id: 'two', title: 'Published discussion', excerpt: 'This compares runs at similar temperatures.',
  origin: 'official', coverage: 'summary', fetchedAt: '2026-12-06T00:00:00Z',
}]
let root: Root | undefined
beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  vi.stubGlobal('crypto', webcrypto)
})
afterEach(async () => {
  if (root) await act(async () => root?.unmount())
  root = undefined
  delete window.zhihuWriting
  document.body.replaceChildren()
  vi.unstubAllGlobals()
})

function button(text: string, target: ParentNode = document): HTMLButtonElement {
  const found = [...target.querySelectorAll('button')].find(node => node.textContent?.trim() === text)
  if (!found) throw new Error('Button unavailable: ' + text)
  return found
}
async function click(element: HTMLElement) {
  await act(async () => { element.click() })
}
async function waitFor(check: () => void) {
  await vi.waitFor(async () => { await act(async () => {}); check() }, { interval: 10 })
}
const testId = (id: string) => document.querySelector<HTMLElement>('[data-testid="' + id + '"]')!
const cards = () => [...document.querySelectorAll<HTMLElement>('[data-testid="zhihu-review"]')]
const check = (title: string) => [...document.querySelectorAll('label')]
  .find(label => label.textContent?.trim() === title)?.querySelector<HTMLInputElement>('input[type="checkbox"]')

function answer(input: GapReviewRequest): GapReviewResult {
  return {
    withheld: 0,
    reviews: input.passages.map((before, index) => ({
      id: 'card-' + index, batchId: input.requestId, priority: index + 1,
      questionUrl: QUESTION.url, before, after: before + ' State the comparison condition.',
      reason: 'The question needs the applicable test condition.', basis: input.sourceIds,
      evidence: input.evidence, evidenceState: 'missing', origin: 'model', version: input.version, status: 'pending',
    })),
  }
}
async function mount(reviewHandler: WritingBridge['reviewGaps'] = async (_id, input) => answer(input)) {
  let manuscript = [COLD, BASELINE, SCHEDULE, EXTRA].join('\n')
  let current: WritingContext = { id: 'manuscript', revision: 1, mirror: false, title: 'Battery report',
    directory: 'local-directory', task: { question: QUESTION, sources: SOURCES, reviews: [] } }
  const api = {
    load: vi.fn(async () => current),
    store: vi.fn(async (_id: string, revision: number, task: WritingTask) => {
      expect(revision).toBe(current.revision)
      current = { ...current, revision: revision + 1, task }
      return current
    }),
    reviewGaps: vi.fn(reviewHandler),
    cancelModelRequest: vi.fn(async () => true),
    exportDraft: vi.fn(async () => null),
  }
  window.zhihuWriting = api as unknown as WritingBridge
  const host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
  const surface = {
    read() { return { text: manuscript, passages: manuscript.split('\n') } },
    locate: vi.fn((quote: string) => manuscript.split('\n').includes(quote)),
    replace: vi.fn((before: string, after: string) => {
      if (!manuscript.split('\n').includes(before)) return false
      manuscript = manuscript.replace(before, () => after)
      return true
    }),
  }
  await act(async () => root!.render(createElement(ZhihuWriting, { surface, lang: 'en' })))
  await click(button('Zhihu writing'))
  return { api, current: () => current, text: () => manuscript, surface,
    authorEdit: () => { manuscript += '\nA manually added passage.' } }
}

it('previews at most three exact passages, sends the chosen two, and accepts both batch cards in sequence', async () => {
  const fixture = await mount()
  await click(check(SOURCES[0]!.title)!)
  await click(testId('zhihu-gap-plan'))
  await waitFor(() => expect(testId('zhihu-gap-preview')).not.toBeNull())
  const preview = testId('zhihu-gap-preview')
  expect(preview.textContent).not.toContain(EXTRA)
  expect(preview.querySelectorAll('input:checked')).toHaveLength(3)
  await click(preview.querySelectorAll<HTMLInputElement>('input')[2]!)
  await click(testId('zhihu-gap-send'))
  await waitFor(() => expect(fixture.current().task.reviews).toHaveLength(2))
  const input = fixture.api.reviewGaps.mock.calls[0]![1]
  expect(input.passages).toHaveLength(2)
  expect(input.passages.every(item => [COLD, BASELINE, SCHEDULE].includes(item))).toBe(true)
  expect(input.sourceIds).toEqual(['one'])
  expect(cards()).toHaveLength(2)
  expect(fixture.surface.replace).not.toHaveBeenCalled()
  await click(button('Locate passage', cards()[0]!))
  expect(fixture.surface.locate).toHaveBeenCalledWith(input.passages[0])
  await click(button('Accept', cards()[0]!))
  await waitFor(() => expect(fixture.current().task.reviews[0]?.status).toBe('accepted'))
  await click(button('Accept', cards()[0]!))
  await waitFor(() => expect(fixture.current().task.reviews[1]?.status).toBe('accepted'))
  expect(fixture.surface.replace).toHaveBeenCalledTimes(2)
  expect(fixture.current().task.reviews.map(item => item.status)).toEqual(['accepted', 'accepted'])
  expect(fixture.text()).toContain(EXTRA)
})

it('ignores a cancelled batch result and stops sibling adoption after a genuine author edit', async () => {
  let finish: (value: GapReviewResult) => void = () => {}
  const fixture = await mount()
  fixture.api.reviewGaps.mockImplementationOnce(async () => {
    return new Promise<GapReviewResult>(resolve => { finish = resolve })
  })
  await click(testId('zhihu-gap-plan'))
  await waitFor(() => expect(testId('zhihu-gap-preview')).not.toBeNull())
  await click(testId('zhihu-gap-send'))
  await waitFor(() => expect(fixture.api.reviewGaps).toHaveBeenCalled())
  const staleInput = fixture.api.reviewGaps.mock.calls[0]![1]
  await click(testId('zhihu-gap-cancel'))
  await act(async () => { finish(answer(staleInput)) })
  expect(fixture.api.cancelModelRequest).toHaveBeenCalledWith('manuscript', staleInput.requestId)
  expect(fixture.api.store).not.toHaveBeenCalled()
  expect(cards()).toHaveLength(0)
  await click(testId('zhihu-gap-send'))
  await waitFor(() => expect(fixture.current().task.reviews).toHaveLength(3))
  expect(cards()).toHaveLength(3)
  await click(button('Accept', cards()[0]!))
  await waitFor(() => expect(fixture.current().task.reviews[0]?.status).toBe('accepted'))
  fixture.authorEdit()
  await click(button('Accept', cards()[0]!))
  await waitFor(() => expect(document.querySelector('[role="alert"]')?.textContent).toMatch(/changed/i))
  expect(fixture.surface.replace).toHaveBeenCalledTimes(1)
  expect(fixture.current().task.reviews.map(item => item.status)).toEqual(['accepted', 'pending', 'pending'])
  expect(document.querySelector('[role="alert"]')?.textContent).toMatch(/changed/i)
})

it('resets comparison when a source is unchecked or removed and exports an ordinary draft', async () => {
  const fixture = await mount()
  await click(check(SOURCES[0]!.title)!)
  await click(check(SOURCES[1]!.title)!)
  await click(check('Compare viewpoints and conditions')!)
  await click(check(SOURCES[0]!.title)!)
  expect(check('Compare viewpoints and conditions')).toBeUndefined()
  await click(check(SOURCES[0]!.title)!)
  expect(check('Compare viewpoints and conditions')?.checked).toBe(false)
  await click(check('Compare viewpoints and conditions')!)
  const source = check(SOURCES[1]!.title)?.closest('article')!
  await click(button('Remove', source))
  expect(check('Compare viewpoints and conditions')).toBeUndefined()
  await click(check(COLD)!)
  await click(button('Save answer'))
  expect(fixture.api.exportDraft).toHaveBeenCalledWith('manuscript', expect.any(Number), [COLD], false, [], undefined)
})
