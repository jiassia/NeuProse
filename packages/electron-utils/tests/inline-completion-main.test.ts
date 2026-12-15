import { EventEmitter } from 'node:events'
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { WebContents } from 'electron'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

const mocks = vi.hoisted(() => ({
  handlers: new Map<string, (...args: any[]) => any>(),
  complete: vi.fn(),
  userData: '',
}))
vi.mock('electron', () => ({
  app: { getPath: () => mocks.userData },
  ipcMain: { handle: (name: string, handler: (...args: any[]) => any) => mocks.handlers.set(name, handler) },
}))
vi.mock('@neuprose/ai-provider', async original => ({
  ...(await original<typeof import('@neuprose/ai-provider')>()),
  completeText: (...args: unknown[]) => mocks.complete(...args),
}))

function editor(id: number, mode: 'markdown' | 'docs') {
  const wc = Object.assign(new EventEmitter(), {
    id, mainFrame: { url: `neuprose-app://${mode}/index.html` }, isDestroyed: () => false,
  }) as unknown as WebContents
  return { wc, event: { sender: wc, senderFrame: wc.mainFrame } }
}

async function configure(model = 'deepseek-flash', acceptKey?: 'Tab' | 'Alt+Enter') {
  const { defaultAiSettings } = await import('@neuprose/ai-provider')
  const settings = defaultAiSettings()
  settings.providers.deepseek = { apiKey: 'fixture-secret', model: 'chat-model' }
  settings.completion = { enabled: true, provider: 'deepseek', model, thinking: 'auto' }
  if (acceptKey) settings.inlineCompletion = { acceptKey }
  else delete settings.inlineCompletion
  await writeFile(join(mocks.userData, 'ai-settings.json'), JSON.stringify(settings))
}

beforeEach(async () => {
  vi.resetModules()
  mocks.handlers.clear()
  mocks.complete.mockReset()
  mocks.userData = await mkdtemp(join(tmpdir(), 'inline-completion-'))
})
afterEach(async () => { await rm(mocks.userData, { recursive: true, force: true }) })

describe('Markdown and Word completion IPC', () => {
  it('requires a configured model, binds each main frame and does not expose credentials', async () => {
    const main = await import('../src/inline-completion-main')
    const { wc, event } = editor(1, 'markdown')
    main.grantInlineCompletion(wc, 'markdown', wc.mainFrame.url)
    const getStatus = mocks.handlers.get('inline-completion:status')!
    const request = mocks.handlers.get('inline-completion:request')!
    expect((await getStatus(event)).enabled).toBe(false)
    expect(await request(event, { requestId: 'a', prefix: '', suffix: '', context: '', mode: 'markdown' }))
      .toMatchObject({ text: '' })
    expect(mocks.complete).not.toHaveBeenCalled()
    await configure()
    const selected = await getStatus(event)
    expect(selected.enabled).toBe(true)
    expect(selected.acceptKey).toBe('Tab')
    expect(JSON.stringify(selected)).not.toContain('fixture-secret')
    await expect(getStatus({ ...event, senderFrame: { url: wc.mainFrame.url } })).rejects.toThrow('Unauthorized')
    expect(await request(event, { requestId: 'b', prefix: '', suffix: '', context: '', mode: 'word' }))
      .toEqual({ text: '' })
    mocks.complete.mockResolvedValue('续写')
    expect(await request(event, { requestId: 'c', prefix: '前', suffix: '后', context: '段落', mode: 'markdown' }))
      .toEqual({ text: '续写', configKey: selected.configKey })
    main.revokeInlineCompletion(wc)
    await expect(getStatus(event)).rejects.toThrow('Unauthorized')
  })

  it('cancels only the owning sender and ignores late responses', async () => {
    await configure()
    const main = await import('../src/inline-completion-main')
    const markdown = editor(1, 'markdown'), word = editor(2, 'docs')
    main.grantInlineCompletion(markdown.wc, 'markdown', markdown.wc.mainFrame.url)
    main.grantInlineCompletion(word.wc, 'word', word.wc.mainFrame.url)
    let finish!: (text: string) => void
    mocks.complete.mockImplementation(() => new Promise(resolve => { finish = resolve }))
    const request = mocks.handlers.get('inline-completion:request')!
    const cancel = mocks.handlers.get('inline-completion:cancel')!
    const pending = request(markdown.event, { requestId: 'shared', prefix: '', suffix: '', context: '', mode: 'markdown' })
    const signal = mocks.complete.mock.calls[0]![2] as AbortSignal
    cancel(word.event, 'shared')
    expect(signal.aborted).toBe(false)
    cancel(markdown.event, 'other')
    expect(signal.aborted).toBe(false)
    cancel(markdown.event, 'shared')
    expect(signal.aborted).toBe(true)
    finish('late result')
    expect(await pending).toEqual({ text: '' })
  })

  it('stops an old model request when settings change', async () => {
    await configure()
    const main = await import('../src/inline-completion-main')
    const word = editor(3, 'docs')
    main.grantInlineCompletion(word.wc, 'word', word.wc.mainFrame.url)
    let finish!: (text: string) => void
    mocks.complete.mockImplementation(() => new Promise(resolve => { finish = resolve }))
    const getStatus = mocks.handlers.get('inline-completion:status')!
    const oldKey = await (await getStatus(word.event)).configKey
    const pending = mocks.handlers.get('inline-completion:request')!(word.event,
      { requestId: 'old', prefix: '前文', suffix: '后文', context: '正文', mode: 'word' })
    const signal = mocks.complete.mock.calls[0]![2] as AbortSignal
    await configure('deepseek-v4-pro')
    main.invalidateInlineCompletions()
    expect(signal.aborted).toBe(true)
    expect((await getStatus(word.event)).configKey).not.toBe(oldKey)
    finish('outdated')
    expect(await pending).toEqual({ text: '' })
  })

  it('reads a changed acceptance key and invalidates the current suggestion', async () => {
    await configure()
    const main = await import('../src/inline-completion-main')
    const word = editor(4, 'docs')
    main.grantInlineCompletion(word.wc, 'word', word.wc.mainFrame.url)
    let finish!: (text: string) => void
    mocks.complete.mockImplementation(() => new Promise(resolve => { finish = resolve }))
    const getStatus = mocks.handlers.get('inline-completion:status')!
    const before = await getStatus(word.event)
    const pending = mocks.handlers.get('inline-completion:request')!(word.event,
      { requestId: 'key-change', prefix: '', suffix: '', context: '', mode: 'word' })
    const signal = mocks.complete.mock.calls[0]![2] as AbortSignal
    await configure('deepseek-flash', 'Alt+Enter')
    main.invalidateInlineCompletions()
    const after = await getStatus(word.event)
    expect(after.acceptKey).toBe('Alt+Enter')
    expect(after.configKey).not.toBe(before.configKey)
    expect(signal.aborted).toBe(true)
    finish('old shortcut')
    expect(await pending).toEqual({ text: '' })
  })
})
