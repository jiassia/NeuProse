import { EventEmitter } from 'node:events'
import { beforeEach, describe, expect, it, vi } from 'vitest'

const mocks = vi.hoisted(() => ({
  handlers: new Map<string, (...args: any[]) => any>(),
  events: new Map<string, (...args: any[]) => any>(),
  ask: vi.fn(),
  nextId: 0,
}))
vi.mock('electron', () => ({
  app: { getPath: () => 'unused' },
  ipcMain: {
    handle: (name: string, handler: (...args: any[]) => any) => mocks.handlers.set(name, handler),
    on: (name: string, handler: (...args: any[]) => any) => mocks.events.set(name, handler),
  },
  dialog: {},
  BrowserWindow: { getFocusedWindow: () => null },
  WebContentsView: class {
    webContents = Object.assign(new EventEmitter(), {
      id: ++mocks.nextId,
      mainFrame: { url: 'neuprose-app://latex/index.html' },
      setWindowOpenHandler: vi.fn(),
      loadURL: vi.fn().mockResolvedValue(undefined),
      isDestroyed: () => false,
      send: vi.fn(),
    })
  },
}))
vi.mock('@neuprose/electron-utils', () => ({ rendererUrl: () => 'neuprose-app://latex/index.html' }))
vi.mock('@neuprose/i18n', () => ({ getUiLang: () => 'zh' }))
vi.mock('./latex-agent', async (original) => ({
  ...(await original<typeof import('./latex-agent')>()),
  askLatexModel: (...args: unknown[]) => mocks.ask(...args),
}))

beforeEach(() => {
  vi.resetModules()
  mocks.handlers.clear()
  mocks.events.clear()
  mocks.ask.mockReset()
})

describe('LaTeX chat IPC authority', () => {
  it('rejects another frame and only cancels its own active request', async () => {
    const main = await import('./latex-main')
    const wc = main.createLatexView().webContents as any
    const event = { sender: wc, senderFrame: wc.mainFrame }
    const chat = mocks.handlers.get('latex:chat')!
    const cancel = mocks.handlers.get('latex:cancel-chat')!
    const request = { requestId: 'request-1', messages: [{ role: 'user', text: 'Hi' }] }
    await expect(chat({ sender: wc, senderFrame: { url: wc.mainFrame.url } }, request)).rejects.toThrow('Unauthorized')
    mocks.ask.mockImplementation((_request: unknown, signal: AbortSignal) => new Promise((resolve) => {
      signal.addEventListener('abort', () => resolve({ ok: false, error: 'cancelled' }), { once: true })
    }))
    const pending = chat(event, request)
    await vi.waitFor(() => expect(mocks.ask).toHaveBeenCalledOnce())
    const signal = mocks.ask.mock.calls[0]![1] as AbortSignal
    await cancel(event, 'different-request')
    expect(signal.aborted).toBe(false)
    await cancel(event, request.requestId)
    expect(signal.aborted).toBe(true)
    expect(await pending).toEqual({ ok: false, error: 'cancelled' })
  })

  it('aborts an active request when its LaTeX view is destroyed', async () => {
    const main = await import('./latex-main')
    const wc = main.createLatexView().webContents as any
    mocks.ask.mockImplementation((_request: unknown, signal: AbortSignal) => new Promise((resolve) => {
      signal.addEventListener('abort', () => resolve({ ok: false, error: 'cancelled' }), { once: true })
    }))
    const pending = mocks.handlers.get('latex:chat')!(
      { sender: wc, senderFrame: wc.mainFrame },
      { requestId: 'request-2', messages: [{ role: 'user', text: 'Hi' }] },
    )
    await vi.waitFor(() => expect(mocks.ask).toHaveBeenCalledOnce())
    wc.emit('destroyed')
    expect(await pending).toEqual({ ok: false, error: 'cancelled' })
  })
})
