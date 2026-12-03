import { existsSync } from 'node:fs'
import { ipcMain, webContents } from 'electron'
import type { DocsControl, McpEditorCommandName } from './tools/document-tools'

const READY_TIMEOUT_MS = 24_000
const COMMAND_TIMEOUT_MS = 120_000

interface PendingCommand {
  wcId: number
  resolve: (result: unknown) => void
  reject: (error: Error) => void
  timer: NodeJS.Timeout
}

const readyIds = new Set<number>()
interface ReadyWaiter {
  resolve: () => void
  reject: (error: Error) => void
}
const readyWaiters = new Map<number, ReadyWaiter[]>()

const watchedIds = new Set<number>()
const pending = new Map<string, PendingCommand>()
let requestSeq = 0
let installed = false

function takeWaiters(wcId: number): ReadyWaiter[] {
  const waiters = readyWaiters.get(wcId) ?? []
  readyWaiters.delete(wcId)
  return waiters
}

function markReady(wcId: number): void {
  readyIds.add(wcId)
  for (const waiter of takeWaiters(wcId)) waiter.resolve()
}

function watchDestroyed(wcId: number): void {
  if (watchedIds.has(wcId)) return
  const wc = webContents.fromId(wcId)
  if (!wc || wc.isDestroyed()) return
  watchedIds.add(wcId)
  wc.once('destroyed', () => {
    watchedIds.delete(wcId)
    readyIds.delete(wcId)
    const closed = new Error('the document tab was closed')
    for (const waiter of takeWaiters(wcId)) waiter.reject(closed)

    for (const [requestId, entry] of pending) {
      if (entry.wcId !== wcId) continue
      pending.delete(requestId)
      clearTimeout(entry.timer)
      entry.reject(closed)
    }
  })
}

function waitForReady(wcId: number): Promise<void> {
  if (readyIds.has(wcId)) return Promise.resolve()
  const wc = webContents.fromId(wcId)
  if (!wc || wc.isDestroyed()) return Promise.reject(new Error('the document tab was closed'))
  watchDestroyed(wcId)
  return new Promise((resolve, reject) => {
    const waiters = readyWaiters.get(wcId) ?? []
    const timer = setTimeout(() => {
      const list = readyWaiters.get(wcId)
      if (list) {
        const at = list.indexOf(waiter)
        if (at >= 0) list.splice(at, 1)
        if (list.length === 0) readyWaiters.delete(wcId)
      }
      reject(new Error(`the document did not become ready within ${READY_TIMEOUT_MS}ms`))
    }, READY_TIMEOUT_MS)
    const waiter: ReadyWaiter = {
      resolve: () => {
        clearTimeout(timer)
        resolve()
      },
      reject: (error) => {
        clearTimeout(timer)
        reject(error)
      },
    }
    waiters.push(waiter)
    readyWaiters.set(wcId, waiters)
  })
}

export function installDocsBridge(): void {
  if (installed) return
  installed = true
  ipcMain.on('docs:mcp-ready', (event) => {
    const wcId = event.sender.id
    markReady(wcId)

    watchDestroyed(wcId)
  })
  ipcMain.on('docs:mcp-result', (event, result: unknown) => {
    const payload = result as {
      requestId?: unknown
      ok?: unknown
      result?: unknown
      error?: unknown
    }
    if (!payload || typeof payload.requestId !== 'string') return
    const entry = pending.get(payload.requestId)
    if (!entry) return

    if (entry.wcId !== event.sender.id) return
    pending.delete(payload.requestId)
    clearTimeout(entry.timer)
    if (payload.ok === true) entry.resolve(payload.result)
    else
      entry.reject(new Error(typeof payload.error === 'string' ? payload.error : 'command failed'))
  })
}

export interface DocsBridgeDeps {

  openBlankTab: () => number

  authorizeSave: (wcId: number, filePath: string) => void

  abandonBlankTab?: (wcId: number) => void
}

export function createDocsControl(deps: DocsBridgeDeps): DocsControl {
  const runCommand = async (
    wcId: number,
    command: McpEditorCommandName,
    payload: unknown,
  ): Promise<unknown> => {
    const wc = webContents.fromId(wcId)
    if (!wc || wc.isDestroyed()) throw new Error('the target document is no longer open')
    await waitForReady(wcId)
    if (command === 'save_document') {
      const { path: target, overwrite } = (payload ?? {}) as { path?: unknown; overwrite?: unknown }
      if (typeof target !== 'string') throw new Error('save_document requires a path')

      if (existsSync(target) && overwrite !== true) {
        throw new Error(`file already exists: ${target} (pass overwrite:true to replace it)`)
      }
      deps.authorizeSave(wcId, target)
    }
    const requestId = `mcp-${++requestSeq}`
    const result = new Promise<unknown>((resolve, reject) => {
      const timer = setTimeout(() => {
        pending.delete(requestId)
        reject(new Error(`the document command timed out after ${COMMAND_TIMEOUT_MS}ms`))
      }, COMMAND_TIMEOUT_MS)
      pending.set(requestId, { wcId, resolve, reject, timer })
    })
    wc.send('docs:mcp-command', { requestId, command, payload })
    return result
  }

  return {

    openBlankTab: async () => {
      const wcId = deps.openBlankTab()
      try {
        await waitForReady(wcId)
      } catch (error) {
        deps.abandonBlankTab?.(wcId)
        throw error
      }
      return wcId
    },
    runCommand,
  }
}
