import { loadElectronAiSettings, loadElectronAiSettingsAsync } from './ai-settings-main'
import { app, ipcMain, type IpcMainInvokeEvent, type WebContents } from 'electron'
import { createHmac, randomBytes } from 'node:crypto'
import { join } from 'node:path'
import {
  completeText, completionCapability, normalizeCompletionSettings, normalizeInlineCompletionSettings,
  resolveCompletionTarget, resolveProfileCredential,
} from '@neuprose/ai-provider'
import type { AiSettings } from '@neuprose/ai-provider'
import {
  INLINE_COMPLETION_CHANNELS,
  type InlineCompletionMode,
  type InlineCompletionRequest,
} from './inline-completion-wire'

interface Binding { wc: WebContents; mode: InlineCompletionMode; expectedUrl: string }
interface ActiveRequest { requestId: string; controller: AbortController; configKey: string }

const bindings = new Map<number, Binding>()
const activeRequests = new Map<number, ActiveRequest>()
const keySecret = randomBytes(32)
let registered = false

const settingsPath = () => join(app.getPath('userData'), 'ai-settings.json')
function readSettings(): AiSettings {
  return loadElectronAiSettings(settingsPath())
}

function status(settings: AiSettings): { enabled: boolean; promptEnabled: boolean; configKey: string; acceptKey: 'Tab' | 'Alt+Enter' } {
  const selection = normalizeCompletionSettings(settings.completion)
  const { acceptKey, promptPrediction } = normalizeInlineCompletionSettings(settings.inlineCompletion)
  const target = resolveCompletionTarget(settings)
  const credential = target ? resolveProfileCredential(target.config) : undefined
  const configKey = createHmac('sha256', keySecret)
    .update(JSON.stringify({ selection, target: credential, acceptKey, promptPrediction })).digest('hex')
  const ready = !!target &&
    !(target.provider === 'deepseek' && target.config.deepseekAuth === 'account') &&
    !(target.provider === 'custom' && !target.config.baseUrl?.trim()) &&
    (target.provider === 'custom' || !!credential?.apiKey?.trim()) &&
    completionCapability(target, selection).valid
  const enabled = selection.enabled && ready
  return { enabled, promptEnabled: enabled && promptPrediction === true, configKey, acceptKey }
}

function allowedLocation(actualUrl: string, expectedUrl: string): boolean {
  try {
    const actual = new URL(actualUrl)
    const expected = new URL(expectedUrl)
    return actual.protocol === expected.protocol && actual.host === expected.host && actual.pathname === expected.pathname
  } catch { return false }
}

function authorized(event: IpcMainInvokeEvent): Binding {
  const binding = bindings.get(event.sender.id)
  if (!binding || binding.wc !== event.sender || event.sender.isDestroyed() ||
      !event.senderFrame || event.senderFrame !== event.sender.mainFrame ||
      !allowedLocation(event.senderFrame.url, binding.expectedUrl))
    throw new Error('Unauthorized completion frame')
  return binding
}

function validRequest(value: unknown, mode: InlineCompletionMode): value is InlineCompletionRequest {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return false
  const input = value as Record<string, unknown>
  return Object.keys(input).every(key => ['requestId', 'prefix', 'suffix', 'context', 'mode'].includes(key)) &&
    typeof input.requestId === 'string' && /^[\w-]{1,128}$/.test(input.requestId) &&
    typeof input.prefix === 'string' && input.prefix.length <= 24_000 &&
    typeof input.suffix === 'string' && input.suffix.length <= 12_000 &&
    typeof input.context === 'string' && input.context.length <= 16_000 &&
    (input.mode === 'prompt'
      ? input.prefix.length <= 2000 && input.prefix.trim().length >= 2 &&
        !input.prefix.trimStart().startsWith('/') && !input.suffix && !input.context
      : input.mode === mode)
}

function abortRequest(id: number): void {
  const active = activeRequests.get(id)
  if (!active) return
  activeRequests.delete(id)
  active.controller.abort()
}

/** Called when settings are persisted, so old streams stop before the renderer is notified. */
export function invalidateInlineCompletions(): void {
  if (!activeRequests.size) return
  let currentKey: string | undefined
  try { currentKey = status(readSettings()).configKey }
  catch { /* Locked or invalid credentials invalidate every in-flight request. */ }
  for (const [id, active] of activeRequests) {
    if (active.configKey !== currentKey) abortRequest(id)
  }
}

function registerInlineCompletionIpc(): void {
  if (registered) return
  registered = true
  ipcMain.handle(INLINE_COMPLETION_CHANNELS.status, async event => {
    const binding = authorized(event)
    const settings = await loadElectronAiSettingsAsync(settingsPath())
    if (authorized(event) !== binding) throw new Error('Completion binding changed')
    return status(settings)
  })
  ipcMain.handle(INLINE_COMPLETION_CHANNELS.request, async (event, value: unknown) => {
    const binding = authorized(event)
    if (!validRequest(value, binding.mode)) return { text: '' }
    const settings = readSettings()
    const selected = status(settings)
    if (!selected.enabled || (value.mode === 'prompt' && !selected.promptEnabled))
      return { text: '', configKey: selected.configKey }
    const id = event.sender.id
    abortRequest(id)
    const active = { requestId: value.requestId, controller: new AbortController(), configKey: selected.configKey }
    activeRequests.set(id, active)
    const timer = setTimeout(() => active.controller.abort(), 60_000)
    try {
      const text = await completeText(settings, value, active.controller.signal)
      if (active.controller.signal.aborted || activeRequests.get(id) !== active ||
          bindings.get(id) !== binding || event.sender.isDestroyed() ||
          !event.senderFrame || event.senderFrame !== event.sender.mainFrame ||
          !allowedLocation(event.senderFrame.url, binding.expectedUrl) ||
          status(readSettings()).configKey !== selected.configKey) return { text: '' }
      return { text, configKey: selected.configKey }
    } catch {
      return { text: '' }
    } finally {
      clearTimeout(timer)
      if (activeRequests.get(id) === active) activeRequests.delete(id)
    }
  })
  ipcMain.handle(INLINE_COMPLETION_CHANNELS.cancel, (event, requestId: unknown) => {
    authorized(event)
    if (typeof requestId === 'string' && activeRequests.get(event.sender.id)?.requestId === requestId)
      abortRequest(event.sender.id)
  })
}

/** Bind only app-owned views. A prompt-only binding cannot request document completions. */
export function grantInlineCompletion(wc: WebContents, mode: InlineCompletionMode, expectedUrl: string): void {
  registerInlineCompletionIpc()
  abortRequest(wc.id)
  const binding = { wc, mode, expectedUrl }
  bindings.set(wc.id, binding)
  wc.on('did-start-navigation', (_event, _url, isInPlace, isMainFrame) => {
    if (isMainFrame && !isInPlace && bindings.get(wc.id) === binding) abortRequest(wc.id)
  })
  wc.once('destroyed', () => {
    if (bindings.get(wc.id) === binding) revokeInlineCompletion(wc)
  })
  wc.on('render-process-gone', () => {
    if (bindings.get(wc.id) === binding) abortRequest(wc.id)
  })
}

export function revokeInlineCompletion(wc: WebContents): void {
  if (bindings.get(wc.id)?.wc !== wc) return
  bindings.delete(wc.id)
  abortRequest(wc.id)
}
