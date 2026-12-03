import { app } from 'electron'
import { createHmac, randomBytes } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import {
  completeText, completionCapability, defaultAiSettings, normalizeCompletionSettings,
  resolveAiSettings, resolveCompletionTarget, resolveProfileCredential,
} from '@neuprose/ai-provider'
import type { AiSettings } from '@neuprose/ai-provider'
import type { LatexCompletionRequest, LatexCompletionStatus } from '../shared/ipc'

const keySecret = randomBytes(32)

export function readCompletionSettings(): AiSettings {
  let stored: unknown = {}
  try {
    const bytes = readFileSync(join(app.getPath('userData'), 'ai-settings.json'))
    if (bytes.length <= 2 * 1024 * 1024) stored = JSON.parse(bytes.toString('utf8'))
  } catch { /* Treat an absent or invalid settings file as unconfigured. */ }
  return resolveAiSettings(stored, defaultAiSettings())
}

export function completionStatus(settings: AiSettings): LatexCompletionStatus {
  const selection = normalizeCompletionSettings(settings.completion)
  const target = resolveCompletionTarget(settings)
  const credential = target ? resolveProfileCredential(target.config) : undefined
  const configKey = createHmac('sha256', keySecret).update(JSON.stringify({ selection, target: credential })).digest('hex')
  if (!target) return { enabled: selection.enabled, ready: false, configKey, message: 'model-unavailable' }
  if (target.provider === 'deepseek' && target.config.deepseekAuth === 'account')
    return { enabled: selection.enabled, ready: false, configKey, message: 'account-route-unsupported' }
  if (target.provider === 'custom' && !target.config.baseUrl?.trim())
    return { enabled: selection.enabled, ready: false, configKey, message: 'connection-unavailable' }
  if (target.provider !== 'codex' && target.provider !== 'custom' && !credential?.apiKey?.trim())
    return { enabled: selection.enabled, ready: false, configKey, message: 'connection-unavailable' }
  if (!completionCapability(target, selection).valid)
    return { enabled: selection.enabled, ready: false, configKey, message: 'thinking-unsupported' }
  return { enabled: selection.enabled, ready: true, configKey }
}

export function validateCompletionRequest(value: unknown): LatexCompletionRequest | null {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return null
  const input = value as Record<string, unknown>
  if (Object.keys(input).some(k => !['requestId', 'prefix', 'suffix', 'context', 'mode', 'length'].includes(k))) return null
  if (typeof input.requestId !== 'string' || !/^[\w-]{1,128}$/.test(input.requestId) ||
      typeof input.prefix !== 'string' || input.prefix.length > 24_000 ||
      typeof input.suffix !== 'string' || input.suffix.length > 12_000 ||
      (input.context !== undefined && (typeof input.context !== 'string' || input.context.length > 16_000)) ||
      (input.mode !== undefined && input.mode !== 'source' && input.mode !== 'prose') ||
      (input.length !== undefined && input.length !== 'short' && input.length !== 'long')) return null
  return input as unknown as LatexCompletionRequest
}

export async function runCompletionTest(value: unknown): Promise<{ ok: boolean; durationMs: number; error?: string }> {
  const settings = readCompletionSettings()
  settings.completion = normalizeCompletionSettings(value)
  const status = completionStatus(settings)
  if (!status.ready) return { ok: false, durationMs: 0, error: status.message }
  const controller = new AbortController()
  const timer = setTimeout(() => controller.abort(), 60_000)
  const start = Date.now()
  try {
    await completeText(settings, { prefix: 'The result is ', suffix: '.', mode: 'prose' }, controller.signal)
    return { ok: true, durationMs: Date.now() - start }
  } catch (error) {
    return { ok: false, durationMs: Date.now() - start, error: completionError(error, controller.signal) }
  } finally { clearTimeout(timer) }
}

export function completionError(error: unknown, signal: AbortSignal): string {
  if (signal.aborted) return 'cancelled'
  const message = error instanceof Error ? error.message : ''
  if (/^(model-unavailable|thinking-unsupported|account-route-unsupported|no-content|response-too-long)$/.test(message)) return message
  if (/\b(401|403)\b/.test(message)) return 'authentication'
  if (/\b429\b|quota|credit/i.test(message)) return 'quota'
  if (/timeout|network|fetch|connect/i.test(message)) return 'connection'
  return 'failed'
}
