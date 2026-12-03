import { app, ipcMain } from 'electron'
import { join } from 'node:path'
import { readFileSync } from 'node:fs'
import type { AgentMessage } from '@neuprose/agent-core'
import { streamForProvider } from '@neuprose/ai-provider'
import {
  buildNamingInstruction,
  excerptForNaming,
  NAMING_MAX_TOKENS,
  sanitizeFileStem,
} from './ai-naming'
import { resolveNamingProvider } from './ai-naming-provider'

export const AI_NAMING_SUGGEST_CHANNEL = 'ai:suggest-file-name'

function readAiSettingsFile(): unknown {
  try {
    return JSON.parse(
      readFileSync(join(app.getPath('userData'), 'ai-settings.json'), 'utf8'),
    ) as unknown
  } catch {

    return {}
  }
}

async function askModel(content: string, lang: string): Promise<string> {
  const target = resolveNamingProvider(readAiSettingsFile())
  if (!target) return ''

  let out = ''
  const messages: AgentMessage[] = [
    { role: 'user', text: buildNamingInstruction(excerptForNaming(content), lang) },
  ]
  const controller = new AbortController()

  const timer = setTimeout(() => controller.abort(), 30_000)
  try {
    await streamForProvider(target.provider, target.config, '', messages, [], NAMING_MAX_TOKENS, {
      onDelta: (text) => {
        out += text
      },
      onToolCall: () => {},
      signal: controller.signal,
    })
  } catch (err) {
    console.warn('[shell] file naming failed:', err)
    return ''
  } finally {
    clearTimeout(timer)
  }

  return sanitizeFileStem(out.split('\n').find((line) => line.trim()) ?? '')
}

export function registerAiNamingIpc(lang: () => string): void {
  ipcMain.handle(
    AI_NAMING_SUGGEST_CHANNEL,
    async (
      _event,
      input: { content?: unknown },
    ): Promise<{ ok: boolean; name?: string; reason?: string }> => {
      const content = typeof input?.content === 'string' ? input.content : ''
      if (!content.trim()) return { ok: false, reason: 'empty-content' }
      const name = await askModel(content, lang())

      if (!name) return { ok: false, reason: 'empty-name' }
      return { ok: true, name }
    },
  )
}
