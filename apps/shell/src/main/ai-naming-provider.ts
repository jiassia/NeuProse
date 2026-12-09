import type { AiProviderConfig, AiProviderId } from '@neuprose/ai-provider'
import {
  activeProvider,
  defaultAiSettings,
  resolveAiSettings,
  resolveProfileCredential,
} from '@neuprose/ai-provider'

export interface NamingProvider {
  provider: AiProviderId
  config: AiProviderConfig
}

export function resolveNamingProvider(stored: unknown): NamingProvider | null {
  const settings = resolveAiSettings(stored, defaultAiSettings())

  settings.provider = activeProvider(settings)
  const provider = settings.provider
  const storedConfig = settings.providers?.[provider]
  if (!storedConfig) return null

  const config = resolveProfileCredential(storedConfig)

  if (provider === 'custom' && !config.baseUrl?.trim()) return null
  if (provider !== 'codex' && provider !== 'custom' && !config.apiKey?.trim()) return null
  if (provider !== 'codex' && !config.model?.trim()) return null
  return { provider, config }
}
