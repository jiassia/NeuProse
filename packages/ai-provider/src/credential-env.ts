import { normalizeCustomProfile } from './custom-profile'
import type { AiProviderConfig } from './types'

export type EnvLookup = (name: string) => string | undefined

export function resolveProfileCredential(
  config: AiProviderConfig,
  lookup: EnvLookup = (name) => process.env[name],
): AiProviderConfig {
  if (config.deepseekAuth === 'account') return { ...config, apiKey: '' }
  if (config.apiKey?.trim()) return config
  const apiKeyEnv = normalizeCustomProfile(config.profile)?.apiKeyEnv
  if (!apiKeyEnv) return config
  const value = lookup(apiKeyEnv)
  if (!value?.trim()) return config
  return { ...config, apiKey: value.trim() }
}
