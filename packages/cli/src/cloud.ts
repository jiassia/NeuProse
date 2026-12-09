import { join } from 'node:path'
import { readAiSettingsFile } from '@neuprose/ai-search'
import { AiSettingsVaultError } from '@neuprose/ai-provider/settings-vault'
import { windowsDpapiCipher } from '@neuprose/ai-provider/settings-vault-dpapi'
import { neuproseUserDataDir } from './gui'
import { CliError, EXIT } from './result'

export function aiSettingsPath(env: NodeJS.ProcessEnv): string {
  return env.NEUPROSE_AI_SETTINGS || join(neuproseUserDataDir(env), 'ai-settings.json')
}

export function cliAiSettingsSource(env: NodeJS.ProcessEnv): () => ReturnType<typeof readAiSettingsFile> {
  const path = aiSettingsPath(env)
  return async () => {
    try {
      return await readAiSettingsFile(path, process.platform === 'win32' ? windowsDpapiCipher : undefined)
    } catch (error) {
      if (error instanceof AiSettingsVaultError) {
        const unlock = error.code === 'open-failed' || error.code === 'cipher-unavailable' || error.code === 'cipher-mismatch'
        throw new CliError(EXIT.app, error.message, { settings_error: error.code }, {
          suggestion: unlock
            ? 'Use a compatible NeuProse CLI on the Windows device and account that encrypted these settings. Otherwise re-enter provider settings locally in NeuProse.'
            : 'Use an updated NeuProse CLI or restore a known-good AI settings file.',
        })
      }
      throw new CliError(EXIT.app, 'Could not read the NeuProse AI settings.', undefined, {
        suggestion: 'Check NEUPROSE_AI_SETTINGS or open the AI settings in NeuProse and repair the configuration.',
      })
    }
  }
}

export function proxyUrlFromEnv(env: NodeJS.ProcessEnv): string | null {
  return (
    [
      env.HTTPS_PROXY,
      env.https_proxy,
      env.HTTP_PROXY,
      env.http_proxy,
      env.ALL_PROXY,
      env.all_proxy,
    ].find((v) => v && /^https?:\/\//.test(v)) ?? null
  )
}

let prepared = false

export async function prepareCloud(env: NodeJS.ProcessEnv): Promise<void> {
  if (prepared) return
  prepared = true
  const proxy = proxyUrlFromEnv(env)
  if (proxy) {
    const { ProxyAgent, setGlobalDispatcher } = await import('undici')
    setGlobalDispatcher(new ProxyAgent(proxy))
  }
}
