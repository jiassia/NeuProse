type ProviderProtocol = 'openai-completions' | 'openai-responses' | 'anthropic-messages' | 'google-generative-ai'

type ProviderUsage = Partial<Record<
  'inputTokens' | 'outputTokens' | 'totalTokens' | 'cacheReadTokens' | 'cacheWriteTokens' | 'reasoningTokens',
  number
>>

interface BridgeConfig {
  baseURL: string
  model: string
  apiKey?: string
  protocol?: ProviderProtocol
  bodyExtras?: Record<string, unknown>
  headers?: HeadersInit
  omitTemperature?: boolean
  useMaxCompletionTokens?: boolean
  echoReasoning?: boolean
}

interface ProviderCompatibilityBridge {
  readonly maxRequestBytes: number
  baseURL: string
  nonce: string
  keyForSdk: string
  usageFor(requestId: string, complete: boolean): ProviderUsage | undefined
  diagnostics: {
    mode: 'private-loopback-compatibility'
    anonymous: boolean
    bodyExtras: number
    bind: '127.0.0.1'
  }
  close(): Promise<void>
}

export const PROVIDER_NONCE_HEADER: string
export const PROVIDER_USAGE_HEADER: string
export function providerUsage(protocol: ProviderProtocol, event: unknown): ProviderUsage | undefined
export function providerTransportDiagnostic(phase: unknown, error: unknown): {
  phase: 'request-preparation' | 'upstream-request' | 'upstream-response' | 'unknown-phase'
  category: 'dns' | 'connection-refused' | 'unreachable' | 'connection-reset' | 'timeout' | 'aborted' | 'tls' | 'unknown'
}
export function createProviderCompatibilityBridge(
  config: BridgeConfig,
  options?: { observationOnly?: boolean; explain?: boolean },
): Promise<ProviderCompatibilityBridge>
