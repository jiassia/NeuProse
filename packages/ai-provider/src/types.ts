import type { AgentMessage, AgentToolCall, AgentToolDef } from '@neuprose/agent-core'

export type AiProviderId =
  | 'codex'
  | 'anthropic'
  | 'gemini'
  | 'deepseek'
  | 'openai'
  | 'kimi'
  | 'glm'
  | 'qwen'
  | 'doubao'
  | 'mimo'
  | 'hunyuan'
  | 'ling'
  | 'spark'
  | 'longcat'
  | 'minimax'
  | 'xai'
  | 'mistral'
  | 'openrouter'
  | 'requesty'
  | 'opper'
  | 'cheaperinference'
  | 'atlascloud'
  | 'runcrate'
  | 'cloudgpu'
  | 'siliconflow'
  | 'ppio'
  | 'opencode-zen'
  | 'opencode-go'
  | 'commandcode'
  | 'custom'

export interface AiProviderConfig {
  deepseekAuth?: 'account' | 'api-key'
  apiKey: string
  model: string
  planningModel?: string

  baseUrl?: string | undefined

  cliPath?: string | undefined

  profile?: AiCustomProfile | undefined

  thinking?: Record<string, string> | undefined
}

export type AiCustomProtocol = 'openai-compatible' | 'anthropic' | 'gemini'

/**
 * Vendor quirks an endpoint can declare instead of leaving the built-in
 * model-name heuristics to guess. Absent means "fall through to the
 * heuristic", so an endpoint that says nothing behaves exactly as before.
 */
export interface AiCustomCompat {

  omitTemperature?: boolean | undefined

  echoReasoning?: boolean | undefined

  vision?: boolean | undefined

  useMaxCompletionTokens?: boolean | undefined
}

/**
 * One model declared by the user for their endpoint, so a vendor's newest
 * release — which no shipped heuristic knows yet — carries real facts instead
 * of a guess. Fields left unset fall through to the endpoint compat, then the
 * heuristics; `alias` maps the listed id to the spelling the wire expects.
 */
export interface AiCustomModelProfile {
  id: string

  alias?: string | undefined

  name?: string | undefined

  vision?: boolean | undefined
  omitTemperature?: boolean | undefined
  echoReasoning?: boolean | undefined
  useMaxCompletionTokens?: boolean | undefined

  maxTokens?: number | undefined

  contextWindow?: number | undefined
}

export interface AiCustomProfile {

  api?: AiCustomProtocol | undefined

  apiKeyEnv?: string | undefined

  headers?: Record<string, string> | undefined

  idleTimeoutMs?: number | undefined

  compat?: AiCustomCompat | undefined

  bodyExtras?: Record<string, unknown> | undefined

  modelProfiles?: AiCustomModelProfile[] | undefined

  probedProfiles?: AiCustomModelProfile[] | undefined
}

export interface AiCustomEndpoint extends AiCustomProfile {
  id: string
  name: string
  baseUrl: string
  apiKey: string
  model: string
  planningModel?: string

  models?: string[] | undefined

  thinking?: Record<string, string> | undefined
}

export interface CodexModelCatalog {
  models: string[]
  defaultModel: string
  visionModels?: string[] | undefined
  imageGeneration?: boolean | undefined
  webSearch?: boolean | undefined

  profiles?: AiCustomModelProfile[] | undefined
}

export interface AiProviderMeta {
  id: AiProviderId
  label: string
  models: string[]
  defaultModel: string
  keyPlaceholder: string
  needsBaseUrl?: boolean
  needsCliPath?: boolean

  liveModels?: boolean
}

export type AiMediaProviderId =
  | 'codex'
  | 'openai'
  | 'gemini'
  | 'doubao'
  | 'glm'
  | 'xai'
  | 'qwen'
  | 'minimax'
  | 'deepseek'
  | 'stability'
  | 'bfl'
  | 'microsoft'
  | 'custom'

export type AiImageProtocol =
  'codex-app-server' | 'openai-images' | 'gemini' | 'dashscope' | 'minimax' | 'stability' | 'bfl' | 'mai'

export type AiAnalysisProtocol = 'openai-chat' | 'gemini' | 'codex-app-server'

export interface AiMediaProviderConfig {
  apiKey: string

  baseUrl?: string | undefined

  imageModel: string

  analysisModel: string

  analysisThinking?: string | undefined
  cliPath?: string | undefined

  requestHeaders?: Record<string, string> | undefined
  reuseProtocol?: 'openai-responses' | 'openai-compatible' | 'gemini' | 'anthropic' | undefined
  reuseImageResponses?: boolean | undefined
}

export interface AiMediaProviderMeta {
  id: AiMediaProviderId
  label: string

  description: string
  keyPlaceholder: string
  needsBaseUrl?: boolean

  defaultBaseUrl: string

  imageProtocol?: AiImageProtocol
  imageModels: string[]
  defaultImageModel: string

  analysisProtocol?: AiAnalysisProtocol
  analysisModels: string[]
  defaultAnalysisModel: string
}

export interface AiMediaSettings {

  imageProvider: AiMediaProviderId

  analysisProvider: AiMediaProviderId

  reuseAiModelForImage?: boolean | undefined
  reuseAiModelForAnalysis?: boolean | undefined

  paddleOcrToken?: string | undefined
  providers: Record<AiMediaProviderId, AiMediaProviderConfig>

  provider?: AiMediaProviderId | undefined
}

export type AiSearchProviderId =
  'serper' | 'serply' | 'searchapi' | 'tavily' | 'parallel' | 'exa' | 'firecrawl' | 'keenable'

export interface AiSearchProviderMeta {
  id: AiSearchProviderId
  label: string
  keyPlaceholder: string

  imageSearch: boolean
}

export interface AiSearchSettings {
  provider: AiSearchProviderId

  reuseAiModel?: boolean | undefined

  reuseModel?: string | undefined
  providers: Record<AiSearchProviderId, { apiKey: string }>
}

export interface AiModelLimitOverride {
  provider: AiProviderId
  model: string
  customEndpointId?: string | undefined
  contextWindow?: number | undefined
  maxOutputTokens?: number | undefined
  turnMaxOutputTokens?: number | undefined
}

export interface AiModelCatalogLimits {
  contextWindow?: number | undefined
  maxOutputTokens?: number | undefined
  updatedAt?: number | undefined
}

/** A separate model choice for inline completion. An absent provider means unconfigured. */
export type CompletionServiceId = 'sapling' | 'deepseek-fim' | 'codestral'
export interface AiCompletionSettings {
  enabled: boolean
  provider?: AiProviderId | CompletionServiceId | undefined
  apiKeys?: Partial<Record<CompletionServiceId, string>> | undefined
  customEndpointId?: string | undefined
  model: string
  thinking: 'auto' | 'minimal' | 'low' | 'medium' | 'high' | 'xhigh' | 'max'
}

/** Acceptance key for the Markdown and Word editors. LaTeX keeps its own keys. */
export interface AiInlineCompletionSettings {
  acceptKey: 'Tab' | 'Alt+Enter'
  promptPrediction?: boolean
}

export interface AiSettings {
  provider: AiProviderId
  providers: Record<AiProviderId, AiProviderConfig>

  completion?: AiCompletionSettings | undefined
  inlineCompletion?: AiInlineCompletionSettings | undefined

  customEndpoints?: AiCustomEndpoint[] | undefined

  customEndpoint?: string | undefined

  modelLimits?: AiModelLimitOverride[] | undefined

  media?: AiMediaSettings | undefined

  search?: AiSearchSettings | undefined

  maxOutputTokens?: number | undefined
}

export interface LegacyAiSettings {
  baseUrl?: string
  apiKey?: string
  model?: string
}

export interface AiChatRequest {
  settings: AiSettings
  system: string
  user: string
}

export interface AiChatResponse {
  ok: boolean
  content?: string
  error?: string
}

export interface AiStreamRequest {
  requestId: string

  sessionId?: string
  settings: AiSettings
  system: string
  messages: AgentMessage[]
  tools?: AgentToolDef[]
  maxTokens?: number
}

export interface AiTokenUsage {
  inputTokens?: number
  outputTokens?: number
}

export interface AiStreamChunk {
  requestId: string

  type: 'delta' | 'reasoning' | 'tool-call' | 'usage' | 'done' | 'error' | 'ping'
  text?: string

  toolCall?: AgentToolCall
  error?: string

  errorCode?: 'timeout' | 'credits' | 'network' | 'overloaded' | 'region'

  stopReason?: string

  usage?: AiTokenUsage
}
