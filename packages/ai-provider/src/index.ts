export type {
  AiCustomCompat,
  AiCompletionSettings,
  AiInlineCompletionSettings,
  AiCustomEndpoint,
  AiCustomModelProfile,
  AiCustomProfile,
  AiCustomProtocol,
  AiModelCatalogLimits,
  AiModelLimitOverride,
  AiChatRequest,
  AiChatResponse,
  AiMediaProviderConfig,
  AiMediaProviderId,
  AiMediaProviderMeta,
  AiMediaSettings,
  AiAnalysisProtocol,
  AiImageProtocol,
  AiSearchProviderId,
  AiSearchProviderMeta,
  AiSearchSettings,
  CodexModelCatalog,
  AiProviderConfig,
  AiProviderId,
  AiProviderMeta,
  AiSettings,
  AiStreamChunk,
  AiStreamRequest,
  AiTokenUsage,
  LegacyAiSettings,
} from './types'
export { normalizeCompletionSettings, normalizeInlineCompletionSettings, resolveCompletionTarget, completionCapability } from './completion-settings'
export type { CompletionCapability, CompletionTarget } from './completion-settings'
export { CompletionLifecycle } from './completion-lifecycle'
export type { CompletionTicket } from './completion-lifecycle'
export {
  resolveModelLimits,
  MAX_MODEL_LIMIT,
  type ResolvedModelLimits,
  type ModelLimitSource,
} from './model-limits'
export { ModelCatalog } from './model-catalog'
export {
  AI_PROVIDERS,
  DEFAULT_AI_PROVIDER,
  DEFAULT_MAX_OUTPUT_TOKENS,
  MAX_MAX_OUTPUT_TOKENS,
  MIN_MAX_OUTPUT_TOKENS,
  activeProvider,
  aiSettingsForAgentTask,
  clampMaxOutputTokens,
  defaultAiSettings,
  isProviderConfigured,
  maxOutputTokensOf,
  resolveAiSettings,
} from './providers'
export {
  activeCustomEndpoint,
  customEndpointLabel,
  newCustomEndpointId,
  removeCustomEndpoint,
  resolveCustomEndpoints,
  selectCustomEndpoint,
  upsertCustomEndpoint,
} from './custom-endpoints'
export {
  AI_CUSTOM_PROTOCOLS,
  declaredModelProfile,
  normalizeCustomProfile,
  resolveCustomProfile,
} from './custom-profile'
export type { ResolvedCustomProfile } from './custom-profile'
export { resolveProfileCredential } from './credential-env'
export { registerDeepSeekAccountChat } from './deepseek-account'
export type { EnvLookup } from './credential-env'
export {
  AI_MEDIA_PROVIDERS,
  GEMINI_MEDIA_BASE_URL,
  OPENAI_IMAGES_BASE_URL,
  activeMediaConfig,
  activeMediaProvider,
  defaultAiMediaSettings,
  getMediaProviderMeta,
  imageGenerationAvailable,
  mediaAnalysisAvailable,
  mediaConfigUsable,
  mediaReuseError,
  providerHasCapability,
  resolveAiMediaSettings,
} from './media'
export type { MediaCapability } from './media'
export {
  AI_SEARCH_PROVIDERS,
  activeSearchProvider,
  defaultAiSearchSettings,
  resolveAiSearchSettings,
} from './search-settings'
export {
  analyzeMediaWithProvider,
  generateImageWithProvider,
  sniffImageMime,
  testMediaProvider,
  setMediaImageDownloadFetch,
} from './media-protocols'
export type {
  AnalyzeMediaInput,
  ByokMediaProviderId,
  GenerateImageInput,
  MediaBlob,
  MediaImageDownloadFetch,
} from './media-protocols'
export {
  AI_PROVIDER_ADAPTERS,
  getProviderAdapter,
  modelLacksVision,
  normalizeBaseUrl,
} from './registry'
export {
  inferModelCapabilities,
  modelContextWindow,
  modelEchoesReasoning,
  modelHasFixedSampling,
  modelMaxOutputTokens,
  type InferredModelCapabilities,
} from './model-heuristics'
export type {
  AiProtocol,
  ProviderAdapter,
  ProviderCapabilities,
  ResolvedEndpoint,
} from './registry'
export { sanitizeAiSettings, sanitizeCliPath, validCliPath } from './ai-settings-guard'
export {
  configForWireModel,
  anthropicThinkingFields,
  geminiThinkingLevelFor,
  toggleThinkingBodyFor,
  isThinkingEffort,
  resolveThinkingEffort,
  thinkingShapeFor,
  THINKING_LEVELS,
  type ThinkingEffort,
  type ThinkingShape,
} from './thinking-effort'
export { chatForProvider } from './chat'
export { setAiUserAgent, setRescueFetch } from './fetch'
export { isAiNetworkError } from './network-error'
export { isAiOverloadedError } from './overload-error'
export { isAiRegionBlockedError } from './region-error'
export { parseOutputCapRejection } from './output-cap'
export { AiCreditsError, sseLines, streamForProvider } from './stream'
export { completeText, stableCompletionPrefix } from './completion'
export type { CompletionTextRequest } from './completion'
export type { StreamCallbacks } from './stream'
export {
  AI_CHAT_RESPONSE_TIMEOUT_MS,
  AI_CONNECT_TIMEOUT_MS,
  AI_IDLE_TIMEOUT_MS,
  AiTimeoutError,
  createStreamWatchdog,
} from './watchdog'
export type { StreamWatchdog } from './watchdog'
