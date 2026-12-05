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
  AiProviderConfig,
  AiProviderId,
  AiProviderMeta,
  AiSettings,
  CodexModelCatalog,
} from './types'
export { normalizeCompletionSettings, normalizeInlineCompletionSettings, resolveCompletionTarget, completionCapability, COMPLETION_SERVICES, completionService } from './completion-settings'
export type { CompletionCapability, CompletionTarget } from './completion-settings'
export { CompletionLifecycle } from './completion-lifecycle'
export type { CompletionTicket } from './completion-lifecycle'
export {
  resolveModelLimits,
  MAX_MODEL_LIMIT,
  type ResolvedModelLimits,
  type ModelLimitSource,
} from './model-limits'
export {
  AI_PROVIDERS,
  DEFAULT_AI_PROVIDER,
  activeProvider,
  isProviderConfigured,
  DEFAULT_MAX_OUTPUT_TOKENS,
  MAX_MAX_OUTPUT_TOKENS,
  MIN_MAX_OUTPUT_TOKENS,
  clampMaxOutputTokens,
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
export { endpointSupportsVision, getProviderAdapter, modelLacksVision } from './registry'
export {
  inferModelCapabilities,
  modelContextWindow,
  modelEchoesReasoning,
  modelHasFixedSampling,
  modelMaxOutputTokens,
  type InferredModelCapabilities,
} from './model-heuristics'
export { thinkingShapeFor, type ThinkingEffort, type ThinkingShape } from './thinking-effort'
export { AI_MEDIA_PROVIDERS, imageGenerationAvailable, mediaAnalysisAvailable } from './media'
export { AI_SEARCH_PROVIDERS } from './search-settings'
