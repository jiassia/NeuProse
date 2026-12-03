import type { AiProtocol } from './registry'
import type { AiProviderConfig } from './types'

export const THINKING_LEVELS = ['none', 'low', 'medium', 'high', 'xhigh', 'max'] as const

export type ThinkingEffort = (typeof THINKING_LEVELS)[number]

export function isThinkingEffort(value: unknown): value is ThinkingEffort {
  return typeof value === 'string' && (THINKING_LEVELS as readonly string[]).includes(value)
}

export interface ThinkingShape {
  kind: 'openai-effort' | 'anthropic-adaptive' | 'gemini-level' | 'toggle' | 'qwen-budget'
  levels: readonly ThinkingEffort[]
}

const OPENAI_SIX_LEVELS: readonly ThinkingEffort[] = [
  'none',
  'low',
  'medium',
  'high',
  'xhigh',
  'max',
]
const OPENAI_FIVE_LEVELS: readonly ThinkingEffort[] = ['none', 'low', 'medium', 'high']

const OPENAI_O_SERIES_LEVELS: readonly ThinkingEffort[] = ['low', 'medium', 'high']

const GROK_LEVELS: readonly ThinkingEffort[] = ['low', 'medium', 'high']
const GROK_XHIGH_LEVELS: readonly ThinkingEffort[] = ['low', 'medium', 'high', 'xhigh']

const NO_NONE = /(^|\/)gpt-6(?:\.\d+)?-(?:astra|sol)$/i

const ANTHROPIC_FIVE_LEVELS: readonly ThinkingEffort[] = ['low', 'medium', 'high', 'xhigh', 'max']
const ANTHROPIC_FOUR_SIX_LEVELS: readonly ThinkingEffort[] = ['low', 'medium', 'high']

const GEMINI_LEVELS: readonly ThinkingEffort[] = ['low', 'medium', 'high']

export function thinkingShapeFor(model: string, protocol?: AiProtocol): ThinkingShape {
  const id = model.toLowerCase()
  if (/(^|\/)(gpt-[5-9]|o[134](-|$))/.test(id)) {
    const six = /(^|\/)gpt-6/.test(id)
    const oSeries = /(^|\/)o[134](-|$)/.test(id)
    const openAiRoute = protocol === 'openai-responses' || protocol === 'openai-compatible'
    let levels = oSeries
      ? OPENAI_O_SERIES_LEVELS
      : six && openAiRoute
        ? OPENAI_SIX_LEVELS
        : OPENAI_FIVE_LEVELS
    if (NO_NONE.test(model)) levels = levels.filter((l) => l !== 'none')
    return { kind: 'openai-effort', levels }
  }
  if (/(^|\/)claude/.test(id)) {

    const version =
      /(?:^|\/)(?:claude-)?(?:(?:opus|sonnet|haiku|fable)-)?(\d+)(?:[.-](\d{1,2})(?!\d))?/.exec(id)
    const major = version ? Number(version[1]) : 0
    const minor = version && version[2] !== undefined ? Number(version[2]) : 0

    if (major >= 5) return { kind: 'anthropic-adaptive', levels: ANTHROPIC_FIVE_LEVELS }
    if (major === 4 && minor >= 6) {
      return { kind: 'anthropic-adaptive', levels: ANTHROPIC_FOUR_SIX_LEVELS }
    }
    return { kind: 'anthropic-adaptive', levels: [] }
  }
  if (/(^|\/)gemini-[3-9]/.test(id)) return { kind: 'gemini-level', levels: GEMINI_LEVELS }

  if (/(^|\/)ling-/.test(id) || /(^|\/)ring-/.test(id))
    return { kind: 'toggle', levels: ['none', 'medium'] }

  if (/(^|\/)spark-x/.test(id)) return { kind: 'toggle', levels: ['none', 'medium'] }

  if (/(^|\/)mimo-/.test(id)) return { kind: 'toggle', levels: ['none', 'medium'] }

  if (/(^|\/)qwen\d/.test(id))
    return { kind: 'qwen-budget', levels: ['none', 'low', 'medium', 'high'] }

  if (/(^|\/)grok-/.test(id)) {
    const version = /(?:^|\/)grok-(\d+)(?:[.-](\d{1,2})(?!\d))?/.exec(id)
    const major = version ? Number(version[1]) : 0
    const minor = version && version[2] !== undefined ? Number(version[2]) : 0
    const levels = major > 4 || (major === 4 && minor >= 6) ? GROK_XHIGH_LEVELS : GROK_LEVELS
    return { kind: 'openai-effort', levels }
  }

  if (/(^|\/)deep-?seek/.test(id)) {
    return { kind: 'openai-effort', levels: OPENAI_SIX_LEVELS }
  }

  if (/(^|\/)minimax-m3\.1/.test(id)) {
    return { kind: 'openai-effort', levels: ['low', 'medium', 'high', 'xhigh', 'max'] }
  }

  return { kind: 'openai-effort', levels: [] }
}

export function resolveThinkingEffort(
  config: {
    model: string
    thinking?: Record<string, string> | undefined
  },
  protocol?: AiProtocol,
): ThinkingEffort | undefined {
  const raw = config.thinking?.[config.model]
  if (!isThinkingEffort(raw)) return undefined
  const shape = thinkingShapeFor(config.model, protocol)
  return shape.levels.includes(raw) ? raw : undefined
}

export function openAiEffortFor(
  config: {
    model: string
    thinking?: Record<string, string> | undefined
  },
  protocol?: AiProtocol,
): string | undefined {
  if (thinkingShapeFor(config.model, protocol).kind !== 'openai-effort') return undefined
  return resolveThinkingEffort(config, protocol)
}

export function anthropicThinkingFields(config: {
  model: string
  thinking?: Record<string, string> | undefined
}): { thinking: { type: 'adaptive' }; effort: string } | undefined {
  if (thinkingShapeFor(config.model).kind !== 'anthropic-adaptive') return undefined
  const level = resolveThinkingEffort(config)
  if (level === undefined || level === 'none') return undefined
  return { thinking: { type: 'adaptive' }, effort: level }
}

export function geminiThinkingLevelFor(config: {
  model: string
  thinking?: Record<string, string> | undefined
}): string | undefined {
  if (thinkingShapeFor(config.model).kind !== 'gemini-level') return undefined
  return resolveThinkingEffort(config)
}

export function toggleThinkingBodyFor(config: {
  model: string
  thinking?: Record<string, string> | undefined
}): Record<string, unknown> | undefined {
  const kind = thinkingShapeFor(config.model).kind
  const level = resolveThinkingEffort(config)
  if (level === undefined) return undefined
  if (kind === 'toggle') return { thinking: { type: level === 'none' ? 'disabled' : 'enabled' } }
  if (kind === 'qwen-budget') {
    if (level === 'none') return { enable_thinking: false }
    const budget =
      level === 'low' ? 4096 : level === 'medium' ? 8192 : level === 'high' ? 16384 : undefined
    if (budget === undefined) return undefined
    return { enable_thinking: true, thinking_budget: budget }
  }
  return undefined
}

export function configForWireModel(config: AiProviderConfig, model?: string): AiProviderConfig {
  if (!model || model === config.model) return config
  const saved = config.thinking?.[config.model]
  return { ...config, model, ...(saved !== undefined ? { thinking: { ...config.thinking, [model]: saved } } : {}) }
}
