export function modelHasFixedSampling(model: string): boolean {
  return /(^|\/)(kimi-k3([^\w]|$)|gpt-[5-9]([^\w]|$)|gemini-[3-9]([^\w]|$)|o1(-mini|-preview)?([^\w]|$)|o3(-mini)?([^\w]|$)|o4-mini([^\w]|$))/i.test(
    model,
  )
}

/**
 * Model ids that reject image input even under a vision-capable provider.
 * DeepSeek V4 Pro and V4 Flash are text-only; V4.1 Flash and the -vision*
 * branches take images, so they fall through and receive screenshots.
 * Ling and LongCat are the same shape: only `Ling-3.0-flash-VL` and
 * `LongCat-2.5-Preview` take images; a text-only id added to either provider
 * must be added here too.
 */
export function modelLacksVision(model: string): boolean {

  if (/(^|\/)minimax-m2\.7($|-)/i.test(model)) return true

  // GLM-5.3-Flash ids do take images and fall through.
  if (/^(?:zai-org\/glm-5\.3|minimaxai\/minimax-m(?:3|2\.5))$/i.test(model)) return true

  // V4.1 Flash, GLM-5.3-Flash and Kimi K2.6 ids take images and fall through.
  if (/^(?:qwen\/qwen3\.8-flash|openai\/gpt-oss-120b)$/i.test(model)) return true
  return (
    /(^|\/)deep-?seek-v4-(?:pro(?:$|-)|flash(?!-vision))/i.test(model) ||
    /(^|\/)(?:ling-(?:3\.0-flash(?!-vl)|3\.0-tiny|2\.6-1t|2\.6-flash)|ring-2\.6-1t|longcat-2\.0(?:$|-))/i.test(
      model,
    )
  )
}

export function modelEchoesReasoning(model: string): boolean {
  return /(^|\/)(minimax-m|deep-?seek-(v4|flash)|hy-?[34]([^\w]|$))/i.test(model)
}

export interface InferredModelCapabilities {

  contextWindow: number

  maxTokens?: number | undefined

  family: string
}

function parseExplicitContextWindow(leaf: string): number | undefined {
  const mMatch = leaf.match(/(?:^|[-_/:])(1|2|4|10)m(?:$|[-_/:])/i)
  if (mMatch) return Number(mMatch[1]) * 1_000_000
  const kMatch = leaf.match(
    /(?:^|[-_/:])(8|16|32|64|100|128|131|160|192|200|256|262|300|400|500|512|1000|1024)k(?:$|[-_/:])/i,
  )
  if (!kMatch) return undefined
  const table: Record<string, number> = {
    '8': 8_192,
    '16': 16_384,
    '32': 32_768,
    '64': 65_536,
    '131': 131_072,
    '262': 262_144,
    '1024': 1_048_576,
  }
  const raw = kMatch[1]!
  return table[raw] ?? Number(raw) * 1000
}

const MODEL_FAMILY_CAPABILITIES: readonly {
  pattern: RegExp
  contextWindow: number
  maxTokens?: number
  family: string
}[] = [

  { pattern: /^gpt-[6-9](?:[^\w]|$)/i, contextWindow: 1_000_000, maxTokens: 128_000, family: 'GPT-6' },
  { pattern: /^gpt-5(?:[^\w]|$)/i, contextWindow: 400_000, maxTokens: 128_000, family: 'GPT-5' },
  { pattern: /^gpt-4\.1(?:[^\w]|$)/i, contextWindow: 1_000_000, maxTokens: 32_768, family: 'GPT-4.1' },
  { pattern: /^gpt-4\.5(?:[^\w]|$)/i, contextWindow: 128_000, maxTokens: 16_384, family: 'GPT-4.5' },
  { pattern: /^(?:gpt-4o|chatgpt-4o|gpt-4-turbo)(?:[^\w]|$)/i, contextWindow: 128_000, maxTokens: 16_384, family: 'GPT-4o' },
  { pattern: /^gpt-4-32k(?:[^\w]|$)/i, contextWindow: 32_768, maxTokens: 8_192, family: 'GPT-4' },
  { pattern: /^gpt-4(?:$|[-_])/i, contextWindow: 8_192, maxTokens: 8_192, family: 'GPT-4' },
  { pattern: /^gpt-3\.5(?:[^\w]|$)/i, contextWindow: 16_385, maxTokens: 4_096, family: 'GPT-3.5' },
  { pattern: /^gpt-oss-/i, contextWindow: 131_072, maxTokens: 32_768, family: 'GPT-OSS' },
  { pattern: /^(?:o[134](?:$|[-_])|codex-)/i, contextWindow: 200_000, maxTokens: 100_000, family: 'OpenAI Reasoning' },

  { pattern: /^claude-(?:[a-z]+-)?[5-9](?:[^\w]|$)/i, contextWindow: 1_000_000, maxTokens: 64_000, family: 'Claude 5+' },
  { pattern: /^claude-(?:[a-z]+-)?(?:4(?:\.\d+)?|3[._-][57])(?:[^\w]|$)/i, contextWindow: 200_000, maxTokens: 64_000, family: 'Claude' },
  { pattern: /^claude-3(?:[^\w]|$)/i, contextWindow: 200_000, maxTokens: 8_192, family: 'Claude 3' },

  { pattern: /^gemini-(?:1\.5|[2-9])(?:[^\w]|$)/i, contextWindow: 1_000_000, maxTokens: 65_536, family: 'Gemini' },

  { pattern: /^deep-?seek-(?:v[34]|r1|chat|reasoner)(?:[^\w]|$)/i, contextWindow: 128_000, maxTokens: 65_536, family: 'DeepSeek' },
  { pattern: /^qwen-?long(?:[^\w]|$)/i, contextWindow: 1_000_000, maxTokens: 32_768, family: 'Qwen Long' },
  { pattern: /^qwen-?(?:3(?:\.\d+)?|max|plus|turbo|coder)(?:[^\w]|$)/i, contextWindow: 256_000, maxTokens: 65_536, family: 'Qwen' },
  { pattern: /^qwen-?2\.5(?:[^\w]|$)/i, contextWindow: 128_000, maxTokens: 16_384, family: 'Qwen 2.5' },
  { pattern: /^kimi-?k3(?:\.\d+)?(?:[^\w]|$)/i, contextWindow: 1_000_000, maxTokens: 128_000, family: 'Kimi K3' },
  { pattern: /^(?:kimi-?k2|moonshot-v1-auto)(?:[^\w]|$)/i, contextWindow: 256_000, maxTokens: 128_000, family: 'Kimi' },
  { pattern: /^glm-?5(?:\.\d+)?(?:[^\w]|$)/i, contextWindow: 200_000, maxTokens: 128_000, family: 'GLM-5' },
  { pattern: /^glm-?4(?:\.\d+)?(?:[^\w]|$)/i, contextWindow: 128_000, maxTokens: 32_768, family: 'GLM-4' },
  { pattern: /^minimax-?m3(?:\.\d+)?(?:[^\w]|$)/i, contextWindow: 1_000_000, maxTokens: 128_000, family: 'MiniMax M3' },
  { pattern: /^minimax-?m2(?:\.\d+)?(?:[^\w]|$)/i, contextWindow: 204_800, maxTokens: 128_000, family: 'MiniMax M2' },
  { pattern: /^grok-?4\.[5-9](?:[^\w]|$)/i, contextWindow: 500_000, maxTokens: 64_000, family: 'Grok 4' },
  { pattern: /^grok-?4(?:[^\w]|$)/i, contextWindow: 256_000, maxTokens: 64_000, family: 'Grok 4' },
  { pattern: /^grok-?3(?:[^\w]|$)/i, contextWindow: 131_072, maxTokens: 64_000, family: 'Grok 3' },
  { pattern: /^llama-?4(?:[^\w]|$)/i, contextWindow: 1_000_000, maxTokens: 32_768, family: 'Llama 4' },
  { pattern: /^llama-?3\.[123](?:[^\w]|$)/i, contextWindow: 128_000, maxTokens: 16_384, family: 'Llama 3' },
  { pattern: /^hy-?4(?:[^\w]|$)/i, contextWindow: 1_000_000, maxTokens: 32_768, family: 'Hunyuan 4' },
  { pattern: /^hy-?3(?:[^\w]|$)/i, contextWindow: 256_000, maxTokens: 32_768, family: 'Hunyuan 3' },
  { pattern: /^(?:mimo-?v2|doubao-seed-)/i, contextWindow: 256_000, maxTokens: 32_768, family: 'Foundation' },
  { pattern: /^(?:step-?[23]|mistral-|codestral|pixtral|ling-|ring-|longcat-|spark-)/i, contextWindow: 128_000, maxTokens: 32_768, family: 'Foundation' },
]

export function inferModelCapabilities(model: string): InferredModelCapabilities | undefined {
  const trimmed = model.trim()
  if (!trimmed) return undefined

  const leaf = trimmed.includes('/') ? trimmed.slice(trimmed.lastIndexOf('/') + 1) : trimmed

  if (/^gpt-image-/i.test(leaf)) return undefined

  const explicitContext = parseExplicitContextWindow(leaf)

  const base = leaf.replace(/:[^/]+$/, '')
  const matched = MODEL_FAMILY_CAPABILITIES.find((entry) => entry.pattern.test(base))
  if (explicitContext !== undefined) {
    return {
      contextWindow: explicitContext,
      ...(matched?.maxTokens !== undefined ? { maxTokens: matched.maxTokens } : {}),
      family: matched?.family ?? 'Explicit',
    }
  }
  if (!matched) return undefined
  return {
    contextWindow: matched.contextWindow,
    ...(matched.maxTokens !== undefined ? { maxTokens: matched.maxTokens } : {}),
    family: matched.family,
  }
}

export function modelContextWindow(model: string): number | undefined {
  return inferModelCapabilities(model)?.contextWindow
}

export function modelMaxOutputTokens(model: string): number | undefined {
  return inferModelCapabilities(model)?.maxTokens
}
