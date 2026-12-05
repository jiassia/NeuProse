import { describe, expect, it, vi } from 'vitest'
import { activeMediaConfig, aiSettingsForAgentTask, defaultAiSettings, resolveAiSettings, sanitizeAiSettings } from '@neuprose/ai-provider'
import { dshProviderFromSettings } from '../src/main/document-agent-runtime'

vi.mock('electron', () => ({
  BrowserWindow: { getFocusedWindow: () => null },
  webContents: { fromId: () => undefined },
  ipcMain: { on: vi.fn(), handle: vi.fn(), removeHandler: vi.fn(), removeListener: vi.fn() },
}))
vi.mock('../../slides/src/main/slides-main', () => ({
  applySessionTxn: vi.fn(),
  syncAttachedPaths: vi.fn(),
}))
vi.mock('../../slides/src/main/fonts', async () => {
  const { HeuristicMetrics } = await import('@neuprose/pptx-render')
  return {
    createSystemFontMetrics: () => new HeuristicMetrics(),
    resetFontRegistry: vi.fn(),
    familyAvailable: () => true,
    checkFontGlyphCoverage: () => ({ status: 'passed', complete: true, missing: [], faces: [] }),
    listPrivateFontFaces: () => [],
    getPrivateFontData: () => undefined,
  }
})

describe('document runtime model limits', () => {
  it('uses the task model’s wire alias and limits without changing the default or the dedicated image route', () => {
    const settings = defaultAiSettings()
    settings.provider = 'custom'
    settings.customEndpoint = 'local'
    settings.customEndpoints = [{ id: 'local', name: 'Local', model: 'writer', planningModel: 'planner', apiKey: '', baseUrl: 'http://127.0.0.1:15432/v1',
      modelProfiles: [{ id: 'writer', alias: 'writer-v3', vision: true },
        { id: 'planner', alias: 'planner-v5', contextWindow: 55_000, maxTokens: 7_000, vision: false }] }]
    settings.media!.imageProvider = 'openai'
    settings.media!.providers.openai!.imageModel = 'image-settings-model'
    settings.media!.providers.openai!.apiKey = 'in-memory-fixture'
    const reopened = resolveAiSettings(sanitizeAiSettings(settings), defaultAiSettings())
    expect(dshProviderFromSettings(reopened, null, 'writing')).toMatchObject({ model: 'writer-v3', connection: 'custom', vision: true })
    expect(dshProviderFromSettings(reopened, null, 'planning')).toMatchObject({ model: 'planner-v5', connection: 'custom',
      vision: false, contextWindow: 55_000, maxTokens: 7_000 })
    expect(reopened.providers.custom.model).toBe('writer')
    expect(activeMediaConfig(aiSettingsForAgentTask(reopened, 'planning'), 'image')).toMatchObject({ provider: 'openai', config: { imageModel: 'image-settings-model' } })
    expect(dshProviderFromSettings({ ...reopened, providers: { ...reopened.providers, custom: { ...reopened.providers.custom, planningModel: '' } } }, null, 'planning').model)
      .toBe('writer-v3')
  })
  it('passes the selected overrides and caps the turn using the selected model', () => {
    const settings = defaultAiSettings()
    settings.provider = 'openai'
    settings.providers.openai = { apiKey: 'test-key', model: 'gpt-4o' }
    settings.modelLimits = [
      {
        provider: 'openai',
        model: 'gpt-4o',
        contextWindow: 200_000,
        maxOutputTokens: 40_000,
        turnMaxOutputTokens: 30_000,
      },
      {
        provider: 'openai',
        model: 'gpt-4o-mini',
        contextWindow: 90_000,
        maxOutputTokens: 6_000,
        turnMaxOutputTokens: 9_000,
      },
    ]
    expect(
      dshProviderFromSettings(settings, { contextWindow: 128_000, maxOutputTokens: 16_384 }),
    ).toMatchObject({ model: 'gpt-4o', contextWindow: 200_000, maxTokens: 30_000 })
    settings.providers.openai.model = 'gpt-4o-mini'
    expect(
      dshProviderFromSettings(settings, { contextWindow: 128_000, maxOutputTokens: 16_384 }),
    ).toMatchObject({ model: 'gpt-4o-mini', contextWindow: 90_000, maxTokens: 6_000 })
  })

  it('honors an explicit model limit over a custom endpoint declaration', () => {
    const settings = defaultAiSettings()
    settings.provider = 'custom'
    settings.customEndpoint = 'one'
    settings.providers.custom = {
      apiKey: '',
      baseUrl: 'http://localhost:11434/v1',
      model: 'local-model',
      profile: { modelProfiles: [{ id: 'local-model', contextWindow: 64_000, maxTokens: 8_000 }] },
    }
    settings.modelLimits = [
      {
        provider: 'custom',
        customEndpointId: 'one',
        model: 'local-model',
        contextWindow: 120_000,
        maxOutputTokens: 50_000,
        turnMaxOutputTokens: 40_000,
      },
    ]
    expect(dshProviderFromSettings(settings)).toMatchObject({
      contextWindow: 120_000,
      maxTokens: 40_000,
    })
  })

  it('reserves input space and reports a context too small for the runtime', () => {
    const settings = defaultAiSettings()
    settings.provider = 'openai'
    settings.providers.openai = { apiKey: 'test-key', model: 'gpt-4o' }
    settings.modelLimits = [
      { provider: 'openai', model: 'gpt-4o', contextWindow: 10_000, turnMaxOutputTokens: 8_000 },
    ]
    expect(dshProviderFromSettings(settings).maxTokens).toBe(5_904)
    settings.modelLimits[0]!.contextWindow = 4096
    expect(() => dshProviderFromSettings(settings)).toThrow('4096')
  })
})

it.each([
  ['openai', 'gpt-6-luna', 'high', { reasoning: { effort: 'high' } }],
  ['anthropic', 'claude-sonnet-5', 'high', { thinking: { type: 'adaptive' }, output_config: { effort: 'high' } }],
  ['gemini', 'gemini-3.8-flash', 'low', { generationConfig: { thinkingConfig: { thinkingLevel: 'low' } } }],
  ['qwen', 'qwen3-test', 'low', { enable_thinking: true, thinking_budget: 4096 }],
  ['mimo', 'mimo-test', 'none', { thinking: { type: 'disabled' } }],
] as const)('DSH 对 %s 传递已支持的推理参数', (provider, model, level, expected) => {
  const settings = defaultAiSettings()
  settings.provider = provider
  settings.providers[provider] = { apiKey: 'test', model, thinking: { [model]: level } }
  expect(dshProviderFromSettings(settings).bodyExtras).toMatchObject(expected)
})

it('视觉能力先读模型声明，否则遵循文本模型规则', () => {
  const settings = defaultAiSettings()
  settings.provider = 'custom'
  const model = 'openai/gpt-oss-120b'
  settings.providers.custom = { apiKey: '', baseUrl: 'https://example.invalid/v1', model }
  expect(dshProviderFromSettings(settings).vision).toBe(false)
  settings.providers.custom.profile = { modelProfiles: [{ id: model, vision: true }] }
  expect(dshProviderFromSettings(settings).vision).toBe(true)
})

it('推理设置按用户选择的模型键保存，别名仅用于传输', () => {
  const settings = defaultAiSettings()
  settings.provider = 'custom'
  settings.providers.custom = { model: 'local-alias', apiKey: '', baseUrl: 'https://example.invalid/v1',
    thinking: { 'local-alias': 'high' }, profile: { modelProfiles: [{ id: 'local-alias', alias: 'gpt-6-luna' }] } }
  expect(dshProviderFromSettings(settings)).toMatchObject({ model: 'gpt-6-luna', bodyExtras: { reasoning_effort: 'high' } })
})
