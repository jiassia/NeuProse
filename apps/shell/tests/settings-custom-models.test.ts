/**
 * @vitest-environment jsdom
 */
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import type { Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import {
  AI_MEDIA_PROVIDERS,
  AI_SEARCH_PROVIDERS,
  defaultAiSettings,
  resolveCustomEndpoints,
} from '@neuprose/ai-provider'
import type { AiModelCatalogLimits, AiSettings, CodexModelCatalog } from '@neuprose/ai-provider'
import type { HomeApi } from '../src/shared/home-api'
import { LocaleProvider } from '../src/renderer/src/locale'
import { SettingsModal } from '../src/renderer/src/SettingsModal'

const BASE_URL = 'http://127.0.0.1:8800/v1'
const OTHER_URL = 'http://127.0.0.1:11434/v1'

const DEBOUNCE_MS = 400

const actEnvironment = globalThis as typeof globalThis & { IS_REACT_ACT_ENVIRONMENT?: boolean }
actEnvironment.IS_REACT_ACT_ENVIRONMENT = true

let host: HTMLDivElement
let root: Root

let calls: Array<{
  baseUrl: string
  apiKey: string | undefined
  resolve: (catalog: CodexModelCatalog) => void
  reject: (error: Error) => void
}>
let setAiSettings: ReturnType<typeof vi.fn>
let testAiModelCapability: ReturnType<typeof vi.fn>
let testAiMediaSettings: ReturnType<typeof vi.fn>
let testAiSearchSettings: ReturnType<typeof vi.fn>

beforeEach(() => {
  vi.useFakeTimers()
  calls = []
  setAiSettings = vi.fn(async () => undefined)
  testAiModelCapability = vi.fn(async () => ({ ok: true }))
  testAiMediaSettings = vi.fn(async () => ({ ok: true }))
  testAiSearchSettings = vi.fn(async () => ({ ok: true }))
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
})

afterEach(() => {
  act(() => root.unmount())
  host.remove()
  vi.unstubAllGlobals()
  vi.useRealTimers()
})

function storedSettings(
  options: { provider?: AiSettings['provider']; baseUrl?: string; model?: string } = {},
): AiSettings {
  const settings = defaultAiSettings()
  settings.provider = options.provider ?? 'custom'
  settings.providers.custom = {
    apiKey: '',
    model: options.model ?? '',
    baseUrl: options.baseUrl ?? BASE_URL,
  }
  return settings
}

function installApi(settings: AiSettings, modelLimits?: AiModelCatalogLimits): void {
  window.aiOffice = {
    getTheme: async () => 'system',
    getDefaultSaveDir: async () => '',
    getAiPanelPrefs: async () => ({ fontSize: 'medium', customFontSize: 14, spellcheck: true }),
    setAiPanelPrefs: async (patch: unknown) => patch,
    getAppVersion: async () => '1.0.0',
    getAiProviders: () => [
      {
        id: 'anthropic',
        label: 'Anthropic',
        models: [],
        defaultModel: '',
        keyPlaceholder: 'k',
        defaultBaseUrl: '',
      },
      {
        id: 'custom',
        label: 'Custom',
        models: [],
        defaultModel: '',
        keyPlaceholder: 'API Key',
        needsBaseUrl: true,
        defaultBaseUrl: '',
      },
    ],
    getAiSettings: async () => settings,
    getAiMediaProviders: () => AI_MEDIA_PROVIDERS,
    getAiSearchProviders: () => AI_SEARCH_PROVIDERS,
    getModelLimits: async () => modelLimits ?? null,
    setAiSettings,
    testAiModelCapability,
    testAiMediaSettings,
    testAiSearchSettings,
    getCustomModels: (baseUrl: string, apiKey?: string) =>
      new Promise<CodexModelCatalog>((resolve, reject) =>
        calls.push({ baseUrl, apiKey, resolve, reject }),
      ),
  } as unknown as HomeApi
}

async function openAiPane(): Promise<void> {
  await act(async () => {
    root.render(
      createElement(
        LocaleProvider,
        { initial: 'en' },
        createElement(SettingsModal, {
          onClose: vi.fn(),
        }),
      ),
    )
    await Promise.resolve()
  })
  const nav = Array.from(host.querySelectorAll<HTMLButtonElement>('.set-nav-item')).find((button) =>
    button.textContent?.includes('AI Model'),
  )
  await click(nav!)
}

async function openSection(name: string): Promise<void> {
  await openAiPane()
  const nav = Array.from(host.querySelectorAll<HTMLButtonElement>('.set-nav-item')).find((button) =>
    button.textContent?.includes(name),
  )
  await click(nav!)
}

async function click(button: HTMLButtonElement): Promise<void> {
  await act(async () => {
    button.click()
    await Promise.resolve()
  })
}

async function tick(ms = DEBOUNCE_MS): Promise<void> {
  await act(async () => {
    await vi.advanceTimersByTimeAsync(ms)
  })
}

async function answer(
  index: number,
  models: string[],
  profiles?: CodexModelCatalog['profiles'],
): Promise<void> {
  await act(async () => {
    calls[index]!.resolve({ models, defaultModel: '', profiles })
    await Promise.resolve()
  })
}

async function type(input: HTMLInputElement, value: string): Promise<void> {
  const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!
  await act(async () => {
    setter.call(input, value)
    input.dispatchEvent(new Event('input', { bubbles: true }))
    await Promise.resolve()
  })
}

function field(id: string): HTMLInputElement {
  return host.querySelector<HTMLInputElement>(`#${id}`)!
}

function modelBox(): HTMLInputElement | null {
  return host.querySelector<HTMLInputElement>('#set-ai-model')
}

function picker(label: string): HTMLButtonElement | null {
  return host.querySelector<HTMLButtonElement>(`.gs-dd-btn[aria-label="${label}"]`)
}

async function modelOptions(): Promise<string[]> {
  const trigger = picker('Model')!
  await click(trigger)
  const options = Array.from(host.querySelectorAll<HTMLButtonElement>('.gs-dd-pop [role="option"]'))
  const labels = options.map((option) => option.getAttribute('aria-label') ?? option.textContent!)
  await click(trigger)
  return labels
}

async function pickModel(model: string): Promise<void> {
  await click(picker('Model')!)
  const option = Array.from(
    host.querySelectorAll<HTMLButtonElement>('.gs-dd-pop [role="option"]'),
  ).find((button) => button.textContent === model)
  await click(option!)
}

async function pickProvider(label: string): Promise<void> {
  await click(picker('Provider')!)
  const option = Array.from(
    host.querySelectorAll<HTMLButtonElement>('.gs-dd-pop [role="option"]'),
  ).find((button) => button.textContent?.includes(label))
  await click(option!)
}

describe('the refresh touches the catalog and nothing else', () => {
  it('does not revert a key typed while the probe is in flight', async () => {
    installApi(storedSettings())
    await openAiPane()
    await tick()
    expect(calls).toHaveLength(1)

    await type(field('set-ai-key'), 'sk-typed-while-waiting')
    expect(field('set-ai-key').value).toBe('sk-typed-while-waiting')

    await answer(0, ['stale'])
    expect(field('set-ai-key').value).toBe('sk-typed-while-waiting')
    expect(modelBox()).not.toBeNull()

    await tick()
    expect(calls).toHaveLength(2)
    await answer(1, ['alpha', 'beta'])

    expect(field('set-ai-key').value).toBe('sk-typed-while-waiting')
    expect(modelBox()).toBeNull()
  })

  it('does not revert an unrelated setting changed while the probe is in flight', async () => {

    installApi(resolveCustomEndpoints(storedSettings({ model: 'chat' })))
    await openAiPane()
    await tick()
    expect(calls).toHaveLength(1)

    const cap = field('set-ai-max-tokens')
    await type(cap, '9216')
    await act(async () => {
      cap.dispatchEvent(new FocusEvent('focusout', { bubbles: true }))
      await Promise.resolve()
    })
    expect(field('set-ai-max-tokens').value).toBe('9216')

    await answer(0, ['alpha', 'beta'])
    expect(field('set-ai-max-tokens').value).toBe('9216')
    expect(modelBox()).toBeNull()
  })

  it('never persists settings of its own accord', async () => {
    installApi(storedSettings())
    await openAiPane()
    await tick()
    await answer(0, ['alpha', 'beta'])
    expect(setAiSettings).not.toHaveBeenCalled()
  })

  it('opens the picker with nothing selected rather than a guessed model', async () => {
    installApi(storedSettings())
    await openAiPane()
    await tick()
    await answer(0, ['text-embedding-nomic-embed-text-v1.5', 'chat'])

    expect(picker('Model')!.textContent).toBe('')
    expect(host.textContent).not.toContain('text-embedding-nomic-embed-text-v1.5')
  })
})

describe('model limits in settings', () => {
  it('saves per-model values, restores automatic values, and preserves hidden endpoint fields', async () => {
    const settings = resolveCustomEndpoints(storedSettings({ model: 'chat' }))
    const endpoint = settings.customEndpoints![0]!
    Object.assign(endpoint, {
      headers: { 'X-Tenant': 'office' },
      idleTimeoutMs: 300_000,
      apiKeyEnv: 'GATEWAY_KEY',
      compat: { vision: true, omitTemperature: true },
      modelProfiles: [{ id: 'legacy-model', contextWindow: 9999 }],
    })
    const configured = resolveCustomEndpoints(settings)
    installApi(configured, { contextWindow: 1_050_000, maxOutputTokens: 128_000 })
    await openAiPane()

    const parameters = host.querySelector('section[aria-labelledby="set-model-parameters-title"]')
    expect(field('set-ai-model').closest('.set-field')?.nextElementSibling).toBe(parameters)
    expect(host.querySelector('[data-testid="ai-model-capabilities"]')).toBeNull()
    expect(parameters?.textContent).toContain('Model parameters')
    expect(parameters?.querySelectorAll('input')).toHaveLength(3)
    expect(parameters?.contains(field('set-ai-max-tokens'))).toBe(true)
    expect(field('set-ai-context-window').value).toBe('1050000')
    expect(field('set-ai-model-max-output').value).toBe('128000')
    expect(host.textContent).toContain('models.dev')
    for (const hidden of [
      'set-ai-endpoint-headers',
      'set-ai-endpoint-idle',
      'set-ai-endpoint-key-env',
      'set-ai-endpoint-models',
    ])
      expect(host.querySelector(`#${hidden}`)).toBeNull()

    await type(field('set-ai-context-window'), '4096')
    await tick()
    expect(field('set-ai-context-window').getAttribute('aria-invalid')).toBe('true')
    expect(setAiSettings).not.toHaveBeenCalled()
    expect(host.textContent).toContain('Context must exceed 4,096 tokens')
    await type(field('set-ai-context-window'), '100000')
    await type(field('set-ai-model-max-output'), '20000')
    await type(field('set-ai-max-tokens'), '10000')
    expect(field('set-ai-context-window').getAttribute('aria-invalid')).toBe('false')
    await tick()
    const saved = setAiSettings.mock.lastCall![0] as AiSettings
    expect(saved.modelLimits).toEqual([
      {
        provider: 'custom',
        model: 'chat',
        customEndpointId: endpoint.id,
        contextWindow: 100_000,
        maxOutputTokens: 20_000,
        turnMaxOutputTokens: 10_000,
      },
    ])
    expect(saved.customEndpoints![0]).toMatchObject({
      headers: { 'X-Tenant': 'office' },
      idleTimeoutMs: 300_000,
      apiKeyEnv: 'GATEWAY_KEY',
      compat: { vision: true, omitTemperature: true },
      modelProfiles: [{ id: 'legacy-model', contextWindow: 9999 }],
    })

    const reset = host.querySelector<HTMLButtonElement>(
      'button[aria-label="Model context window (tokens): Reset to automatic"]',
    )!
    await click(reset)
    expect(field('set-ai-context-window').value).toBe('1050000')
    expect(field('set-ai-model-max-output').value).toBe('20000')
    expect(field('set-ai-max-tokens').value).toBe('10000')
    await tick()
    const resetSaved = setAiSettings.mock.calls[1]![0] as AiSettings
    expect(resetSaved.modelLimits).toEqual([
      {
        provider: 'custom',
        model: 'chat',
        customEndpointId: endpoint.id,
        maxOutputTokens: 20_000,
        turnMaxOutputTokens: 10_000,
      },
    ])
  })
})

describe('saving a refreshed probe cache', () => {
  function cachedSettings(): AiSettings {
    const settings = storedSettings({ model: 'a' })
    settings.customEndpoint = 'ep-cache'
    settings.customEndpoints = [
      {
        id: 'ep-cache',
        name: '',
        baseUrl: BASE_URL,
        apiKey: 'k',
        model: 'a',
        models: ['b'],
        modelProfiles: [{ id: 'manual', vision: true }],
        probedProfiles: [{ id: 'a', vision: false, maxTokens: 8192 }],
      },
    ]
    return resolveCustomEndpoints(settings)
  }

  async function saveDraft(): Promise<AiSettings> {
    await type(field('set-ai-endpoint-name'), 'Updated endpoint')
    await tick()
    return setAiSettings.mock.lastCall![0] as AiSettings
  }

  it('clears old capability facts when a successful listing has no metadata', async () => {
    installApi(cachedSettings())
    await openAiPane()
    await tick()
    await answer(0, ['a', 'b'])
    const saved = await saveDraft()
    expect(saved.customEndpoints![0]!.probedProfiles).toBeUndefined()
    expect(saved.providers.custom.profile?.probedProfiles).toBeUndefined()
    expect(saved.customEndpoints![0]!.modelProfiles).toEqual([{ id: 'manual', vision: true }])
  })

  it('clears stale model ids when only the selected model is still served', async () => {
    installApi(cachedSettings())
    await openAiPane()
    await tick()
    await answer(0, ['a'])
    const saved = await saveDraft()
    expect(saved.customEndpoints![0]!.models ?? []).toEqual([])
    expect(saved.customEndpoints![0]!.probedProfiles).toBeUndefined()
  })

  it('replaces the cache without merging probe facts into user declarations', async () => {
    installApi(cachedSettings())
    await openAiPane()
    await tick()
    const profiles = [{ id: 'c', vision: true, maxTokens: 4096 }]
    await answer(0, ['a', 'c'], profiles)
    const saved = await saveDraft()
    expect(saved.customEndpoints![0]!.models).toEqual(['c'])
    expect(saved.customEndpoints![0]!.probedProfiles).toEqual(profiles)
    expect(saved.providers.custom.profile?.probedProfiles).toEqual(profiles)
    expect(saved.customEndpoints![0]!.modelProfiles).toEqual([{ id: 'manual', vision: true }])
  })

  it('retains the saved cache when the probe cannot supply a catalogue', async () => {
    const settings = cachedSettings()
    installApi(settings)
    await openAiPane()
    await tick()
    await answer(0, [])
    const saved = await saveDraft()
    expect(saved.customEndpoints![0]!.models).toEqual(settings.customEndpoints![0]!.models)
    expect(saved.customEndpoints![0]!.probedProfiles).toEqual(
      settings.customEndpoints![0]!.probedProfiles,
    )
  })
})

describe('the fold', () => {
  it('turns the model box into a picker listing what the endpoint advertises', async () => {
    installApi(storedSettings())
    await openAiPane()
    expect(modelBox()).not.toBeNull()
    await tick()
    await answer(0, ['alpha', 'beta'])
    expect(modelBox()).toBeNull()
    expect(await modelOptions()).toEqual(['alpha', 'beta'])
  })

  it('pins a hand-typed model to the top when the live list lacks it', async () => {
    installApi(storedSettings({ model: 'my-local-gguf' }))
    await openAiPane()
    await tick()
    await answer(0, ['alpha', 'beta'])
    expect(await modelOptions()).toEqual(['my-local-gguf', 'alpha', 'beta'])
  })

  it('does not duplicate a stored model the live list already has', async () => {
    installApi(storedSettings({ model: 'beta' }))
    await openAiPane()
    await tick()
    await answer(0, ['alpha', 'beta'])
    expect(await modelOptions()).toEqual(['alpha', 'beta'])
  })

  it('sends the stored key with the request', async () => {
    installApi(storedSettings())
    await openAiPane()
    await type(field('set-ai-key'), 'sk-stored')
    await tick()
    expect(calls.map((call) => [call.baseUrl, call.apiKey])).toEqual([[BASE_URL, 'sk-stored']])
  })

  it('leaves every other provider entry alone', async () => {
    installApi(storedSettings())
    await openAiPane()
    await tick()
    await answer(0, ['alpha', 'beta'])
    expect(modelBox()).toBeNull()

    await pickProvider('Anthropic')
    expect(modelBox()).not.toBeNull()
  })
})

describe('scope', () => {
  it('does not probe a saved endpoint while another provider is selected', async () => {
    installApi(storedSettings({ provider: 'anthropic' }))
    await openAiPane()
    await tick()
    expect(calls).toEqual([])
  })

  it('probes as soon as the provider dropdown switches to the endpoint', async () => {
    installApi(storedSettings({ provider: 'anthropic' }))
    await openAiPane()
    await tick()
    expect(calls).toEqual([])

    await pickProvider('Custom')
    await tick()
    await answer(0, ['alpha', 'beta'])
    expect(modelBox()).toBeNull()
  })

  it('does nothing without an address', async () => {
    installApi(storedSettings({ baseUrl: '' }))
    await openAiPane()
    await tick()
    expect(calls).toEqual([])
    expect(modelBox()).not.toBeNull()
  })
})

describe('request discipline', () => {
  it('collapses a burst of keystrokes in the address field into one request', async () => {
    installApi(storedSettings({ baseUrl: '' }))
    await openAiPane()
    for (const partial of ['http://127.0.0.1:8', 'http://127.0.0.1:88', BASE_URL]) {
      await type(field('set-ai-base-url'), partial)
      await tick(100)
    }
    expect(calls).toEqual([])
    await tick()
    expect(calls.map((call) => call.baseUrl)).toEqual([BASE_URL])
  })

  it('an edit that changes nothing it depends on costs no request', async () => {
    installApi(storedSettings())
    await openAiPane()
    await tick()
    await answer(0, ['alpha', 'beta'])
    for (const value of ['9216', '8192', '9216']) {
      await type(field('set-ai-max-tokens'), value)
      await tick()
    }
    expect(calls).toHaveLength(1)
    expect(modelBox()).toBeNull()
  })

  it("drops a superseded reply — B's list wins and A never lands", async () => {
    installApi(storedSettings())
    await openAiPane()
    await tick()
    expect(calls).toHaveLength(1)

    await type(field('set-ai-base-url'), OTHER_URL)
    await tick()
    expect(calls).toHaveLength(2)

    await answer(1, ['from-B'])
    expect(await modelOptions()).toEqual(['from-B'])

    await answer(0, ['from-A'])
    expect(await modelOptions()).toEqual(['from-B'])
  })

  it('clears the picker the moment the address changes, before the new server answers', async () => {
    installApi(storedSettings())
    await openAiPane()
    await tick()
    await answer(0, ['alpha', 'beta'])
    expect(modelBox()).toBeNull()

    await type(field('set-ai-base-url'), OTHER_URL)
    expect(modelBox()).not.toBeNull()
  })

  it('clears the picker when the address is deleted outright', async () => {

    installApi(storedSettings())
    await openAiPane()
    await tick()
    await answer(0, ['alpha', 'beta'])
    expect(modelBox()).toBeNull()

    await type(field('set-ai-base-url'), '')
    expect(modelBox()).not.toBeNull()
    await tick()
    expect(calls).toHaveLength(1)
  })

  it('keeps the list when the same address fails — a blip must not wipe the picker', async () => {
    installApi(storedSettings())
    await openAiPane()
    await tick()
    await answer(0, ['alpha', 'beta'])

    await type(field('set-ai-key'), 'sk-wrong')
    expect(modelBox()).toBeNull()
    await tick()
    await answer(1, [])
    expect(modelBox()).toBeNull()
    expect(await modelOptions()).toEqual(['alpha', 'beta'])
  })

  it('choosing a model from the picker does not send another request', async () => {
    installApi(storedSettings())
    await openAiPane()
    await tick()
    await answer(0, ['alpha', 'beta'])
    await pickModel('beta')
    await tick()
    expect(calls).toHaveLength(1)
    expect(picker('Model')!.textContent).toBe('beta')
  })

  it('drops a reply that lands after the provider has been switched away', async () => {
    installApi(storedSettings())
    await openAiPane()
    await tick()
    expect(calls).toHaveLength(1)

    await pickProvider('Anthropic')
    await answer(0, ['alpha', 'beta'])

    await pickProvider('Custom')
    expect(modelBox()).not.toBeNull()
  })
})

function mediaSettings(): AiSettings {
  const settings = defaultAiSettings()
  settings.provider = 'anthropic'
  settings.providers.custom = { apiKey: 'chat-key', model: 'chat-model', baseUrl: OTHER_URL }
  settings.media!.imageProvider = 'custom'
  settings.media!.analysisProvider = 'openai'
  settings.media!.providers.custom = {
    apiKey: 'media-key',
    baseUrl: BASE_URL,
    imageModel: 'initial-image',
    analysisModel: 'existing-analysis',
  }
  return settings
}

function mediaModelPicker(): HTMLButtonElement | null {
  return field('set-ai-image-model')
    .closest('.set-field')!
    .querySelector<HTMLButtonElement>('.gs-dd-btn[aria-label="Search models…"]')
}

function buttonNamed(name: string): HTMLButtonElement {
  return Array.from(host.querySelectorAll<HTMLButtonElement>('button')).find(
    (button) => button.textContent === name,
  )!
}

describe('custom media model lists', () => {
  it('uses the media endpoint and supports searching, selection, manual entry, and save', async () => {
    installApi(mediaSettings())
    await openSection('Image generation')
    await tick()
    expect(calls.map((call) => [call.baseUrl, call.apiKey])).toEqual([[BASE_URL, 'media-key']])
    await type(field('set-ai-image-model'), 'hand-typed-during-request')
    await answer(0, ['alpha-image', 'beta-image'])
    expect(field('set-ai-image-model').value).toBe('hand-typed-during-request')

    await click(mediaModelPicker()!)
    const search = host.querySelector<HTMLInputElement>('.gs-dd-search')!
    await type(search, 'beta')
    const matches = Array.from(host.querySelectorAll<HTMLButtonElement>('[role="option"]'))
    expect(matches.map((option) => option.getAttribute('data-value'))).toEqual(['beta-image'])
    await click(matches[0]!)
    expect(field('set-ai-image-model').value).toBe('beta-image')
    await type(field('set-ai-image-model'), 'vendor/new-model')
    await tick()
    const saved = setAiSettings.mock.lastCall![0] as AiSettings
    expect(saved.media!.providers.custom).toMatchObject({
      baseUrl: BASE_URL,
      apiKey: 'media-key',
      imageModel: 'vendor/new-model',
      analysisModel: 'existing-analysis',
    })
    expect(saved.providers.custom.baseUrl).toBe(OTHER_URL)
    expect(saved.providers.custom.model).toBe('chat-model')
  })

  it('ignores a late response after changing the media endpoint', async () => {
    installApi(mediaSettings())
    await openSection('Image generation')
    await tick()
    await type(field('set-ai-image-base-url'), OTHER_URL)
    await type(field('set-ai-image-key'), 'other-media-key')
    await tick()
    expect(calls.map((call) => [call.baseUrl, call.apiKey])).toEqual([
      [BASE_URL, 'media-key'],
      [OTHER_URL, 'other-media-key'],
    ])
    await answer(1, ['new-model'])
    await answer(0, ['stale-model'])
    await click(mediaModelPicker()!)
    expect(
      Array.from(host.querySelectorAll('[role="option"]')).map((el) => el.textContent),
    ).toContain('new-model')
    expect(host.textContent).not.toContain('stale-model')
  })

  it('discards a pending list when switching away from the custom provider', async () => {
    installApi(mediaSettings())
    await openSection('Image generation')
    await tick()
    const section = field('set-ai-image-model').closest('section')!
    const provider = () =>
      section.querySelector<HTMLButtonElement>('.gs-dd-btn[aria-label="Provider"]')!
    const choose = async (name: string) => {
      await click(provider())
      const option = Array.from(host.querySelectorAll<HTMLButtonElement>('[role="option"]')).find(
        (el) => el.getAttribute('aria-label') === name,
      )!
      await click(option)
    }
    await choose('OpenAI')
    await answer(0, ['stale-model'])
    await choose('Custom')
    expect(mediaModelPicker()).toBeNull()
    await tick()
    await answer(1, ['current-model'])
    await click(mediaModelPicker()!)
    expect(host.textContent).toContain('current-model')
    expect(host.textContent).not.toContain('stale-model')
  })

  it.each(['empty', 'failure'])(
    'keeps manual entry available on an %s response',
    async (result) => {
      installApi(mediaSettings())
      await openSection('Image generation')
      await tick()
      if (result === 'empty') await answer(0, [])
      else
        await act(async () => {
          calls[0]!.reject(new Error('unavailable'))
          await Promise.resolve()
        })
      expect(mediaModelPicker()).toBeNull()
      await type(field('set-ai-image-model'), 'manual-model')
      await tick()
      const saved = setAiSettings.mock.lastCall![0] as AiSettings
      expect(saved.media!.providers.custom.imageModel).toBe('manual-model')
    },
  )
})

describe('media and search connection tests', () => {
  it('tests the reused image model and independent analysis provider separately', async () => {
    installApi(mediaSettings())
    await openSection('Image generation')
    const reuse = host.querySelector<HTMLButtonElement>(
      'button[role="switch"][aria-label="Image generation: Reuse AI address and key"]',
    )!
    await click(reuse)
    await click(buttonNamed('Test image generation'))
    expect(testAiModelCapability).toHaveBeenCalledOnce()
    const input = testAiModelCapability.mock.calls[0]![0]
    expect(input.capability).toBe('image')
    expect(input.settings.media.reuseAiModelForImage).toBe(true)
    expect(testAiMediaSettings).not.toHaveBeenCalled()
    await click(buttonNamed('Test image analysis'))
    expect(testAiMediaSettings).toHaveBeenCalledOnce()
    expect(testAiMediaSettings.mock.calls[0]![0].provider).toBe('openai')
    const subheads = Array.from(host.querySelectorAll('.set-pane-subhead'))
    for (const name of ['Image generation', 'Image analysis']) {
      expect(
        subheads
          .find((item) => item.textContent?.includes(name))
          ?.querySelector('.set-ai-status.ok'),
      ).not.toBeNull()
    }
  })

  it('tests the reused image analysis model without testing image generation', async () => {
    const settings = mediaSettings()
    settings.media!.reuseAiModelForImage = true
    settings.media!.reuseAiModelForAnalysis = true
    installApi(settings)
    await openSection('Image generation')
    await click(buttonNamed('Test image analysis'))
    expect(testAiModelCapability).toHaveBeenCalledOnce()
    expect(testAiModelCapability.mock.calls[0]![0].capability).toBe('analysis')
    expect(testAiMediaSettings).not.toHaveBeenCalled()
  })

  it('tests reused web search instead of the image search provider', async () => {
    installApi(mediaSettings())
    await openSection('Web search')
    const reuse = host.querySelector<HTMLButtonElement>(
      'button[role="switch"][aria-label="Web search: Reuse AI address and key"]',
    )!
    await click(reuse)
    await click(buttonNamed('Test web search'))
    expect(testAiModelCapability).toHaveBeenCalledOnce()
    const input = testAiModelCapability.mock.calls[0]![0]
    expect(input.capability).toBe('search')
    expect(input.settings.search.reuseAiModel).toBe(true)
    expect(testAiSearchSettings).not.toHaveBeenCalled()
  })

  it('ignores an unfinished test after the settings change and enables testing when it settles', async () => {
    const settings = mediaSettings()
    settings.media!.reuseAiModelForImage = true
    installApi(settings)
    let finish!: (value: { ok: boolean }) => void
    testAiModelCapability.mockImplementation(
      () =>
        new Promise((resolve) => {
          finish = resolve
        }),
    )
    await openSection('Image generation')
    const testButton = buttonNamed('Test image generation')
    await click(testButton)
    expect(testButton.disabled).toBe(true)
    const reuse = host.querySelector<HTMLButtonElement>(
      'button[role="switch"][aria-label="Image generation: Reuse AI address and key"]',
    )!
    await click(reuse)
    await act(async () => {
      finish({ ok: true })
      await Promise.resolve()
    })
    expect(testButton.disabled).toBe(false)
    expect(host.querySelector('.set-ai-status.ok')).toBeNull()
  })
})
