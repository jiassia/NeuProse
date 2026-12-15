import { HomeBackgroundSetting } from './HomeBackground'
import { applyChromeTheme } from '@neuprose/ui'
import { isLang, LANGS, type Lang } from '@neuprose/i18n'
import { formatPublicProductVersion } from '@neuprose/electron-utils/product-version'
import { DeepSeekAccountRow, useDeepSeekAccount } from './DeepSeekAccountRow'
import { useCallback, useEffect, useLayoutEffect, useRef, useState, type KeyboardEvent, type ReactNode } from 'react'
import {
  AI_CUSTOM_FONT_MAX_PX,
  AI_CUSTOM_FONT_MIN_PX,
  AiV3ExtensionsManager,
  ConfirmDialog,
  DEFAULT_AI_PANEL_PREFS,
  ComboBox,
  Dropdown,
  InsetGroup,
  InsetRow,
  InsetSection,
  ModalDialog,
  SwitchToggle,
  V2Icon,
  agentModelLabels,
  aiPanelFontPx,
  clampAiCustomFontSize,
  marketplaceLabels,
} from '@neuprose/ui'
import type { AiFontSize, AiPanelPrefs, AiPanelSide } from '@neuprose/ui'
import {
  AI_CUSTOM_PROTOCOLS,
  MAX_MODEL_LIMIT,
  activeCustomEndpoint,
  customEndpointLabel,
  getProviderAdapter,
  newCustomEndpointId,
  removeCustomEndpoint,
  resolveModelLimits,
  selectCustomEndpoint,
  thinkingShapeFor,
  upsertCustomEndpoint,
} from '@neuprose/ai-provider/browser'
import type { ModelLimitSource } from '@neuprose/ai-provider/browser'
import type {
  AiCustomCompat,
  AiCustomEndpoint,
  AiCustomModelProfile,
  AiCustomProtocol,
  AiMediaProviderId,
  AiMediaProviderMeta,
  AiMediaSettings,
  AiModelCatalogLimits,
  AiModelLimitOverride,
  AiProtocol,
  AiSearchProviderMeta,
  AiSearchSettings,
  AiSettings,
  CodexModelCatalog,
} from '@neuprose/ai-provider'
import type {
  AiCatalogEntry,
  AuthorNameSetting,
  DefaultAppStatus,
  DocTheme,
  UiTheme,
} from '../../shared/home-api'
import {
  AUTHOR_NAME_MAX,
  CSV_IMPORT_DEFAULT_LIMIT_MB,
  CSV_IMPORT_LIMIT_CHOICES_MB,
  PADDLE_OCR_TOKEN_URL,
  SUBAGENT_LIMIT_CHOICES,
  SUBAGENT_LIMIT_DEFAULT,
  COMMAND_MODES,
  COMMAND_MODE_DEFAULT,
  type CommandMode,
} from '../../shared/home-api'
import { useI18n } from './locale'
import type { StringKey, TFunc } from './locale'
import { ProviderLogo } from './provider-logos'
import { useAiSettingsAutosave } from './use-ai-settings-autosave'
import { FoundSkills } from './FoundSkills'
import { ApiKeyInput } from './ApiKeyInput'
import { CompletionSettings } from './CompletionSettings'
import { tOnboarding } from './i18n/strings-onboarding'
import { AppUpdateSettings } from './AppUpdateSettings'
import { useAppUpdater } from './use-app-updater'
import appIcon from './assets/app-icon.png'
import './settings.css'

const LANG_LABELS: Record<Lang, string> = { zh: '简体中文', 'zh-TW': '繁體中文', en: 'English' }
const LANG_OPTIONS = LANGS.map(value => ({ value, label: LANG_LABELS[value] }))

const GROUP_TITLES = {
  appearance: { zh: '语言与外观', 'zh-TW': '語言與外觀', en: 'Language and appearance' },
  sidebar: { zh: 'AI 侧栏', 'zh-TW': 'AI 側邊欄', en: 'AI sidebar' },
  agent: { zh: '高级设置 · Agent 执行', 'zh-TW': '進階設定 · Agent 執行', en: 'Advanced · Agent execution' },
  documents: { zh: '文档与保存', 'zh-TW': '文件與儲存', en: 'Documents and saving' },
  opening: { zh: '打开与导入', 'zh-TW': '開啟與匯入', en: 'Opening and importing' },
  session: { zh: '启动与标签页', 'zh-TW': '啟動與分頁', en: 'Startup and tabs' },
  models: { zh: '模型与推理', 'zh-TW': '模型與推理', en: 'Models and reasoning' },
  connection: { zh: '连接与认证', 'zh-TW': '連線與驗證', en: 'Connection and authentication' },
  request: { zh: '高级请求设置', 'zh-TW': '進階請求設定', en: 'Advanced request settings' },
} satisfies Record<string, Record<Lang, string>>

const THEME_OPTIONS = [
  { value: 'system', labelKey: 'themeSystem' },
  { value: 'light', labelKey: 'themeLight' },
  { value: 'dark', labelKey: 'themeDark' },
] as const satisfies readonly { value: UiTheme; labelKey: StringKey }[]

const DOC_THEME_OPTIONS = [
  { value: 'follow', labelKey: 'docThemeFollowApp' },
  { value: 'light', labelKey: 'themeLight' },
  { value: 'dark', labelKey: 'themeDark' },
] as const satisfies readonly { value: DocTheme; labelKey: StringKey }[]

const AI_FONT_SIZE_OPTIONS = [
  { value: 'default', labelKey: 'aiFontSizeDefault' },
  { value: 'large', labelKey: 'aiFontSizeLarge' },
  { value: 'xlarge', labelKey: 'aiFontSizeXLarge' },
  { value: 'custom', labelKey: 'aiFontSizeCustom' },
] as const satisfies readonly { value: AiFontSize; labelKey: StringKey }[]

function CustomFontSizeInput({
  value,
  label,
  onCommit,
}: {
  value: number
  label: string
  onCommit: (px: number) => void
}) {
  const [draft, setDraft] = useState(String(value))
  const [editing, setEditing] = useState(false)
  const shown = editing ? draft : String(value)
  const commit = (raw: string) => {
    const px = clampAiCustomFontSize(raw)
    if (px !== null && px !== value) onCommit(px)
  }
  return (
    <label className="set-num">
      <input
        type="number"
        className="as-v2-input as-v2-input--compact set-input set-num-input"
        aria-label={label}
        min={AI_CUSTOM_FONT_MIN_PX}
        max={AI_CUSTOM_FONT_MAX_PX}
        step={1}
        value={shown}
        onFocus={() => {
          setDraft(String(value))
          setEditing(true)
        }}
        onChange={(e) => {
          setDraft(e.target.value)
          const n = Number(e.target.value)
          if (Number.isInteger(n) && n >= AI_CUSTOM_FONT_MIN_PX && n <= AI_CUSTOM_FONT_MAX_PX) {
            onCommit(n)
          }
        }}
        onBlur={() => {
          commit(draft)
          setEditing(false)
        }}
        onKeyDown={(e) => {
          if (e.key === 'Enter') e.currentTarget.blur()
        }}
      />
      <span className="set-num-unit">px</span>
    </label>
  )
}

export type SectionId =
  | 'aiModel'
  | 'aiMedia'
  | 'aiSearch'
  | 'general'
  | 'skills'
  | 'about'

type SettingsNavEntry = { id: SectionId; labelKey: StringKey }
const SECTIONS: readonly SettingsNavEntry[] = [
  { id: 'aiModel', labelKey: 'setSecAiModel' },
  { id: 'aiMedia', labelKey: 'setAiCapImage' },
  { id: 'aiSearch', labelKey: 'setAiCapSearch' },
  { id: 'general', labelKey: 'setSecGeneral' },
  { id: 'skills', labelKey: 'setSecSkills' },
  { id: 'about', labelKey: 'setSecAbout' },
]

function SectionIcon({ id }: { id: SectionId }) {
  const iconName =
    id === 'aiModel'
      ? 'sparkles'
      : id === 'aiMedia'
        ? 'image'
        : id === 'aiSearch'
          ? 'search'
          : id === 'skills'
            ? 'skill'
            : id === 'general'
              ? 'sliders'
              : 'info'
  return <V2Icon name={iconName} size={16} />
}

const CUSTOM_MODELS_DEBOUNCE_MS = 400

function foldModels(providerId: string, models: string[]) {
  return (current: AiCatalogEntry[]): AiCatalogEntry[] =>
    current.map((entry) =>
      entry.id === providerId ? { ...entry, models, defaultModel: '' } : entry,
    )
}

type LimitField = 'contextWindow' | 'maxOutputTokens' | 'turnMaxOutputTokens'
const LIMIT_SOURCE_KEYS: Record<ModelLimitSource | 'legacy', StringKey> = {
  override: 'setAiLimitSourceOverride',
  declaration: 'setAiLimitSourceDeclaration',
  'models.dev': 'setAiLimitSourceCatalog',
  endpoint: 'setAiLimitSourceEndpoint',
  heuristic: 'setAiLimitSourceHeuristic',
  default: 'setAiLimitSourceDefault',
  legacy: 'setAiLimitSourceLegacy',
}

function validLimitDraft(raw: string): boolean {
  if (raw === '') return true
  if (!/^\d+$/.test(raw)) return false
  const value = Number(raw)
  return Number.isSafeInteger(value) && value >= 1 && value <= MAX_MODEL_LIMIT
}

function formatHeadersText(headers?: Record<string, string>): string {
  if (!headers) return ''
  return Object.entries(headers)
    .map(([k, v]) => `${k}: ${v}`)
    .join('\n')
}

function parseHeadersText(raw: string): { ok: true; value?: Record<string, string> } | { ok: false } {
  const lines = raw
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean)
  if (lines.length === 0) return { ok: true, value: undefined }
  const out: Record<string, string> = {}
  for (const line of lines) {
    const colon = line.indexOf(':')
    if (colon <= 0) return { ok: false }
    const key = line.slice(0, colon).trim()
    const val = line.slice(colon + 1).trim()
    if (!key) return { ok: false }
    out[key] = val
  }
  return { ok: true, value: out }
}

function CustomEndpointDialog({
  t,
  endpoint,
  providerLabel,
  onSave,
  onClose,
}: {
  t: TFunc
  endpoint: AiCustomEndpoint
  providerLabel: string
  onSave: (patch: Partial<AiCustomEndpoint>) => void
  onClose: () => void
}) {
  const { lang } = useI18n()
  const [apiKeyEnv, setApiKeyEnv] = useState(endpoint.apiKeyEnv ?? '')
  const [idleSec, setIdleSec] = useState(
    endpoint.idleTimeoutMs ? String(Math.round(endpoint.idleTimeoutMs / 1000)) : '',
  )
  const [headersRaw, setHeadersRaw] = useState(() => formatHeadersText(endpoint.headers))
  const [headersInvalid, setHeadersInvalid] = useState(false)
  const [compat, setCompat] = useState<AiCustomCompat>(() => ({ ...(endpoint.compat ?? {}) }))

  const setTriState = (key: keyof AiCustomCompat, next: boolean | undefined) => {
    setCompat((prev) => {
      const copy = { ...prev }
      if (next === undefined) delete copy[key]
      else copy[key] = next
      return copy
    })
  }

  const commit = () => {
    const parsedHeaders = parseHeadersText(headersRaw)
    if (!parsedHeaders.ok) {
      setHeadersInvalid(true)
      return
    }
    const sec = Number(idleSec.trim())
    const idleTimeoutMs =
      idleSec.trim() !== '' && Number.isFinite(sec) && sec > 0 ? Math.round(sec * 1000) : undefined
    const hasCompat = Object.keys(compat).length > 0
    onSave({
      apiKeyEnv: apiKeyEnv.trim() || undefined,
      idleTimeoutMs,
      headers: parsedHeaders.value,
      compat: hasCompat ? compat : undefined,
    })
    onClose()
  }

  const renderTriControl = (
    key: keyof AiCustomCompat,
    labels: { auto: string; on: string; off: string },
  ) => {
    const val = compat[key]
    return (
      <div className="as-v2-segmented" role="group">
        <button
          type="button"
          className={`as-v2-segmented-item${val === undefined ? ' is-active' : ''}`}
          aria-pressed={val === undefined}
          onClick={() => setTriState(key, undefined)}
        >
          {labels.auto}
        </button>
        <button
          type="button"
          className={`as-v2-segmented-item${val === true ? ' is-active' : ''}`}
          aria-pressed={val === true}
          onClick={() => setTriState(key, true)}
        >
          {labels.on}
        </button>
        <button
          type="button"
          className={`as-v2-segmented-item${val === false ? ' is-active' : ''}`}
          aria-pressed={val === false}
          onClick={() => setTriState(key, false)}
        >
          {labels.off}
        </button>
      </div>
    )
  }

  const triDefault = {
    auto: t('setAiSwitchAuto'),
    on: t('setAiSwitchOn'),
    off: t('setAiSwitchOff'),
  }

  return (
    <ModalDialog
      open
      size="lg"
      className="set-endpoint-dialog"
      title={customEndpointLabel(endpoint, providerLabel)}
      description={t('setAiCompatEchoHint')}
      showCloseButton
      closeLabel={t('setCloseSettings')}
      onClose={onClose}
      footer={
        <>
          <button type="button" className="as-v2-btn" onClick={onClose}>
            {t('cancel')}
          </button>
          <button type="button" className="as-v2-btn is-primary" onClick={commit}>
            {t('setAiSave')}
          </button>
        </>
      }
    >
      <InsetSection title={t('setAiCompatTitle')}>
        <InsetRow
          label={t('setAiCompatVision')}
          control={renderTriControl('vision', {
            auto: t('setAiCompatVisionAuto'),
            on: t('setAiCompatVisionYes'),
            off: t('setAiCompatVisionNo'),
          })}
        />
        <InsetRow
          label={t('setAiCompatOmitTemp')}
          control={renderTriControl('omitTemperature', triDefault)}
        />
        <InsetRow
          label={t('setAiCompatEchoReasoning')}
          control={renderTriControl('echoReasoning', triDefault)}
        />
        <InsetRow
          label={t('setAiCompatMaxCompletion')}
          control={renderTriControl('useMaxCompletionTokens', triDefault)}
        />
      </InsetSection>

      <InsetSection title={GROUP_TITLES.request[lang]}>
        <InsetRow
          label={
            <label className="set-label-reset" htmlFor="set-ai-endpoint-key-env">
              {t('setAiEndpointKeyEnv')}
            </label>
          }
          description={t('setAiEndpointKeyEnvHint')}
          control={
            <input
              id="set-ai-endpoint-key-env"
              className="as-v2-input as-v2-input--compact set-input"
              type="text"
              value={apiKeyEnv}
              placeholder="OPENAI_API_KEY"
              spellCheck={false}
              onChange={(e) => setApiKeyEnv(e.target.value)}
            />
          }
        />
        <InsetRow
          label={
            <label className="set-label-reset" htmlFor="set-ai-endpoint-idle">
              {t('setAiEndpointIdleTimeout')}
            </label>
          }
          description={t('setAiEndpointIdleTimeoutHint')}
          control={
            <input
              id="set-ai-endpoint-idle"
              className="as-v2-input as-v2-input--compact set-input set-num-input"
              type="number"
              min={5}
              max={3600}
              value={idleSec}
              placeholder="180"
              onChange={(e) => setIdleSec(e.target.value)}
            />
          }
        />
        <div className="as-v2-inset-row as-v2-inset-row--stacked">
          <div className="as-v2-inset-row-copy">
            <label className="as-v2-inset-row-label" htmlFor="set-ai-endpoint-headers">
              {t('setAiEndpointHeaders')}
            </label>
            <span className="as-v2-inset-row-desc">
              {headersInvalid ? t('setAiEndpointHeadersBad') : t('setAiEndpointHeadersHint')}
            </span>
          </div>
          <textarea
            id="set-ai-endpoint-headers"
            className={`as-v2-input set-input-multiline${headersInvalid ? ' set-input-invalid' : ''}`}
            rows={3}
            value={headersRaw}
            placeholder="X-Tenant: office"
            spellCheck={false}
            onChange={(e) => {
              setHeadersRaw(e.target.value)
              if (headersInvalid) setHeadersInvalid(false)
            }}
          />
        </div>
      </InsetSection>
    </ModalDialog>
  )
}

type AiSettingsUpdate = (value: AiSettings | ((current: AiSettings) => AiSettings)) => void

function AiModelPane({
  t,
  settings,
  setSettings,
}: {
  t: TFunc
  settings: AiSettings
  setSettings: AiSettingsUpdate
}) {
  const [catalog, setCatalog] = useState<AiCatalogEntry[]>(
    () => window.aiOffice.getAiProviders?.() ?? [],
  )
  const [testing, setTesting] = useState(false)
  const [testResult, setTestResult] = useState<{ ok: boolean; error?: string } | null>(null)
  const [limitDrafts, setLimitDrafts] = useState<Partial<Record<LimitField, string>>>({})
  const [automaticLimits, setAutomaticLimits] = useState<{
    key: string
    value: AiModelCatalogLimits | null
  } | null>(null)
  const [editingEndpointOpen, setEditingEndpointOpen] = useState(false)
  const [confirmDeleteEndpoint, setConfirmDeleteEndpoint] = useState(false)

  const { lang: modelPaneLang } = useI18n()
  const deepSeekZh = modelPaneLang.toLowerCase().startsWith('zh')
  const deepSeekAccountMode = settings.provider === 'deepseek' && settings.providers.deepseek?.deepseekAuth === 'account'
  const [deepSeekModels, setDeepSeekModels] = useState<Array<{ id: string; name: string }>>([])
  const { state: deepSeekState, action: deepSeekAction, busy: deepSeekBusy, unavailable: deepSeekUnavailable } = useDeepSeekAccount(deepSeekAccountMode)
  useEffect(() => {
    setDeepSeekModels([])
    if (!deepSeekAccountMode || deepSeekState?.status !== 'credential-stored') return
    let cancelled = false
    void window.aiOffice.deepSeekAccountModels().then(models => {
      if (!cancelled) setDeepSeekModels(models)
    }).catch(() => undefined)
    return () => { cancelled = true }
  }, [deepSeekAccountMode, deepSeekState?.status])

  const currentProvider = settings?.provider
  const currentModel = currentProvider ? (settings?.providers[currentProvider]?.model ?? '') : ''
  const currentEndpoint = settings?.customEndpoint ?? ''
  const limitKey = JSON.stringify([currentProvider, currentModel, currentEndpoint])

  useEffect(() => {
    setLimitDrafts({})
  }, [limitKey])

  useEffect(() => {
    if (!currentProvider || !currentModel.trim()) return
    let cancelled = false
    let retry: ReturnType<typeof setTimeout> | undefined
    const load = () => {
      const request = window.aiOffice.getModelLimits?.({
        provider: currentProvider,
        model: currentModel.trim(),
      })
      if (!request) return
      void request
        .then((value) => {
          if (cancelled) return
          setAutomaticLimits({ key: limitKey, value })
          if (!value && !retry) retry = setTimeout(load, 2000)
        })
        .catch(() => undefined)
    }
    load()
    return () => {
      cancelled = true
      if (retry) clearTimeout(retry)
    }
  }, [currentProvider, currentModel, limitKey])

  const refreshCodexModels = useCallback(async (cliPath = '', selectedModel = '') => {
    if (!window.aiOffice.getCodexModels) return
    const live = await window.aiOffice.getCodexModels(cliPath)
    setCatalog((current) =>
      current.map((entry) => {
        if (entry.id !== 'codex') return entry
        const models =
          selectedModel && !live.models.includes(selectedModel)
            ? [selectedModel, ...live.models]
            : live.models
        return { ...entry, models, defaultModel: live.defaultModel }
      }),
    )
  }, [])

  const testSeqRef = useRef(0)
  useEffect(() => {
    const codex = settings.providers.codex
    if (settings.provider === 'codex' && codex) void refreshCodexModels(codex.cliPath ?? '', codex.model).catch(() => undefined)
  }, [refreshCodexModels, settings.provider, settings.providers.codex?.cliPath, settings.providers.codex?.model])

  const liveEntry = catalog.find(
    (entry) => entry.id === settings?.provider && (entry.needsBaseUrl || entry.liveModels),
  )
  const endpointProvider = liveEntry?.id
  const endpointConfig = settings ? settings.providers[settings.provider] : undefined
  const endpointBaseUrl =
    (endpointConfig?.baseUrl ?? '').trim() ||
    (liveEntry?.liveModels ? liveEntry.defaultBaseUrl : '')
  const shippedModelsRef = useRef(new Map(catalog.map((entry) => [entry.id, entry.models])))
  const endpointApiKey = endpointConfig?.apiKey ?? ''
  const endpointApi = endpointConfig?.profile?.api
  const selectedModelRef = useRef('')
  useEffect(() => {
    selectedModelRef.current = endpointConfig?.model ?? ''
  })
  const listedForRef = useRef('')
  const probedProfilesRef = useRef<AiCustomModelProfile[] | undefined>(undefined)

  useEffect(() => {
    if (!endpointProvider) return
    if (listedForRef.current && listedForRef.current !== endpointBaseUrl) {
      listedForRef.current = ''
      probedProfilesRef.current = undefined
      setCatalog(foldModels(endpointProvider, shippedModelsRef.current.get(endpointProvider) ?? []))
    }
    if (!endpointBaseUrl || !window.aiOffice.getCustomModels) return
    let cancelled = false
    const timer = setTimeout(() => {
      void window.aiOffice
        .getCustomModels(endpointBaseUrl, endpointApiKey, endpointApi)
        .then((live) => {
          if (cancelled || !live || live.models.length === 0) return
          const selected = selectedModelRef.current.trim()
          const models =
            selected && !live.models.includes(selected) ? [selected, ...live.models] : live.models
          listedForRef.current = endpointBaseUrl
          probedProfilesRef.current = live.profiles
          setCatalog(foldModels(endpointProvider, models))
          if (endpointProvider === 'custom') {
            setSettings((current) => {
              const active = activeCustomEndpoint(current)
              if (
                current.provider !== 'custom' ||
                !active ||
                active.baseUrl.trim() !== endpointBaseUrl
              )
                return current
              const available = live.models.filter((model) => model !== active.model)
              const { models: _models, probedProfiles: _profiles, ...declarations } = active
              return upsertCustomEndpoint(current, {
                ...declarations,
                ...(available.length ? { models: available } : {}),
                ...(live.profiles?.length ? { probedProfiles: live.profiles } : {}),
              })
            })
          }
        })
        .catch(() => undefined)
    }, CUSTOM_MODELS_DEBOUNCE_MS)
    return () => {
      cancelled = true
      clearTimeout(timer)
    }
  }, [endpointProvider, endpointBaseUrl, endpointApiKey, endpointApi, setSettings])

  if (!settings) return null
  const provider = settings.provider
  const meta = catalog.find((c) => c.id === provider)
  const config = settings.providers[provider] ?? {
    apiKey: '',
    model: meta?.defaultModel ?? '',
    baseUrl: undefined,
    cliPath: undefined,
  }
  const isCodex = provider === 'codex'
  const modelOptions = deepSeekAccountMode && deepSeekModels.length ? deepSeekModels.map(({ id, name }) => ({ value: id, label: name || id }))
    : (meta?.models ?? []).map(model => ({ value: model, label: model }))

  const touch = () => {
    testSeqRef.current += 1
    setTesting(false)
    setTestResult(null)
  }
  const endpoint = meta?.needsBaseUrl ? activeCustomEndpoint(settings) : undefined
  const updateEndpointProfile = (patch: Partial<AiCustomEndpoint>) => {
    if (!endpoint) return
    setSettings(upsertCustomEndpoint(settings, { ...endpoint, ...patch }))
    touch()
  }

  let thinkingProtocol: AiProtocol | undefined
  try {
    thinkingProtocol = getProviderAdapter(provider).resolveEndpoint(config).protocol
  } catch {
    thinkingProtocol = undefined
  }
  const thinkingLevels = isCodex || deepSeekAccountMode ? [] : thinkingShapeFor(config.model, thinkingProtocol).levels
  const storedThinking = config.thinking?.[config.model]
  const thinkingValue = thinkingLevels.find((level) => level === storedThinking) ?? ''

  const updateConfig = (patch: Partial<typeof config>) => {
    if (meta?.needsBaseUrl) {
      const base = endpoint ?? {
        id: newCustomEndpointId(),
        name: '',
        baseUrl: config.baseUrl ?? '',
        apiKey: config.apiKey,
        model: config.model,
      }
      const { cliPath: _cli, ...fields } = patch
      setSettings(upsertCustomEndpoint(settings, { ...base, ...fields }, true))
    } else {
      setSettings({
        ...settings,
        providers: { ...settings.providers, [provider]: { ...config, ...patch } },
      })
    }
    touch()
  }

  const addEndpoint = () => {
    setSettings(
      upsertCustomEndpoint(
        settings,
        { id: newCustomEndpointId(), name: '', baseUrl: '', apiKey: '', model: '' },
        true,
      ),
    )
    touch()
  }

  const renameEndpoint = (name: string) => {
    if (!endpoint) return
    setSettings(upsertCustomEndpoint(settings, { ...endpoint, name }))
    touch()
  }

  const pickEndpoint = (id: string) => {
    setSettings(selectCustomEndpoint(settings, id))
    touch()
  }

  const deleteEndpointNow = () => {
    setConfirmDeleteEndpoint(false)
    if (!endpoint) return
    setSettings(removeCustomEndpoint(settings, endpoint.id))
    touch()
  }

  const matchesCurrentModel = (entry: AiModelLimitOverride) =>
    entry.provider === provider &&
    entry.model === config.model &&
    (provider !== 'custom' || entry.customEndpointId === settings.customEndpoint)
  const currentOverride = settings.modelLimits?.find(matchesCurrentModel)

  const updateModelLimit = (field: LimitField, value: number | undefined) => {
    if (!config.model.trim() || (provider === 'custom' && !settings.customEndpoint)) return
    if (currentOverride?.[field] === value) return
    const remaining = (settings.modelLimits ?? []).filter((entry) => !matchesCurrentModel(entry))
    const next: AiModelLimitOverride = currentOverride
      ? { ...currentOverride }
      : {
          provider,
          model: config.model,
          ...(provider === 'custom' ? { customEndpointId: settings.customEndpoint } : {}),
        }
    if (value === undefined) delete next[field]
    else next[field] = value
    if (
      next.contextWindow !== undefined ||
      next.maxOutputTokens !== undefined ||
      next.turnMaxOutputTokens !== undefined
    ) {
      remaining.push(next)
    }
    setSettings({ ...settings, modelLimits: remaining.length ? remaining : undefined })
    touch()
  }

  const liveProfiles =
    endpointProvider === provider && listedForRef.current === endpointBaseUrl
      ? probedProfilesRef.current
      : undefined
  const limitSettings = liveProfiles?.length
    ? {
        ...settings,
        providers: {
          ...settings.providers,
          [provider]: { ...config, profile: { ...config.profile, probedProfiles: liveProfiles } },
        },
      }
    : settings
  const limits = resolveModelLimits(
    limitSettings,
    automaticLimits?.key === limitKey ? automaticLimits.value : null,
  )
  const contextTooSmall = !!config.model.trim() && limits.contextWindow <= 4096

  const selectProvider = (id: AiSettings['provider']) => {
    setSettings({
      ...settings,
      provider: id,
    })
    touch()
  }

  const test = () => {
    const seq = ++testSeqRef.current
    setTesting(true)
    setTestResult(null)
    window.aiOffice
      .testAiSettings?.(settings)
      .then((r) => {
        if (seq !== testSeqRef.current) return
        setTestResult(r ?? { ok: false })
        if (r?.ok && isCodex) {
          void refreshCodexModels(config.cliPath ?? '', config.model).catch(() => undefined)
        }
      })
      .catch((error) => {
        if (seq !== testSeqRef.current) return
        setTestResult({ ok: false, error: error instanceof Error ? error.message : String(error) })
      })
      .finally(() => {
        if (seq === testSeqRef.current) setTesting(false)
      })
  }

  const limitRow = (
    field: LimitField,
    id: string,
    label: string,
    value: number,
    source: ModelLimitSource | 'legacy',
  ) => {
    const draft = limitDrafts[field]
    const invalidDraft = draft !== undefined && !validLimitDraft(draft)
    const smallDraft =
      field === 'contextWindow' &&
      draft !== undefined &&
      draft !== '' &&
      validLimitDraft(draft) &&
      Number(draft) <= 4096
    const invalid = invalidDraft || smallDraft || (field === 'contextWindow' && contextTooSmall)
    const disabled = !config.model.trim() || (provider === 'custom' && !settings.customEndpoint)
    return (
      <InsetRow
        key={field}
        className="set-field"
        label={
          <label className="set-label-reset" htmlFor={id}>
            {label}
          </label>
        }
        description={
          <span id={`${id}-description`}>
            {invalidDraft
              ? t('setAiLimitInvalid')
              : field === 'contextWindow' && (contextTooSmall || smallDraft)
                ? t('setAiLimitTooSmall')
                : t('setAiLimitSource', { source: t(LIMIT_SOURCE_KEYS[source]) })}
            {!invalid &&
              !contextTooSmall &&
              field === 'turnMaxOutputTokens' &&
              ` ${t('setAiLimitTurnHint', { tokens: limits.effectiveTurnMaxOutputTokens.toLocaleString() })}`}
          </span>
        }
        control={
          <div className="set-limit-controls">
            <input
              id={id}
              className={
                'as-v2-input as-v2-input--compact set-input set-limit-input' +
                (invalid ? ' set-input-invalid' : '')
              }
              type="number"
              min={1}
              max={MAX_MODEL_LIMIT}
              step={1}
              value={draft ?? String(value)}
              disabled={disabled}
              aria-invalid={invalid}
              aria-describedby={`${id}-description`}
              onChange={(e) => {
                const raw = e.target.value
                setLimitDrafts((prev) => ({ ...prev, [field]: raw }))
                if (
                  validLimitDraft(raw) &&
                  (field !== 'contextWindow' || raw === '' || Number(raw) > 4096)
                )
                  updateModelLimit(field, raw === '' ? undefined : Number(raw))
              }}
              onBlur={() => {
                if (draft === undefined || !validLimitDraft(draft)) return
                setLimitDrafts((prev) => {
                  const next = { ...prev }
                  delete next[field]
                  return next
                })
              }}
              onKeyDown={(e) => {
                if (e.key === 'Enter') e.currentTarget.blur()
              }}
            />
            <button
              type="button"
              className="as-v2-btn as-v2-btn--sm set-btn"
              disabled={disabled || (currentOverride?.[field] === undefined && !invalidDraft)}
              aria-label={`${label}: ${t('setAiLimitAuto')}`}
              onClick={() => {
                setLimitDrafts((prev) => {
                  const next = { ...prev }
                  delete next[field]
                  return next
                })
                updateModelLimit(field, undefined)
              }}
            >
              {t('setAiLimitAuto')}
            </button>
          </div>
        }
      />
    )
  }

  return (
    <div className="set-pane-sections">
      <CompletionSettings settings={settings} setSettings={setSettings} />
      <InsetSection title={t('askThreadsTitle')} footer={isCodex ? t('setAiCodexHint') : deepSeekAccountMode ? undefined : t('setAiByokNote')}>
        <InsetRow
          className="set-field"
          label={t('setAiProvider')}
          control={
            <Dropdown
              className="set-dd"
              value={provider}
              ariaLabel={t('setAiProvider')}
              options={catalog.map((c) => ({
                value: c.id,
                label: c.label,
                render: (
                  <>
                    <ProviderLogo id={c.id} />
                    {c.label}
                  </>
                ),
              }))}
              onPick={(v) => selectProvider(v as AiSettings['provider'])}
            />
          }
        />
        {meta?.needsBaseUrl && (
          <>
            <InsetRow
              className="set-field"
              label={t('setAiEndpoint')}
              description={t('setAiEndpointHint')}
              control={
                <div className="set-ai-endpoint-row">
                  {endpoint && (
                    <Dropdown
                      className="set-dd"
                      value={endpoint.id}
                      ariaLabel={t('setAiEndpoint')}
                      options={(settings.customEndpoints ?? []).map((e) => ({
                        value: e.id,
                        label: customEndpointLabel(e, meta.label),
                      }))}
                      onPick={pickEndpoint}
                    />
                  )}
                  <button
                    className="as-v2-btn as-v2-btn--sm set-btn"
                    type="button"
                    onClick={addEndpoint}
                  >
                    {t('setAiEndpointAdd')}
                  </button>
                  {endpoint && (
                    <button
                      className="as-v2-btn as-v2-btn--sm set-btn"
                      type="button"
                      aria-haspopup="dialog"
                      onClick={() => setEditingEndpointOpen(true)}
                    >
                      <V2Icon name="sliders" size={13} />
                      <span>{`${t('setAiCompatTitle')}…`}</span>
                    </button>
                  )}
                  {endpoint && (
                    <button
                      className="as-v2-btn as-v2-btn--sm is-danger-subtle set-btn"
                      type="button"
                      aria-haspopup="dialog"
                      onClick={() => setConfirmDeleteEndpoint(true)}
                    >
                      {`${t('setAiEndpointRemove')}…`}
                    </button>
                  )}
                </div>
              }
            />
            {endpoint && (
              <InsetRow
                className="set-field"
                label={
                  <label className="set-label-reset" htmlFor="set-ai-endpoint-name">
                    {t('setAiEndpointName')}
                  </label>
                }
                control={
                  <input
                    id="set-ai-endpoint-name"
                    className="as-v2-input as-v2-input--compact set-input"
                    type="text"
                    value={endpoint.name}
                    placeholder={customEndpointLabel(endpoint, meta.label)}
                    spellCheck={false}
                    onChange={(e) => renameEndpoint(e.target.value)}
                  />
                }
              />
            )}
          </>
        )}
      </InsetSection>

      <InsetSection title={GROUP_TITLES.models[modelPaneLang]}>
        <InsetRow
          className="set-field"
          label={t('setAiModelId')}
          control={
            <div className="set-ai-model-controls">
              <AiStatusPill
                status={
                  testing
                    ? { kind: 'testing', text: t('setAiTesting') }
                    : testResult
                      ? testResult.ok
                        ? { kind: 'ok', text: t('setAiTestOk') }
                        : { kind: 'err', text: testResult.error || t('setAiTestFail') }
                      : null
                }
              />
              <button
                className="as-v2-btn as-v2-btn--sm set-btn"
                type="button"
                disabled={testing}
                onClick={test}
              >
                {t('setAiTest')}
              </button>
              {modelOptions.length > 0 ? (
                <Dropdown
                  className="set-dd"
                  value={config.model || meta?.defaultModel || ''}
                  ariaLabel={t('setAiModelId')}
                  options={modelOptions}
                  onPick={(model) => updateConfig({ model })}
                  searchPlaceholder={modelOptions.length > 12 ? t('setAiModelSearch') : undefined}
                />
              ) : (
                <input
                  id="set-ai-model"
                  className="as-v2-input as-v2-input--compact set-input"
                  type="text"
                  value={config.model}
                  placeholder="model-id"
                  spellCheck={false}
                  onChange={(e) => updateConfig({ model: e.target.value })}
                />
              )}
            </div>
          }
        />
        {thinkingLevels.length > 0 ? (
          <InsetRow
            className="set-field"
            label={<span id="set-ai-thinking-label">{t('setAiThinking')}</span>}
            control={
              <Dropdown
                className="set-dd"
                ariaLabel={t('setAiThinking')}
                value={thinkingValue}
                options={[
                  { value: '', label: t('setAiThinkingDefault') },
                  ...thinkingLevels.map((level) => ({
                    value: level,
                    label: level === 'none' ? t('setAiSwitchOff') : level,
                  })),
                ]}
                onPick={(next) => {
                  const thinking = { ...(config.thinking ?? {}) }
                  if (next === '') delete thinking[config.model]
                  else thinking[config.model] = next
                  updateConfig({
                    thinking: Object.keys(thinking).length > 0 ? thinking : undefined,
                  })
                }}
              />
            }
          />
        ) : null}
        <section className="set-model-parameters" aria-labelledby="set-model-parameters-title">
          <h4 id="set-model-parameters-title" className="set-model-parameters-title">
            <V2Icon name="sliders" size={15} />
            {t('setAiModelParameters')}
          </h4>
          {limitRow(
            'contextWindow',
            'set-ai-context-window',
            t('setAiLimitContext'),
            limits.contextWindow,
            limits.contextSource,
          )}
          {limitRow(
            'maxOutputTokens',
            'set-ai-model-max-output',
            t('setAiLimitModelOutput'),
            limits.modelMaxOutputTokens,
            limits.modelMaxOutputSource,
          )}
          {limitRow(
            'turnMaxOutputTokens',
            'set-ai-max-tokens',
            t('setAiLimitTurnOutput'),
            limits.turnMaxOutputTokens,
            limits.turnMaxOutputSource,
          )}
        </section>
        <InsetRow
          className="set-field"
          label={<label className="set-label-reset" htmlFor="set-ai-planning-model">{agentModelLabels(modelPaneLang).planning}</label>}
          control={<ComboBox id="set-ai-planning-model" className="as-v2-input as-v2-input--compact set-input"
            aria-label={agentModelLabels(modelPaneLang).planning}
            value={config.planningModel ?? ''} placeholder={config.model || meta?.defaultModel || 'model-id'}
            suggestions={modelOptions.map(option => option.value)} maxLength={256} spellCheck={false}
            onValueChange={planningModel => updateConfig({ planningModel })} />}
        />
      </InsetSection>

      <InsetSection title={GROUP_TITLES.connection[modelPaneLang]}>
        {provider === 'deepseek' && (
          <InsetRow className="set-field" label={deepSeekZh ? '认证方式' : 'Authentication'} control={
            <Dropdown className="set-dd" value={deepSeekAccountMode ? 'account' : 'api-key'}
              ariaLabel={deepSeekZh ? 'DeepSeek 认证方式' : 'DeepSeek authentication'}
              options={[{ value: 'api-key', label: 'API Key' },
                { value: 'account', label: deepSeekZh ? 'DeepSeek 账号登录' : 'DeepSeek account sign-in' }]}
              onPick={value => updateConfig({ deepseekAuth: value === 'account' ? 'account' : 'api-key' })} />
          } />
        )}
        {deepSeekAccountMode ? (
          <DeepSeekAccountRow zh={deepSeekZh} state={deepSeekState} busy={deepSeekBusy}
            unavailable={deepSeekUnavailable} action={command => { touch(); void deepSeekAction(command) }} />
        ) : isCodex ? (
          <InsetRow
            className="set-field"
            label={
              <label className="set-label-reset" htmlFor="set-ai-cli-path">
                {t('setAiCodexPath')}
              </label>
            }
            description={t('setAiCodexPathHint')}
            control={
              <input
                id="set-ai-cli-path"
                className="as-v2-input as-v2-input--compact set-input"
                type="text"
                value={config.cliPath ?? ''}
                placeholder={t('setAiCodexAutoPlaceholder')}
                spellCheck={false}
                autoComplete="off"
                onChange={(e) => updateConfig({ cliPath: e.target.value.trim() })}
                onBlur={(e) => {
                  const cliPath = e.target.value.trim()
                  void refreshCodexModels(cliPath, config.model).catch(() => undefined)
                }}
              />
            }
          />
        ) : (
          <>
            <InsetRow
              className="set-field"
              label={
                <label className="set-label-reset" htmlFor="set-ai-key">
                  {t('setAiApiKey')}
                </label>
              }
              description={t('setAiKeyHint')}
              control={
                <ApiKeyInput
                  key={meta?.needsBaseUrl ? `${provider}:${endpoint?.id ?? currentEndpoint}` : provider}
                  id="set-ai-key"
                  value={config.apiKey}
                  placeholder={meta?.keyPlaceholder ?? 'API Key'}
                  onChange={(value) => updateConfig({ apiKey: value.trim() })}
                />
              }
            />
            <InsetRow
              className="set-field"
              label={
                <label className="set-label-reset" htmlFor="set-ai-base-url">
                  {t('setAiBaseUrl')}
                </label>
              }
              description={!meta?.needsBaseUrl ? t('setAiBaseUrlHint') : undefined}
              control={
                <input
                  id="set-ai-base-url"
                  className="as-v2-input as-v2-input--compact set-input"
                  type="text"
                  value={config.baseUrl ?? ''}
                  placeholder={meta?.needsBaseUrl ? 'https://…/v1' : meta?.defaultBaseUrl}
                  spellCheck={false}
                  onChange={(e) => updateConfig({ baseUrl: e.target.value.trim() })}
                />
              }
            />
            {endpoint && (
              <InsetRow
                className="set-field"
                label={t('setAiApiProtocol')}
                description={t('setAiApiProtocolHint')}
                control={
                  <Dropdown
                    className="set-dd"
                    value={endpoint.api ?? 'openai-compatible'}
                    ariaLabel={t('setAiApiProtocol')}
                    options={AI_CUSTOM_PROTOCOLS.map((api) => ({
                      value: api,
                      label: t(PROTOCOL_LABEL_KEYS[api]),
                    }))}
                    onPick={(api) => updateEndpointProfile({ api: api as AiCustomProtocol })}
                  />
                }
              />
            )}
          </>
        )}
      </InsetSection>

      {editingEndpointOpen && endpoint && (
        <CustomEndpointDialog
          t={t}
          endpoint={endpoint}
          providerLabel={meta?.label ?? ''}
          onSave={updateEndpointProfile}
          onClose={() => setEditingEndpointOpen(false)}
        />
      )}

      {confirmDeleteEndpoint && endpoint && (
        <ConfirmDialog
          open
          title={t('setAiEndpointRemove')}
          description={customEndpointLabel(endpoint, meta?.label ?? '')}
          cancelLabel={t('cancel')}
          confirmLabel={t('setAiEndpointRemove')}
          danger
          onCancel={() => setConfirmDeleteEndpoint(false)}
          onConfirm={deleteEndpointNow}
        />
      )}
    </div>
  )
}

type Capability = 'image' | 'analysis' | 'search'
export interface SettingsTarget {
  section: SectionId | 'extensions'
  block?: Capability
}
type TestResult = { ok: boolean; error?: string }

function AiServicesPane({
  t,
  section,
  focusBlock,
  settings,
  setSettings,
}: {
  t: TFunc
  section: 'aiMedia' | 'aiSearch'
  focusBlock?: Capability
  settings: AiSettings
  setSettings: AiSettingsUpdate
}) {
  const [aiCatalog] = useState(() => window.aiOffice.getAiProviders?.() ?? [])
  const [mediaCatalog] = useState<AiMediaProviderMeta[]>(
    () => window.aiOffice.getAiMediaProviders?.() ?? [],
  )
  const [searchCatalog] = useState<AiSearchProviderMeta[]>(
    () => window.aiOffice.getAiSearchProviders?.() ?? [],
  )
  const [testing, setTesting] = useState<Partial<Record<Capability, boolean>>>({})
  const [testResults, setTestResults] = useState<Partial<Record<Capability, TestResult>> | null>(
    null,
  )
  const focused = useRef(false)
  const scrollToFocused = (el: HTMLDivElement | null) => {
    if (!el || focused.current) return
    focused.current = true
    el.scrollIntoView({ block: 'start' })
  }
  const testSeqRef = useRef(0)

  const [customMediaCatalog, setCustomMediaCatalog] = useState<{
    baseUrl: string
    apiKey: string
    models: string[]
  } | null>(null)
  const customMedia = settings?.media?.providers.custom
  const customMediaUrl = customMedia?.baseUrl?.trim() ?? ''
  const customMediaKey = customMedia?.apiKey ?? ''
  const customMediaSelected =
    section === 'aiMedia' &&
    !!settings?.media &&
    ((settings.media.imageProvider === 'custom' && !settings.media.reuseAiModelForImage) ||
      (settings.media.analysisProvider === 'custom' && !settings.media.reuseAiModelForAnalysis))

  useEffect(() => {
    if (!customMediaSelected || !customMediaUrl || !window.aiOffice.getCustomModels) return
    let cancelled = false
    const timer = setTimeout(() => {
      void window.aiOffice
        .getCustomModels(customMediaUrl, customMediaKey)
        .then((catalog) => {
          if (cancelled) return
          const models = [
            ...new Set((catalog?.models ?? []).map((model) => model.trim()).filter(Boolean)),
          ]
          setCustomMediaCatalog({ baseUrl: customMediaUrl, apiKey: customMediaKey, models })
        })
        .catch(() => {
          if (!cancelled)
            setCustomMediaCatalog({ baseUrl: customMediaUrl, apiKey: customMediaKey, models: [] })
        })
    }, CUSTOM_MODELS_DEBOUNCE_MS)
    return () => {
      cancelled = true
      clearTimeout(timer)
    }
  }, [customMediaSelected, customMediaUrl, customMediaKey])

  const customMediaModels =
    customMediaSelected &&
    customMediaCatalog?.baseUrl === customMediaUrl &&
    customMediaCatalog.apiKey === customMediaKey
      ? customMediaCatalog.models
      : []

  const aiConfig = settings.providers[settings.provider]
  const accountOnly = settings.provider === 'deepseek' && aiConfig?.deepseekAuth === 'account'
  let reuseEndpoint: { baseUrl: string; api: AiCustomProtocol } | null = null
  try {
    if (aiConfig && !accountOnly) {
      const endpoint = getProviderAdapter(settings.provider).resolveEndpoint(aiConfig)
      if (endpoint.protocol !== 'codex-app-server' && endpoint.baseUrl) {
        reuseEndpoint = {
          baseUrl: endpoint.baseUrl,
          api:
            endpoint.protocol === 'anthropic' || endpoint.protocol === 'gemini'
              ? endpoint.protocol
              : 'openai-compatible',
        }
      }
    }
  } catch {

  }
  const reuseBaseUrl = reuseEndpoint?.baseUrl ?? ''
  const reuseApi = reuseEndpoint?.api ?? 'openai-compatible'
  const reuseApiKey = aiConfig?.apiKey ?? ''
  const reuseProvider = settings.provider
  const reuseEndpointId = settings.customEndpoint ?? ''
  const reuseSelected =
    section === 'aiMedia'
      ? !!settings.media?.reuseAiModelForImage || !!settings.media?.reuseAiModelForAnalysis
      : !!settings.search?.reuseAiModel
  const codex = settings.providers.codex
  const cliPath = codex?.cliPath ?? ''
  const nativeSelected = reuseProvider === 'codex' && reuseSelected || (section === 'aiMedia' &&
    ((!settings.media?.reuseAiModelForImage && settings.media?.imageProvider === 'codex') ||
      (!settings.media?.reuseAiModelForAnalysis && settings.media?.analysisProvider === 'codex')))
  const [codexCatalog, setCodexCatalog] = useState<{ path: string; catalog?: CodexModelCatalog } | null>(null)
  const [codexRefresh, setCodexRefresh] = useState(0)
  useEffect(() => {
    if (!nativeSelected) return
    const load = window.aiOffice.getCodexModels
    if (!load) {
      setCodexCatalog({ path: cliPath })
      return
    }
    let active = true
    const finish = (catalog?: CodexModelCatalog) => {
      if (!active) return
      active = false
      clearTimeout(timer)
      setCodexCatalog({ path: cliPath, catalog })
    }
    const timer = setTimeout(() => finish(), 10000)
    void load(cliPath).then(finish, () => finish())
    return () => {
      active = false
      clearTimeout(timer)
    }
  }, [nativeSelected, cliPath, codexRefresh])
  const currentCodexCatalog = codexCatalog?.path === cliPath ? codexCatalog.catalog : undefined
  const [reuseCatalog, setReuseCatalog] = useState<{
    provider: string
    endpointId: string
    baseUrl: string
    apiKey: string
    api: AiCustomProtocol
    models: string[]
  } | null>(null)

  useEffect(() => {
    if (!reuseSelected || !reuseBaseUrl || !window.aiOffice.getCustomModels) return
    let cancelled = false
    const timer = setTimeout(() => {
      void window.aiOffice
        .getCustomModels(reuseBaseUrl, reuseApiKey, reuseApi)
        .then((catalog) => {
          if (cancelled) return
          const models = [
            ...new Set((catalog?.models ?? []).map((model) => model.trim()).filter(Boolean)),
          ]
          setReuseCatalog({
            provider: reuseProvider,
            endpointId: reuseEndpointId,
            baseUrl: reuseBaseUrl,
            apiKey: reuseApiKey,
            api: reuseApi,
            models,
          })
        })
        .catch(() => {
          if (!cancelled) setReuseCatalog(null)
        })
    }, CUSTOM_MODELS_DEBOUNCE_MS)
    return () => {
      cancelled = true
      clearTimeout(timer)
    }
  }, [reuseSelected, reuseProvider, reuseEndpointId, reuseBaseUrl, reuseApiKey, reuseApi])

  const reuseModels =
    reuseSelected &&
    reuseCatalog?.provider === reuseProvider &&
    reuseCatalog.endpointId === reuseEndpointId &&
    reuseCatalog.baseUrl === reuseBaseUrl &&
    reuseCatalog.apiKey === reuseApiKey &&
    reuseCatalog.api === reuseApi
      ? reuseCatalog.models
      : []

  if (!settings?.media || !settings.search) return null
  const media: AiMediaSettings = settings.media
  const search: AiSearchSettings = settings.search
  const touch = () => {
    testSeqRef.current += 1
    setTestResults(null)
  }
  const setMedia = (next: AiMediaSettings) => {
    setSettings({ ...settings, media: next })
    touch()
  }
  const setSearch = (next: AiSearchSettings) => {
    setSettings({ ...settings, search: next })
    touch()
  }
  const mediaConfigOf = (id: AiMediaProviderId) => {
    const meta = mediaCatalog.find((m) => m.id === id)
    return (
      media.providers[id] ?? {
        apiKey: '',
        imageModel: meta?.defaultImageModel ?? '',
        analysisModel: meta?.defaultAnalysisModel ?? '',
      }
    )
  }
  const updateMediaConfig = (
    id: AiMediaProviderId,
    patch: Partial<AiMediaSettings['providers'][AiMediaProviderId]>,
  ) =>
    setMedia({
      ...media,
      providers: { ...media.providers, [id]: { ...mediaConfigOf(id), ...patch } },
    })

  const test = async (block: Capability) => {
    if (testing[block]) return
    const seq = testSeqRef.current
    setTesting((current) => ({ ...current, [block]: true }))
    setTestResults((current) => {
      if (!current) return null
      const next = { ...current }
      delete next[block]
      return next
    })
    const fallback: TestResult = { ok: false, error: t('setAiTestFail') }
    const testReused = (useConfiguredProvider?: boolean) =>
      window.aiOffice.testAiModelCapability?.({ settings, capability: block, ...(useConfiguredProvider && { useConfiguredProvider }) }) ??
      Promise.resolve(fallback)
    let result: TestResult
    try {
      if (block === 'search') {
        result = await (search.reuseAiModel
          ? testReused()
          : (window.aiOffice.testAiSearchSettings?.({
              provider: search.provider,
              apiKey: search.providers[search.provider]?.apiKey ?? '',
            }) ?? Promise.resolve(fallback)))
      } else {
        const reused =
          block === 'image' ? media.reuseAiModelForImage : media.reuseAiModelForAnalysis
        const provider = block === 'image' ? media.imageProvider : media.analysisProvider
        result = await (reused
          ? testReused()
          : provider === 'codex' ? testReused(true)
          : (window.aiOffice.testAiMediaSettings?.({ provider, config: mediaConfigOf(provider) }) ??
            Promise.resolve(fallback)))
      }
    } catch (error) {
      result = { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
    setTesting((current) => ({ ...current, [block]: false }))
    if (seq !== testSeqRef.current) return
    setTestResults((current) => ({ ...current, [block]: result }))
  }

  const blockStatus = (block: Capability): AiStatus | null => {
    if (testing[block]) return { kind: 'testing', text: t('setAiTesting') }
    const result = testResults?.[block]
    if (!result) return null
    return result.ok
      ? { kind: 'ok', text: t('setAiTestOk') }
      : { kind: 'err', text: result.error || t('setAiTestFail') }
  }

  const subhead = (block: Capability, title: string, unavailable = false) => (
    <div
      className="as-v2-inset-section-head set-pane-subhead set-ai-capability-subhead"
      ref={block === focusBlock ? scrollToFocused : undefined}
    >
      <h3 className="as-v2-inset-section-title set-pane-subtitle">{title}</h3>
      <div className="set-pane-actions">
        <AiStatusPill status={blockStatus(block)} />
        {block !== 'search' && (
          <button
            type="button"
            className="as-v2-btn as-v2-btn--sm set-btn"
            disabled={unavailable || !!testing[block]}
            onClick={() => void test(block)}
          >
            {t(block === 'image' ? 'setAiTestImage' : 'setAiTestAnalysis')}
          </button>
        )}
      </div>
    </div>
  )

  const reuseRow = (
    title: string,
    checked: boolean,
    onChange: (value: boolean) => void,
    description: string,
    reuseLabel = t('setAiReuseModel'),
  ) => (
    <InsetRow
      className="set-field"
      label={reuseLabel}
      description={description}
      control={
        <SwitchToggle
          className="set-switch"
          checked={checked}
          ariaLabel={`${title}: ${reuseLabel}`}
          onChange={onChange}
        />
      }
    />
  )

  const providerRow = (
    label: string,
    value: string,
    options: { id: string; label: string; disabled?: boolean }[],
    onPick: (id: string) => void,
    description?: string,
  ) => (
    <InsetRow
      className="set-field"
      label={label}
      description={description}
      control={
        <Dropdown
          className="set-dd"
          value={value}
          ariaLabel={label}
          options={options.map((c) => ({
            value: c.id,
            label: c.label,
            disabled: c.disabled,
            render: (
              <>
                {c.id && c.id !== 'follow' && <ProviderLogo id={c.id} />}
                {c.label}
              </>
            ),
          }))}
          onPick={onPick}
        />
      }
    />
  )

  const modelRow = (
    id: string,
    models: string[],
    fallback: string,
    value: string,
    onChange: (v: string) => void,
    label = t('setAiModelId'),
  ) => (
    <InsetRow
      className="set-field"
      label={
        <label className="set-label-reset" htmlFor={id}>
          {label}
        </label>
      }
      control={
        <div className="set-media-model-controls">
          <input
            id={id}
            className="as-v2-input as-v2-input--compact set-input"
            type="text"
            value={value}
            placeholder={fallback || t('setAiModelPlaceholder')}
            spellCheck={false}
            onChange={(e) => onChange(e.target.value)}
          />
          {models.length > 0 && (
            <Dropdown
              className="set-media-model-dropdown"
              value=""
              ariaLabel={t('setAiModelSearch')}
              options={[
                { value: '', label: t('setAiModelSearch'), disabled: true },
                ...models.map((model) => ({ value: model, label: model })),
              ]}
              onPick={onChange}
              searchPlaceholder={t('setAiModelSearch')}
            />
          )}
        </div>
      }
    />
  )

  const codexModelRow = (capability: Capability, value: string, onPick: (model: string) => void) => {
    const model = value.trim() || codex?.model || ''
    const models = capability === 'analysis'
      ? currentCodexCatalog?.visionModels ?? currentCodexCatalog?.models ?? []
      : currentCodexCatalog?.models ?? []
    const label = capability === 'search' ? t('setAiSearchModel') : t('setAiModelId')
    const unsupported = (capability === 'image' && currentCodexCatalog?.imageGeneration === false) ||
      (capability === 'search' && currentCodexCatalog?.webSearch === false)
    const status = codexCatalog?.path !== cliPath
      ? t('setAiCatalogLoading')
      : !currentCodexCatalog
        ? t('setAiCatalogFailed')
        : unsupported || !models.length
          ? t('setAiCatalogEmpty')
          : model && !models.includes(model) ? t('setAiCatalogMissing') : undefined
    return <InsetRow className="set-field" label={label} description={status}
      control={<div className="set-media-model-controls">
        <Dropdown className="set-dd" ariaLabel={label} value={value.trim()} options={[
          {
            value: '',
            label: codex?.model ? t('setAiUseDefault') + ' · ' + codex.model : t('setAiModelSearch'),
            disabled: !codex?.model || (!!currentCodexCatalog && !models.includes(codex.model)),
          },
          ...(value.trim() && !models.includes(model) ? [{ value: model, label: model, disabled: true }] : []),
          ...models.map((name) => ({ value: name, label: name })),
        ]} onPick={onPick} searchPlaceholder={t('setAiModelSearch')} />
        <button className="as-v2-btn as-v2-btn--sm set-btn" type="button" onClick={() => {
          setCodexCatalog(null)
          setCodexRefresh((current) => current + 1)
        }}>{t('setAiCatalogRefresh')}</button>
      </div>} />
  }

  const keyRow = (
    id: string,
    value: string,
    placeholder: string,
    onChange: (v: string) => void,
    label = t('setAiApiKey'),
    labelLink?: React.ReactNode,
    resetKey?: string,
  ) => (
    <InsetRow
      className="set-field"
      label={
        labelLink ?? (
          <label className="set-label-reset" htmlFor={id}>
            {label}
          </label>
        )
      }
      description={t('setAiKeyHint')}
      control={
        <ApiKeyInput
          key={resetKey ?? id}
          id={id}
          ariaLabel={labelLink ? label : undefined}
          value={value}
          placeholder={placeholder}
          onChange={(next) => onChange(next.trim())}
        />
      }
    />
  )

  const baseUrlRow = (
    id: string,
    meta: AiMediaProviderMeta,
    value: string,
    onChange: (v: string) => void,
  ) => (
    <InsetRow
      className="set-field"
      label={
        <label className="set-label-reset" htmlFor={id}>
          {t('setAiBaseUrl')}
        </label>
      }
      description={!meta.needsBaseUrl ? t('setAiBaseUrlHint') : undefined}
      control={
        <input
          id={id}
          className="as-v2-input as-v2-input--compact set-input"
          type="text"
          value={value}
          placeholder={meta.needsBaseUrl ? 'https://…/v1' : meta.defaultBaseUrl}
          spellCheck={false}
          onChange={(e) => onChange(e.target.value.trim())}
        />
      }
    />
  )

  const sourceName = reuseProvider === 'custom'
    ? activeCustomEndpoint(settings)?.name || t('setAiMediaCustom')
    : aiCatalog.find((entry) => entry.id === reuseProvider)?.label ??
      mediaCatalog.find((entry) => entry.id === reuseProvider)?.label ?? reuseProvider
  const following = t('setAiFollowing', { provider: sourceName })

  const mediaBlock = (cap: 'image' | 'analysis') => {
    const image = cap === 'image'
    const title = image ? t('setAiCapImage') : t('setAiCapAnalysis')
    const reused = image ? !!media.reuseAiModelForImage : !!media.reuseAiModelForAnalysis
    const selected = image ? media.imageProvider : media.analysisProvider
    const native = (reused ? reuseProvider : selected) === 'codex'
    const options = mediaCatalog
      .filter((m) => image ? m.imageProtocol : m.analysisProtocol)
      .map((m) => m.id === 'custom' ? { ...m, label: t('setAiMediaCustom') } : m)
    const formats = options.filter((m) => m.id !== 'codex')
    const meta = native
      ? options.find((m) => m.id === 'codex')
      : formats.find((m) => m.id === selected)
    const config = meta && mediaConfigOf(meta.id)
    const select = (follow: boolean, id: AiMediaProviderId) =>
      setMedia(image
        ? { ...media, reuseAiModelForImage: follow, imageProvider: id }
        : { ...media, reuseAiModelForAnalysis: follow, analysisProvider: id })
    const sourceHint = reused
      ? accountOnly ? t('setAiMediaUnavailable') : following
      : native ? t('setAiLocalLogin') : undefined
    return (
      <section key={cap} className="as-v2-inset-section">
        {subhead(cap, title, !meta || (reused && accountOnly))}
        <InsetGroup>
          {providerRow(
            t('setAiServiceSource'),
            reused ? 'follow' : selected,
            [{ id: 'follow', label: t('setAiFollow'), disabled: accountOnly }, ...options],
            (id) => {
              if (id === 'follow') {
                select(true, selected)
              } else {
                const provider = options.find((m) => m.id === id)
                if (provider) select(false, provider.id)
              }
            },
            sourceHint,
          )}
          {reused && !native && !accountOnly && providerRow(
            t('setAiMediaProtocol'),
            meta?.id ?? '',
            meta ? formats : [{ id: '', label: t('setAiPickFormat'), disabled: true }, ...formats],
            (id) => {
              const format = formats.find((m) => m.id === id)
              if (format) select(true, format.id)
            },
            t('setAiReuseMediaDesc'),
          )}
          {meta && config && !(reused && accountOnly) && (
            <>
              {native ? codexModelRow(cap, image ? config.imageModel : config.analysisModel, (value) =>
                updateMediaConfig('codex', image ? { imageModel: value } : { analysisModel: value }),
              ) : modelRow(
                `set-ai-${cap}-model`,
                reused
                  ? reuseModels
                  : meta.id === 'custom'
                    ? customMediaModels
                    : image
                      ? meta.imageModels
                      : meta.analysisModels,
                image ? meta.defaultImageModel : meta.defaultAnalysisModel,
                image ? config.imageModel : config.analysisModel,
                (value) =>
                  updateMediaConfig(
                    meta.id,
                    image ? { imageModel: value } : { analysisModel: value },
                  ),
              )}
              {!reused && !native &&
                keyRow(
                  `set-ai-${cap}-key`,
                  config.apiKey,
                  meta.keyPlaceholder,
                  (value) => updateMediaConfig(meta.id, { apiKey: value }),
                  t('setAiApiKey'),
                  undefined,
                  `${section}:${cap}:${meta.id}`,
                )}
              {!reused && !native &&
                baseUrlRow(`set-ai-${cap}-base-url`, meta, config.baseUrl ?? '', (value) =>
                  updateMediaConfig(meta.id, { baseUrl: value }),
                )}
            </>
          )}
        </InsetGroup>
      </section>
    )
  }

  const searchMeta = searchCatalog.find((m) => m.id === search.provider)
  const searchKey = search.providers[search.provider]?.apiKey ?? ''
  const searchProviderHint = search.reuseAiModel
    ? t(searchMeta?.imageSearch ? 'setAiSearchImageOnlyHint' : 'setAiSearchImageFallbackHint')
    : search.provider === 'parallel'
      ? t('setAiSearchParallelHint')
      : search.provider === 'keenable'
        ? t('setAiSearchKeenableHint')
        : search.provider === 'serply'
          ? t('setAiSearchSerplyHint')
          : search.provider === 'searchapi'
            ? t('setAiSearchSearchApiHint')
            : searchMeta?.imageSearch
              ? t('setAiSearchSerperHint')
              : search.provider === 'tavily'
                ? t('setAiSearchTavilyHint')
                : t('setAiSearchGenericHint', {
                    provider: searchMeta?.label ?? search.provider,
                  })

  return (
    <div className="set-pane-sections">
      {section === 'aiMedia' ? (
        <>
          {mediaBlock('image')}
          {mediaBlock('analysis')}
          <InsetSection key="ocr" title={t('setAiCapOcr')} footer={t('setAiPaddleOcrDesc')}>
            {keyRow(
              'set-ai-paddle-ocr-token',
              media.paddleOcrToken ?? '',
              t('setAiPaddleOcrPlaceholder'),
              (value) =>
                setMedia({
                  ...media,
                  paddleOcrToken: value || undefined,
                }),
              t('setAiPaddleOcrToken'),
              <a
                className="set-field-link"
                href={PADDLE_OCR_TOKEN_URL}
                title={t('setAiPaddleOcrLink')}
                onClick={(event) => {
                  event.preventDefault()
                  void window.aiOffice.openPaddleOcrTokenPage().catch((error: unknown) => {
                    console.warn('Could not open the PaddleOCR access token page', error)
                  })
                }}
              >
                {t('setAiPaddleOcrToken')}
                <V2Icon name="external-link" size={13} />
              </a>,
              `${section}:paddle-ocr`,
            )}
          </InsetSection>
        </>
      ) : (
        <section className="as-v2-inset-section">
          <div className="as-v2-inset-section-head set-pane-subhead set-ai-capability-subhead">
            <h3 className="as-v2-inset-section-title set-pane-subtitle">{t('setAiCapSearch')}</h3>
            <div className="set-pane-actions">
              <AiStatusPill status={blockStatus('search')} />
              <button
                type="button"
                className="as-v2-btn as-v2-btn--sm set-btn"
                disabled={!!testing.search}
                onClick={() => void test('search')}
              >
                {t('setAiTestSearch')}
              </button>
            </div>
          </div>
          <InsetGroup>
            {reuseRow(
              t('setAiCapSearch'),
              !!search.reuseAiModel,
              (value) =>
                setSearch({
                  ...search,
                  reuseAiModel: value,
                  ...(value && search.reuseModel === undefined ? { reuseModel: '' } : {}),
                }),
              reuseProvider === 'codex' ? (search.reuseAiModel ? following : t('setAiLocalLogin')) : t('setAiReuseSearchDesc'),
              reuseProvider === 'codex' ? t('setAiFollow') : undefined,
            )}
            {search.reuseAiModel && (reuseProvider === 'codex'
              ? codexModelRow('search', search.reuseModel ?? '', (value) => setSearch({ ...search, reuseModel: value }))
              : modelRow(
                'set-ai-search-model',
                reuseModels,
                '',
                search.reuseModel ?? '',
                (value) => setSearch({ ...search, reuseModel: value }),
                t('setAiSearchModel'),
              ))}
            {providerRow(
              search.reuseAiModel ? t('setAiImageSearchProvider') : t('setAiProvider'),
              search.provider,
              searchCatalog,
              (value) => setSearch({ ...search, provider: value as AiSearchSettings['provider'] }),
              searchProviderHint,
            )}
            {keyRow(
              'set-ai-search-key',
              searchKey,
              searchMeta?.keyPlaceholder ?? 'API Key',
              (value) =>
                setSearch({
                  ...search,
                  providers: { ...search.providers, [search.provider]: { apiKey: value } },
                }),
              search.reuseAiModel ? t('setAiImageSearchApiKey') : t('setAiApiKey'),
              undefined,
              `${section}:search:${search.provider}`,
            )}
          </InsetGroup>
          <p className="as-v2-inset-footer">{t('setAiSearchTestHint')}</p>
        </section>
      )}
    </div>
  )
}

interface AiStatus {
  kind: 'testing' | 'ok' | 'err'
  text: string
}

function AiStatusPill({ status }: { status: AiStatus | null }) {
  if (!status) return null
  return (
    <span
      className={`set-ai-status ${status.kind}`}
      role="status"
      title={status.kind === 'err' ? status.text : undefined}
    >
      {status.kind === 'testing' ? (
        <span className="set-ai-spin" aria-hidden="true" />
      ) : status.kind === 'ok' ? (
        <V2Icon name="success" size={14} className="set-ai-status-icon" />
      ) : (
        <V2Icon name="error" size={14} className="set-ai-status-icon" />
      )}
      <span className="set-ai-status-text">{status.text}</span>
    </span>
  )
}

function revealActiveSection(button: HTMLButtonElement | null) {
  button?.scrollIntoView?.({ block: 'nearest', inline: 'nearest' })
}

function navigateSettings(event: KeyboardEvent<HTMLElement>) {
  if (event.altKey || event.ctrlKey || event.metaKey || event.shiftKey) return
  const buttons = Array.from(event.currentTarget.querySelectorAll<HTMLButtonElement>('.set-nav-item'))
  const index = buttons.findIndex(button => button === event.target)
  if (index < 0) return
  const last = buttons.length - 1
  let next: number
  switch (event.key) {
    case 'Home': next = 0; break
    case 'End': next = last; break
    case 'ArrowUp':
    case 'ArrowLeft': next = index === 0 ? last : index - 1; break
    case 'ArrowDown':
    case 'ArrowRight': next = index === last ? 0 : index + 1; break
    default: return
  }
  event.preventDefault()
  buttons[next]?.focus()
}

function SettingsScrollPane({ section, children }: { section: SectionId; children: ReactNode }) {
  const frameRef = useRef<HTMLDivElement>(null)
  const paneRef = useRef<HTMLDivElement>(null)
  const contentRef = useRef<HTMLDivElement>(null)

  useLayoutEffect(() => {
    const frame = frameRef.current
    const pane = paneRef.current
    const content = contentRef.current
    if (!frame || !pane || !content) return
    let pending: number | null = null
    const syncEdges = () => {
      const max = pane.scrollHeight - pane.clientHeight
      const top = Math.max(0, pane.scrollTop)

      frame.toggleAttribute('data-fade-start', top > 1)
      frame.toggleAttribute('data-fade-end', max - top > 1)
    }
    const onScroll = () => {
      if (pending !== null) return
      pending = requestAnimationFrame(() => {
        pending = null
        syncEdges()
      })
    }
    const observer = typeof ResizeObserver === 'undefined' ? null : new ResizeObserver(syncEdges)
    observer?.observe(pane)
    observer?.observe(content)
    pane.addEventListener('scroll', onScroll, { passive: true })
    syncEdges()
    return () => {
      if (pending !== null) cancelAnimationFrame(pending)
      observer?.disconnect()
      pane.removeEventListener('scroll', onScroll)
    }
  }, [])

  return (
    <div ref={frameRef} className="set-pane-frame" data-menu-bounds="">
      <div
        ref={paneRef}
        className={'set-pane as-v2-scroll' + (section === 'aiModel' ? ' set-pane-ai-model' : '')}
      >
        <div ref={contentRef} className="set-pane-content">
          {children}
        </div>
      </div>
    </div>
  )
}

const IDLE_CLOSE = Symbol('idle-close')

export interface SettingsModalProps {
  onClose: () => void

  target?: SettingsTarget | null

  /** 校验捕获到的目标对象是否仍为当前有效请求，用于在 IPC 入口即拦截过期的关闭操作。 */
  isTargetCurrent?: (target: SettingsTarget | null | undefined) => boolean

  /** Replays the first-run tour; only Home can host it, so the About row appears only when set. */
  onReplayTour?: () => void
}

export function SettingsModal({
  onClose,
  target,
  isTargetCurrent,
  onReplayTour,
}: SettingsModalProps) {
  const { lang, setLang, t } = useI18n()
  const {
    settings: aiSettings,
    update: updateAiSettings,
    flush: flushAiSettings,
    retry: retryAiSettings,
    discardPending: discardAiSettings,
    error: aiSaveError,
  } = useAiSettingsAutosave()
  const aiFailureBar = useRef<HTMLDivElement>(null)
  const focusFailurePending = useRef(false)
  const mountedRef = useRef(true)
  const currentTargetRef = useRef(target)
  const closingTargetRef = useRef<SettingsTarget | null | undefined | typeof IDLE_CLOSE>(IDLE_CLOSE)
  const [section, setSection] = useState<SectionId>(
    target && target.section !== 'extensions' ? target.section : 'aiModel',
  )
  const [marketplaceOpen, setMarketplaceOpen] = useState<false | 'marketplace' | 'extensions'>(
    target?.section === 'extensions' ? 'extensions' : false,
  )
  useLayoutEffect(() => {
    mountedRef.current = true
    return () => {
      mountedRef.current = false
    }
  }, [])
  useLayoutEffect(() => {
    currentTargetRef.current = target
  }, [target])
  useEffect(() => {
    if (!target) return
    focusFailurePending.current = false
    if (target.section === 'extensions') {
      setMarketplaceOpen('extensions')
      return
    }
    setMarketplaceOpen(false)
    setSection(target.section)
  }, [target])
  useEffect(() => {
    if (!focusFailurePending.current || marketplaceOpen || !aiFailureBar.current) return
    focusFailurePending.current = false
    aiFailureBar.current.focus()
  }, [marketplaceOpen, aiSaveError])
  const isCloseTargetCurrent = useCallback(
    (capturedTarget: SettingsTarget | null | undefined) => {
      if (!mountedRef.current) return false
      if (isTargetCurrent) return isTargetCurrent(capturedTarget)
      return Object.is(currentTargetRef.current, capturedTarget)
    },
    [isTargetCurrent],
  )
  const revealFailureBar = useCallback(() => {
    setMarketplaceOpen(false)
    if (aiFailureBar.current) {
      aiFailureBar.current.focus()
      return
    }
    focusFailurePending.current = true
  }, [])
  const closeSettings = useCallback(() => {
    const capturedTarget = target
    if (!isCloseTargetCurrent(capturedTarget)) return
    if (aiSaveError === 'write' || aiSaveError === 'invalid-url') {
      revealFailureBar()
      return
    }
    if (Object.is(closingTargetRef.current, capturedTarget)) return
    closingTargetRef.current = capturedTarget
    void flushAiSettings().then((saved) => {
      if (Object.is(closingTargetRef.current, capturedTarget)) {
        closingTargetRef.current = IDLE_CLOSE
      }
      if (!isCloseTargetCurrent(capturedTarget)) return
      if (saved) onClose()
      else revealFailureBar()
    })
  }, [aiSaveError, flushAiSettings, isCloseTargetCurrent, onClose, revealFailureBar, target])
  const [theme, setTheme] = useState<UiTheme>('system')
  const [docTheme, setDocTheme] = useState<DocTheme>('follow')
  const [csvLimitMb, setCsvLimitMb] = useState(CSV_IMPORT_DEFAULT_LIMIT_MB)
  const [saveDir, setSaveDir] = useState('')
  const [autoSaveOn, setAutoSaveOn] = useState(false)
  const [tabSleepOn, setTabSleepOn] = useState(true)
  const [subagentLimit, setSubagentLimit] = useState<number>(SUBAGENT_LIMIT_DEFAULT)
  const [commandMode, setCommandMode] = useState<CommandMode>(COMMAND_MODE_DEFAULT)
  const [restoreSessionOn, setRestoreSessionOn] = useState(false)
  const [defaultApp, setDefaultApp] = useState<DefaultAppStatus | null>(null)
  const [defaultAppBusy, setDefaultAppBusy] = useState(false)
  const [defaultAppFailed, setDefaultAppFailed] = useState(false)
  const [aiPrefs, setAiPrefs] = useState<AiPanelPrefs>(DEFAULT_AI_PANEL_PREFS)
  const [authorName, setAuthorName] = useState<AuthorNameSetting>({ value: '', fallback: '' })
  const [legacyImportPrompt, setLegacyImportPrompt] = useState(true)
  const [appVersion, setAppVersion] = useState('')
  const appUpdater = useAppUpdater()

  useEffect(() => {
    let alive = true
    void window.aiOffice.getTheme?.().then((th) => {
      if (alive) setTheme(th)
    })
    void window.aiOffice.getDocumentTheme?.().then((th) => {
      if (alive) setDocTheme(th)
    })
    void window.aiOffice.getDefaultSaveDir?.().then((dir) => {
      if (alive && dir) setSaveDir(dir)
    })
    void window.aiOffice.getAutoSaveDefault?.().then((v) => {
      if (alive) setAutoSaveOn(v.on)
    })
    void window.aiOffice.getTabSleepEnabled?.().then((on) => {
      if (alive) setTabSleepOn(on)
    })
    void window.aiOffice.getSubagentLimit?.().then((count) => {
      if (alive && count > 0) setSubagentLimit(count)
    })
    void window.aiOffice.getCommandMode?.().then((mode) => {
      if (alive) setCommandMode(mode)
    })
    void window.aiOffice.getCsvImportLimit?.().then((mb) => {
      if (alive && mb > 0) setCsvLimitMb(mb)
    })
    void window.aiOffice.getRestoreLastSession?.().then((on) => {
      if (alive) setRestoreSessionOn(on)
    })
    void window.aiOffice.getDefaultAppStatus?.().then((st) => {
      if (alive) setDefaultApp(st)
    })
    void window.aiOffice.getAiPanelPrefs?.().then((prefs) => {
      if (alive) setAiPrefs(prefs)
    })
    void window.aiOffice.getLegacyImportPrompt?.().then((v) => {
      if (alive) setLegacyImportPrompt(v)
    })
    void window.aiOffice.getAuthorName?.().then((v) => {
      if (alive) setAuthorName(v)
    })
    void window.aiOffice.getAppVersion?.().then((v) => {
      if (alive && v) setAppVersion(v)
    })
    return () => {
      alive = false
    }
  }, [])

  const applyTheme = (next: UiTheme) => {
    setTheme(next)
    void window.aiOffice.setTheme(next)
    applyChromeTheme(next)
  }

  const applyDocumentTheme = (next: DocTheme) => {
    setDocTheme(next)
    void window.aiOffice.setDocumentTheme(next)
  }

  const commitAuthorName = () => {
    void window.aiOffice.setAuthorName?.(authorName.value).then(setAuthorName)
  }

  const updateAiPrefs = (patch: Partial<AiPanelPrefs>) => {
    setAiPrefs((prev) => ({ ...prev, ...patch }))
    void window.aiOffice.setAiPanelPrefs(patch).then(setAiPrefs)
  }

  const changeSaveDir = () => {
    void window.aiOffice.pickDefaultSaveDir?.().then((dir) => {
      if (dir) setSaveDir(dir)
    })
  }

  useEffect(() => {
    if (!defaultApp?.manualOnly) return
    const refresh = () => {
      void window.aiOffice.getDefaultAppStatus?.().then(setDefaultApp)
    }
    window.addEventListener('focus', refresh)
    return () => window.removeEventListener('focus', refresh)
  }, [defaultApp?.manualOnly])

  const claimDefaultApp = () => {
    setDefaultAppBusy(true)
    setDefaultAppFailed(false)
    void window.aiOffice
      .setDefaultApp()
      .then((st) => {
        setDefaultApp(st)
        if (!st.manualOnly && st.state !== 'default') setDefaultAppFailed(true)
      })
      .catch(() => setDefaultAppFailed(true))
      .finally(() => setDefaultAppBusy(false))
  }

  const defaultAppDesc = (() => {
    if (!defaultApp) return ''
    if (defaultAppFailed) return t('setDefaultAppFailed')
    if (defaultApp.state === 'default') return t('setDefaultAppIs')
    if (defaultApp.state === 'other' && defaultApp.others.length > 0)
      return t('setDefaultAppOther', { app: defaultApp.others.join(', ') })
    return t('setDefaultAppDesc')
  })()

  const activeSectionMeta = SECTIONS.find((s) => s.id === section) ?? SECTIONS[0]!
  const sectionLabel = (entry: SettingsNavEntry) => t(entry.labelKey)

  if (marketplaceOpen) {
    return marketplaceOpen === 'marketplace' ? (
      <AiV3ExtensionsManager
        key="marketplace"
        lang={lang}
        initialTab="marketplace"
        onClose={() => setMarketplaceOpen(false)}
      />
    ) : (
      <AiV3ExtensionsManager key="extensions" lang={lang} onClose={closeSettings} />
    )
  }

  return (
    <ModalDialog
      open
      flush
      size="auto"
      role="dialog"
      ariaLabel={t('settings')}
      onClose={closeSettings}
      backdropClassName="set-overlay"
      className="set-dialog"
    >
      <button
        className="as-v2-modal-close set-close"
        data-tip={t('setCloseSettings')}
        type="button"
        onClick={closeSettings}
        aria-label={t('setCloseSettings')}
      >
        <V2Icon name="close" size={17} />
      </button>
      <div className="set-body">
        <nav
          className="set-nav as-v2-scroll"
          aria-label={t('settings')}
          onKeyDown={navigateSettings}
        >
          <div className="set-header">
            <h2 className="set-title">{t('settings')}</h2>
          </div>
          {SECTIONS.map((s) => (
            <button
              key={s.id}
              type="button"
              className={`as-v2-nav-item set-nav-item${section === s.id ? ' active' : ''}`}
              ref={section === s.id ? revealActiveSection : undefined}
              aria-current={section === s.id ? 'page' : undefined}
              onClick={() => setSection(s.id)}
            >
              <SectionIcon id={s.id} />
              <span className="set-nav-label">{sectionLabel(s)}</span>
            </button>
          ))}
          <button
            type="button"
            className="as-v2-nav-item set-nav-item"
            onClick={() => setMarketplaceOpen('marketplace')}
          >
            <V2Icon name="skill" size={16} />
            <span className="set-nav-label">{marketplaceLabels[lang].title}</span>
          </button>
        </nav>
        <SettingsScrollPane key={section} section={section}>
          <header className="set-pane-header" data-menu-header="">
            <h2 className="set-pane-title">{sectionLabel(activeSectionMeta)}</h2>
          </header>

          {aiSaveError && (
            <div className="as-v2-error-strip set-intg-warn" role="alert" tabIndex={-1} ref={aiFailureBar}>
              <V2Icon name="warning" size={15} />
              <span>
                {aiSaveError === 'invalid-url' ? t('setAiAutoSaveInvalidUrl') :
                  aiSaveError === 'read' ? t('setAiReadFailed') : t('setAiAutoSaveFailed')}
              </span>
              {aiSaveError !== 'invalid-url' && (
                <button type="button" className="as-v2-btn as-v2-btn--sm" onClick={() => void retryAiSettings()}>
                  {t('setAiSettingsRetry')}
                </button>
              )}
              {aiSaveError !== 'read' && (
                <button type="button" className="as-v2-btn as-v2-btn--sm" onClick={() => {
                  if (!isCloseTargetCurrent(target)) return
                  if (discardAiSettings()) onClose()
                }}>
                  {t('setAiDiscardAndClose')}
                </button>
              )}
            </div>
          )}

          {section === 'aiModel' && aiSettings && (
            <AiModelPane t={t} settings={aiSettings} setSettings={updateAiSettings} />
          )}

          {(section === 'aiMedia' || section === 'aiSearch') && aiSettings && (
            <AiServicesPane
              key={section}
              t={t}
              section={section}
              focusBlock={target?.block}
              settings={aiSettings}
              setSettings={updateAiSettings}
            />
          )}

          {section === 'general' && (
            <div className="set-pane-sections">
              <InsetSection title={GROUP_TITLES.appearance[lang]}>
                <InsetRow
                  className="set-field"
                  label={t('language')}
                  control={
                    <Dropdown
                      className="set-dd"
                      value={lang}
                      ariaLabel={t('language')}
                      options={LANG_OPTIONS.map((opt) => ({ value: opt.value, label: opt.label }))}
                      onPick={(v) => { if (isLang(v)) setLang(v) }}
                    />
                  }
                />
                <InsetRow
                  className="set-field set-theme-field"
                  label={t('theme')}
                  description={
                    <span className="set-theme-preview-grid" role="group" aria-label={t('theme')}>
                      {THEME_OPTIONS.map((opt) => (
                        <button
                          key={opt.value}
                          type="button"
                          className={`set-theme-card${theme === opt.value ? ' active' : ''}`}
                          data-theme-preview={opt.value}
                          aria-pressed={theme === opt.value}
                          onClick={() => applyTheme(opt.value)}
                        >
                          <span className={`set-theme-thumb is-${opt.value}`} aria-hidden="true">
                            <span className="set-theme-thumb-rail" />
                            <span className="set-theme-thumb-page">
                              <span className="set-theme-thumb-line wide" />
                              <span className="set-theme-thumb-line short" />
                            </span>
                          </span>
                          <span className="set-theme-card-label">{t(opt.labelKey)}</span>
                        </button>
                      ))}
                    </span>
                  }
                  control={
                    <Dropdown
                      className="set-dd"
                      value={theme}
                      ariaLabel={t('theme')}
                      options={THEME_OPTIONS.map((opt) => ({
                        value: opt.value,
                        label: t(opt.labelKey),
                      }))}
                      onPick={(v) => applyTheme(v as UiTheme)}
                    />
                  }
                />
                <HomeBackgroundSetting />
                <InsetRow
                  className="set-field"
                  label={t('documentTheme')}
                  control={
                    <Dropdown
                      className="set-dd"
                      value={docTheme}
                      ariaLabel={t('documentTheme')}
                      options={DOC_THEME_OPTIONS.map((opt) => ({
                        value: opt.value,
                        label: t(opt.labelKey),
                      }))}
                      onPick={(v) => applyDocumentTheme(v as DocTheme)}
                    />
                  }
                />
              </InsetSection>

              <InsetSection title={GROUP_TITLES.sidebar[lang]}>
                <InsetRow
                  className="set-field"
                  label={t('setAiPanelSide')}
                  control={
                    <Dropdown
                      className="set-dd"
                      value={aiPrefs.side}
                      ariaLabel={t('setAiPanelSide')}
                      options={[
                        { value: 'left', label: t('aiPanelSideLeft') },
                        { value: 'right', label: t('aiPanelSideRight') },
                      ]}
                      onPick={(side) => updateAiPrefs({ side: side as AiPanelSide })}
                    />
                  }
                />
                <InsetRow
                  className="set-field"
                  label={t('setAiFontSize')}
                  control={
                    <div className="set-inline-controls">
                      {aiPrefs.fontSize === 'custom' && (
                        <CustomFontSizeInput
                          value={aiPrefs.customFontSize}
                          label={t('aiFontSizeCustom')}
                          onCommit={(px) => updateAiPrefs({ customFontSize: px })}
                        />
                      )}
                      <Dropdown
                        className="set-dd"
                        value={aiPrefs.fontSize}
                        ariaLabel={t('setAiFontSize')}
                        options={AI_FONT_SIZE_OPTIONS.map((opt) => ({
                          value: opt.value,
                          label: t(opt.labelKey),
                        }))}
                        onPick={(v) => {
                          const fontSize = v as AiFontSize
                          updateAiPrefs(
                            fontSize === 'custom' && aiPrefs.fontSize !== 'custom'
                              ? { fontSize, customFontSize: aiPanelFontPx(aiPrefs) }
                              : { fontSize },
                          )
                        }}
                      />
                    </div>
                  }
                />
                <InsetRow
                  className="set-field"
                  label={t('setAiShowSidebar')}
                  description={t('setAiShowSidebarDesc')}
                  control={
                    <SwitchToggle
                      className="set-switch"
                      checked={aiPrefs.showAiSidebar}
                      ariaLabel={t('setAiShowSidebar')}
                      onChange={(next) => updateAiPrefs({ showAiSidebar: next })}
                    />
                  }
                />
                <InsetRow
                  className="set-field"
                  label={t('setAiOpenInNewDocs')}
                  description={t('setAiOpenInNewDocsDesc')}
                  control={
                    <SwitchToggle
                      className="set-switch"
                      checked={aiPrefs.openInNewDocs}
                      ariaLabel={t('setAiOpenInNewDocs')}
                      onChange={(next) => updateAiPrefs({ openInNewDocs: next })}
                    />
                  }
                />
                <InsetRow
                  className="set-field"
                  label={t('setAiSpellcheck')}
                  description={t('setAiSpellcheckDesc')}
                  control={
                    <SwitchToggle
                      className="set-switch"
                      checked={aiPrefs.spellcheck}
                      ariaLabel={t('setAiSpellcheck')}
                      onChange={(next) => updateAiPrefs({ spellcheck: next })}
                    />
                  }
                />
              </InsetSection>

              <InsetSection title={GROUP_TITLES.agent[lang]}>
                <InsetRow
                  className="set-field"
                  label={t('setCommandMode')}
                  description={t(`setCommandModeDesc_${commandMode}`)}
                  control={
                    <Dropdown
                      className="set-dd"
                      value={commandMode}
                      ariaLabel={t('setCommandMode')}
                      options={COMMAND_MODES.map((mode) => ({
                        value: mode,
                        label: t(`setCommandMode_${mode}`),
                      }))}
                      onPick={(v) => {
                        if (!COMMAND_MODES.includes(v as CommandMode)) return
                        setCommandMode(v as CommandMode)
                        void window.aiOffice.setCommandMode?.(v as CommandMode).catch(() => {})
                      }}
                    />
                  }
                />
                <InsetRow
                  className="set-field"
                  label={t('setSubagentLimit')}
                  description={t('setSubagentLimitDesc')}
                  control={
                    <Dropdown
                      className="set-dd"
                      value={String(subagentLimit)}
                      ariaLabel={t('setSubagentLimit')}
                      options={SUBAGENT_LIMIT_CHOICES.map((count) => ({
                        value: String(count),
                        label: String(count),
                      }))}
                      onPick={(v) => {
                        const count = Number(v)
                        if (!Number.isInteger(count)) return
                        setSubagentLimit(count)
                        void window.aiOffice.setSubagentLimit?.(count).catch(() => {})
                      }}
                    />
                  }
                />
              </InsetSection>

              <InsetSection title={GROUP_TITLES.documents[lang]}>
                <InsetRow
                  className="set-field"
                  label={
                    <label className="set-label-reset" htmlFor="set-author-name">
                      {t('setAuthorName')}
                    </label>
                  }
                  description={t('setAuthorNameDesc')}
                  control={
                    <input
                      id="set-author-name"
                      className="as-v2-input as-v2-input--compact set-input"
                      type="text"
                      value={authorName.value}
                      placeholder={authorName.fallback}
                      maxLength={AUTHOR_NAME_MAX}
                      spellCheck={false}
                      autoComplete="off"
                      onChange={(e) =>
                        setAuthorName((prev) => ({ ...prev, value: e.target.value }))
                      }
                      onBlur={commitAuthorName}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter') e.currentTarget.blur()
                      }}
                    />
                  }
                />
                <InsetRow
                  className="set-field"
                  label={t('saveLocation')}
                  description={
                    <span className="set-path-value" data-tip={saveDir || undefined}>
                      {saveDir || '—'}
                    </span>
                  }
                  control={
                    <button
                      type="button"
                      className="as-v2-btn as-v2-btn--sm set-btn"
                      onClick={changeSaveDir}
                    >
                      {t('setChange')}
                    </button>
                  }
                />
                <InsetRow
                  className="set-field"
                  label={t('setAutoSave')}
                  description={t('setAutoSaveDesc')}
                  control={
                    <SwitchToggle
                      className="set-switch"
                      checked={autoSaveOn}
                      ariaLabel={t('setAutoSave')}
                      onChange={(next) => {
                        setAutoSaveOn(next)
                        void window.aiOffice.setAutoSaveDefault?.(next).catch(() => {})
                      }}
                    />
                  }
                />
              </InsetSection>

              <InsetSection title={GROUP_TITLES.opening[lang]}>
                <InsetRow
                  className="set-field"
                  label={t('csvImportLimit')}
                  control={
                    <Dropdown
                      className="set-dd"
                      value={String(csvLimitMb)}
                      ariaLabel={t('csvImportLimit')}
                      options={CSV_IMPORT_LIMIT_CHOICES_MB.map((mb) => ({
                        value: String(mb),
                        label: `${mb} MB`,
                      }))}
                      onPick={(v) => {
                        const mb = Number(v)
                        if (!Number.isInteger(mb)) return
                        setCsvLimitMb(mb)
                        void window.aiOffice.setCsvImportLimit?.(mb)
                      }}
                    />
                  }
                />
                <InsetRow
                  className="set-field"
                  label={t('setLegacyImportPrompt')}
                  description={t('setLegacyImportPromptDesc')}
                  control={
                    <SwitchToggle
                      className="set-switch"
                      checked={legacyImportPrompt}
                      ariaLabel={t('setLegacyImportPrompt')}
                      onChange={(next) => {
                        setLegacyImportPrompt(next)
                        void window.aiOffice
                          .setLegacyImportPrompt?.(next)
                          .then(setLegacyImportPrompt)
                      }}
                    />
                  }
                />
                {defaultApp && defaultApp.state !== 'unsupported' && (
                  <InsetRow
                    className="set-field"
                    label={t('setDefaultApp')}
                    description={defaultAppDesc}
                    control={
                      <button
                        type="button"
                        className="as-v2-btn as-v2-btn--sm set-btn"
                        disabled={defaultAppBusy || defaultApp.state === 'default'}
                        onClick={claimDefaultApp}
                      >
                        {defaultApp.manualOnly
                          ? t('setDefaultAppOpenSettings')
                          : t('setDefaultAppSet')}
                      </button>
                    }
                  />
                )}
              </InsetSection>

              <InsetSection title={GROUP_TITLES.session[lang]}>
                <InsetRow
                  className="set-field"
                  label={t('setRestoreSession')}
                  description={t('setRestoreSessionDesc')}
                  control={
                    <SwitchToggle
                      className="set-switch"
                      checked={restoreSessionOn}
                      ariaLabel={t('setRestoreSession')}
                      onChange={(next) => {
                        setRestoreSessionOn(next)
                        void window.aiOffice.setRestoreLastSession?.(next).catch(() => {})
                      }}
                    />
                  }
                />
                <InsetRow
                  className="set-field"
                  label={t('setTabSleep')}
                  description={t('setTabSleepDesc')}
                  control={
                    <SwitchToggle
                      className="set-switch"
                      checked={tabSleepOn}
                      ariaLabel={t('setTabSleep')}
                      onChange={(next) => {
                        setTabSleepOn(next)
                        void window.aiOffice.setTabSleepEnabled?.(next).catch(() => {})
                      }}
                    />
                  }
                />
              </InsetSection>
            </div>
          )}

          {section === 'skills' && <FoundSkills t={t} />}

          {section === 'about' && (
            <div className="set-pane-sections">
              <InsetGroup>
                <div className="as-v2-inset-row set-about-hero">
                  <img className="set-about-logo" src={appIcon} alt="" />
                  <div className="set-about-meta">
                    <div className="set-about-name">NeuProse</div>
                    <div>{tOnboarding(lang, 'welcomeSubtitle')}</div>
                    <div className="set-about-ver">
                      {t('versionLabel')}: {formatPublicProductVersion(appVersion) || '—'}
                    </div>
                  </div>
                </div>
                <InsetRow
                  className="set-field"
                  label={t('versionLabel')}
                  control={<span className="set-mono-value">{formatPublicProductVersion(appVersion) || '—'}</span>}
                />
              </InsetGroup>
              <AppUpdateSettings lang={lang} updater={appUpdater} />
              {onReplayTour && (
                <InsetSection>
                  <InsetRow
                    className="set-field"
                    label={tOnboarding(lang, 'replayLabel')}
                    description={tOnboarding(lang, 'replayDesc')}
                    control={
                      <button
                        type="button"
                        className="as-v2-btn as-v2-btn--sm set-btn"
                        data-testid="settings-replay-tour"
                        onClick={() => {
                          void flushAiSettings().then((saved) => {
                            if (saved) onReplayTour()
                          })
                        }}
                      >
                        {tOnboarding(lang, 'replayButton')}
                      </button>
                    }
                  />
                </InsetSection>
              )}
            </div>
          )}
        </SettingsScrollPane>
      </div>
    </ModalDialog>
  )
}

const PROTOCOL_LABEL_KEYS: Record<AiCustomProtocol, StringKey> = {
  'openai-compatible': 'setAiApiOpenai',
  anthropic: 'setAiApiAnthropic',
  gemini: 'setAiApiGemini',
}
