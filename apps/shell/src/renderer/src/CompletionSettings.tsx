import { useEffect, useRef, useState } from 'react'
import { Dropdown, InsetGroup, InsetRow, SwitchToggle } from '@neuprose/ui'
import { completionCapability, customEndpointLabel, COMPLETION_SERVICES, completionService, isProviderConfigured, normalizeCompletionSettings, resolveCompletionTarget } from '@neuprose/ai-provider/browser'
import type { AiCompletionSettings, AiSettings } from '@neuprose/ai-provider'
import { useI18n } from './locale'
import { ApiKeyInput } from './ApiKeyInput'

export function CompletionSettings({ settings, setSettings }: {
  settings: AiSettings
  setSettings: (value: AiSettings | ((current: AiSettings) => AiSettings)) => void
}) {
  const { lang, t } = useI18n()
  const zh = lang.toLowerCase().startsWith('zh')
  const label = (cn: string, en: string) => zh ? cn : en
  const selection = normalizeCompletionSettings(settings.completion, settings.providers)
  const providers = window.aiOffice.getAiProviders?.() ?? []
  const service = completionService(selection.provider)
  const choices: { value: string; label: string }[] = COMPLETION_SERVICES.map(p => ({ value: p.id, label: p.label }))
  const providerMeta = providers.find(p => p.id !== 'codex' && p.id === selection.provider)
  // Keep existing HTTP connections selectable, including after a switch to FIM.
  for (const p of providers) {
    if (p.needsCliPath || p.id === 'codex' || p.id === 'custom' || settings.providers[p.id]?.deepseekAuth === 'account') continue
    if (p.id !== selection.provider && !isProviderConfigured(settings, p.id)) continue
    choices.push({ value: p.id, label: p.label + ' · Chat API' })
  }
  for (const endpoint of settings.customEndpoints ?? []) {
    if (endpoint.baseUrl.trim() || endpoint.id === selection.customEndpointId)
      choices.push({ value: `custom:${endpoint.id}`, label: customEndpointLabel(endpoint, label('自定义连接', 'Custom connection')) })
  }
  const providerKey = selection.provider === 'custom' ? `custom:${selection.customEndpointId ?? ''}` : selection.provider ?? ''
  const target = resolveCompletionTarget(settings)
  const capability = target ? completionCapability(target, selection) : undefined
  const endpoint = settings.customEndpoints?.find(e => e.id === selection.customEndpointId)
  const [liveModels, setLiveModels] = useState<string[]>([])
  const connection = (target ?? resolveCompletionTarget({
    ...settings, completion: { ...selection, model: selection.model.trim() || 'model' },
  }))?.config
  useEffect(() => {
    setLiveModels([])
    let active = true
    let pending: Promise<{ models: string[] }> | undefined
    if (connection?.deepseekAuth !== 'account' && (providerMeta?.liveModels || selection.provider === 'custom')) {
      const base = connection?.baseUrl?.trim() || providerMeta?.defaultBaseUrl
      if (base) pending = window.aiOffice.getCustomModels(base, connection?.apiKey, connection?.profile?.api)
    }
    void pending?.then(result => { if (active) setLiveModels(result.models) }).catch(() => undefined)
    return () => { active = false }
  }, [selection.provider, selection.customEndpointId, connection?.baseUrl, connection?.apiKey,
    connection?.deepseekAuth, connection?.profile?.api, providerMeta?.liveModels, providerMeta?.defaultBaseUrl])
  const models = service ? [service.model] : [...new Set([...liveModels, ...(providerMeta?.models ?? []), ...(endpoint?.models ?? []), endpoint?.model ?? '', providerMeta ? settings.providers[providerMeta.id]?.model ?? '' : ''].filter(Boolean))]
  const [test, setTest] = useState<{ ok: boolean; durationMs: number; error?: string } | null>(null)
  const [testing, setTesting] = useState(false)
  const sequence = useRef(0)
  useEffect(() => { sequence.current++; setTest(null); setTesting(false) }, [JSON.stringify(selection)])
  const update = (patch: Partial<AiCompletionSettings>) => setSettings(current => ({
    ...current, completion: { ...normalizeCompletionSettings(current.completion), ...patch },
  }))
  const status = !selection.provider || !selection.model.trim()
    ? label('请选择服务商和模型。', 'Choose a provider and model.')
    : !capability?.valid
      ? label('当前模型不支持所选思考档位，请调整。', 'The selected thinking level is not supported for this model.')
      : capability.kind === 'unknown'
        ? label('思考能力待验证，请通过测试确认连接与正文输出。', 'Thinking capability is unknown. Test the connection and output.')
        : capability.kind === 'toggle'
          ? label('思考已启用，强度由服务商决定。', 'Thinking is enabled; the provider controls its intensity.')
          : capability.kind === 'unavailable'
            ? label('该模型不提供可配置的思考档位。', 'This model has no configurable thinking level.')
            : `${label('当前档位', 'Effective level')}: ${capability.effective}`
  const errorLabel = (code?: string) => {
    if (code === 'model-unavailable' || code === 'connection-unavailable') return label('请检查服务商连接和模型。', 'Check the provider connection and model.')
    if (code === 'thinking-unsupported') return label('所选思考档位不可用。', 'The selected thinking level is unavailable.')
    if (code === 'account-route-unsupported') return label('该账号连接暂不支持补全，请选择 API 连接。', 'This account connection does not yet support completion; choose an API connection.')
    if (code === 'authentication') return label('认证失败，请检查服务商连接。', 'Authentication failed. Check the provider connection.')
    if (code === 'no-content') return label('模型没有返回正文。', 'The model returned no final text.')
    if (code === 'cancelled') return label('请求超时或已取消。', 'The request timed out or was cancelled.')
    return label('连接测试失败，请检查服务商设置。', 'Connection test failed. Check the provider settings.')
  }
  const testNow = async () => {
    const current = ++sequence.current
    setTesting(true); setTest(null)
    try {
      const result = await window.aiOffice.testCompletionSettings(selection)
      if (current === sequence.current) setTest(result)
    } catch {
      if (current === sequence.current) setTest({ ok: false, durationMs: 0 })
    } finally { if (current === sequence.current) setTesting(false) }
  }
  return (
    <section aria-label={label('自动补全模型', 'Autocomplete model')}>
      <div className="as-v2-inset-section-head set-pane-subhead set-ai-capability-subhead">
        <h3 className="as-v2-inset-section-title set-pane-subtitle">{label('自动补全模型', 'Autocomplete model')}</h3>
        <div className="set-pane-actions">
          {test && <span role="status">{test.ok ? `${label('测试通过', 'Test passed')} · ${test.durationMs} ms` : errorLabel(test.error)}</span>}
          <button type="button" className="as-v2-btn as-v2-btn--sm set-btn" disabled={testing} onClick={() => void testNow()}>
            {testing ? label('测试中', 'Testing') : label('测试', 'Test')}
          </button>
        </div>
      </div>
      <InsetGroup>
        <InsetRow className="set-field" label={label('自动补全', 'Autocomplete')} description={label('用于 LaTeX、Markdown 和 Word 编辑器。', 'Available in the LaTeX, Markdown, and Word editors.')} control={
          <SwitchToggle className="set-switch" checked={selection.enabled} ariaLabel={label('自动补全', 'Autocomplete')} onChange={enabled => update({ enabled })} />
        } />
        <InsetRow className="set-field" label={label('提示词预测', 'Prompt prediction')}
          description={label('用补全模型续写 Agent 输入框的草稿，不会自动发送。', 'Use autocomplete to suggest the rest of your Agent draft, without sending it.')} control={
          <SwitchToggle className="set-switch" checked={settings.inlineCompletion?.promptPrediction === true}
            ariaLabel={label('提示词预测', 'Prompt prediction')} onChange={promptPrediction => setSettings(current => ({
              ...current, inlineCompletion: { acceptKey: current.inlineCompletion?.acceptKey ?? 'Tab', promptPrediction },
            }))} />
        } />
        <InsetRow className="set-field" label={label('接受建议的快捷键', 'Accept suggestion')} description={label('用于 Agent 提示词、Markdown 和 Word。', 'For Agent prompts, Markdown, and Word.')} control={
          <Dropdown className="set-dd" value={settings.inlineCompletion?.acceptKey === 'Alt+Enter' ? 'Alt+Enter' : 'Tab'}
            ariaLabel={label('接受建议的快捷键', 'Accept suggestion shortcut')}
            options={[{ value: 'Tab', label: 'Tab' }, { value: 'Alt+Enter', label: 'Alt+Enter' }]}
            onPick={value => setSettings(current => ({ ...current,
              inlineCompletion: { ...current.inlineCompletion, acceptKey: value === 'Alt+Enter' ? 'Alt+Enter' : 'Tab' },
            }))} />
        } />
        <InsetRow className="set-field" label={label('服务商', 'Provider')} control={
          <Dropdown className="set-dd" value={providerKey} ariaLabel={label('补全服务商', 'Completion provider')}
            options={[{ value: '', label: label('请选择', 'Choose') }, ...choices]}
            onPick={value => {
              const picked = completionService(value)
              update(value.startsWith('custom:')
                ? { provider: 'custom', customEndpointId: value.slice(7), model: settings.customEndpoints?.find(e => e.id === value.slice(7))?.model ?? '', thinking: 'auto' }
                : { provider: picked?.id ?? providers.find(p => p.id !== 'codex' && p.id === value)?.id, customEndpointId: undefined,
                  model: picked?.model ?? '', thinking: 'auto' })
            }} />
        } />
        {service && <InsetRow className="set-field" label={t('setAiApiKey')} description={service.endpoint} control={
          <ApiKeyInput
            key={service.id}
            ariaLabel={service.label + ' API Key'}
            value={selection.apiKeys?.[service.id] ?? ''}
            onChange={value => update({ apiKeys: { ...selection.apiKeys, [service.id]: value } })}
          />
        } />}
        {selection.provider && service?.id !== 'sapling' && <InsetRow className="set-field" label={label('模型', 'Model')} control={
          <input className="as-v2-input as-v2-input--compact set-input" aria-label={label('补全模型', 'Completion model')} list="completion-model-options"
            value={selection.model} placeholder={label('输入或选择模型 ID', 'Enter or select model ID')} spellCheck={false}
            onChange={event => update({ model: event.target.value })} />
        } />}
        <datalist id="completion-model-options">{models.map(model => <option key={model} value={model} />)}</datalist>
        {selection.provider && !service && <InsetRow className="set-field" label={label('思考程度', 'Thinking level')} description={status} control={
          <Dropdown className="set-dd" value={selection.thinking} ariaLabel={label('补全思考程度', 'Completion thinking level')}
            options={[
              { value: 'auto', label: label('自动：最低启用档位', 'Auto: lowest enabled level') },
              ...(capability?.levels ?? []).map(level => ({ value: level, label: level })),
              ...(!capability?.valid && selection.thinking !== 'auto' ? [{ value: selection.thinking, label: `${selection.thinking} (${label('不可用', 'unavailable')})` }] : []),
            ]}
            onPick={value => update({ thinking: value as AiCompletionSettings['thinking'] })} />
        } />}
      </InsetGroup>
    </section>
  )
}
