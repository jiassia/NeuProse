import { useCallback, useEffect, useRef, useState } from 'react'
import { ConfirmDialog, InsetRow, InsetSection, SwitchToggle } from '@neuprose/ui'
import type { ZhihuCapability, ZhihuFailureCode, ZhihuQuotaReport, ZhihuResult, ZhihuStatus } from '@neuprose/ui/zhihu-knowledge'
import { useI18n } from './locale'
import { zhihuSettingsLabels } from './i18n/strings-zhihu-settings'

const CAPABILITIES = [
  ['search', 'search'], ['answers', 'answers'], ['questions', 'questions'],
  ['webSearch', 'webSearch'], ['hotList', 'hotList'], ['myComments', 'creator'], ['zhida', 'zhida'],
] as const satisfies readonly (readonly [ZhihuCapability, keyof typeof zhihuSettingsLabels.zh])[]
const QUOTAS = [
  ['zhihu_search', 'search'], ['question_discovery', 'answers'], ['global_search', 'webSearch'],
  ['hot_list', 'hotList'], ['creator', 'creator'], ['zhida_openai', 'zhida'],
] as const

export function ZhihuKnowledgeSettings() {
  const { lang, dateLocale, t } = useI18n()
  const labels = zhihuSettingsLabels[lang]
  const api = window.zhihuKnowledgeSettings
  const [status, setStatus] = useState<ZhihuStatus>()
  const [draft, setDraft] = useState('')
  const [enableNew, setEnableNew] = useState(false)
  const [report, setReport] = useState<ZhihuQuotaReport>()
  const [error, setError] = useState<ZhihuFailureCode>()
  const [testPending, setTestPending] = useState(false)
  const [mutationPending, setMutationPending] = useState(false)
  const [confirmRemove, setConfirmRemove] = useState(false)
  const active = useRef<string | undefined>(undefined)
  const sequence = useRef(0)
  const invalidateTest = useCallback(() => {
    sequence.current++
    const requestId = active.current
    active.current = undefined
    if (requestId) void api?.cancel(requestId).catch(() => undefined)
  }, [api])

  useEffect(() => {
    const version = ++sequence.current
    if (api) void api.status().then(value => {
      if (sequence.current === version) setStatus(value)
    }).catch(() => {
      if (sequence.current === version) setError('unavailable')
    })
    return invalidateTest
  }, [api, invalidateTest])

  function cancelTest() {
    invalidateTest()
    setTestPending(false)
  }

  async function test(useDraft: boolean) {
    if (!api || active.current) return
    const version = ++sequence.current, requestId = crypto.randomUUID()
    active.current = requestId
    setError(undefined)
    setTestPending(true)
    try {
      const result = await api.test(useDraft ? draft : undefined, requestId)
      if (sequence.current !== version) return
      if (result.ok) setReport(result.value)
      else { setReport(undefined); setError(result.error.code) }
      if (!useDraft) {
        const next = await api.status()
        if (sequence.current === version) setStatus(next)
      }
    } catch {
      if (sequence.current === version) { setReport(undefined); setError('unavailable') }
    } finally {
      if (active.current === requestId) {
        active.current = undefined
        setTestPending(false)
      }
    }
  }

  async function update(change: () => Promise<ZhihuResult<ZhihuStatus>>, clearDraft = false) {
    cancelTest()
    const version = sequence.current
    setReport(undefined)
    setError(undefined)
    setMutationPending(true)
    try {
      const result = await change()
      if (sequence.current !== version) return
      if (result.ok) {
        setStatus(result.value)
        if (clearDraft) setDraft('')
      } else {
        setError(result.error.code)
        const current = await api?.status()
        if (current && sequence.current === version) setStatus(current)
      }
    } catch {
      if (sequence.current === version) setError('unavailable')
    } finally {
      if (sequence.current === version) setMutationPending(false)
    }
  }

  const enabled = status?.configured ? status.enabled : enableNew
  const connection = status?.connection
  const issue = error ?? status?.connectionError
  const quota = report ?? status?.quota
  const number = new Intl.NumberFormat(dateLocale)
  const connectionText = report ? labels.connected : connection === 'connected' ? labels.connected
    : connection === 'auth' ? labels.clockHint : connection === 'unavailable' ? labels.unavailable
      : connection === 'unverified' ? labels.pending : labels.unknown
  const computedState = (route: ZhihuCapability) => {
    switch (status?.capabilities[route]) {
      case 'available': return labels.connected
      case 'disabled': return labels.off
      case 'permission': return labels.restricted
      case 'quotaExceeded': return labels.exhausted
      case 'unavailable': return labels.unavailable
      case 'unverified': return labels.pending
      case 'notImplemented': return labels.unsupported
      default: return labels.unknown
    }
  }
  const button = 'as-v2-btn as-v2-btn--sm set-btn'
  return <>
    <InsetSection title="Zhihu · 知乎" footer={labels.testHint}>
      <InsetRow label={labels.enable} control={<SwitchToggle checked={enabled} ariaLabel={labels.enable}
        disabled={!api || mutationPending} onChange={next => {
          if (status?.configured && api) void update(() => api.setEnabled(next))
          else setEnableNew(next)
        }} />} />
      <InsetRow label={<label htmlFor="zhihu-access-secret">Access Secret</label>}
        description={status?.storage === 'session' ? labels.sessionStorage : status?.storage === 'system' ? labels.systemStorage : undefined}
        control={<input id="zhihu-access-secret" className="as-v2-input as-v2-input--compact set-input"
          type="password" autoComplete="new-password" spellCheck={false} maxLength={4096}
          value={draft} placeholder={status?.configured ? '••••••••' : undefined} disabled={!api || mutationPending}
          onChange={event => { cancelTest(); setReport(undefined); setError(undefined); setDraft(event.currentTarget.value) }} />} />
      <InsetRow label={connectionText} description={issue ? <span role="status">
        {issue === 'auth' || issue === 'invalidInput' ? labels.clockHint : issue === 'permission' ? labels.restricted
          : issue === 'quotaExceeded' ? labels.exhausted : labels.unavailable} <bdi>({issue})</bdi>
      </span> : undefined} control={<div className="set-limit-controls">
        <button type="button" className={button} disabled={!window.zhihuKnowledge?.openExternal}
          onClick={() => void window.zhihuKnowledge?.openExternal?.('https://developer.zhihu.com/profile')}>{labels.keyLink}</button>
        <button type="button" className={button} disabled={!window.zhihuKnowledge?.openExternal}
          onClick={() => void window.zhihuKnowledge?.openExternal?.('https://developer.zhihu.com/docs?key=zhihu_search')}>{labels.docsLink}</button>
      </div>} />
      <InsetRow label={draft.trim() ? labels.draftTest : labels.savedTest} control={<div className="set-limit-controls">
        {testPending
          ? <button type="button" className={button} onClick={cancelTest}>{t('cancel')}</button>
          : <button type="button" className={button}
            disabled={!api || mutationPending || (!draft.trim() && !status?.configured)}
            onClick={() => void test(!!draft.trim())}>{t('setAiTest')}</button>}
        <button type="button" className={button} disabled={!api || mutationPending || !draft.trim()}
          onClick={() => api && void update(() => api.save(draft, enabled), true)}>{t('setAiSave')}</button>
        <button type="button" className={button} disabled={!api || mutationPending || !status?.configured}
          onClick={() => setConfirmRemove(true)}>{t('delete')}</button>
      </div>} />
    </InsetSection>
    <InsetSection title={labels.quota}
      footer={quota ? new Intl.DateTimeFormat(dateLocale, { dateStyle: 'short', timeStyle: 'short' }).format(new Date(quota.checkedAt)) : undefined}>
      {QUOTAS.map(([id, label]) => {
        const entry = quota?.items.find(item => item.id === id)
        const fallback = id === 'question_discovery' ? `${labels.questions} / ${labels.answers}` : labels[label]
        return <InsetRow key={id} label={entry?.name ?? fallback}
          control={<bdi>{entry?.remaining === undefined ? labels.unknown : number.format(entry.remaining)}
            {entry?.total !== undefined && ` / ${number.format(entry.total)}`}</bdi>} />
      })}
      <InsetRow label={labels.savedTest} control={<button type="button" className={button}
        disabled={!api || mutationPending || testPending || !status?.configured}
        onClick={() => void test(false)}>{t('setMcpLogRefresh')}</button>} />
    </InsetSection>
    <InsetSection title="API">
      {CAPABILITIES.map(([route, label]) => <InsetRow key={route} label={labels[label]} control={computedState(route)} />)}
    </InsetSection>
    <ConfirmDialog open={confirmRemove} title={`${t('delete')} Access Secret?`}
      cancelLabel={t('cancel')} confirmLabel={t('delete')} danger
      onCancel={() => setConfirmRemove(false)} onConfirm={() => {
        setConfirmRemove(false)
        if (api) void update(() => api.remove(), true)
      }} />
  </>
}
