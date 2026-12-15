import { useEffect, useId, useRef, useState } from 'react'
import type { SlideSourceExcerpt } from '@neuprose/pipelines/slides'
import { useI18n } from '../i18n/locale'
import type { SlideEvidenceStatus } from '../../shared/ipc'

const evidenceMessage = {
  opened: 'appEvidenceOpened',
  unbound: 'appEvidenceUnbound',
  'outside-project': 'appEvidenceOutsideProject',
  changed: 'appEvidenceChanged',
  missing: 'appEvidenceMissing',
  'position-unavailable': 'appEvidencePositionUnavailable',
  unavailable: 'appEvidenceOpenFailed',
} as const satisfies Record<SlideEvidenceStatus, string>

export function SlideSourcePractice({ documentPath, partPath }: { documentPath: string | null; partPath: string }) {
  const { t } = useI18n()
  const dialog = useRef<HTMLDialogElement>(null)
  const title = useId()
  const [open, setOpen] = useState(false)
  const [expert, setExpert] = useState(false)
  const [sources, setSources] = useState<SlideSourceExcerpt[] | null>(null)
  const [unavailable, setUnavailable] = useState(false)
  const key = documentPath && 'neuprose.slide-practice.' + JSON.stringify([documentPath, partPath])
  const readAnswer = (audience: string) => {
    try { return key ? localStorage.getItem(key + '.' + audience) ?? '' : '' } catch { return '' }
  }
  const [drafts, setDrafts] = useState(() => ({ general: readAnswer('general'), expert: readAnswer('expert') }))
  const [saveFailed, setSaveFailed] = useState(false)
  useEffect(() => {
    if (!open) return
    const modal = dialog.current
    modal?.showModal()
    let cancelled = false
    setSources(null)
    setUnavailable(false)
    void window.slidesApi.getSourceExcerpts(partPath).then(records => {
      if (!cancelled) setSources(records)
    }).catch(() => { if (!cancelled) setUnavailable(true) })
    return () => { cancelled = true; modal?.close() }
  }, [open, partPath])
  const audience = expert ? 'expert' : 'general'
  return <>
    <button type="button" className="as-v2-btn" onClick={() => setOpen(true)}>{t('appSourcePractice')}</button>
    {open && <dialog ref={dialog} className="notes-source-dialog" aria-labelledby={title}
      onKeyDown={event => event.stopPropagation()} onClose={() => setOpen(false)}>
      <h2 id={title}>{t('appSourcePractice')}</h2>
      <label><input type="checkbox" checked={expert} onChange={event => setExpert(event.target.checked)} /> {t('appExpertAudience')}</label>
      <p>{t(expert ? 'appExpertQuestion' : 'appGeneralQuestion')}</p>
      <label>{t('appPracticeAnswer')}<textarea value={drafts[audience]} maxLength={16000} onChange={event => {
        const value = event.target.value
        setDrafts(previous => ({ ...previous, [audience]: value }))
        if (key) {
          try { if (value) localStorage.setItem(key + '.' + audience, value); else localStorage.removeItem(key + '.' + audience); setSaveFailed(false) }
          catch { setSaveFailed(true) }
        }
      }} /></label>
      {saveFailed && <p role="alert">{t('appStatusSaveFailed', { error: t('appPracticeAnswer') })}</p>}
      {sources?.length === 0 && <p role="status">{t('appNoSourceExcerpt')}</p>}
      <details>
        <summary>{t('appSourceExcerpts')}</summary>
        {unavailable ? <p>{t('appEvidenceUnavailable')}</p> : sources?.map((item, i) => <section key={i}>
            <strong>{item.document}</strong>{item.tableRow && <span> · {t('appSourceTableRow', { n: item.tableRow })}</span>}
            {item.version && <small title={item.version}> · {item.version.slice(0, 10)}</small>}
            <blockquote>{item.excerpt}</blockquote>
          </section>)}
      </details>
      <button className="as-v2-btn" type="button" onClick={() => dialog.current?.close()}>{t('paneCsdClose')}</button>
    </dialog>}
  </>
}

export function SlideEvidenceBar({ partPath }: { partPath: string }) {
  const { t } = useI18n()
  const [items, setItems] = useState<SlideSourceExcerpt[]>([])
  const [loadFailed, setLoadFailed] = useState(false)
  const [pending, setPending] = useState<number | null>(null)
  const [result, setResult] = useState<{ status: SlideEvidenceStatus; document: string } | null>(null)
  useEffect(() => {
    let active = true
    void window.slidesApi.getSourceExcerpts(partPath).then(entries => { if (active) setItems(entries) })
      .catch(() => { if (active) setLoadFailed(true) })
    return () => { active = false }
  }, [partPath])
  if (!loadFailed && !items.some(item => item.research)) return null
  const locator = (anchor: string) => {
    if (anchor === 'image') return t('appEvidenceImage')
    if (anchor.startsWith('p. ')) return t('appEvidencePage', { n: anchor.slice(3) })
    if (anchor.startsWith('block: ')) return t('appEvidenceBlock', { n: Number(anchor.slice(7)) + 1 })
    if (anchor.startsWith('line: ')) return t('appEvidenceLine', { n: anchor.slice(6) })
    return anchor.startsWith('range: ') ? anchor.slice(7) : anchor
  }
  return <nav aria-label={t('appEvidenceSources')} className="slide-evidence-bar">
    {items.map((item, index) => {
      const source = item.research
      if (!source) return null
      return <button key={index} type="button" className="as-v2-btn" disabled={pending !== null}
        title={source.sourcePath} onClick={async () => {
          setPending(index)
          setResult(null)
          try {
            const status = await window.slidesApi.openEvidence(partPath, index, source)
            setResult({ status, document: item.document })
          } catch {
            setResult({ status: 'unavailable', document: item.document })
          } finally {
            setPending(null)
          }
        }}>{item.document} · {locator(source.anchor)}{source.label ? ' · ' + source.label : ''}</button>
    })}
    <span role="status">
      {loadFailed ? t('appEvidenceUnavailable') : pending !== null ? t('appEvidenceOpening', { name: items[pending]?.document ?? '' })
        : result ? t(evidenceMessage[result.status], { name: result.document }) : ''}
    </span>
  </nav>
}
