import { useEffect, useId, useRef, useState } from 'react'
import type { SlideSourceExcerpt } from '@neuprose/pipelines/slides'
import { useI18n } from '../i18n/locale'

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
