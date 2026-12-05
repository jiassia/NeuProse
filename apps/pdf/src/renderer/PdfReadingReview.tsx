import { useEffect, useState } from 'react'
import type { TFunc } from './i18n/locale'

export function PdfReadingReview({ t, page, extracted, confirmed, stale, partial, disabled, save, close }: {
  t: TFunc; page: number; extracted: string; confirmed?: string; stale: boolean; partial: boolean; disabled: boolean
  save(text: string | null): Promise<boolean>; close(): void
}) {
  const [draft, setDraft] = useState(confirmed ?? extracted)
  const [editing, setEditing] = useState(false)
  const [saving, setSaving] = useState(false)
  useEffect(() => {
    if (!editing) setDraft(confirmed ?? extracted)
  }, [confirmed, extracted, editing])
  const submit = async (value: string | null) => {
    setSaving(true)
    try { if (await save(value)) setEditing(false) } finally { setSaving(false) }
  }
  return <aside className="pdf-thumbs pdf-outline-pane pdf-reading-review">
    <div className="pdf-outline-header">
      <span>{t('ocrReviewTitle')}</span>
      <button type="button" className="rb-icon" aria-label={t('noteClose')} onClick={close}>×</button>
    </div>
    <strong>{t('comparePage', { page })}</strong>
    {stale && <p role="status">{t('ocrReviewStale')}</p>}
    {partial && confirmed === undefined && <p role="status">{t('ocrReviewPartial')}</p>}
    {disabled && <p role="status">{t('compareNeedsSaved')}</p>}
    <details><summary>{t('ocrReviewOriginal')}</summary><pre>{extracted || t('ocrReviewEmpty')}</pre></details>
    <textarea aria-label={t('ocrReviewTitle')} value={draft} maxLength={100000} rows={12}
      placeholder={t('ocrReviewEmpty')} disabled={disabled || saving}
      onChange={e => { setEditing(true); setDraft(e.target.value) }} />
    <button type="button" className="as-v2-btn" disabled={disabled || saving || !draft.trim() || draft === confirmed}
      onClick={() => void submit(draft)}>{t('ocrReviewSave')}</button>
    {confirmed !== undefined && <button type="button" className="as-v2-btn" disabled={disabled || saving}
      onClick={() => void submit(null)}>{t('ocrReviewRemove')}</button>}
  </aside>
}
