import { useState } from 'react'
import type { ReactElement } from 'react'
import type { TFunc } from './i18n/locale'
import { PdfModal } from './PdfModal'

export interface LinkDraft {
  pageIndex: number
  rect: [number, number, number, number]
}

export function LinkDialog({
  t,
  pageCount,
  onCancel,
  onApply,
}: {
  t: TFunc
  pageCount: number
  onCancel: () => void
  onApply: (target: { url: string } | { destPage: number }) => void
}): ReactElement {
  const [url, setUrl] = useState('')
  const [page, setPage] = useState('')

  const pageNum = Number(page)
  const urlValid = /^[a-zA-Z][a-zA-Z0-9+.-]*:/.test(url.trim()) || url.trim().startsWith('www.')
  const pageValid =
    page.trim() !== '' && Number.isInteger(pageNum) && pageNum >= 1 && pageNum <= pageCount

  const target: { url: string } | { destPage: number } | null =
    urlValid && !pageValid
      ? { url: url.trim().startsWith('www.') ? `https://${url.trim()}` : url.trim() }
      : pageValid && !urlValid
        ? { destPage: pageNum }
        : null

  return (
    <PdfModal
      size="sm"
      title={t('linkDialogTitle')}
      onClose={onCancel}
      footer={
        <>
          <button type="button" className="as-v2-btn" onClick={onCancel}>
            {t('cancel')}
          </button>
          <button
            type="button"
            className="as-v2-btn is-primary"
            disabled={!target}
            onClick={() => target && onApply(target)}
          >
            {t('ok')}
          </button>
        </>
      }
    >
      <label className="pdf-field">
        <span>{t('linkUrlLabel')}</span>
        <input
          className="pdf-modal-input"
          autoFocus
          placeholder="https://…"
          value={url}
          onChange={(e) => {
            setUrl(e.target.value)
            if (e.target.value.trim() !== '') setPage('')
          }}
          onKeyDown={(e) => {
            if (e.key === 'Enter' && target) onApply(target)
          }}
        />
      </label>
      <label className="pdf-field">
        <span>{t('linkPageLabel', { n: pageCount })}</span>
        <input
          className="pdf-modal-input"
          inputMode="numeric"
          placeholder="1–"
          value={page}
          onChange={(e) => {
            setPage(e.target.value.replace(/[^0-9]/g, ''))
            if (e.target.value !== '') setUrl('')
          }}
          onKeyDown={(e) => {
            if (e.key === 'Enter' && target) onApply(target)
          }}
        />
      </label>
    </PdfModal>
  )
}
