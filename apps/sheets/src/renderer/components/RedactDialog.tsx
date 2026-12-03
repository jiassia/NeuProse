import { useRedactLabelField } from '@neuprose/ui'

import { useI18n } from '../i18n/locale'

interface Props {

  seed: string

  rangeLabel: string
  onSubmit: (label: string) => void
  onCancel: () => void
}

export function RedactDialog({ seed, rangeLabel, onSubmit, onCancel }: Props) {
  const { t } = useI18n()
  const field = useRedactLabelField(seed, onSubmit, onCancel)

  return (
    <div
      className="modal-backdrop redact-dialog"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onCancel()
      }}
    >
      <div
        className="modal"
        role="dialog"
        aria-modal="true"
        aria-label={t('redactMenuLabel').replace(/…$/, '')}
      >
        <h2>{t('redactMenuLabel').replace(/…$/, '')}</h2>
        <label className="redact-dialog-desc" htmlFor="gx-redact-label">
          {t('redactDialogDesc')}

          <p className="redact-dialog-scope">{t('redactDialogScope')}</p>
        </label>
        <p className="redact-dialog-range">{rangeLabel}</p>
        <div className="redact-dialog-preview" aria-live="polite">
          {field.marker}
        </div>
        <input
          id="gx-redact-label"
          ref={field.inputRef}
          value={field.value}
          maxLength={field.maxLength}
          placeholder={t('redactDialogPlaceholder')}
          onChange={(e) => field.setValue(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter' && field.label) {
              e.preventDefault()
              onSubmit(field.label)
            } else if (e.key === 'Escape') {
              e.preventDefault()
              onCancel()
            }
          }}
        />
        <div className="modal-actions">
          <button className="btn-ghost" onClick={onCancel}>
            {t('redactCancel')}
          </button>
          <button
            className="btn-primary"
            disabled={field.empty}
            onClick={() => onSubmit(field.label)}
          >
            {t('redactInsert')}
          </button>
        </div>
      </div>
    </div>
  )
}
