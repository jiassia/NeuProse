import { useI18n } from '../i18n/locale'
import { useRedactLabelField } from '@neuprose/ui'

interface Props {

  seed: string
  onSubmit: (label: string) => void
  onCancel: () => void
}

export function RedactDialog({ seed, onSubmit, onCancel }: Props) {
  const { t } = useI18n()
  const field = useRedactLabelField(seed, onSubmit, onCancel)

  return (
    <div
      className="modal-backdrop as-v2-backdrop"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onCancel()
      }}
    >
      <div
        className="modal as-v2-modal"
        role="dialog"
        aria-modal="true"
        aria-label={t('redactMenuLabel')}
      >

        <h2>{t('redactMenuLabel')}</h2>
        <p className="redact-desc">{t('redactDialogDesc')}</p>

        <p className="redact-desc">{t('redactDialogScope')}</p>
        <div className="redact-preview">{field.marker}</div>
        <input
          ref={field.inputRef}
          value={field.value}
          maxLength={field.maxLength}
          placeholder={t('redactDialogPlaceholder')}
          onChange={(e) => field.setValue(e.target.value)}
          onKeyDown={field.onKeyDown}
        />
        <div className="modal-actions">
          <button type="button" onClick={onCancel}>
            {t('redactCancel')}
          </button>
          <button
            type="button"
            className="primary"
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
