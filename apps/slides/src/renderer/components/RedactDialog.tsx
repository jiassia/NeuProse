import { useRedactLabelField } from '@neuprose/ui'
import { useModalDialog } from './modal-dialog'
import { useI18n } from '../i18n/locale'

interface Props {

  seed: string
  onSubmit: (label: string) => void
  onCancel: () => void
}

export function RedactDialog({ seed, onSubmit, onCancel }: Props) {
  const { t } = useI18n()
  const field = useRedactLabelField(seed, onSubmit, onCancel)
  const { titleId, dialogProps } = useModalDialog(onCancel)

  return (

    <div className="modal-backdrop as-v2-backdrop" data-keep-edit="" onClick={onCancel}>
      <div className="modal as-v2-modal" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId} className="as-v2-modal-title">
          {t('redactMenuLabel').replace(/\s*(?:\u2026|\.{3})$/, '')}
        </h2>
        <p className="modal-note">{t('redactDialogDesc')}</p>

        <p className="modal-note">{t('redactDialogScope')}</p>
        <div className="redact-preview" aria-live="polite">
          {field.marker}
        </div>
        <input
          ref={field.inputRef}
          type="text"
          value={field.value}
          maxLength={field.maxLength}
          placeholder={t('redactDialogPlaceholder')}
          onChange={(e) => field.setValue(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter' && field.label) {
              e.preventDefault()
              onSubmit(field.label)
            }
          }}
        />
        <div className="modal-actions as-v2-modal-footer">
          <button className="as-v2-btn" onClick={onCancel}>
            {t('redactCancel')}
          </button>
          <button
            className="primary as-v2-btn is-primary"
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
