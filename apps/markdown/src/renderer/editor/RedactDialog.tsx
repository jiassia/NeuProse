import { ModalDialog, useRedactLabelField } from '@neuprose/ui'
import { useI18n } from '../i18n/locale'

interface Props {

  seed: string
  onSubmit: (label: string) => void
  onCancel: () => void
}

export function RedactDialog({ seed, onSubmit, onCancel }: Props) {
  const { t } = useI18n()
  const field = useRedactLabelField(seed, onSubmit, onCancel)

  return (
    <ModalDialog
      size="sm"
      title={t('redactDialogTitle')}
      description={t('redactDialogDesc')}
      showCloseButton
      closeLabel={t('closeEsc')}
      onClose={onCancel}
      className="redact-dialog-card"
      backdropClassName="redact-dialog"
      footer={
        <>
          <button type="button" className="as-v2-btn redact-dialog-btn" onClick={onCancel}>
            {t('redactCancel')}
          </button>
          <button
            type="button"
            className="as-v2-btn is-primary redact-dialog-btn primary"
            disabled={field.empty}
            onClick={() => onSubmit(field.label)}
          >
            {t('redactInsert')}
          </button>
        </>
      }
    >
      <p className="redact-dialog-scope">{t('redactDialogScope')}</p>
      <div className="redact-dialog-preview">{field.marker}</div>
      <input
        ref={field.inputRef}
        className="as-v2-input redact-dialog-input"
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
    </ModalDialog>
  )
}
