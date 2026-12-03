import { FieldError, PasswordInput } from './PasswordInput'

export function PasswordDialog({
  title,
  body,
  label,
  placeholder,
  value,
  error,
  busy = false,
  submitLabel,
  cancelLabel,
  onChange,
  onSubmit,
  onCancel,
}: {
  title: string

  body: string

  label: string

  placeholder?: string
  value: string

  error: string

  busy?: boolean
  submitLabel: string
  cancelLabel: string
  onChange: (value: string) => void
  onSubmit: () => void
  onCancel: () => void
}) {
  return (
    <div className="modal-backdrop as-v2-backdrop">
      <div className="modal gs-form pwd-dialog as-v2-modal" role="dialog" aria-modal="true">
        <h2>{title}</h2>
        <p className="modal-desc">{body}</p>
        <label className={`fld${error ? ' has-error' : ''}`}>
          {label}
          <PasswordInput
            value={value}
            placeholder={placeholder}
            invalid={!!error}
            autoFocus
            disabled={busy}
            onChange={onChange}
            onKeyDown={(e) => {
              if (e.key === 'Enter') onSubmit()
            }}
          />
          {error && <FieldError>{error}</FieldError>}
        </label>
        <div className="modal-actions">
          <button onClick={onCancel}>{cancelLabel}</button>
          <button className="btn-primary" disabled={busy || !value} onClick={onSubmit}>
            {submitLabel}
          </button>
        </div>
      </div>
    </div>
  )
}
