import { useLayoutEffect, useRef, useState } from 'react'
import { useI18n } from './i18n/locale'
import { IconAlert, IconEye, IconEyeOff } from './icons'
import { PdfModal } from './PdfModal'

export function PasswordDialog({
  fileName,
  value,
  wrong,
  onChange,
  onSubmit,
  onCancel,
}: {
  fileName: string
  value: string

  wrong: boolean
  onChange: (value: string) => void
  onSubmit: () => void
  onCancel: () => void
}) {
  const { t } = useI18n()
  const [show, setShow] = useState(false)
  const inputRef = useRef<HTMLInputElement>(null)

  const caretRef = useRef<[number, number] | null>(null)

  const toggleShow = () => {
    const el = inputRef.current
    caretRef.current = el
      ? [el.selectionStart ?? value.length, el.selectionEnd ?? value.length]
      : null
    setShow((s) => !s)
  }

  useLayoutEffect(() => {
    const el = inputRef.current
    const caret = caretRef.current
    caretRef.current = null
    if (!el || !caret) return
    const restore = () => {
      if (document.activeElement === el) el.setSelectionRange(caret[0], caret[1])
    }
    restore()

    const raf = requestAnimationFrame(restore)
    return () => cancelAnimationFrame(raf)
  }, [show])

  return (
    <PdfModal
      size="md"
      title={t('pwTitle')}
      description={t('pwBody', { name: fileName })}
      closeOnBackdrop={false}
      onClose={onCancel}
      className="pdf-pwd-dialog"
      backdropClassName="pdf-pwd-mask"
      footer={
        <>
          <button type="button" className="as-v2-btn" onClick={onCancel}>
            {t('cancel')}
          </button>
          <button
            type="button"
            className="as-v2-btn is-primary"
            disabled={!value}
            onClick={onSubmit}
          >
            {t('pwOpen')}
          </button>
        </>
      }
    >
      <label className={`pdf-pwd-fld${wrong ? ' has-error' : ''}`}>
        {t('pwLabel')}
        <span className="pdf-pwd-wrap">
          <input
            ref={inputRef}
            type={show ? 'text' : 'password'}
            className={wrong ? 'invalid' : undefined}
            autoFocus
            placeholder={t('pwPlaceholder')}
            value={value}
            onChange={(e) => onChange(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter' && value) onSubmit()
            }}
          />
          <button
            type="button"
            className="pdf-pwd-eye"
            tabIndex={-1}
            aria-label={t(show ? 'pwHide' : 'pwShow')}

            onMouseDown={(e) => e.preventDefault()}
            onClick={toggleShow}
          >
            {show ? <IconEyeOff size={16} /> : <IconEye size={16} />}
          </button>
        </span>
        {wrong && (
          <span className="pdf-pwd-error" role="alert">
            <IconAlert size={13} />
            {t('pwWrong')}
          </span>
        )}
      </label>
    </PdfModal>
  )
}
