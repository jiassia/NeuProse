import { useLayoutEffect, useRef, useState } from 'react'
import { useI18n } from '../i18n/locale'
import { IconAlert, IconEye, IconEyeOff } from './icons'

export function PasswordInput({
  value,
  onChange,
  onKeyDown,
  autoFocus,
  disabled,
  maxLength,
  invalid,
  hideReveal,
  placeholder,
}: {
  value: string
  onChange: (value: string) => void
  onKeyDown?: (e: React.KeyboardEvent<HTMLInputElement>) => void
  autoFocus?: boolean
  disabled?: boolean
  maxLength?: number
  invalid?: boolean
  hideReveal?: boolean
  placeholder?: string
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
    <span className="pwd-wrap">
      <input
        ref={inputRef}
        type={show && !hideReveal ? 'text' : 'password'}
        className={invalid ? 'invalid' : undefined}
        autoFocus={autoFocus}
        disabled={disabled}
        maxLength={maxLength}
        placeholder={placeholder}
        value={value}
        onChange={(e) => onChange(e.target.value)}
        onKeyDown={onKeyDown}
      />
      {!hideReveal && (
        <button
          type="button"
          className="pwd-eye"
          tabIndex={-1}
          disabled={disabled}
          aria-label={t(show ? 'appPwdHide' : 'appPwdShow')}

          onMouseDown={(e) => e.preventDefault()}
          onClick={toggleShow}
        >
          {show ? <IconEyeOff size={16} /> : <IconEye size={16} />}
        </button>
      )}
    </span>
  )
}

export function FieldError({ children }: { children: React.ReactNode }) {
  return (
    <span className="fld-error" role="alert">
      <IconAlert size={13} />
      {children}
    </span>
  )
}
