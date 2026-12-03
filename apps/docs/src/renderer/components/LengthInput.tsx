import { useEffect, useRef } from 'react'
import type { FocusEvent, FormEvent, KeyboardEvent } from 'react'
import { useMeasurement } from '../use-measurement'
import { UNIT_STEP } from '../units'

export function LengthInput({
  value,
  onCommit,
  min = 0,
  max,
  allowEmpty = false,
  live = false,
  placeholder,
  disabled,
  ariaLabel,
  className,
  autoFocus,
  onEnter,
  onFocus,
  onBlur,
}: {

  value: number | null
  onCommit: (twips: number | null) => void

  min?: number
  max?: number

  allowEmpty?: boolean

  live?: boolean
  placeholder?: string
  disabled?: boolean
  ariaLabel?: string
  className?: string
  autoFocus?: boolean

  onEnter?: (input: HTMLInputElement) => void
  onFocus?: (e: FocusEvent<HTMLInputElement>) => void
  onBlur?: (e: FocusEvent<HTMLInputElement>) => void
}) {
  const m = useMeasurement()
  const ref = useRef<HTMLInputElement>(null)

  const committedRef = useRef(value)
  const text = value === null ? '' : m.format(value)

  useEffect(() => {
    committedRef.current = value
  }, [value])
  useEffect(() => {
    const el = ref.current
    if (el && document.activeElement !== el) el.value = text
  }, [text])

  const emit = (next: number | null) => {
    if (next === committedRef.current) return
    committedRef.current = next
    onCommit(next)
  }

  const clamp = (twips: number) => {
    let v = Math.max(min, twips)
    if (max !== undefined) v = Math.min(max, v)
    return v
  }

  const isShownText = (raw: string) =>
    raw === text || raw === (committedRef.current === null ? '' : m.format(committedRef.current))

  const commit = (el: HTMLInputElement): void => {
    const raw = el.value.trim()
    if (isShownText(raw)) return
    if (raw === '' && allowEmpty) {
      emit(null)
      return
    }
    const parsed = raw === '' ? null : m.parse(raw)
    if (parsed === null) {
      el.value = text
      return
    }
    const next = clamp(parsed)
    el.value = m.format(next)
    emit(next)
  }

  const onInput = (e: FormEvent<HTMLInputElement>) => {
    if (!live) return
    const raw = e.currentTarget.value.trim()
    if (isShownText(raw)) return
    if (raw === '' && allowEmpty) emit(null)
    else if (raw !== '') {
      const parsed = m.parse(raw)
      if (parsed !== null) emit(clamp(parsed))
    }
  }

  const onKeyDown = (e: KeyboardEvent<HTMLInputElement>) => {
    const el = e.currentTarget
    if (e.key === 'Enter') {
      e.preventDefault()
      commit(el)
      onEnter?.(el)
      return
    }
    if (e.key === 'ArrowUp' || e.key === 'ArrowDown') {
      e.preventDefault()
      const typed = el.value.trim()
      const base = isShownText(typed)
        ? (committedRef.current ?? 0)
        : (m.parse(typed) ?? committedRef.current ?? 0)
      const step = m.fromUnit(UNIT_STEP[m.unit]) * (e.key === 'ArrowUp' ? 1 : -1)

      const stepped = Math.round((base + step) / Math.abs(step)) * Math.abs(step)
      const next = clamp(stepped)
      el.value = m.format(next)
      emit(next)
    }
  }

  return (
    <input
      ref={ref}
      type="text"
      inputMode="decimal"
      className={className ? `len-input ${className}` : 'len-input'}
      defaultValue={text}
      placeholder={placeholder}
      disabled={disabled}
      aria-label={ariaLabel}
      autoFocus={autoFocus}
      data-unit={m.unit}
      onInput={onInput}
      onKeyDown={onKeyDown}
      onFocus={onFocus}
      onBlur={(e) => {
        commit(e.currentTarget)
        onBlur?.(e)
      }}
    />
  )
}
