import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import type { KeyboardEvent, RefObject } from 'react'
import {
  MAX_LABEL_LENGTH,
  placeholderSource,
  sanitizeLabel,
} from '@neuprose/agent-core/redact-core'

export interface RedactLabelField {
  value: string
  setValue: (next: string) => void

  label: string

  marker: string

  empty: boolean
  inputRef: RefObject<HTMLInputElement | null>
  onKeyDown: (event: KeyboardEvent<HTMLInputElement>) => void

  maxLength: number
}

export function useRedactLabelField(
  seed: string,
  onSubmit: (label: string) => void,
  onCancel: () => void,
): RedactLabelField {
  const [value, setValue] = useState(seed)
  const inputRef = useRef<HTMLInputElement>(null)

  useEffect(() => {
    inputRef.current?.focus()
    inputRef.current?.select()
  }, [])

  const label = useMemo(() => sanitizeLabel(value), [value])

  const onKeyDown = useCallback(
    (event: KeyboardEvent<HTMLInputElement>) => {
      if (event.key === 'Enter' && sanitizeLabel(value) !== '') {

        event.preventDefault()
        onSubmit(sanitizeLabel(value))
      } else if (event.key === 'Escape') {
        event.preventDefault()
        onCancel()
      }
    },
    [onCancel, onSubmit, value],
  )

  return {
    value,
    setValue,
    label,
    marker: placeholderSource(label),
    empty: label === '',
    inputRef,
    onKeyDown,
    maxLength: MAX_LABEL_LENGTH,
  }
}
