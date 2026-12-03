import { useEffect, useRef } from 'react'
import type { FocusEvent as ReactFocusEvent, KeyboardEvent as ReactKeyboardEvent } from 'react'

const FOCUSABLE = 'a[href], button, input, textarea, select, [tabindex]:not([tabindex="-1"])'

export function useImageViewerFocus(onClose: () => void, initialFocus: string) {
  const ref = useRef<HTMLDivElement>(null)

  const restoreTo = useRef<HTMLElement | null>(null)
  const captured = useRef(false)

  useEffect(() => {
    const el = ref.current
    if (!el) return
    if (!captured.current) {
      captured.current = true
      if (document.activeElement instanceof HTMLElement) restoreTo.current = document.activeElement
    }

    if (!el.contains(document.activeElement)) {
      const target = el.querySelector<HTMLElement>(initialFocus)
      ;(target ?? el).focus()
    }
    return () => {
      const previous = restoreTo.current
      if (previous && previous.isConnected) previous.focus()
    }
  }, [initialFocus])

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key !== 'Escape' || !focusOutsideViewer(ref.current)) return
      e.preventDefault()
      e.stopPropagation()
      onClose()
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [onClose])

  const onKeyDown = (e: ReactKeyboardEvent) => {
    if (e.key === 'Escape') {
      e.preventDefault()
      e.stopPropagation()
      onClose()
      return
    }
    if (e.key === 'Tab') trapTab(ref.current, e)
  }

  const onBlur = (e: ReactFocusEvent) => {
    const el = ref.current
    if (!el || e.relatedTarget) return
    el.focus()
  }

  return { ref, onKeyDown, onBlur }
}

function focusOutsideViewer(container: HTMLElement | null): boolean {
  const active = document.activeElement
  return !active || active === document.body || !container?.contains(active)
}

function trapTab(container: HTMLElement | null, e: ReactKeyboardEvent): void {
  if (!container) return
  const items = [...container.querySelectorAll<HTMLElement>(FOCUSABLE)].filter(
    (el) => !el.hasAttribute('disabled') && el.tabIndex >= 0,
  )
  if (items.length === 0) {
    e.preventDefault()
    return
  }
  const first = items[0]!
  const last = items[items.length - 1]!
  const active = document.activeElement as HTMLElement | null

  if (e.shiftKey && (active === first || active === container || !container.contains(active))) {
    e.preventDefault()
    last.focus()
  } else if (!e.shiftKey && (active === last || active === container)) {
    e.preventDefault()
    first.focus()
  }
}
