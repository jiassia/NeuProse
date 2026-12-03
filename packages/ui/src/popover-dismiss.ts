import { useEffect, useRef } from 'react'

type ChromePressedApi = { onChromePressed?: (handler: () => void) => () => void }

export function subscribeChromePressed(handler: () => void): (() => void) | undefined {
  const w = window as unknown as Record<string, ChromePressedApi | undefined>
  for (const name of [
    'slidesApi',
    'desktopApi',
    'desktop',
    'pdfApi',
    'markdownApi',
    'aiOfficeTabs',
  ]) {
    const sub = w[name]?.onChromePressed
    if (typeof sub === 'function') return sub.call(w[name], handler)
  }
  return undefined
}

let openPopovers = 0
function bumpOpenPopovers(delta: 1 | -1): void {
  openPopovers = Math.max(0, openPopovers + delta)
  document.documentElement.classList.toggle('neuprose-popover-open', openPopovers > 0)
}

export interface PopoverDismissOptions {

  inside?: () => ReadonlyArray<Element | null | undefined>

  escape?: boolean
}

export function installPopoverDismiss(
  close: () => void,
  options?: PopoverDismissOptions,
): () => void {
  const inside = options?.inside
  const onPress = (e: Event) => {
    if (inside) {
      const target = e.target as Node | null
      if (target) {
        for (const root of inside()) if (root && root.contains(target)) return
      }
    }
    close()
  }
  const onBlur = () => close()
  const onKey = (e: KeyboardEvent) => {
    if (e.key === 'Escape') close()
  }
  if (inside) window.addEventListener('pointerdown', onPress, true)
  else window.addEventListener('mousedown', onPress)
  window.addEventListener('blur', onBlur)
  if (options?.escape) window.addEventListener('keydown', onKey)
  const offChrome = subscribeChromePressed(close)
  bumpOpenPopovers(1)
  let tornDown = false
  return () => {
    if (tornDown) return
    tornDown = true
    if (inside) window.removeEventListener('pointerdown', onPress, true)
    else window.removeEventListener('mousedown', onPress)
    window.removeEventListener('blur', onBlur)
    if (options?.escape) window.removeEventListener('keydown', onKey)
    offChrome?.()
    bumpOpenPopovers(-1)
  }
}

export function useEscapeToClose(active: boolean, close: () => void): void {
  const closeRef = useRef(close)
  closeRef.current = close
  useEffect(() => {
    if (!active) return
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') closeRef.current()
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [active])
}

export function useDismissablePopover(
  open: boolean,
  close: () => void,
  options?: PopoverDismissOptions,
): void {
  const closeRef = useRef(close)
  closeRef.current = close
  const insideRef = useRef(options?.inside)
  insideRef.current = options?.inside
  const guarded = options?.inside != null
  const escape = options?.escape === true
  useEffect(() => {
    if (!open) return
    return installPopoverDismiss(
      () => closeRef.current(),
      guarded ? { inside: () => insideRef.current?.() ?? [], escape } : { escape },
    )
  }, [open, guarded, escape])
}
