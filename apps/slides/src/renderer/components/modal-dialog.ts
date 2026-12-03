import { useEffect, useId, useRef, useState } from 'react'
import type { RefObject } from 'react'
import { useEscOverlay } from '../esc-overlay'

export interface ModalDialogProps {
  ref: RefObject<HTMLDivElement | null>
  role: 'dialog'
  'aria-modal': true
  'aria-labelledby': string
}

export function useModalDialog(onClose: () => void): {
  titleId: string
  dialogProps: ModalDialogProps
} {
  useEscOverlay(true, onClose)
  const ref = useRef<HTMLDivElement>(null)
  const titleId = useId()

  const [opener] = useState(() => document.activeElement as HTMLElement | null)

  useEffect(() => {
    const card = ref.current
    if (card && !card.contains(document.activeElement)) {
      card.querySelector<HTMLElement>('input, textarea, select, button')?.focus()
    }
    return () => {
      if (opener && opener !== document.body && opener.isConnected) opener.focus()
    }
  }, [opener])

  return {
    titleId,
    dialogProps: { ref, role: 'dialog', 'aria-modal': true, 'aria-labelledby': titleId },
  }
}
