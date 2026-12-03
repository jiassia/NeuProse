import { useEffect, useId } from 'react'
import type { KeyboardEvent as ReactKeyboardEvent, ReactElement, ReactNode } from 'react'
import { ModalDialog, type ModalDialogSize } from '@neuprose/ui'

export interface PdfModalProps {
  readonly open?: boolean
  readonly title: ReactNode
  readonly ariaLabel?: string
  readonly description?: ReactNode
  readonly size?: ModalDialogSize
  readonly role?: 'dialog' | 'alertdialog'
  readonly closeOnBackdrop?: boolean

  readonly escapeEnabled?: boolean
  readonly onEscapeIntercept?: () => void
  readonly onClose: () => void
  readonly leadingFooter?: ReactNode
  readonly footer?: ReactNode
  readonly className?: string
  readonly backdropClassName?: string
  readonly children?: ReactNode
}

export function PdfModal({
  open = true,
  title,
  ariaLabel,
  description,
  size = 'md',
  role = 'dialog',
  closeOnBackdrop = true,
  escapeEnabled = true,
  onEscapeIntercept,
  onClose,
  leadingFooter,
  footer,
  className,
  backdropClassName,
  children,
}: PdfModalProps): ReactElement | null {
  const baseId = useId()
  const descId = `${baseId}-desc`
  const resolvedAriaLabel = ariaLabel ?? (typeof title === 'string' ? title : undefined)
  const hasFooter = footer !== undefined || leadingFooter !== undefined

  useEffect(() => {
    if (!open || !escapeEnabled) return
    const onWindowKeyDown = (event: KeyboardEvent): void => {
      if (event.key === 'Escape' && !event.defaultPrevented) {
        event.preventDefault()
        onClose()
      }
    }
    window.addEventListener('keydown', onWindowKeyDown)
    return () => window.removeEventListener('keydown', onWindowKeyDown)
  }, [open, escapeEnabled, onClose])

  if (!open) return null

  const handleShellKeyDown = (event: ReactKeyboardEvent<HTMLDivElement>): void => {
    if (!escapeEnabled && event.key === 'Escape') {
      event.preventDefault()
      event.stopPropagation()
      onEscapeIntercept?.()
    }
  }

  return (
    <ModalDialog
      open={open}
      flush
      role={role}
      size={size}
      ariaLabel={resolvedAriaLabel}
      closeOnBackdrop={closeOnBackdrop}
      onClose={onClose}
      className={`pdf-modal${className ? ` ${className}` : ''}`}
      backdropClassName={`pdf-modal-mask${backdropClassName ? ` ${backdropClassName}` : ''}`}
    >
      <div className="pdf-modal-shell" onKeyDown={handleShellKeyDown}>
        <div className="as-v2-modal-header">
          <div className="as-v2-modal-heading">
            <h2 className="as-v2-modal-title">{title}</h2>
            {description !== undefined ? (
              <p id={descId} className="as-v2-modal-desc">
                {description}
              </p>
            ) : null}
          </div>
        </div>
        {children !== undefined && children !== null ? (
          <div className="as-v2-modal-body">{children}</div>
        ) : null}
        {hasFooter ? (
          <div className="as-v2-modal-footer">
            {leadingFooter ? (
              <div className="as-v2-modal-footer-leading">{leadingFooter}</div>
            ) : null}
            {footer}
          </div>
        ) : null}
      </div>
    </ModalDialog>
  )
}
