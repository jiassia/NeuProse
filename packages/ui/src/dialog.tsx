import React, { useId } from 'react'
import { useModalKeys } from './modal-keys'
import { V2Icon } from './v2-sprite'

export type ModalDialogSize = 'sm' | 'md' | 'lg' | 'xl' | 'auto'

export interface ModalDialogProps {

  readonly open?: boolean | undefined
  readonly onClose: () => void
  readonly title?: React.ReactNode | undefined
  readonly description?: React.ReactNode | undefined

  readonly ariaLabel?: string | undefined
  readonly role?: 'dialog' | 'alertdialog' | undefined
  readonly size?: ModalDialogSize | undefined

  readonly flush?: boolean | undefined

  readonly showCloseButton?: boolean | undefined
  readonly closeLabel?: string | undefined

  readonly closeOnBackdrop?: boolean | undefined

  readonly restoreFocus?: boolean | undefined

  readonly leadingFooter?: React.ReactNode | undefined

  readonly footer?: React.ReactNode | undefined
  readonly className?: string | undefined
  readonly backdropClassName?: string | undefined
  readonly children?: React.ReactNode | undefined
}

function ModalDialogInner({
  onClose,
  title,
  description,
  ariaLabel,
  role = 'dialog',
  size = 'md',
  flush = false,
  showCloseButton = false,
  closeLabel = 'Close',
  closeOnBackdrop = true,
  restoreFocus = true,
  leadingFooter,
  footer,
  className,
  backdropClassName,
  children,
}: Omit<ModalDialogProps, 'open'>): React.JSX.Element {
  const modalKeys = useModalKeys(onClose, { restoreFocus })
  const baseId = useId()
  const titleId = `${baseId}-title`
  const descId = `${baseId}-desc`
  const hasHeader = title !== undefined || description !== undefined || showCloseButton
  const hasFooter = footer !== undefined || leadingFooter !== undefined

  const modalClasses = [
    'as-v2-modal',
    `as-v2-modal--${size}`,
    flush ? 'as-v2-modal--flush' : '',
    className ?? '',
  ]
    .filter(Boolean)
    .join(' ')

  return (
    <div
      ref={modalKeys.ref}
      tabIndex={-1}
      className={`as-v2-backdrop${backdropClassName ? ` ${backdropClassName}` : ''}`}
      onKeyDown={modalKeys.onKeyDown}
      onClick={closeOnBackdrop ? onClose : undefined}
    >
      <div
        role={role}
        aria-modal="true"
        aria-label={title === undefined ? ariaLabel : undefined}
        aria-labelledby={title !== undefined ? titleId : undefined}
        aria-describedby={description !== undefined ? descId : undefined}
        className={modalClasses}
        onClick={(e) => e.stopPropagation()}
      >
        {hasHeader ? (
          <div className="as-v2-modal-header">
            <div className="as-v2-modal-heading">
              {title !== undefined ? (
                <h2 id={titleId} className="as-v2-modal-title">
                  {title}
                </h2>
              ) : null}
              {description !== undefined ? (
                <p id={descId} className="as-v2-modal-desc">
                  {description}
                </p>
              ) : null}
            </div>
            {showCloseButton ? (
              <button
                type="button"
                className="as-v2-modal-close"
                data-tip={closeLabel}
                aria-label={closeLabel}
                onClick={onClose}
              >
                <V2Icon name="close" size={15} />
              </button>
            ) : null}
          </div>
        ) : null}
        {flush ? (
          children
        ) : children !== undefined && children !== null ? (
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
    </div>
  )
}

export function ModalDialog({ open = true, ...rest }: ModalDialogProps): React.JSX.Element | null {
  if (!open) return null
  return <ModalDialogInner {...rest} />
}

export interface ConfirmDialogProps {
  readonly open?: boolean | undefined
  readonly title: React.ReactNode
  readonly description?: React.ReactNode | undefined
  readonly cancelLabel: string
  readonly confirmLabel: string

  readonly danger?: boolean | undefined
  readonly confirmDisabled?: boolean | undefined
  readonly closeOnBackdrop?: boolean | undefined
  readonly leadingFooter?: React.ReactNode | undefined
  readonly children?: React.ReactNode | undefined
  readonly onCancel: () => void
  readonly onConfirm: () => void
  readonly className?: string | undefined
}

export function ConfirmDialog({
  open = true,
  title,
  description,
  cancelLabel,
  confirmLabel,
  danger = false,
  confirmDisabled = false,
  closeOnBackdrop = true,
  leadingFooter,
  children,
  onCancel,
  onConfirm,
  className,
}: ConfirmDialogProps): React.JSX.Element | null {
  if (!open) return null
  return (
    <ModalDialog
      open={open}
      role="alertdialog"
      size="sm"
      title={title}
      description={description}
      closeOnBackdrop={closeOnBackdrop}
      leadingFooter={leadingFooter}
      onClose={onCancel}
      className={className}
      footer={
        <>
          <button type="button" className="as-v2-btn" onClick={onCancel}>
            {cancelLabel}
          </button>
          <button
            type="button"
            className={`as-v2-btn ${danger ? 'is-danger' : 'is-primary'}`}
            disabled={confirmDisabled}
            onClick={onConfirm}
          >
            {confirmLabel}
          </button>
        </>
      }
    >
      {children}
    </ModalDialog>
  )
}
