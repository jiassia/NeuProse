import { useState } from 'react'
import { RibbonCheckbox } from '@neuprose/ui'
import type { TFunc } from './i18n/locale'
import type { PdfPermissions } from '../shared/ipc'
import { PdfModal } from './PdfModal'

export function ProtectionDialog({
  t,
  hasPassword,
  permissions,
  onApply,
  onRemove,
  onClose,
}: {
  t: TFunc

  hasPassword: boolean
  permissions: PdfPermissions
  onApply: (result: {
    userPassword: string
    ownerPassword: string
    permissions: PdfPermissions
  }) => void
  onRemove: () => void
  onClose: () => void
}): React.JSX.Element {
  const [password, setPassword] = useState('')
  const [confirm, setConfirm] = useState('')
  const [owner, setOwner] = useState('')
  const [perms, setPerms] = useState<PdfPermissions>(permissions)
  const [error, setError] = useState<string | null>(null)

  const apply = (): void => {
    if (password.length === 0 || password !== confirm) {
      setError(t('protectMismatch'))
      return
    }
    onApply({
      userPassword: password,
      ownerPassword: owner.length > 0 ? owner : password,
      permissions: perms,
    })
  }

  const toggle = (key: keyof PdfPermissions): void => {
    setPerms((current) => ({ ...current, [key]: !current[key] }))
  }

  return (
    <PdfModal
      size="md"
      title={t('protectTitle')}
      description={hasPassword ? t('protectChangeHint') : t('protectSetHint')}
      onClose={onClose}
      leadingFooter={
        hasPassword ? (
          <button
            type="button"
            className="as-v2-btn is-danger-subtle"
            onClick={() => {
              onRemove()
            }}
          >
            {t('protectRemove')}
          </button>
        ) : undefined
      }
      footer={
        <>
          <button type="button" className="as-v2-btn" onClick={onClose}>
            {t('cancel')}
          </button>
          <button type="button" className="as-v2-btn is-primary" onClick={apply}>
            {t('protectApply')}
          </button>
        </>
      }
    >
      <div className="pdf-field-stack">
        <label className="pdf-perm-row">
          <span>{t('protectPasswordLabel')}</span>
          <input
            type="password"
            className="pdf-modal-input"
            value={password}
            onChange={(e) => {
              setPassword(e.target.value)
              setError(null)
            }}
            autoFocus
          />
        </label>
        <label className="pdf-perm-row">
          <span>{t('protectConfirmLabel')}</span>
          <input
            type="password"
            className="pdf-modal-input"
            value={confirm}
            onChange={(e) => {
              setConfirm(e.target.value)
              setError(null)
            }}
          />
        </label>
        <label className="pdf-perm-row">
          <span>{t('protectOwnerLabel')}</span>
          <input
            type="password"
            className="pdf-modal-input"
            value={owner}
            onChange={(e) => setOwner(e.target.value)}
          />
        </label>
      </div>

      <div className="pdf-field-stack">
        <div className="pdf-modal-hint">{t('protectPermsLabel')}</div>
        <RibbonCheckbox
          variant="form"
          checked={perms.printing}
          onChange={() => toggle('printing')}
          label={t('permPrint')}
        />
        <RibbonCheckbox
          variant="form"
          checked={perms.modifying}
          onChange={() => toggle('modifying')}
          label={t('permModify')}
        />
        <RibbonCheckbox
          variant="form"
          checked={perms.annotating}
          onChange={() => toggle('annotating')}
          label={t('permAnnotate')}
        />
        <RibbonCheckbox
          variant="form"
          checked={perms.copying}
          onChange={() => toggle('copying')}
          label={t('permCopy')}
        />
      </div>

      {error && (
        <div className="pdf-cert-error" role="alert">
          {error}
        </div>
      )}
    </PdfModal>
  )
}
