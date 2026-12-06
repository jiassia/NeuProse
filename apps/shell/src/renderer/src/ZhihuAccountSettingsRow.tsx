import { useState } from 'react'
import { LoaderCircle } from 'lucide-react'
import { ConfirmDialog, InsetRow, InsetSection } from '@neuprose/ui'
import { useI18n } from './locale'
import { tZhihuAccount, type ZhihuAccountKey } from './i18n/strings-zhihu-account'
import { loginFailureText, useZhihuAccount } from './use-zhihu-account'
import { ZhihuAvatar } from './ZhihuAvatar'
import './zhihu-account.css'

/** Settings → External Knowledge: the 「知乎账号」 row with login state and login / logout. */
export function ZhihuAccountSettingsRow() {
  const { lang, t } = useI18n()
  const tz = (key: ZhihuAccountKey, params?: Record<string, string | number>) => tZhihuAccount(lang, key, params)
  const { status, failure, busy, login, cancel, logout } = useZhihuAccount()
  const [confirm, setConfirm] = useState(false)
  if (!status) return null
  const button = 'as-v2-btn as-v2-btn--sm set-btn'
  const profile = status.profile
  const description = failure ? <span className="zk-issue" role="alert">{loginFailureText(lang, failure)}</span>
    : status.state === 'notConfigured' ? tz('notConfiguredDesc')
    : status.state === 'pending' ? tz('pending')
    : status.state === 'expired' ? tz('expiredDesc')
    : status.loggedIn ? profile?.headline || undefined
    : tz('settingsSignedOut')
  const label = status.loggedIn && profile ? (
    <span className="zp-settings-lead">
      <ZhihuAvatar src={profile.avatar} name={profile.fullname} size={28} />
      <span className="zp-settings-copy"><strong>{tz('settingsSignedIn', { name: profile.fullname })}</strong></span>
    </span>
  ) : tz('settingsRow')
  const control = status.state === 'notConfigured'
    ? <span className="zk-badge">{tz('notConfigured')}</span>
    : status.state === 'pending'
      ? <span className="set-limit-controls">
          <span className="zk-badge"><LoaderCircle size={12} className="zp-spin" aria-hidden="true" />{tz('pending')}</span>
          <button type="button" className={button} onClick={() => void cancel()}>{tz('cancelLogin')}</button>
        </span>
      : status.loggedIn
        ? <button type="button" className={`${button} is-danger-subtle`} disabled={busy} onClick={() => setConfirm(true)}>{tz('logout')}</button>
        : <button type="button" className={`${button} is-primary`} onClick={() => void login()}>
            {status.state === 'expired' ? tz('relogin') : tz('login')}</button>
  return <>
    <InsetSection className="zk-section">
      <InsetRow label={label} description={description} control={control} />
    </InsetSection>
    <ConfirmDialog open={confirm} danger title={tz('logoutTitle')} description={tz('logoutDesc')}
      cancelLabel={t('cancel')} confirmLabel={tz('logout')} onCancel={() => setConfirm(false)}
      onConfirm={() => { setConfirm(false); void logout() }} />
  </>
}
