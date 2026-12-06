import { useEffect, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import { CircleAlert, LoaderCircle, UserRound } from 'lucide-react'
import { V2Icon } from '@neuprose/ui'
import { useI18n } from './locale'
import { tZhihuAccount, type ZhihuAccountKey } from './i18n/strings-zhihu-account'
import { loginFailureText, useZhihuAccount } from './use-zhihu-account'
import { ZhihuAvatar } from './ZhihuAvatar'
import { ZhihuProfilePage } from './ZhihuProfilePage'
import './zhihu-account.css'

/** Home top-bar account chip: login entry, pending state, avatar, and the user page it opens. */
export function ZhihuAccountEntry({ onOpenSecretSettings }: { onOpenSecretSettings(): void }) {
  const { lang } = useI18n()
  const tz = (key: ZhihuAccountKey, params?: Record<string, string | number>) => tZhihuAccount(lang, key, params)
  const account = useZhihuAccount()
  const { status, failure } = account
  const [pageOpen, setPageOpen] = useState(false)
  const [notice, setNotice] = useState(false)
  const popRef = useRef<HTMLDivElement>(null)
  const showPop = !!failure || notice

  useEffect(() => {
    if (!showPop) return
    const onKey = (event: KeyboardEvent) => {
      if (event.key === 'Escape') { setNotice(false); account.dismiss() }
    }
    const onDown = (event: PointerEvent) => {
      if (popRef.current && !popRef.current.contains(event.target as Node)) { setNotice(false); account.dismiss() }
    }
    window.addEventListener('keydown', onKey)
    window.addEventListener('pointerdown', onDown, true)
    return () => { window.removeEventListener('keydown', onKey); window.removeEventListener('pointerdown', onDown, true) }
  }, [showPop, account.dismiss])

  useEffect(() => {
    if (pageOpen && !status?.profile) setPageOpen(false)
  }, [pageOpen, status?.profile])

  if (!status) return null
  const state = status.state
  const login = () => { setNotice(false); void account.login() }
  const name = status.profile?.fullname ?? ''

  let chip
  if (state === 'pending') {
    chip = (
      <div className="zp-chip is-pending" role="status" data-testid="zhihu-chip" data-state="pending">
        <LoaderCircle size={15} strokeWidth={2} className="zp-spin" aria-hidden="true" />
        <span className="zp-chip-label">{tz('pending')}</span>
        <button type="button" className="zp-chip-cancel" aria-label={tz('cancelLogin')} data-tip={tz('cancelLogin')}
          onClick={() => void account.cancel()}>
          <V2Icon name="close" size={12} />
        </button>
      </div>
    )
  } else if (state === 'loggedIn' && status.profile) {
    chip = (
      <button type="button" className="studio-icon-btn zp-chip-avatar" data-testid="zhihu-chip" data-state="loggedIn"
        aria-label={tz('accountAria', { name })} data-tip={name} aria-haspopup="dialog" aria-expanded={pageOpen}
        onClick={() => { void account.refresh(); setPageOpen(true) }}>
        <ZhihuAvatar src={status.profile.avatar} name={name} size={28} />
      </button>
    )
  } else if (state === 'expired' && status.profile) {
    chip = (
      <button type="button" className="zp-chip is-expired" data-testid="zhihu-chip" data-state="expired"
        data-tip={tz('expiredChip')} aria-label={`${tz('expiredChip')} · ${tz('relogin')}`} onClick={login}>
        <span className="zp-chip-mini"><ZhihuAvatar src={status.profile.avatar} name={name} size={22} />
          <span className="zp-chip-dot" aria-hidden="true" /></span>
        <span className="zp-chip-label">{tz('relogin')}</span>
      </button>
    )
  } else {
    const unconfigured = state === 'notConfigured'
    chip = (
      <button type="button" className={`zp-chip${unconfigured ? ' is-unconfigured' : ''}`} data-testid="zhihu-chip" data-state={state}
        aria-label={unconfigured ? `${tz('login')} · ${tz('notConfigured')}` : tz('loginAria')}
        onClick={() => (unconfigured ? setNotice((open) => !open) : login())}>
        <UserRound size={15} strokeWidth={1.75} aria-hidden="true" />
        <span className="zp-chip-label">{tz('login')}</span>
        {unconfigured && <span className="zp-chip-badge">{tz('notConfigured')}</span>}
      </button>
    )
  }

  return (
    <div className="zp-entry" ref={popRef}>
      {chip}
      {showPop && !pageOpen && (
        <div className="zp-pop" role="alert" data-testid="zhihu-login-error">
          <span className="zp-pop-icon" aria-hidden="true"><CircleAlert size={16} strokeWidth={1.9} /></span>
          <div className="zp-pop-copy">
            <strong>{failure ? tz('loginFailed') : tz('notConfigured')}</strong>
            <span>{failure ? loginFailureText(lang, failure) : tz('notConfiguredDesc')}</span>
          </div>
          <div className="zp-pop-actions">
            <button type="button" className="as-v2-btn as-v2-btn--sm" onClick={() => { setNotice(false); account.dismiss() }}>{tz('dismiss')}</button>
            {failure && failure.error !== 'notConfigured' && (
              <button type="button" className="as-v2-btn as-v2-btn--sm is-primary" onClick={login}>{tz('retry')}</button>
            )}
          </div>
        </div>
      )}
      {pageOpen && status.profile && createPortal(
        // The top bar's backdrop-filter would become the containing block of the fixed backdrop.
        <ZhihuProfilePage status={status} onClose={() => { setPageOpen(false); account.dismiss() }} onLogin={login}
          onLogout={account.logout} failure={failure ? loginFailureText(lang, failure) : undefined} onDismissFailure={account.dismiss}
          onOpenSecretSettings={() => { setPageOpen(false); onOpenSecretSettings() }} />,
        document.body,
      )}
    </div>
  )
}
