import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react'
import type { CSSProperties, KeyboardEvent as ReactKeyboardEvent, ReactNode } from 'react'
import {
  CircleAlert, Clock, ExternalLink, KeyRound, LoaderCircle, LogIn, LogOut, Mail, Mars, MessageCircle, PenLine, Phone,
  RefreshCw, ThumbsUp, UserRound, Users, Venus,
} from 'lucide-react'
import { ConfirmDialog, ModalDialog, V2Icon } from '@neuprose/ui'
import type { Lang } from '@neuprose/i18n'
import type {
  ZhihuAccountStatus, ZhihuContentType, ZhihuCreation, ZhihuFollowee, ZhihuListResult,
} from '../../shared/zhihu-account'
import { useI18n } from './locale'
import { tZhihuAccount, type ZhihuAccountKey } from './i18n/strings-zhihu-account'
import { LIST_ERROR_KEYS, useZhihuList, type ZhihuListState } from './use-zhihu-account'
import { ZhihuAvatar } from './ZhihuAvatar'

type Tab = 'followees' | 'contents'
const TABS: readonly Tab[] = ['followees', 'contents']
const EXIT_MS = 160

const TYPE_KEYS: Record<ZhihuContentType, ZhihuAccountKey> = {
  answer: 'typeAnswer', article: 'typeArticle', pin: 'typePin', zvideo: 'typeZvideo', question: 'typeQuestion', other: 'typeOther',
}

export function ZhihuProfilePage({ status, onClose, onLogin, onLogout, onOpenSecretSettings, failure, onDismissFailure }: {
  status: ZhihuAccountStatus
  onClose(): void
  onLogin(): void
  onLogout(): Promise<void>
  onOpenSecretSettings(): void
  /** Localized reason of the last failed (re-)login started from this page. */
  failure?: string | undefined
  onDismissFailure(): void
}) {
  const { lang, dateLocale, t } = useI18n()
  const tz = (key: ZhihuAccountKey, params?: Record<string, string | number>) => tZhihuAccount(lang, key, params)
  const [closing, setClosing] = useState(false)
  const [tab, setTab] = useState<Tab>('followees')
  const [confirmLogout, setConfirmLogout] = useState(false)
  const closeTimer = useRef<ReturnType<typeof setTimeout>>(undefined)
  const close = useCallback(() => {
    if (closeTimer.current) return
    setClosing(true)
    closeTimer.current = setTimeout(onClose, EXIT_MS)
  }, [onClose])
  useEffect(() => () => clearTimeout(closeTimer.current), [])

  const profile = status.profile
  const sessionKey = status.loggedIn ? `${profile?.uid ?? ''}:${profile?.hashId ?? ''}:${status.expiresAt ?? 0}` : 'out'
  const followees = useZhihuList<ZhihuFollowee>(
    (query) => window.aiOffice.zhihuFollowees(query) as Promise<ZhihuListResult<ZhihuFollowee>>, sessionKey)
  const contents = useZhihuList<ZhihuCreation>(
    (query) => window.aiOffice.zhihuContents(query) as Promise<ZhihuListResult<ZhihuCreation>>, sessionKey)
  const active = tab === 'followees' ? followees : contents
  const canList = status.loggedIn && status.lists === 'available'

  const activePhase = active.state.phase
  const activeLoad = active.load
  useEffect(() => {
    if (canList && activePhase === 'idle') void activeLoad(false)
  }, [canList, activePhase, activeLoad])

  const open = (url: string | undefined) => {
    if (url) void window.aiOffice.zhihuOpenExternal(url)
  }

  if (!profile) return null
  const number = new Intl.NumberFormat(dateLocale)
  const counts: Record<Tab, number | undefined> = {
    followees: followees.state.total ?? (followees.state.phase === 'ready' ? followees.state.items.length : undefined),
    contents: contents.state.total ?? (contents.state.phase === 'ready' ? contents.state.items.length : undefined),
  }
  const panelId = (key: Tab) => `zp-panel-${key}`
  const tabId = (key: Tab) => `zp-tab-${key}`

  return (
    <ModalDialog open flush size="auto" role="dialog" ariaLabel={tz('pageTitle')} onClose={close}
      backdropClassName={`zp-backdrop${closing ? ' is-closing' : ''}`}
      className={`zp-dialog${closing ? ' is-closing' : ''}`}>
      <button type="button" className="as-v2-modal-close zp-close" aria-label={tz('close')} data-tip={tz('close')} onClick={close}>
        <V2Icon name="close" size={15} />
      </button>
      <div className="zp-scroll as-v2-scroll" data-testid="zhihu-profile-page">
        <ProfileHero status={status} lang={lang} onLogin={onLogin} onAskLogout={() => setConfirmLogout(true)}
          onOpenHome={() => open(profile.homepage)} />
        {failure && (
          <div className="zp-inline-alert" role="alert" data-testid="zhihu-login-error">
            <CircleAlert size={16} strokeWidth={1.9} aria-hidden="true" />
            <span><strong>{tz('loginFailed')}</strong>{failure}</span>
            <button type="button" className="as-v2-btn as-v2-btn--sm" onClick={onDismissFailure}>{tz('dismiss')}</button>
          </div>
        )}
        <div className="zp-tabbar">
          <ZhihuTabs tab={tab} onChange={setTab} label={tz('tabsAria')} tabId={tabId} panelId={panelId}
            items={TABS.map((key) => ({
              key, label: tz(key), count: counts[key],
              icon: key === 'followees' ? <Users size={14} strokeWidth={1.75} aria-hidden="true" />
                : <PenLine size={14} strokeWidth={1.75} aria-hidden="true" />,
            }))} />
        </div>
        <section className="zp-panel" role="tabpanel" id={panelId(tab)} aria-labelledby={tabId(tab)} key={tab}>
          {!status.loggedIn ? (
            <StateCard tone="warn" icon={<Clock size={22} strokeWidth={1.75} />} title={tz('expiredTitle')}
              text={tz('expiredDesc')} action={<button type="button" className="as-v2-btn is-primary" onClick={onLogin}>
                <LogIn size={15} strokeWidth={1.75} aria-hidden="true" />{tz('relogin')}</button>} />
          ) : status.lists === 'needsSecret' ? (
            <StateCard tone="accent" icon={<KeyRound size={22} strokeWidth={1.75} />} title={tz('secretTitle')}
              text={tz('secretDesc')} testId="zhihu-needs-secret"
              action={<button type="button" className="as-v2-btn is-primary" onClick={onOpenSecretSettings}>
                <V2Icon name="settings" size={14} />{tz('secretAction')}</button>} />
          ) : (
            <ListBody tab={tab} lang={lang} dateLocale={dateLocale} state={active.state as ZhihuListState<ZhihuFollowee & ZhihuCreation>}
              onRetry={() => void active.load(active.state.errorOnMore === true)} onMore={() => void active.load(true)}
              onOpen={open} number={number} />
          )}
        </section>
      </div>
      <ConfirmDialog open={confirmLogout} danger title={tz('logoutTitle')} description={tz('logoutDesc')}
        cancelLabel={t('cancel')} confirmLabel={tz('logout')}
        onCancel={() => setConfirmLogout(false)}
        onConfirm={() => {
          setConfirmLogout(false)
          void onLogout().then(close)
        }} />
    </ModalDialog>
  )
}

function ProfileHero({ status, lang, onLogin, onAskLogout, onOpenHome }: {
  status: ZhihuAccountStatus
  lang: Lang
  onLogin(): void
  onAskLogout(): void
  onOpenHome(): void
}) {
  const tz = (key: ZhihuAccountKey, params?: Record<string, string | number>) => tZhihuAccount(lang, key, params)
  const profile = status.profile!
  const [expanded, setExpanded] = useState(false)
  const [overflowing, setOverflowing] = useState(false)
  const descRef = useRef<HTMLParagraphElement>(null)
  const minutes = useMinutesLeft(status.expiresAt)
  useLayoutEffect(() => {
    const node = descRef.current
    if (!node) return
    const measure = () => setOverflowing(expanded || node.scrollHeight > node.clientHeight + 1)
    measure()
    const observer = typeof ResizeObserver === 'undefined' ? undefined : new ResizeObserver(measure)
    observer?.observe(node)
    return () => observer?.disconnect()
  }, [profile.description, expanded])
  const pending = status.state === 'pending'
  return (
    <header className="zp-hero">
      <div className="zp-band" aria-hidden="true" />
      <div className="zp-hero-row">
        <ZhihuAvatar src={profile.avatar} name={profile.fullname} size={84} className="zp-hero-avatar" />
        <div className="zp-hero-actions">
          {profile.homepage && (
            <button type="button" className="as-v2-btn zp-btn" onClick={onOpenHome}>
              <ExternalLink size={14} strokeWidth={1.75} aria-hidden="true" />{tz('viewOnZhihu')}
            </button>
          )}
          {status.loggedIn ? (
            <button type="button" className="as-v2-btn is-ghost zp-btn zp-btn-danger" onClick={onAskLogout}>
              <LogOut size={14} strokeWidth={1.75} aria-hidden="true" />{tz('logout')}
            </button>
          ) : (
            <button type="button" className="as-v2-btn is-primary zp-btn" onClick={onLogin} disabled={pending}>
              {pending ? <LoaderCircle size={14} className="zp-spin" aria-hidden="true" />
                : <LogIn size={14} strokeWidth={1.75} aria-hidden="true" />}
              {pending ? tz('pending') : tz('relogin')}
            </button>
          )}
        </div>
      </div>
      <div className="zp-identity">
        <div className="zp-name-row">
          <h2 className="zp-name" data-testid="zhihu-profile-name">{profile.fullname}</h2>
          {profile.gender !== 'unknown' && (
            <span className={`zp-gender is-${profile.gender}`} role="img" aria-label={tz(profile.gender)} title={tz(profile.gender)}>
              {profile.gender === 'male' ? <Mars size={13} strokeWidth={2} aria-hidden="true" />
                : <Venus size={13} strokeWidth={2} aria-hidden="true" />}
            </span>
          )}
        </div>
        {profile.headline && <p className="zp-headline">{profile.headline}</p>}
        {profile.description && (
          <div className="zp-desc-wrap">
            <p ref={descRef} className={`zp-desc${expanded ? ' is-expanded' : ''}`}>{profile.description}</p>
            {overflowing && (
              <button type="button" className="zp-desc-toggle" aria-expanded={expanded} onClick={() => setExpanded((v) => !v)}>
                {expanded ? tz('collapse') : tz('expand')}
              </button>
            )}
          </div>
        )}
        <div className="zp-meta">
          {profile.email && <span className="zp-meta-chip"><Mail size={13} strokeWidth={1.75} aria-hidden="true" /><bdi>{profile.email}</bdi></span>}
          {profile.phone && <span className="zp-meta-chip"><Phone size={13} strokeWidth={1.75} aria-hidden="true" /><bdi>{profile.phone}</bdi></span>}
          {status.loggedIn && minutes !== undefined ? (
            <span className={`zp-meta-chip is-expiry${minutes <= 5 ? ' is-soon' : ''}`} data-testid="zhihu-expiry">
              <Clock size={13} strokeWidth={1.75} aria-hidden="true" />
              {minutes <= 1 ? tz('expiresSoon') : tz('expiresIn', { n: minutes })}
            </span>
          ) : !status.loggedIn ? (
            <span className="zp-meta-chip is-expired" role="status"><Clock size={13} strokeWidth={1.75} aria-hidden="true" />{tz('expiredTitle')}</span>
          ) : null}
          {status.storage === 'memory' && <span className="zp-meta-chip">{tz('memoryOnly')}</span>}
        </div>
      </div>
    </header>
  )
}

function useMinutesLeft(expiresAt: number | undefined): number | undefined {
  const [now, setNow] = useState(() => Date.now())
  useEffect(() => {
    if (!expiresAt) return
    const timer = setInterval(() => setNow(Date.now()), 15_000)
    return () => clearInterval(timer)
  }, [expiresAt])
  return expiresAt ? Math.max(0, Math.ceil((expiresAt - now) / 60_000)) : undefined
}

function ZhihuTabs({ tab, onChange, label, items, tabId, panelId }: {
  tab: Tab
  onChange(next: Tab): void
  label: string
  items: { key: Tab; label: string; count?: number | undefined; icon: ReactNode }[]
  tabId(key: Tab): string
  panelId(key: Tab): string
}) {
  const ref = useRef<HTMLDivElement>(null)
  const layoutKey = items.map((item) => `${item.label}:${item.count ?? ''}`).join('|')
  useLayoutEffect(() => {
    const host = ref.current
    if (!host) return
    const measure = () => {
      const current = host.querySelector<HTMLElement>('.nav-item.active')
      if (!current || current.offsetWidth === 0) { delete host.dataset.indicatorReady; return }
      host.style.setProperty('--seg-x', `${current.offsetLeft}px`)
      host.style.setProperty('--seg-w', `${current.offsetWidth}px`)
      host.dataset.indicatorReady = 'true'
    }
    measure()
    if (typeof ResizeObserver === 'undefined') return
    const observer = new ResizeObserver(measure)
    observer.observe(host)
    host.querySelectorAll('.nav-item').forEach((node) => observer.observe(node))
    return () => observer.disconnect()
  }, [tab, layoutKey])
  const onKeyDown = (event: ReactKeyboardEvent<HTMLDivElement>) => {
    const step = event.key === 'ArrowRight' ? 1 : event.key === 'ArrowLeft' ? -1 : 0
    if (!step && event.key !== 'Home' && event.key !== 'End') return
    event.preventDefault()
    const rtl = getComputedStyle(event.currentTarget).direction === 'rtl'
    const index = TABS.indexOf(tab)
    const next = event.key === 'Home' ? 0 : event.key === 'End' ? TABS.length - 1
      : (index + (rtl ? -step : step) + TABS.length) % TABS.length
    onChange(TABS[next]!)
    requestAnimationFrame(() => ref.current?.querySelectorAll<HTMLElement>('.nav-item')[next]?.focus())
  }
  return (
    <div ref={ref} className="studio-lib-tabs zp-tabs" role="tablist" aria-label={label} onKeyDown={onKeyDown}>
      <span className="studio-lib-indicator" aria-hidden="true" />
      {items.map((item) => (
        <button key={item.key} type="button" role="tab" id={tabId(item.key)} aria-controls={panelId(item.key)}
          aria-selected={tab === item.key} tabIndex={tab === item.key ? 0 : -1}
          className={`nav-item${tab === item.key ? ' active' : ''}`} onClick={() => onChange(item.key)}>
          {item.icon}
          <span className="nav-label">{item.label}</span>
          {item.count !== undefined && <span className="nav-count">{item.count}</span>}
        </button>
      ))}
    </div>
  )
}

function StateCard({ icon, title, text, action, tone, testId }: {
  icon: ReactNode
  title: string
  text: string
  action?: ReactNode
  tone: 'muted' | 'accent' | 'warn' | 'error'
  testId?: string
}) {
  return (
    <div className={`zp-state is-${tone}`} role={tone === 'error' ? 'alert' : 'status'} data-testid={testId}>
      <span className="zp-state-icon" aria-hidden="true">{icon}</span>
      <h3 className="zp-state-title">{title}</h3>
      <p className="zp-state-text">{text}</p>
      {action && <div className="zp-state-action">{action}</div>}
    </div>
  )
}

function ListBody({ tab, lang, dateLocale, state, onRetry, onMore, onOpen, number }: {
  tab: Tab
  lang: Lang
  dateLocale: string
  state: ZhihuListState<ZhihuFollowee & ZhihuCreation>
  onRetry(): void
  onMore(): void
  onOpen(url: string | undefined): void
  number: Intl.NumberFormat
}) {
  const tz = (key: ZhihuAccountKey, params?: Record<string, string | number>) => tZhihuAccount(lang, key, params)
  if (state.phase === 'idle' || state.phase === 'loading') return <Skeleton tab={tab} />
  if (state.phase === 'error' && !state.errorOnMore) {
    return <StateCard tone="error" icon={<CircleAlert size={22} strokeWidth={1.75} />} title={tz('errorTitle')}
      text={tz(LIST_ERROR_KEYS[state.error ?? 'invalid'])} testId="zhihu-list-error"
      action={<button type="button" className="as-v2-btn" onClick={onRetry}>
        <RefreshCw size={14} strokeWidth={1.75} aria-hidden="true" />{tz('retry')}</button>} />
  }
  if (!state.items.length) {
    return tab === 'followees'
      ? <StateCard tone="muted" icon={<UserRound size={22} strokeWidth={1.75} />} title={tz('emptyFollowees')} text={tz('emptyFolloweesDesc')} testId="zhihu-list-empty" />
      : <StateCard tone="muted" icon={<PenLine size={22} strokeWidth={1.75} />} title={tz('emptyContents')} text={tz('emptyContentsDesc')} testId="zhihu-list-empty" />
  }
  const compact = new Intl.NumberFormat(dateLocale, { notation: 'compact', maximumFractionDigits: 1 })
  const date = new Intl.DateTimeFormat(dateLocale, { year: 'numeric', month: 'short', day: 'numeric' })
  const stagger = (index: number) => ({ '--zp-i': Math.min(12, Math.max(0, index - state.pageStart)) }) as CSSProperties
  return (
    <>
      {tab === 'followees' ? (
        <ul className="zp-people" aria-label={tz('followees')}>
          {state.items.map((person, index) => (
            <li key={`${person.urlToken ?? person.name}-${index}`} className="zp-enter" style={stagger(index)}>
              <button type="button" className="zp-card zp-person" disabled={!person.url} onClick={() => onOpen(person.url)}
                aria-label={`${person.name} · ${tz('openOnZhihu')}`}>
                <ZhihuAvatar src={person.avatar} name={person.name} size={44} />
                <span className="zp-person-copy">
                  <span className="zp-person-name">{person.name}
                    {person.gender !== 'unknown' && (person.gender === 'male'
                      ? <Mars size={12} strokeWidth={2} className="zp-person-gender is-male" aria-hidden="true" />
                      : <Venus size={12} strokeWidth={2} className="zp-person-gender is-female" aria-hidden="true" />)}
                  </span>
                  {person.headline && <span className="zp-person-headline">{person.headline}</span>}
                  {person.followers !== undefined && <span className="zp-person-stat">{tz('followers', { n: compact.format(person.followers) })}</span>}
                </span>
                <ExternalLink size={14} strokeWidth={1.75} className="zp-card-open" aria-hidden="true" />
              </button>
            </li>
          ))}
        </ul>
      ) : (
        <ul className="zp-works" aria-label={tz('contents')}>
          {state.items.map((work, index) => (
            <li key={`${work.url ?? work.title}-${index}`} className="zp-enter" style={stagger(index)}>
              <button type="button" className="zp-card zp-work" disabled={!work.url} onClick={() => onOpen(work.url)}
                aria-label={`${tz(TYPE_KEYS[work.type])} · ${work.title || work.summary || tz('untitled')} · ${tz('openOnZhihu')}`}>
                <span className="zp-work-head">
                  <span className={`zp-type is-${work.type}`}>{tz(TYPE_KEYS[work.type])}</span>
                  {work.createdAt !== undefined && <time className="zp-work-date" dateTime={new Date(work.createdAt * 1000).toISOString()}>
                    {date.format(new Date(work.createdAt * 1000))}</time>}
                  <ExternalLink size={14} strokeWidth={1.75} className="zp-card-open" aria-hidden="true" />
                </span>
                {/* Pins usually have no title: their text becomes the heading instead of an 「无标题」 placeholder. */}
                <span className={`zp-work-title${work.title ? '' : ' is-text'}`}>{work.title || work.summary || tz('untitled')}</span>
                {work.title && work.summary && <span className="zp-work-summary">{work.summary}</span>}
                {(work.likes !== undefined || work.comments !== undefined) && (
                  <span className="zp-work-stats">
                    {work.likes !== undefined && <span><ThumbsUp size={13} strokeWidth={1.75} aria-hidden="true" />{tz('likes', { n: number.format(work.likes) })}</span>}
                    {work.comments !== undefined && <span><MessageCircle size={13} strokeWidth={1.75} aria-hidden="true" />{tz('comments', { n: number.format(work.comments) })}</span>}
                  </span>
                )}
              </button>
            </li>
          ))}
        </ul>
      )}
      <div className="zp-more">
        {state.phase === 'error' ? (
          <span className="zp-more-error" role="alert">
            <CircleAlert size={14} strokeWidth={1.75} aria-hidden="true" />{tz(LIST_ERROR_KEYS[state.error ?? 'invalid'])}
            <button type="button" className="as-v2-btn as-v2-btn--sm" onClick={onRetry}>{tz('retry')}</button>
          </span>
        ) : state.isEnd ? (
          <span className="zp-more-end" data-testid="zhihu-list-end">{tz('allLoaded', { n: number.format(state.total ?? state.items.length) })}</span>
        ) : (
          <button type="button" className="as-v2-btn zp-more-btn" onClick={onMore} disabled={state.phase === 'more'} aria-busy={state.phase === 'more'}>
            {state.phase === 'more' && <LoaderCircle size={14} className="zp-spin" aria-hidden="true" />}
            {state.phase === 'more' ? tz('loadingMore') : tz('loadMore')}
          </button>
        )}
      </div>
    </>
  )
}

function Skeleton({ tab }: { tab: Tab }) {
  return (
    <ul className={tab === 'followees' ? 'zp-people' : 'zp-works'} aria-hidden="true" data-testid="zhihu-list-loading">
      {Array.from({ length: tab === 'followees' ? 6 : 4 }, (_, index) => (
        <li key={index} className="zp-enter" style={{ '--zp-i': index } as CSSProperties}>
          <div className={`zp-card zp-skeleton ${tab === 'followees' ? 'zp-person' : 'zp-work'}`}>
            {tab === 'followees' ? (
              <>
                <span className="zp-bone zp-bone-avatar" />
                <span className="zp-person-copy"><span className="zp-bone zp-bone-line is-short" /><span className="zp-bone zp-bone-line" /></span>
              </>
            ) : (
              <>
                <span className="zp-bone zp-bone-chip" />
                <span className="zp-bone zp-bone-line is-title" />
                <span className="zp-bone zp-bone-line" />
                <span className="zp-bone zp-bone-line is-short" />
              </>
            )}
          </div>
        </li>
      ))}
    </ul>
  )
}
