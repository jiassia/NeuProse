import { useCallback, useEffect, useRef, useState } from 'react'
import type { Lang } from '@neuprose/i18n'
import type {
  ZhihuAccountStatus, ZhihuListError, ZhihuListResult, ZhihuLoginError,
} from '../../shared/zhihu-account'
import { tZhihuAccount, type ZhihuAccountKey } from './i18n/strings-zhihu-account'

export interface ZhihuLoginFailure {
  error: ZhihuLoginError
  detail?: string
}

/** Live account status (pushed by main on login / logout / expiry) plus the login actions. */
export function useZhihuAccount() {
  const [status, setStatus] = useState<ZhihuAccountStatus>()
  const [failure, setFailure] = useState<ZhihuLoginFailure>()
  const [busy, setBusy] = useState(false)
  useEffect(() => {
    const api = window.aiOffice
    if (!api?.zhihuAccountStatus) return
    let live = true
    void api.zhihuAccountStatus().then((next) => { if (live) setStatus(next) }, () => undefined)
    const off = api.onZhihuAccountChanged?.((next) => { if (live) setStatus(next) })
    return () => { live = false; off?.() }
  }, [])
  const login = useCallback(async () => {
    setFailure(undefined)
    try {
      const result = await window.aiOffice.zhihuLogin()
      setStatus(result.status)
      if (!result.ok && result.error !== 'cancelled')
        setFailure({ error: result.error, ...(result.detail ? { detail: result.detail } : {}) })
    } catch {
      setFailure({ error: 'network' })
    }
  }, [])
  const cancel = useCallback(async () => {
    try { setStatus(await window.aiOffice.zhihuLoginCancel()) } catch { /* the login promise settles anyway */ }
  }, [])
  const logout = useCallback(async () => {
    setBusy(true)
    try { setStatus(await window.aiOffice.zhihuLogout()) } finally { setBusy(false) }
  }, [])
  const dismiss = useCallback(() => setFailure(undefined), [])
  /** Re-reads status, e.g. after an Access Secret was saved in Settings (that change is not pushed). */
  const refresh = useCallback(async () => {
    try { setStatus(await window.aiOffice.zhihuAccountStatus()) } catch { /* keep the last known status */ }
  }, [])
  return { status, failure, busy, login, cancel, logout, dismiss, refresh }
}

export type ZhihuAccountController = ReturnType<typeof useZhihuAccount>

const LOGIN_ERROR_KEYS: Record<ZhihuLoginError, ZhihuAccountKey> = {
  notConfigured: 'notConfiguredDesc', portInUse: 'errPortInUse', listenFailed: 'errListen', browser: 'errBrowser',
  timeout: 'errTimeout', cancelled: 'errTimeout', denied: 'errDenied', exchange: 'errExchange', profile: 'errProfile',
  network: 'errNetwork',
}

const CJK = new Set<Lang>(['zh', 'zh-TW', 'ja'])
export function loginFailureText(lang: Lang, failure: ZhihuLoginFailure): string {
  const detail = failure.detail ? (CJK.has(lang) ? `（${failure.detail}）` : ` (${failure.detail})`) : ''
  return tZhihuAccount(lang, LOGIN_ERROR_KEYS[failure.error], { port: failure.detail ?? '47823', detail })
}

export const LIST_ERROR_KEYS: Record<ZhihuListError, ZhihuAccountKey> = {
  needsSecret: 'secretDesc', loggedOut: 'expiredDesc', expired: 'expiredDesc', auth: 'errorAuth',
  rateLimited: 'errorRate', quota: 'errorQuota', network: 'errorNetwork', invalid: 'errorInvalid', forbidden: 'errorForbidden',
}

export interface ZhihuListState<T> {
  items: T[]
  phase: 'idle' | 'loading' | 'more' | 'ready' | 'error'
  error?: ZhihuListError
  /** The failed request was a follow-up page; existing items stay visible. */
  errorOnMore?: boolean
  nextOffset?: number
  isEnd: boolean
  total?: number
  /** Index where the most recently appended page starts, for the stagger. */
  pageStart: number
}

const PAGE_SIZE = 20
const initial = <T,>(): ZhihuListState<T> => ({ items: [], phase: 'idle', isEnd: false, pageStart: 0 })

/** One paged list (followees or creations). Resets when `sessionKey` changes. */
export function useZhihuList<T>(
  fetchPage: (query: { offset: number; limit: number }) => Promise<ZhihuListResult<T>>,
  sessionKey: string,
) {
  const [state, setRawState] = useState<ZhihuListState<T>>(initial)
  const stateRef = useRef(state)
  const setState = useCallback((next: ZhihuListState<T>) => {
    stateRef.current = next
    setRawState(next)
  }, [])
  const sequence = useRef(0)
  const fetchRef = useRef(fetchPage)
  fetchRef.current = fetchPage
  useEffect(() => {
    sequence.current++
    setState(initial())
  }, [sessionKey, setState])
  const load = useCallback(async (more: boolean) => {
    const version = ++sequence.current
    const prev = stateRef.current
    const offset = more ? prev.nextOffset ?? prev.items.length : 0
    setState(more ? { ...prev, phase: 'more', error: undefined, errorOnMore: false } : { ...initial<T>(), phase: 'loading' })
    let result: ZhihuListResult<T>
    try { result = await fetchRef.current({ offset, limit: PAGE_SIZE }) }
    catch { result = { ok: false, error: 'network' } }
    if (sequence.current !== version) return
    const base = stateRef.current
    if (!result.ok) { setState({ ...base, phase: 'error', error: result.error, errorOnMore: more }); return }
    setState({
      items: more ? [...base.items, ...result.items] : result.items,
      phase: 'ready', isEnd: result.isEnd, pageStart: more ? base.items.length : 0,
      ...(result.nextOffset !== undefined ? { nextOffset: result.nextOffset } : {}),
      ...(result.total !== undefined ? { total: result.total } : {}),
    })
  }, [setState])
  return { state, load }
}
