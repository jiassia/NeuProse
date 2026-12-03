import { useEffect, useRef, useState } from 'react'
import { InsetRow } from '@neuprose/ui'
import type { DeepSeekAccountState } from '../../shared/deepseek-account'

type Command = 'start' | 'cancel' | 'sign-out'
const activePhases = ['initializing', 'waiting-browser', 'exchanging', 'committing']

export function useDeepSeekAccount(enabled: boolean) {
  const [state, setState] = useState<DeepSeekAccountState>()
  const [unavailable, setUnavailable] = useState(false)
  const [busy, setBusy] = useState(false)
  const revision = useRef(0)
  useEffect(() => {
    if (!enabled) return
    let disposed = false
    let timer: ReturnType<typeof setTimeout>
    const poll = async () => {
      const seq = revision.current
      let delay = 3000
      try {
        const next = await window.aiOffice.deepSeekAccountState()
        if (disposed) return
        if (seq === revision.current) {
          setState(next)
          setUnavailable(false)
        }
        if (next.attempt && activePhases.includes(next.attempt.phase)) delay = 600
      } catch {
        if (!disposed && seq === revision.current) setUnavailable(true)
      }
      if (!disposed) timer = setTimeout(poll, delay)
    }
    void poll()
    return () => { disposed = true; clearTimeout(timer) }
  }, [enabled])
  const action = async (command: Command) => {
    if (busy) return
    revision.current++
    setBusy(true)
    try {
      const next = await (command === 'start' ? window.aiOffice.deepSeekAccountStart()
        : command === 'cancel' ? window.aiOffice.deepSeekAccountCancel() : window.aiOffice.deepSeekAccountSignOut())
      revision.current++
      setState(next)
      setUnavailable(false)
    } catch {
      revision.current++
      setUnavailable(true)
    } finally {
      setBusy(false)
    }
  }
  return { state, action, busy, unavailable }
}

export function DeepSeekAccountRow({ zh, state, action, busy, unavailable }: {
  zh: boolean; state?: DeepSeekAccountState; busy: boolean; unavailable: boolean; action(command: Command): void
}) {
  const localized = (chinese: string, english: string) => zh ? chinese : english
  const signedIn = state?.status === 'credential-stored'
  const phase = state?.attempt?.phase
  const pending = phase != null && activePhases.includes(phase)
  const description = unavailable ? localized('账号服务暂不可用，请检查网络和系统凭证存储。', 'Account service unavailable. Check your network and system credential store.')
    : signedIn ? localized('授权已保存。请用「测试连接」确认模型可用。', 'Authorization saved. Use Test connection to verify the model.')
    : phase === 'waiting-browser' ? localized('请在浏览器的 DeepSeek 官方页面确认授权。', 'Confirm authorization on the official DeepSeek page in your browser.')
    : pending ? localized('正在完成授权…', 'Completing authorization…')
    : phase === 'expired' ? localized('授权已过期，请重新登录。', 'Authorization expired. Sign in again.')
    : phase === 'failed' ? localized('授权失败，请检查网络或稍后重试。', 'Authorization failed. Check the network or try again.')
    : phase === 'cancelled' ? localized('已取消登录。', 'Sign-in cancelled.')
    : localized('通过浏览器授权，无需填写 API Key。', 'Authorize in your browser without an API key.')
  return <InsetRow className="set-field" label={localized('DeepSeek 账号', 'DeepSeek account')}
    description={<span role="status">{description}</span>} control={
      <button type="button" className="as-v2-btn as-v2-btn--sm set-btn" disabled={busy || phase === 'committing'}
        onClick={() => action(signedIn ? 'sign-out' : pending ? 'cancel' : 'start')}>
        {signedIn ? localized('退出登录', 'Sign out') : pending ? localized('取消登录', 'Cancel sign-in')
          : localized('在浏览器登录', 'Sign in with browser')}
      </button>
    } />
}
