import { useEffect, useState } from 'react'
import { CircleAlert, CircleCheck } from 'lucide-react'
import { setToastEmitter, type ToastData } from './toast-bus'

export function ToastHost() {
  const [toast, setToast] = useState<ToastData | null>(null)
  const [visible, setVisible] = useState(false)
  useEffect(() => {
    let hideTimer: number | undefined
    let clearTimer: number | undefined
    let raf = 0
    setToastEmitter((next) => {
      window.clearTimeout(hideTimer)
      window.clearTimeout(clearTimer)
      window.cancelAnimationFrame(raf)
      setToast(next)

      setVisible(false)
      raf = window.requestAnimationFrame(() => {
        raf = window.requestAnimationFrame(() => setVisible(true))
      })
      const shownMs = next.kind === 'error' ? 4000 : 2000
      hideTimer = window.setTimeout(() => setVisible(false), shownMs)

      clearTimer = window.setTimeout(() => setToast(null), shownMs + 200)
    })
    return () => {
      setToastEmitter(null)
      window.clearTimeout(hideTimer)
      window.clearTimeout(clearTimer)
      window.cancelAnimationFrame(raf)
    }
  }, [])
  if (!toast) return null
  const StatusIcon = toast.kind === 'success' ? CircleCheck : CircleAlert
  return (
    <div className={`app-toast ${toast.kind}${visible ? ' show' : ''}`} role="status">
      <StatusIcon className="app-toast-icon" size={16} strokeWidth={1.75} aria-hidden="true" />
      {toast.text}
    </div>
  )
}
