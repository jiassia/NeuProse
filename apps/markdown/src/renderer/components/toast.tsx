import { useEffect, useState } from 'react'
import { V2Icon } from '@neuprose/ui'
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
  return (
    <div className={`app-toast ${toast.kind}${visible ? ' show' : ''}`} role="status">
      <span className="app-toast-icon" aria-hidden="true">
        <V2Icon name={toast.kind === 'success' ? 'success' : 'warning'} size={16} />
      </span>
      <span>{toast.text}</span>
    </div>
  )
}
