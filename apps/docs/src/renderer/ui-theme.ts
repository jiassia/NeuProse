import { useEffect, useState } from 'react'

export function uiThemeIsDark(): boolean {
  const attr = document.documentElement.getAttribute('data-theme')
  if (attr === 'dark') return true
  if (attr === 'light') return false
  return window.matchMedia?.('(prefers-color-scheme: dark)').matches ?? false
}

export function docThemeIsDark(): boolean {
  const attr = document.documentElement.getAttribute('data-doc-theme')
  if (attr === 'dark') return true
  if (attr === 'light') return false
  return uiThemeIsDark()
}

export function useDocThemeIsDark(): boolean {
  const [dark, setDark] = useState(docThemeIsDark)
  useEffect(() => {
    const update = (): void => setDark(docThemeIsDark())

    const offDoc = window.desktop?.onDocumentThemeChanged?.(update)
    const offUi = window.desktop?.onThemeChanged?.(update)
    const mq = window.matchMedia?.('(prefers-color-scheme: dark)')
    mq?.addEventListener('change', update)
    return () => {
      offDoc?.()
      offUi?.()
      mq?.removeEventListener('change', update)
    }
  }, [])
  return dark
}

export function useUiThemeIsDark(): boolean {
  const [dark, setDark] = useState(uiThemeIsDark)
  useEffect(() => {
    const update = (): void => setDark(uiThemeIsDark())

    const off = window.desktop?.onThemeChanged?.(update)
    const mq = window.matchMedia?.('(prefers-color-scheme: dark)')
    mq?.addEventListener('change', update)
    return () => {
      off?.()
      mq?.removeEventListener('change', update)
    }
  }, [])
  return dark
}
