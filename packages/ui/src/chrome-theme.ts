let paint = 0

/** Change the entire palette in one paint, without staggering each control's hover transition. */
export function applyChromeTheme(theme: 'light' | 'dark' | 'system'): void {
  const root = document.documentElement
  const value = theme === 'system' ? null : theme
  if (root.getAttribute('data-theme') === value) return
  if (document.body?.childElementCount && typeof requestAnimationFrame === 'function') {
    root.setAttribute('data-theme-changing', '')
    cancelAnimationFrame(paint)
    paint = requestAnimationFrame(() => {
      paint = requestAnimationFrame(() => {
        root.removeAttribute('data-theme-changing')
        paint = 0
      })
    })
  }
  if (value) root.setAttribute('data-theme', value)
  else root.removeAttribute('data-theme')
}
