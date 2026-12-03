import { createRoot } from 'react-dom/client'
import { htmlDir, htmlLang, type Lang } from '@neuprose/i18n'
import App from './App'
import { LocaleProvider } from './i18n/locale'
import type { UiTheme } from '../shared/ipc'
import '@neuprose/ui/tokens.css'
import '@neuprose/ui/screentip.css'
import '@neuprose/ui/ai-model-picker.css'
import '@neuprose/ui/ai-queue-strip.css'
import '@neuprose/ui/ai-usage.css'
import '@neuprose/ui/ai-skills.css'
import '@neuprose/ui/color-picker.css'
import '@neuprose/ui/dropdown.css'
import '@neuprose/ui/ribbon-collapse.css'
import '@neuprose/ui/markdown.css'
import '@neuprose/ui/ai-panel-prefs.css'
import '@neuprose/ui/ai-scope-quote.css'
import './styles.css'
import '@neuprose/ui/v2-surface.css'
import '@neuprose/ui/ribbon-v2.css'
import './v2-pdf.css'
import { applyAiPanelPrefs, installScreenTips, V2SpriteRoot } from '@neuprose/ui'

installScreenTips()

function applyTheme(theme: UiTheme): void {
  if (theme === 'system') document.documentElement.removeAttribute('data-theme')
  else document.documentElement.setAttribute('data-theme', theme)
}

void (async () => {
  const [lang, theme] = await Promise.all([
    window.pdfApi.getLanguage().catch(() => 'zh' as const),
    window.pdfApi.getTheme().catch(() => 'system' as const),
  ])
  document.documentElement.lang = htmlLang(lang as Lang)
  document.documentElement.dir = htmlDir(lang)
  applyTheme(theme)
  window.pdfApi.onThemeChanged(applyTheme)
  await window.pdfApi
    ?.getAiPanelPrefs?.()
    .then(applyAiPanelPrefs)
    .catch(() => {})
  window.pdfApi?.onAiPanelPrefsChanged?.(applyAiPanelPrefs)
  createRoot(document.getElementById('root')!).render(
    <LocaleProvider initial={lang}>
      <V2SpriteRoot />
      <App />
    </LocaleProvider>,
  )
})()
