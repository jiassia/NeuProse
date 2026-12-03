import { createRoot } from 'react-dom/client'
import { htmlDir, htmlLang } from '@neuprose/i18n'
import { applyAiPanelPrefs, installScreenTips, V2SpriteRoot } from '@neuprose/ui'
import '@neuprose/ui/tokens.css'
import '@neuprose/ui/screentip.css'
import '@neuprose/ui/ribbon-collapse.css'
import '@neuprose/ui/v2-surface.css'
import '@neuprose/ui/ribbon-v2.css'
import '@neuprose/ui/ai-panel-prefs.css'
import '@neuprose/ui/ai-model-picker.css'
import '@neuprose/ui/ai-queue-strip.css'
import '@neuprose/ui/ai-usage.css'
import '@neuprose/ui/ai-skills.css'
import '@neuprose/ui/ai-review.css'
import '@neuprose/ui/ai-scope-quote.css'
import '@neuprose/ui/dropdown.css'
import '@neuprose/ui/image-viewer.css'
import '@neuprose/ui/markdown.css'
import '@neuprose/ui/find-panel.css'
import 'katex/dist/katex.min.css'
import './styles.css'
import App from './App'
import { language } from './strings'

installScreenTips()

function applyTheme(theme: 'light' | 'dark' | 'system'): void {
  if (theme === 'system') document.documentElement.removeAttribute('data-theme')
  else document.documentElement.setAttribute('data-theme', theme)
}

void (async () => {
  const [rawLanguage, theme] = await Promise.all([
    window.latexApi.getLanguage().catch(() => 'zh'),
    window.latexApi.getTheme().catch(() => 'system' as const),
  ])
  const lang = language(rawLanguage)
  document.documentElement.lang = htmlLang(lang)
  document.documentElement.dir = htmlDir(lang)
  applyTheme(theme)
  window.latexApi.onThemeChanged(applyTheme)
  await window.latexApi
    .getAiPanelPrefs()
    .then(applyAiPanelPrefs)
    .catch(() => {})
  window.latexApi.onAiPanelPrefsChanged(applyAiPanelPrefs)
  createRoot(document.getElementById('root')!).render(
    <>
      <V2SpriteRoot />
      <App initialLanguage={lang} />
    </>,
  )
})()
