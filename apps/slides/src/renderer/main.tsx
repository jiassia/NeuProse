import React from 'react'
import { createRoot } from 'react-dom/client'
import { htmlDir, htmlLang, type Lang } from '@neuprose/i18n'
import { App } from './App'
import { AudienceView } from './components/AudienceView'
import { LocaleProvider, setModuleLang } from './i18n/locale'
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
import './v2-slides.css'
import { applyAiPanelPrefs, installScreenTips, V2SpriteRoot } from '@neuprose/ui'

installScreenTips()

for (const variant of ['', 'bold ', 'italic ', 'italic bold ']) {
  document.fonts?.load?.(`${variant}16px Carlito`).catch(() => {})
  document.fonts?.load?.(`${variant}16px 'Carlito GO'`).catch(() => {})
}

const mode = new URLSearchParams(window.location.search).get('mode')

if (mode !== 'audience' && navigator.platform.toLowerCase().includes('mac'))
  document.body.classList.add('vib')

function applyTheme(theme: UiTheme): void {
  if (theme === 'system') document.documentElement.removeAttribute('data-theme')
  else document.documentElement.setAttribute('data-theme', theme)
}

async function bootstrap(): Promise<void> {
  let lang: Lang = 'zh'
  let theme: UiTheme = 'system'
  try {

    ;[lang, theme] = await Promise.all([
      window.slidesApi.getLanguage().catch(() => 'zh' as const),
      window.slidesApi.getTheme().catch(() => 'system' as const),
    ])
  } catch {

  }
  setModuleLang(lang)
  document.documentElement.lang = htmlLang(lang)
  document.documentElement.dir = htmlDir(lang)

  if (mode !== 'audience') {
    applyTheme(theme)
    window.slidesApi?.onThemeChanged(applyTheme)
    await window.slidesApi
      ?.getAiPanelPrefs?.()
      .then(applyAiPanelPrefs)
      .catch(() => {})
    window.slidesApi?.onAiPanelPrefsChanged?.(applyAiPanelPrefs)
  }
  createRoot(document.getElementById('root')!).render(
    <React.StrictMode>
      <LocaleProvider initial={lang}>
        <V2SpriteRoot />
        {mode === 'audience' ? <AudienceView /> : <App />}
      </LocaleProvider>
    </React.StrictMode>,
  )
}

void bootstrap()
