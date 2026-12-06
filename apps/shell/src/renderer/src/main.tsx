import React from 'react'
import { createRoot } from 'react-dom/client'
import { htmlDir, htmlLang } from '@neuprose/i18n'
import { AppFrame } from './AppFrame'
import { SettingsOverlay } from './SettingsOverlay'
import { LocaleProvider } from './locale'
import '@neuprose/ui/tokens.css'
import '@neuprose/ui/v2-surface.css'
import '@neuprose/ui/screentip.css'
import '@neuprose/ui/dropdown.css'
import '@neuprose/ui/ai-model-picker.css'
import '@neuprose/ui/ai-usage.css'
import '@neuprose/ui/ai-skills.css'
import './home.css'
import './home-studio.css'
import './tabbar.css'
import { installScreenTips, V2SpriteRoot } from '@neuprose/ui'

installScreenTips()

const settingsOverlay = new URLSearchParams(window.location.search).has('settingsOverlay')
if (settingsOverlay) document.documentElement.classList.add('settings-overlay')

const IS_MAC = navigator.platform.toLowerCase().includes('mac')
if (IS_MAC && !settingsOverlay) document.body.classList.add('vib')

document.body.classList.add(IS_MAC ? 'mac' : 'overlay-title-bar')

void Promise.all([
  window.aiOffice.getLanguage(),
  window.aiOffice.getTheme().catch(() => 'system' as const),
]).then(([lang, theme]) => {
  document.documentElement.lang = htmlLang(lang)
  document.documentElement.dir = htmlDir(lang)

  if (theme !== 'system') {
    document.documentElement.setAttribute('data-theme', theme)
  }
  window.aiOffice.onThemeChanged((next) => {
    if (next === 'system') document.documentElement.removeAttribute('data-theme')
    else document.documentElement.setAttribute('data-theme', next)
  })
  createRoot(document.getElementById('root')!).render(
    <React.StrictMode>
      <LocaleProvider initial={lang}>
        <V2SpriteRoot />
        {settingsOverlay ? <SettingsOverlay /> : <AppFrame />}
      </LocaleProvider>
    </React.StrictMode>,
  )
})
