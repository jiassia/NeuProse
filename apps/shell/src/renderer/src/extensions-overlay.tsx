import React from 'react'
import { createRoot } from 'react-dom/client'
import { installScreenTips, V2SpriteRoot } from '@neuprose/ui'
import { LocaleProvider } from './locale'
import { SettingsOverlay } from './SettingsOverlay'
import { loadShellAppearance } from './shell-appearance'
import '@neuprose/ui/tokens.css'
import '@neuprose/ui/v2-surface.css'
import '@neuprose/ui/screentip.css'
import '@neuprose/ui/dropdown.css'
import '@neuprose/ui/ai-model-picker.css'
import '@neuprose/ui/ai-usage.css'
import '@neuprose/ui/ai-skills.css'

installScreenTips()
document.body.classList.add(navigator.platform.toLowerCase().includes('mac') ? 'mac' : 'overlay-title-bar')

void loadShellAppearance().then((lang) => {
  createRoot(document.getElementById('root')!).render(
    <React.StrictMode>
      <LocaleProvider initial={lang}>
        <V2SpriteRoot />
        <SettingsOverlay />
      </LocaleProvider>
    </React.StrictMode>,
  )
}, () => window.aiOffice.closeSettingsOverlay())
