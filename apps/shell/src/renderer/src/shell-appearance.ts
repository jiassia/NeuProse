import { applyChromeTheme } from '@neuprose/ui'
import { htmlDir, htmlLang } from '@neuprose/i18n'

export async function loadShellAppearance() {
  const [lang, theme] = await Promise.all([
    window.aiOffice.getLanguage(),
    window.aiOffice.getTheme().catch(() => 'system' as const),
  ])
  document.documentElement.lang = htmlLang(lang)
  document.documentElement.dir = htmlDir(lang)

  applyChromeTheme(theme)
  window.aiOffice.onThemeChanged(applyChromeTheme)
  return lang
}
