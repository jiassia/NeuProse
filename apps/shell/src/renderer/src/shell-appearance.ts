import { htmlDir, htmlLang } from '@neuprose/i18n'

export async function loadShellAppearance() {
  const [lang, theme] = await Promise.all([
    window.aiOffice.getLanguage(),
    window.aiOffice.getTheme().catch(() => 'system' as const),
  ])
  document.documentElement.lang = htmlLang(lang)
  document.documentElement.dir = htmlDir(lang)

  if (theme !== 'system') document.documentElement.setAttribute('data-theme', theme)
  window.aiOffice.onThemeChanged((next) => {
    if (next === 'system') document.documentElement.removeAttribute('data-theme')
    else document.documentElement.setAttribute('data-theme', next)
  })
  return lang
}
