import { flushSync } from 'react-dom'
import { createRoot } from 'react-dom/client'
import { htmlDir, htmlLang, type Lang } from '@neuprose/i18n'
import { App } from './App'
import { RootErrorBoundary } from './root-error-boundary'
import { setAuthorName } from './author-name'
import { LocaleProvider, setModuleLang } from './i18n/locale'
import type { DocTheme, UiTheme } from '../shared/ipc'
import '@neuprose/ui/tokens.css'
import '@neuprose/ui/screentip.css'
import '@neuprose/ui/ai-model-picker.css'
import '@neuprose/ui/ai-queue-strip.css'
import '@neuprose/ui/ai-usage.css'
import '@neuprose/ui/ai-skills.css'
import '@neuprose/ui/ai-review.css'
import '@neuprose/ui/color-picker.css'
import '@neuprose/ui/dropdown.css'
import '@neuprose/ui/ribbon-collapse.css'
import '@neuprose/ui/markdown.css'
import '@neuprose/ui/ai-panel-prefs.css'
import '@neuprose/ui/ai-scope-quote.css'
import '@neuprose/ui/image-viewer.css'
import './styles.css'
import '@neuprose/ui/v2-surface.css'
import '@neuprose/ui/ribbon-v2.css'
import './v2-docs.css'
import './docs-studio.css'
import './fonts/fonts.css'
import { applyAiPanelPrefs, installScreenTips, V2SpriteRoot } from '@neuprose/ui'
import { setAltChunkHtmlConverter } from '@neuprose/docx-engine'

installScreenTips()
if (window.desktop?.convertAltChunkHtml) {
  setAltChunkHtmlConverter((html) => window.desktop.convertAltChunkHtml(html))
}

function applyTheme(theme: UiTheme): void {
  if (theme === 'system') document.documentElement.removeAttribute('data-theme')
  else document.documentElement.setAttribute('data-theme', theme)
}

function applyDocumentTheme(theme: DocTheme): void {

  if (theme === 'follow') document.documentElement.removeAttribute('data-doc-theme')
  else document.documentElement.setAttribute('data-doc-theme', theme)
}

async function bootstrap(): Promise<void> {
  let lang: Lang = 'zh'
  let theme: UiTheme = 'system'
  let docTheme: DocTheme = 'follow'
  try {

    const [resolvedLang, resolvedTheme, resolvedDocTheme, panelPrefs, authorName] = await Promise.all([
      window.desktop.getLanguage().catch(() => 'zh' as const),
      window.desktop.getTheme().catch(() => 'system' as const),
      window.desktop.getDocumentTheme?.().catch(() => 'follow' as const),
      window.desktop?.getAiPanelPrefs?.().catch(() => undefined),
      window.desktop?.getAuthorName?.().catch(() => undefined),
    ])
    lang = resolvedLang
    theme = resolvedTheme
    docTheme = resolvedDocTheme
    if (panelPrefs) applyAiPanelPrefs(panelPrefs)
    if (authorName) setAuthorName(authorName)
  } catch {

  }
  setModuleLang(lang)
  document.documentElement.lang = htmlLang(lang)
  document.documentElement.dir = htmlDir(lang)
  applyTheme(theme)
  applyDocumentTheme(docTheme ?? 'follow')
  window.desktop?.onThemeChanged(applyTheme)
  window.desktop?.onDocumentThemeChanged?.(applyDocumentTheme)
  window.desktop?.onAiPanelPrefsChanged?.(applyAiPanelPrefs)
  window.desktop?.onAuthorNameChanged?.(setAuthorName)
  const root = createRoot(document.getElementById('root')!)
  flushSync(() =>
    root.render(
      <LocaleProvider initial={lang}>
        <V2SpriteRoot />
        <RootErrorBoundary>
          <App />
        </RootErrorBoundary>
      </LocaleProvider>,
    ),
  )
}

void bootstrap()
