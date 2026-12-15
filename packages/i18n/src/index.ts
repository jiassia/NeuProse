export const LANGS = ['zh', 'zh-TW', 'en'] as const

export type Lang = (typeof LANGS)[number]

export function isLang(value: unknown): value is Lang {
  return typeof value === 'string' && (LANGS as readonly string[]).includes(value)
}

export function normalizeLang(raw: string | null | undefined): Lang {
  const value = raw?.trim().toLowerCase() ?? ''
  if (/^zh[-_]hans(?:[-_]|$)/.test(value)) return 'zh'
  if (/^zh(?:[-_][a-z0-9]+)*[-_](tw|hk|mo|hant)(?:[-_]|$)/.test(value)) return 'zh-TW'
  if (/^zh(?:[-_]|$)/.test(value)) return 'zh'
  return 'en'
}

const HTML_LANGS: Record<Lang, string> = { zh: 'zh-CN', 'zh-TW': 'zh-TW', en: 'en-US' }

export function htmlLang(lang: Lang): string {
  return HTML_LANGS[lang]
}

const UI_DIRECTION: Record<Lang, 'ltr' | 'rtl'> = { zh: 'ltr', 'zh-TW': 'ltr', en: 'ltr' }

export function isRtlLang(lang: string | undefined | null): boolean {
  return UI_DIRECTION[normalizeLang(lang)] === 'rtl'
}

export function htmlDir(lang: string | undefined | null): 'rtl' | 'ltr' {
  return isRtlLang(lang) ? 'rtl' : 'ltr'
}

const MAC_KEY_NAMES: Record<string, string> = {
  '⌫': 'Backspace',
  '⌦': 'Delete',
  '⏎': 'Enter',
  '↩': 'Enter',
  '␣': 'Space',
}

const HAS_MAC_SYMBOL = /[⌘⌃⌥⇧⌫⌦⏎↩␣]/
const CHORD = /([⌘⌃⌥⇧]+)(F\d{1,2}|[A-Za-z0-9±=`'\\,./;[\]\-←↑→↓⌫⌦⏎↩␣]|\+)?/g

function chordToWin(mods: string, key: string | undefined): string {
  const parts: string[] = []
  if (mods.includes('⌘') || mods.includes('⌃')) parts.push('Ctrl')
  if (mods.includes('⌥')) parts.push('Alt')
  if (mods.includes('⇧')) parts.push('Shift')
  if (key) parts.push(MAC_KEY_NAMES[key] ?? key)
  return parts.join('+')
}

export function macShortcutsToWin(text: string): string {
  if (!HAS_MAC_SYMBOL.test(text)) return text
  return text
    .replace(/⌘\/(?=\p{L}{2})/gu, '')
    .replace(CHORD, (_m, mods: string, key: string | undefined) =>
      key === '+' ? `${chordToWin(mods, undefined)}+` : chordToWin(mods, key),
    )
    .replace(/[⌫⌦⏎↩␣]/g, (glyph) => MAC_KEY_NAMES[glyph] ?? glyph)
}

const IS_MAC = (() => {
  const g = globalThis as {
    navigator?: { platform?: string }
    process?: { platform?: string }
  }
  if (g.navigator?.platform) return /mac/i.test(g.navigator.platform)
  return g.process?.platform === 'darwin'
})()

export const platformShortcuts: (text: string) => string = IS_MAC
  ? (text) => text
  : macShortcutsToWin

export type Params = Record<string, string | number>

export function format(template: string, params?: Params): string {
  if (!params) return template
  return template.replace(/\{(\w+)\}/g, (match, name: string) =>

    Object.hasOwn(params, name) && params[name] != null ? String(params[name]) : match,
  )
}

export type LangDicts<D extends Record<string, string>> = { zh: D } & {
  [L in Exclude<Lang, 'zh'>]: Record<keyof D, string>
}

export function defineStrings<D extends Record<string, string>>(dicts: LangDicts<D>): LangDicts<D> {
  return dicts
}

let uiLang: Lang = 'zh'
const langListeners = new Set<(lang: Lang) => void>()

export function getUiLang(): Lang {
  return uiLang
}

export function setUiLang(lang: Lang): void {
  if (lang === uiLang) return
  uiLang = lang
  for (const listener of langListeners) listener(lang)
}

export function onUiLangChange(listener: (lang: Lang) => void): () => void {
  langListeners.add(listener)
  return () => langListeners.delete(listener)
}

export function createI18n<D extends Record<string, string>>(dicts: LangDicts<D>) {
  return (lang: Lang, key: keyof D, params?: Params): string => {

    const text = dicts[lang]?.[key] ?? dicts.en[key] ?? dicts.zh[key] ?? String(key)
    return format(platformShortcuts(text), params)
  }
}

export * from './font-names'
export * from './common-ribbon'
