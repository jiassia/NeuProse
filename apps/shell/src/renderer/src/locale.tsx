import { createContext, useCallback, useContext, useEffect, useMemo, useState } from 'react'
import type { ReactNode } from 'react'
import { createI18n, htmlDir, htmlLang, type Lang, type Params } from '@neuprose/i18n'
import { strings } from './strings'

const translate = createI18n(strings)

export type StringKey = keyof typeof strings.zh
export type TFunc = (key: StringKey, params?: Params) => string

interface LocaleValue {
  lang: Lang
  setLang: (lang: Lang) => void
}

const LocaleContext = createContext<LocaleValue>({ lang: 'zh', setLang: () => {} })

export function LocaleProvider({ initial, children }: { initial: Lang; children: ReactNode }) {
  const [lang, setLangState] = useState<Lang>(initial)
  const applyLanguage = useCallback((next: Lang) => {
    setLangState(next)
    document.documentElement.lang = htmlLang(next)
    document.documentElement.dir = htmlDir(next)
  }, [])
  useEffect(() => window.aiOffice.onLanguageChanged?.(applyLanguage), [applyLanguage])
  const value = useMemo<LocaleValue>(
    () => ({
      lang,
      setLang: (next) => {

        window.aiOffice.setLanguage(next).then(
          () => applyLanguage(next),
          (err: unknown) => console.warn('language not saved', err),
        )
      },
    }),
    [applyLanguage, lang],
  )
  return <LocaleContext.Provider value={value}>{children}</LocaleContext.Provider>
}

export interface I18n {
  lang: Lang
  setLang: (lang: Lang) => void
  t: TFunc

  dateLocale: string
}

const DATE_LOCALES: Record<Lang, string> = {
  zh: 'zh-CN',
  en: 'en-US',
  'zh-TW': 'zh-TW',
}

export function useI18n(): I18n {
  const { lang, setLang } = useContext(LocaleContext)
  return {
    lang,
    setLang,
    t: (key, params) => translate(lang, key, params),
    dateLocale: DATE_LOCALES[lang],
  }
}
