import { LocaleService, LocaleType, mergeLocales, type ILocales } from '@univerjs/core'
import type { Lang } from '@neuprose/i18n'

import { translateFor } from './i18n/locale'
import type { UniverRuntime } from './univer-state'

type LocalePack = Record<string, unknown>

const UNIVER_LOCALES: Record<
  string,
  { type: LocaleType; load(): Promise<{ default: LocalePack }[]> }
> = {
  zh: {
    type: LocaleType.ZH_CN,
    load: () =>
      Promise.all([
        import('@univerjs/preset-sheets-core/locales/zh-CN'),
        import('@univerjs/preset-sheets-conditional-formatting/locales/zh-CN'),
        import('@univerjs/preset-sheets-data-validation/locales/zh-CN'),
        import('@univerjs/preset-sheets-drawing/locales/zh-CN'),
        import('@univerjs/preset-sheets-filter/locales/zh-CN'),
        import('@univerjs/preset-sheets-find-replace/locales/zh-CN'),
        import('@univerjs/preset-sheets-note/locales/zh-CN'),
        import('@univerjs/preset-sheets-sort/locales/zh-CN'),
        import('@univerjs/preset-sheets-table/locales/zh-CN'),
      ]),
  },
  'zh-TW': {
    type: LocaleType.ZH_TW,
    load: () =>
      Promise.all([
        import('@univerjs/preset-sheets-core/locales/zh-TW'),
        import('@univerjs/preset-sheets-conditional-formatting/locales/zh-TW'),
        import('@univerjs/preset-sheets-data-validation/locales/zh-TW'),
        import('@univerjs/preset-sheets-drawing/locales/zh-TW'),
        import('@univerjs/preset-sheets-filter/locales/zh-TW'),
        import('@univerjs/preset-sheets-find-replace/locales/zh-TW'),
        import('@univerjs/preset-sheets-note/locales/zh-TW'),
        import('@univerjs/preset-sheets-sort/locales/zh-TW'),
        import('@univerjs/preset-sheets-table/locales/zh-TW'),
      ]),
  },
}

const NUMBER_AS_TEXT_MESSAGE =
  'The value in this cell is stored as text — it will not be treated as a number in formulas.'

export function numberAsTextAlertLocale(pack: LocalePack): LocalePack {
  const ns = (name: string) => (pack[name] ?? {}) as Record<string, unknown>
  const info = (name: string) => (ns(name).info ?? {}) as Record<string, string>
  const title = info('sheets-numfmt-ui').forceStringInfo ?? 'Number stored as text'
  const patched = (name: string) => ({
    ...ns(name),
    info: { ...info(name), error: title, forceStringInfo: NUMBER_AS_TEXT_MESSAGE },
  })
  return { 'sheets-ui': patched('sheets-ui'), 'sheets-numfmt-ui': patched('sheets-numfmt-ui') }
}

export function insertRowsBelowLocale(pack: LocalePack): LocalePack {
  const sheetsUi = (pack['sheets-ui'] ?? {}) as Record<string, unknown>
  const rightClick = (sheetsUi.rightClick ?? {}) as Record<string, string>
  if (rightClick.insertRowsAfterSuffix !== 'rows after') return { 'sheets-ui': sheetsUi }
  return {
    'sheets-ui': {
      ...sheetsUi,
      rightClick: { ...rightClick, insertRowsAfterSuffix: 'rows below' },
    },
  }
}

export function hideFromAiLocale(pack: LocalePack, lang: Lang): LocalePack {
  const label = translateFor(UNIVER_LOCALES[lang] ? lang : 'en')('redactMenuLabel')
  const sheetsUi = (pack['sheets-ui'] ?? {}) as Record<string, unknown>
  const rightClick = (sheetsUi.rightClick ?? {}) as Record<string, string>
  return {
    'sheets-ui': {
      ...sheetsUi,
      rightClick: { ...rightClick, hideSelectionFromAi: label },
    },
  }
}

export function univerLocaleFor(lang: string): LocaleType | null {
  return UNIVER_LOCALES[lang]?.type ?? null
}

const activeLocaleChange = new WeakMap<UniverRuntime, object>()

export async function applyUniverLocale(runtime: UniverRuntime, lang: Lang): Promise<void> {
  const change = {}
  activeLocaleChange.set(runtime, change)
  const localeService = runtime.univer.__getInjector().get(LocaleService)
  if (lang === 'en') {
    localeService.setLocale(LocaleType.EN_US)
    return
  }
  const entry = UNIVER_LOCALES[lang]
  if (!entry) return
  const packs = (await entry.load()).map((mod) => mod.default)
  if (activeLocaleChange.get(runtime) !== change) return
  const merged = mergeLocales(...packs) as LocalePack
  Object.assign(merged, numberAsTextAlertLocale(merged))
  Object.assign(merged, insertRowsBelowLocale(merged))
  Object.assign(merged, hideFromAiLocale(merged, lang))
  localeService.load({ [entry.type]: merged } as unknown as ILocales)
  localeService.setLocale(entry.type)
}
