import { createI18n, type Lang, type Params } from '@neuprose/i18n'
import zh from './app-updater/zh'
import zhTW from './app-updater/zh-TW'
import en from './app-updater/en'

export const appUpdaterLabels = {
  zh, 'zh-TW': zhTW, en,
} satisfies Record<Lang, typeof zh>

export type AppUpdaterKey = keyof typeof zh

const translate = createI18n(appUpdaterLabels)

export function tUpdater(lang: Lang, key: AppUpdaterKey, params?: Params): string {
  return translate(lang, key, params)
}
