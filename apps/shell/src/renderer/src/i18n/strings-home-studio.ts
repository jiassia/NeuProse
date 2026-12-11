import { createI18n, type Lang, type Params } from '@neuprose/i18n'
import zh from './home-studio/zh'
import zhTW from './home-studio/zh-TW'
import en from './home-studio/en'

export const homeStudioLabels = {
  zh, 'zh-TW': zhTW, en,
} satisfies Record<Lang, typeof zh>

export type HomeStudioKey = keyof typeof zh

const translate = createI18n(homeStudioLabels)

export function tHome(lang: Lang, key: HomeStudioKey, params?: Params): string {
  return translate(lang, key, params)
}
