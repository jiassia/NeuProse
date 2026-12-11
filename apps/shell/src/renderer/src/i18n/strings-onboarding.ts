import { createI18n, type Lang, type Params } from '@neuprose/i18n'
import zh from './onboarding/zh'
import zhTW from './onboarding/zh-TW'
import en from './onboarding/en'
export const onboardingLabels = {
  zh, 'zh-TW': zhTW, en,
} satisfies Record<Lang, typeof zh>
export type OnboardingKey = keyof typeof zh
const translate = createI18n(onboardingLabels)
export function tOnboarding(lang: Lang, key: OnboardingKey, params?: Params): string {
  return translate(lang, key, params)
}
