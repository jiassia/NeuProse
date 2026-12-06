import { createI18n, type Lang, type Params } from '@neuprose/i18n'
import zh from './onboarding/zh'
import zhTW from './onboarding/zh-TW'
import en from './onboarding/en'
import ja from './onboarding/ja'
import ko from './onboarding/ko'
import fr from './onboarding/fr'
import de from './onboarding/de'
import es from './onboarding/es'
import th from './onboarding/th'
import id from './onboarding/id'
import ru from './onboarding/ru'
import ar from './onboarding/ar'
import pt from './onboarding/pt'
import it from './onboarding/it'
import pl from './onboarding/pl'
import cs from './onboarding/cs'
import nl from './onboarding/nl'
import ms from './onboarding/ms'
import he from './onboarding/he'
import hi from './onboarding/hi'
import vi from './onboarding/vi'
import tr from './onboarding/tr'
export const onboardingLabels = {
  zh, 'zh-TW': zhTW, en, ja, ko, fr, de, es, th, id, ru, ar, pt, it, pl, cs, nl, ms, he, hi, vi, tr,
} satisfies Record<Lang, typeof zh>
export type OnboardingKey = keyof typeof zh
const translate = createI18n(onboardingLabels)
export function tOnboarding(lang: Lang, key: OnboardingKey, params?: Params): string {
  return translate(lang, key, params)
}
