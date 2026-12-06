import { createI18n, type Lang, type Params } from '@neuprose/i18n'
import zh from './home-studio/zh'
import zhTW from './home-studio/zh-TW'
import en from './home-studio/en'
import ja from './home-studio/ja'
import ko from './home-studio/ko'
import fr from './home-studio/fr'
import de from './home-studio/de'
import es from './home-studio/es'
import th from './home-studio/th'
import id from './home-studio/id'
import ru from './home-studio/ru'
import ar from './home-studio/ar'
import pt from './home-studio/pt'
import it from './home-studio/it'
import pl from './home-studio/pl'
import cs from './home-studio/cs'
import nl from './home-studio/nl'
import ms from './home-studio/ms'
import he from './home-studio/he'
import hi from './home-studio/hi'
import vi from './home-studio/vi'
import tr from './home-studio/tr'

export const homeStudioLabels = {
  zh, 'zh-TW': zhTW, en, ja, ko, fr, de, es, th, id, ru, ar, pt, it, pl, cs, nl, ms, he, hi, vi, tr,
} satisfies Record<Lang, typeof zh>

export type HomeStudioKey = keyof typeof zh

const translate = createI18n(homeStudioLabels)

export function tHome(lang: Lang, key: HomeStudioKey, params?: Params): string {
  return translate(lang, key, params)
}
