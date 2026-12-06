import { createI18n, type Lang, type Params } from '@neuprose/i18n'
import zh from './zhihu-account/zh'
import zhTW from './zhihu-account/zh-TW'
import en from './zhihu-account/en'
import ja from './zhihu-account/ja'
import ko from './zhihu-account/ko'
import fr from './zhihu-account/fr'
import de from './zhihu-account/de'
import es from './zhihu-account/es'
import th from './zhihu-account/th'
import id from './zhihu-account/id'
import ru from './zhihu-account/ru'
import ar from './zhihu-account/ar'
import pt from './zhihu-account/pt'
import it from './zhihu-account/it'
import pl from './zhihu-account/pl'
import cs from './zhihu-account/cs'
import nl from './zhihu-account/nl'
import ms from './zhihu-account/ms'
import he from './zhihu-account/he'
import hi from './zhihu-account/hi'
import vi from './zhihu-account/vi'
import tr from './zhihu-account/tr'
export const zhihuAccountLabels = {
  zh, 'zh-TW': zhTW, en, ja, ko, fr, de, es, th, id, ru, ar, pt, it, pl, cs, nl, ms, he, hi, vi, tr,
} satisfies Record<Lang, typeof zh>
export type ZhihuAccountKey = keyof typeof zh
const translate = createI18n(zhihuAccountLabels)
export function tZhihuAccount(lang: Lang, key: ZhihuAccountKey, params?: Params): string {
  return translate(lang, key, params)
}
