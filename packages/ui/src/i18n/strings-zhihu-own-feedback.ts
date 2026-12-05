import zh from './zhihu-own-feedback/zh'
import zhTW from './zhihu-own-feedback/zh-TW'
import en from './zhihu-own-feedback/en'
import fr from './zhihu-own-feedback/fr'
import de from './zhihu-own-feedback/de'
import es from './zhihu-own-feedback/es'
import ja from './zhihu-own-feedback/ja'
import ko from './zhihu-own-feedback/ko'
import ru from './zhihu-own-feedback/ru'
import pt from './zhihu-own-feedback/pt'
import it from './zhihu-own-feedback/it'
import ar from './zhihu-own-feedback/ar'
import th from './zhihu-own-feedback/th'
import id from './zhihu-own-feedback/id'
import ms from './zhihu-own-feedback/ms'
import nl from './zhihu-own-feedback/nl'
import pl from './zhihu-own-feedback/pl'
import cs from './zhihu-own-feedback/cs'
import he from './zhihu-own-feedback/he'
import hi from './zhihu-own-feedback/hi'
import vi from './zhihu-own-feedback/vi'
import tr from './zhihu-own-feedback/tr'

const locales: Record<string, Record<keyof typeof zh, string>> = {
  zh, 'zh-TW': zhTW, en, fr, de, es, ja, ko, ru, pt, it, ar, th, id, ms, nl, pl, cs, he, hi, vi, tr
}

export function ownFeedbackLabels(lang: string) { return locales[lang] ?? en }
