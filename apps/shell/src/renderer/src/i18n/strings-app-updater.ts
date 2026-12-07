import { createI18n, type Lang, type Params } from '@neuprose/i18n'
import zh from './app-updater/zh'
import zhTW from './app-updater/zh-TW'
import en from './app-updater/en'
import ja from './app-updater/ja'
import ko from './app-updater/ko'
import fr from './app-updater/fr'
import de from './app-updater/de'
import es from './app-updater/es'
import th from './app-updater/th'
import id from './app-updater/id'
import ru from './app-updater/ru'
import ar from './app-updater/ar'
import pt from './app-updater/pt'
import it from './app-updater/it'
import pl from './app-updater/pl'
import cs from './app-updater/cs'
import nl from './app-updater/nl'
import ms from './app-updater/ms'
import he from './app-updater/he'
import hi from './app-updater/hi'
import vi from './app-updater/vi'
import tr from './app-updater/tr'

export const appUpdaterLabels = {
  zh, 'zh-TW': zhTW, en, ja, ko, fr, de, es, th, id, ru, ar, pt, it, pl, cs, nl, ms, he, hi, vi, tr,
} satisfies Record<Lang, typeof zh>

export type AppUpdaterKey = keyof typeof zh

const translate = createI18n(appUpdaterLabels)

export function tUpdater(lang: Lang, key: AppUpdaterKey, params?: Params): string {
  return translate(lang, key, params)
}
