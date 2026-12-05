import { ar } from './zhihu-writing/ar'
import { cs } from './zhihu-writing/cs'
import { de } from './zhihu-writing/de'
import { en } from './zhihu-writing/en'
import { es } from './zhihu-writing/es'
import { fr } from './zhihu-writing/fr'
import { he } from './zhihu-writing/he'
import { hi } from './zhihu-writing/hi'
import { id } from './zhihu-writing/id'
import { it } from './zhihu-writing/it'
import { ja } from './zhihu-writing/ja'
import { ko } from './zhihu-writing/ko'
import { ms } from './zhihu-writing/ms'
import { nl } from './zhihu-writing/nl'
import { pl } from './zhihu-writing/pl'
import { pt } from './zhihu-writing/pt'
import { ru } from './zhihu-writing/ru'
import { th } from './zhihu-writing/th'
import { tr } from './zhihu-writing/tr'
import { vi } from './zhihu-writing/vi'
import { zh } from './zhihu-writing/zh'
import { zhTW } from './zhihu-writing/zh-TW'

const locales: Record<string, Record<keyof typeof zh, string>> = {
  ar,
  cs,
  de,
  en,
  es,
  fr,
  he,
  hi,
  id,
  it,
  ja,
  ko,
  ms,
  nl,
  pl,
  pt,
  ru,
  th,
  tr,
  vi,
  zh,
  'zh-TW': zhTW,
}
export function writingLabels(lang: string) {
  return locales[lang] ?? en
}
