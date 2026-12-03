import { createI18n, defineStrings } from '@neuprose/i18n'
import { zh } from './panel/zh'
import { en } from './panel/en'
import { ja } from './panel/ja'
import { ko } from './panel/ko'
import { fr } from './panel/fr'
import { de } from './panel/de'
import { es } from './panel/es'
import { th } from './panel/th'
import { id } from './panel/id'
import { ru } from './panel/ru'
import { ar } from './panel/ar'
import { pt } from './panel/pt'
import { it } from './panel/it'
import { pl } from './panel/pl'
import { cs } from './panel/cs'
import { nl } from './panel/nl'
import { ms } from './panel/ms'
import { he } from './panel/he'
import { hi } from './panel/hi'
import { zhTW } from './panel/zh-TW'
import { vi } from './panel/vi'
import { tr } from './panel/tr'

export const v3PanelStrings = defineStrings({
  zh,
  en,
  ja,
  ko,
  fr,
  de,
  es,
  th,
  id,
  ru,
  ar,
  pt,
  it,
  pl,
  cs,
  nl,
  ms,
  he,
  hi,
  'zh-TW': zhTW,
  vi,
  tr,
})

export const tV3Panel = createI18n(v3PanelStrings)
