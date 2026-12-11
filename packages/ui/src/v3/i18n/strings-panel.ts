import { createI18n, defineStrings } from '@neuprose/i18n'
import { zh } from './panel/zh'
import { en } from './panel/en'
import { zhTW } from './panel/zh-TW'

export const v3PanelStrings = defineStrings({
  zh,
  en,
  'zh-TW': zhTW,
})

export const tV3Panel = createI18n(v3PanelStrings)
