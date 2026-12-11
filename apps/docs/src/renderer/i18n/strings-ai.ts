import { defineStrings } from '@neuprose/i18n'
import { zh } from './ai/zh'
import { en } from './ai/en'
import { zhTW } from './ai/zh-TW'

export const aiStrings = defineStrings({
  zh,
  en,
  'zh-TW': zhTW,
})
