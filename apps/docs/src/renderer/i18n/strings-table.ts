import { defineStrings } from '@neuprose/i18n'
import { zh } from './table/zh'
import { en } from './table/en'
import { zhTW } from './table/zh-TW'

export const tableStrings = defineStrings({
  zh,
  en,
  'zh-TW': zhTW,
})
