import { defineStrings } from '@neuprose/i18n'
import { zh } from './dialogs/zh'
import { en } from './dialogs/en'
import { zhTW } from './dialogs/zh-TW'

export const dialogStrings = defineStrings({
  zh,
  en,
  'zh-TW': zhTW,
})
