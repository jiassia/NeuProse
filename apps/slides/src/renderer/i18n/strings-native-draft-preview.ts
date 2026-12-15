import { defineStrings } from '@neuprose/i18n'
import { zh } from './native-draft-preview/zh'
import { zhTW } from './native-draft-preview/zh-TW'
import { en } from './native-draft-preview/en'

export const nativeDraftPreviewStrings = defineStrings({ zh, 'zh-TW': zhTW, en })
