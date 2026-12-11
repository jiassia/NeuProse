import type { Lang } from '@neuprose/i18n'
import zh from './resources/zh'
import en from './resources/en'
import zhTW from './resources/zh-TW'

export const resourceStrings = { zh, en, 'zh-TW': zhTW,                    } satisfies Record<Lang, Record<keyof typeof zh, string>>
