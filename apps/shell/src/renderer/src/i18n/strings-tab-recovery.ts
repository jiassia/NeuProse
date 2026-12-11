import type { Lang } from '@neuprose/i18n'
import zh from './tab-recovery/zh'
import zhTW from './tab-recovery/zh-TW'
import en from './tab-recovery/en'

export const tabRecoveryLabels = {
  zh, 'zh-TW': zhTW, en,
} satisfies Record<Lang, typeof zh>
