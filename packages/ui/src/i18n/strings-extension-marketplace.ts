import type { Lang } from '@neuprose/i18n'
import zh from './extension-marketplace/zh'
import zhTW from './extension-marketplace/zh-TW'
import en from './extension-marketplace/en'

export const marketplaceLabels: Record<Lang, typeof zh> = {
  zh,
  'zh-TW': zhTW,
  en,
}
