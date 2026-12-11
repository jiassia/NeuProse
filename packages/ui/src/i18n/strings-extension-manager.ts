import type { Lang } from '@neuprose/i18n'
import { ar } from './extension-manager/ar'
import { en } from './extension-manager/en'
import { he } from './extension-manager/he'
import { zh, type ExtensionManagerCopy } from './extension-manager/zh'
import { zhTW } from './extension-manager/zh-TW'
import { marketplaceLabels } from './strings-extension-marketplace'

export type AiV3ExtensionsLabels = ExtensionManagerCopy & { refresh: string }

const copy: Partial<Record<Lang, ExtensionManagerCopy>> = { ar, en, he, zh, 'zh-TW': zhTW }

export function extensionManagerLabels(lang: Lang): AiV3ExtensionsLabels {
  return {
    ...(copy[lang] ?? en),
    refresh: marketplaceLabels[lang].refresh,
  }
}

export function extensionManagerTitle(lang: Lang): string {
  return (copy[lang] ?? en).title
}
