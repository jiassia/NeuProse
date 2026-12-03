import type { StringKey } from '../i18n/locale'

export const TRANSLATE_LANGS = [
  { code: 'en', key: 'English' },
  { code: 'zh', key: 'SimplifiedChinese' },
  { code: 'ja', key: 'Japanese' },
  { code: 'ko', key: 'Korean' },
  { code: 'fr', key: 'French' },
  { code: 'de', key: 'German' },
  { code: 'es', key: 'Spanish' },
  { code: 'th', key: 'Thai' },
  { code: 'id', key: 'Indonesian' },
  { code: 'ru', key: 'Russian' },
  { code: 'ar', key: 'Arabic' },
  { code: 'pt', key: 'Portuguese' },
  { code: 'it', key: 'Italian' },
  { code: 'pl', key: 'Polish' },
  { code: 'cs', key: 'Czech' },
  { code: 'nl', key: 'Dutch' },
  { code: 'ms', key: 'Malay' },
  { code: 'he', key: 'Hebrew' },
  { code: 'hi', key: 'Hindi' },
  { code: 'zh-TW', key: 'TraditionalChinese' },
  { code: 'vi', key: 'Vietnamese' },
  { code: 'tr', key: 'Turkish' },
] as const

export type TranslateLang = (typeof TRANSLATE_LANGS)[number]['code']

export function appLangKey(code: TranslateLang): StringKey {
  const entry = TRANSLATE_LANGS.find((l) => l.code === code)
  return `appLang${entry?.key ?? ''}` as StringKey
}

export function ribbonLangKey(code: TranslateLang): StringKey {
  const entry = TRANSLATE_LANGS.find((l) => l.code === code)
  return `ribbonLang${entry?.key ?? ''}` as StringKey
}
