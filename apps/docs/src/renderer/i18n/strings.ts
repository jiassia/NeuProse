import { aiStrings } from './strings-ai'
import { appStrings } from './strings-app'
import { editorStrings } from './strings-editor'
import { ribbonStrings } from './strings-ribbon'
import { tableStrings } from './strings-table'
import { zoteroStrings } from './strings-zotero'

export const strings = {
  zh: {
    ...appStrings.zh,
    ...ribbonStrings.zh,
    ...tableStrings.zh,
    ...editorStrings.zh,
    ...aiStrings.zh,
    ...zoteroStrings.zh,
  },
  en: {
    ...appStrings.en,
    ...ribbonStrings.en,
    ...tableStrings.en,
    ...editorStrings.en,
    ...aiStrings.en,
    ...zoteroStrings.en,
  },

  'zh-TW': {
    ...appStrings['zh-TW'],
    ...ribbonStrings['zh-TW'],
    ...tableStrings['zh-TW'],
    ...editorStrings['zh-TW'],
    ...aiStrings['zh-TW'],
    ...zoteroStrings['zh-TW'],
  },
}
