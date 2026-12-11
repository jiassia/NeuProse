import { aiStrings } from './strings-ai'
import { appStrings } from './strings-app'
import { dialogStrings } from './strings-dialogs'

const insertIntoChat = { insertIntoChat: 'Insert into chat' }

export const strings = {
  zh: { insertIntoChat: '插入到对话', ...appStrings.zh, ...dialogStrings.zh, ...aiStrings.zh },
  en: { ...insertIntoChat, ...appStrings.en, ...dialogStrings.en, ...aiStrings.en },

  'zh-TW': { insertIntoChat: '插入到對話', ...appStrings['zh-TW'], ...dialogStrings['zh-TW'], ...aiStrings['zh-TW'] },
}
