import { aiStrings } from './strings-ai'
import { appStrings } from './strings-app'
import { dialogStrings } from './strings-dialogs'

const insertIntoChat = { insertIntoChat: 'Insert into chat' }

export const strings = {
  zh: { insertIntoChat: '插入到对话', ...appStrings.zh, ...dialogStrings.zh, ...aiStrings.zh },
  en: { ...insertIntoChat, ...appStrings.en, ...dialogStrings.en, ...aiStrings.en },
  ja: { ...insertIntoChat, ...appStrings.ja, ...dialogStrings.ja, ...aiStrings.ja },
  ko: { ...insertIntoChat, ...appStrings.ko, ...dialogStrings.ko, ...aiStrings.ko },
  fr: { ...insertIntoChat, ...appStrings.fr, ...dialogStrings.fr, ...aiStrings.fr },
  de: { ...insertIntoChat, ...appStrings.de, ...dialogStrings.de, ...aiStrings.de },
  es: { ...insertIntoChat, ...appStrings.es, ...dialogStrings.es, ...aiStrings.es },
  th: { ...insertIntoChat, ...appStrings.th, ...dialogStrings.th, ...aiStrings.th },
  id: { ...insertIntoChat, ...appStrings.id, ...dialogStrings.id, ...aiStrings.id },
  ru: { ...insertIntoChat, ...appStrings.ru, ...dialogStrings.ru, ...aiStrings.ru },
  ar: { ...insertIntoChat, ...appStrings.ar, ...dialogStrings.ar, ...aiStrings.ar },
  pt: { ...insertIntoChat, ...appStrings.pt, ...dialogStrings.pt, ...aiStrings.pt },
  it: { ...insertIntoChat, ...appStrings.it, ...dialogStrings.it, ...aiStrings.it },
  pl: { ...insertIntoChat, ...appStrings.pl, ...dialogStrings.pl, ...aiStrings.pl },
  cs: { ...insertIntoChat, ...appStrings.cs, ...dialogStrings.cs, ...aiStrings.cs },
  nl: { ...insertIntoChat, ...appStrings.nl, ...dialogStrings.nl, ...aiStrings.nl },
  ms: { ...insertIntoChat, ...appStrings.ms, ...dialogStrings.ms, ...aiStrings.ms },
  he: { ...insertIntoChat, ...appStrings.he, ...dialogStrings.he, ...aiStrings.he },
  hi: { ...insertIntoChat, ...appStrings.hi, ...dialogStrings.hi, ...aiStrings.hi },

  vi: { ...insertIntoChat, ...appStrings.vi, ...dialogStrings.vi, ...aiStrings.vi },
  tr: { ...insertIntoChat, ...appStrings.tr, ...dialogStrings.tr, ...aiStrings.tr },
  'zh-TW': { insertIntoChat: '插入到對話', ...appStrings['zh-TW'], ...dialogStrings['zh-TW'], ...aiStrings['zh-TW'] },
}
