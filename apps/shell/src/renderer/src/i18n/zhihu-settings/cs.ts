import type zh from './zh'

const labels = {
  section: "Externí znalosti",
  enable: "Zapnout Zhihu",
  keyLink: "Získat přístupový klíč",
  docsLink: "Oficiální dokumentace",
  testHint: "Kontrola kvóty je zdarma. Hledání a další požadavky mohou být zpoplatněny.",
  draftTest: "Otestovat zadaný klíč",
  savedTest: "Otestovat uložený klíč",
  sessionStorage: "Pouze pro tuto relaci. Po restartu zadejte klíč znovu.",
  systemStorage: "Zašifrováno systémem",
  refreshQuota: "Obnovit kvótu",
  quota: "Dnešní bezplatná kvóta",
  unknown: "Neznámé",
  off: "Vypnuto",
  pending: "Neověřeno",
  connected: "Připojeno",
  unavailable: "Nedostupné",
  restricted: "Bez oprávnění",
  exhausted: "Kvóta vyčerpána",
  unsupported: "V této verzi nedostupné",
  clockHint: "Zkontrolujte přístupový klíč a systémový čas.",
  search: "Hledání na Zhihu",
  answers: "Výňatky z odpovědí",
  questions: "Otázky podle tématu",
  webSearch: "Hledání na webu",
  hotList: "Trendy Zhihu",
  creator: "Můj obsah a komentáře",
  zhida: "Zhihu Zhida",
  connection: "Připojení",
} satisfies Record<keyof typeof zh, string>

export default labels
