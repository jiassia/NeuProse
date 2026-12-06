import type zh from './zh'

const labels = {
  section: "Externe kennis",
  enable: "Zhihu inschakelen",
  keyLink: "Een toegangssleutel ophalen",
  docsLink: "Officiële documentatie",
  testHint: "Quota controleren is gratis. Zoekopdrachten en andere aanvragen kunnen kosten meebrengen.",
  draftTest: "Ingevoerde sleutel testen",
  savedTest: "Opgeslagen sleutel testen",
  sessionStorage: "Alleen deze sessie. Voer de sleutel opnieuw in na een herstart.",
  systemStorage: "Versleuteld door het systeem",
  refreshQuota: "Quotum vernieuwen",
  quota: "Gratis quotum van vandaag",
  unknown: "Onbekend",
  off: "Uitgeschakeld",
  pending: "Niet geverifieerd",
  connected: "Verbonden",
  unavailable: "Niet beschikbaar",
  restricted: "Geen toegang",
  exhausted: "Quotum opgebruikt",
  unsupported: "Niet beschikbaar in deze versie",
  clockHint: "Controleer de toegangssleutel en de systeemklok.",
  search: "Zoeken op Zhihu",
  answers: "Fragmenten van antwoorden",
  questions: "Vragen per onderwerp",
  webSearch: "Zoeken op internet",
  hotList: "Trends op Zhihu",
  creator: "Mijn inhoud en reacties",
  zhida: "Zhihu Zhida",
  connection: "Verbinding",
} satisfies Record<keyof typeof zh, string>

export default labels
