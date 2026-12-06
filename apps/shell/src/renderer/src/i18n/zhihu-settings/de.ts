import type zh from './zh'

const labels = {
  section: "Externe Wissensdienste",
  enable: "Zhihu aktivieren",
  keyLink: "Zugriffsschlüssel abrufen",
  docsLink: "Offizielle Dokumentation",
  testHint: "Die Kontingentabfrage ist kostenlos. Suchanfragen und andere Aufrufe können kostenpflichtig sein.",
  draftTest: "Eingabe testen",
  savedTest: "Gespeicherten Schlüssel testen",
  sessionStorage: "Nur für diese Sitzung. Nach einem Neustart erneut eingeben.",
  systemStorage: "Vom System verschlüsselt",
  refreshQuota: "Kontingent aktualisieren",
  quota: "Kostenloses Tageskontingent",
  unknown: "Unbekannt",
  off: "Deaktiviert",
  pending: "Nicht geprüft",
  connected: "Verbunden",
  unavailable: "Nicht verfügbar",
  restricted: "Kein Zugriff",
  exhausted: "Kontingent erschöpft",
  unsupported: "In dieser Version nicht verfügbar",
  clockHint: "Zugriffsschlüssel und Systemuhr prüfen.",
  search: "Zhihu-Suche",
  answers: "Antwortauszüge",
  questions: "Fragen nach Thema",
  webSearch: "Websuche",
  hotList: "Zhihu-Trends",
  creator: "Eigene Inhalte und Kommentare",
  zhida: "Zhihu Zhida",
  connection: "Verbindung",
} satisfies Record<keyof typeof zh, string>

export default labels
