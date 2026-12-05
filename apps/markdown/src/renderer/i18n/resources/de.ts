import type zh from './zh'

export default {
  check: "Ressourcen prüfen",
  missing: "Datei fehlt",
  unchecked: "Ungeprüft",
  missingAnchor: "Überschriftenanker nicht gefunden",
  diagramError: "Diagramm konnte nicht dargestellt werden",
  checked: "Geprüft",
  partial: "Nur ein Teil wurde geprüft",
  busy: "Prüfung läuft…",
} satisfies Record<keyof typeof zh, string>
