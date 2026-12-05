import type zh from './zh'

export default {
  check: "Bronnen controleren",
  missing: "Bestand ontbreekt",
  unchecked: "Niet gecontroleerd",
  missingAnchor: "Kopanker niet gevonden",
  diagramError: "Diagram kan niet worden weergegeven",
  checked: "Gecontroleerd",
  partial: "Gedeeltelijk gecontroleerd",
  busy: "Bezig met controleren…",
} satisfies Record<keyof typeof zh, string>
