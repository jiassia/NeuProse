import type zh from './zh'

export default {
  check: "Zkontrolovat zdroje",
  missing: "Chybějící soubor",
  unchecked: "Neověřeno",
  missingAnchor: "Kotva nadpisu nebyla nalezena",
  diagramError: "Vykreslení diagramu selhalo",
  checked: "Zkontrolováno",
  partial: "Zkontrolována pouze část dokumentu",
  busy: "Kontrola…",
} satisfies Record<keyof typeof zh, string>
