import type zh from './zh'

export default {
  check: "Sprawdź zasoby",
  missing: "Brak pliku",
  unchecked: "Niesprawdzone",
  missingAnchor: "Nie znaleziono kotwicy nagłówka",
  diagramError: "Nie udało się wyświetlić diagramu",
  checked: "Sprawdzone",
  partial: "Sprawdzono część dokumentu",
  busy: "Sprawdzanie…",
} satisfies Record<keyof typeof zh, string>
