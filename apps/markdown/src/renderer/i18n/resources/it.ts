import type zh from './zh'

export default {
  check: "Verifica risorse",
  missing: "File mancante",
  unchecked: "Non verificato",
  missingAnchor: "Ancora del titolo non trovata",
  diagramError: "Rendering del diagramma non riuscito",
  checked: "Verificati",
  partial: "Verifica parziale",
  busy: "Verifica in corso…",
} satisfies Record<keyof typeof zh, string>
