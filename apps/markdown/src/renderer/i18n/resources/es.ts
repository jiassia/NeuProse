import type zh from './zh'

export default {
  check: "Comprobar recursos",
  missing: "Falta el archivo",
  unchecked: "Sin comprobar",
  missingAnchor: "No se encontró el ancla del título",
  diagramError: "Error al representar el diagrama",
  checked: "Comprobados",
  partial: "Comprobación parcial",
  busy: "Comprobando…",
} satisfies Record<keyof typeof zh, string>
