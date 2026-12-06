import type zh from './zh'

const labels = {
  crashed: "El editor de esta pestaña se detuvo inesperadamente",
  loadFailed: "Esta pestaña no se pudo cargar",
  stalled: "Esta pestaña tarda más de lo habitual en cargar",
  hint: "Recargar suele solucionarlo.",
  stalledHint: "Puedes seguir esperando o recargar.",
  reload: "Recargar",
  close: "Cerrar pestaña",
} satisfies Record<keyof typeof zh, string>

export default labels
