import type zh from './zh'

const labels = {
  crashed: "L'editor di questa scheda si è interrotto inaspettatamente",
  loadFailed: "Impossibile caricare questa scheda",
  stalled: "Questa scheda impiega più del solito a caricarsi",
  hint: "Di solito basta ricaricare.",
  stalledHint: "Puoi attendere o ricaricare.",
  reload: "Ricarica",
  close: "Chiudi scheda",
} satisfies Record<keyof typeof zh, string>

export default labels
