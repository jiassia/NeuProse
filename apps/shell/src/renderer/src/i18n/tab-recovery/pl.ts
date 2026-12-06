import type zh from './zh'

const labels = {
  crashed: "Edytor w tej karcie nieoczekiwanie się zatrzymał",
  loadFailed: "Nie udało się wczytać tej karty",
  stalled: "Ta karta wczytuje się dłużej niż zwykle",
  hint: "Zwykle pomaga ponowne wczytanie.",
  stalledHint: "Możesz poczekać lub wczytać ponownie.",
  reload: "Wczytaj ponownie",
  close: "Zamknij kartę",
} satisfies Record<keyof typeof zh, string>

export default labels
