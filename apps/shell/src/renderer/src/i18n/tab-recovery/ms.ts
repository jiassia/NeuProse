import type zh from './zh'

const labels = {
  crashed: "Editor dalam tab ini berhenti secara tiba-tiba",
  loadFailed: "Tab ini gagal dimuatkan",
  stalled: "Tab ini mengambil masa lebih lama untuk dimuatkan",
  hint: "Muat semula biasanya menyelesaikannya.",
  stalledHint: "Anda boleh menunggu atau muat semula.",
  reload: "Muat semula",
  close: "Tutup tab",
} satisfies Record<keyof typeof zh, string>

export default labels
