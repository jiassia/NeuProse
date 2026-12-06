import type zh from './zh'

const labels = {
  crashed: "Editor di tab ini berhenti tiba-tiba",
  loadFailed: "Tab ini gagal dimuat",
  stalled: "Tab ini dimuat lebih lama dari biasanya",
  hint: "Memuat ulang biasanya memperbaikinya.",
  stalledHint: "Anda bisa menunggu atau memuat ulang.",
  reload: "Muat ulang",
  close: "Tutup tab",
} satisfies Record<keyof typeof zh, string>

export default labels
