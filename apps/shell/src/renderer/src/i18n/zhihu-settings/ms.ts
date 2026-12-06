import type zh from './zh'

const labels = {
  section: "Pengetahuan luaran",
  enable: "Dayakan Zhihu",
  keyLink: "Dapatkan rahsia akses",
  docsLink: "Dokumentasi rasmi",
  testHint: "Semakan kuota adalah percuma. Carian dan permintaan lain mungkin dikenakan caj.",
  draftTest: "Uji rahsia yang dimasukkan",
  savedTest: "Uji kelayakan tersimpan",
  sessionStorage: "Untuk sesi ini sahaja. Masukkan rahsia semula selepas dimulakan semula.",
  systemStorage: "Disulitkan oleh sistem",
  refreshQuota: "Muat semula kuota",
  quota: "Kuota percuma hari ini",
  unknown: "Tidak diketahui",
  off: "Dinyahdayakan",
  pending: "Belum disahkan",
  connected: "Disambungkan",
  unavailable: "Tidak tersedia",
  restricted: "Tiada kebenaran",
  exhausted: "Kuota habis",
  unsupported: "Tiada dalam versi ini",
  clockHint: "Semak rahsia akses dan jam sistem.",
  search: "Carian Zhihu",
  answers: "Petikan jawapan",
  questions: "Soalan mengikut topik",
  webSearch: "Carian web",
  hotList: "Senarai hangat Zhihu",
  creator: "Kandungan dan komen saya",
  zhida: "Zhihu Zhida",
  connection: "Sambungan",
} satisfies Record<keyof typeof zh, string>

export default labels
