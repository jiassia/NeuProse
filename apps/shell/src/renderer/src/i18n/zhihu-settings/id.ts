import type zh from './zh'

const labels = {
  section: "Pengetahuan eksternal",
  enable: "Aktifkan Zhihu",
  keyLink: "Dapatkan rahasia akses",
  docsLink: "Dokumentasi resmi",
  testHint: "Pemeriksaan kuota gratis. Pencarian dan permintaan lain dapat dikenakan biaya.",
  draftTest: "Uji rahasia yang dimasukkan",
  savedTest: "Uji kredensial tersimpan",
  sessionStorage: "Hanya sesi ini. Masukkan lagi setelah memulai ulang.",
  systemStorage: "Dienkripsi oleh sistem",
  refreshQuota: "Muat ulang kuota",
  quota: "Kuota gratis hari ini",
  unknown: "Tidak diketahui",
  off: "Dinonaktifkan",
  pending: "Belum diverifikasi",
  connected: "Terhubung",
  unavailable: "Tidak tersedia",
  restricted: "Izin ditolak",
  exhausted: "Kuota habis",
  unsupported: "Tidak ada di versi ini",
  clockHint: "Periksa rahasia akses dan jam sistem.",
  search: "Pencarian Zhihu",
  answers: "Kutipan jawaban",
  questions: "Pertanyaan menurut topik",
  webSearch: "Pencarian web",
  hotList: "Tren Zhihu",
  creator: "Konten dan komentar saya",
  zhida: "Zhihu Zhida",
  connection: "Koneksi",
} satisfies Record<keyof typeof zh, string>

export default labels
