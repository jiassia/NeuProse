import type zh from './zh'

const labels = {
  heading: "Masukan untuk karya terbit Anda",
  description: "Komentar berasal dari karya yang dipilih pada akun pemilik rahasia akses. Komentar dapat menjadi rujukan untuk draf ini.",
  list: "Baca karya terbit saya",
  comments: "Baca komentar",
  clear: "Cabut akses",
  partial: "Platform tidak memberikan halaman berikutnya yang valid.",
  emptyWorks: "Tidak ada karya yang memenuhi syarat.",
  emptyComments: "Halaman ini tidak memuat komentar.",
} satisfies Record<keyof typeof zh, string>

export default labels
