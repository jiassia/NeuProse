import type zh from './zh'

export default {
  check: "Periksa sumber daya",
  missing: "Berkas tidak ditemukan",
  unchecked: "Belum diperiksa",
  missingAnchor: "Jangkar judul tidak ditemukan",
  diagramError: "Diagram gagal ditampilkan",
  checked: "Diperiksa",
  partial: "Hanya sebagian dokumen diperiksa",
  busy: "Memeriksa…",
} satisfies Record<keyof typeof zh, string>
