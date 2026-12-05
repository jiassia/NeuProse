import type zh from './zh'

export default {
  check: "Semak sumber",
  missing: "Fail tiada",
  unchecked: "Belum disemak",
  missingAnchor: "Pautan tajuk tidak ditemui",
  diagramError: "Gagal memaparkan rajah",
  checked: "Telah disemak",
  partial: "Hanya sebahagian dokumen disemak",
  busy: "Menyemak…",
} satisfies Record<keyof typeof zh, string>
