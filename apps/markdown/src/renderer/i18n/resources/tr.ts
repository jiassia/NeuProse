import type zh from './zh'

export default {
  check: "Kaynakları denetle",
  missing: "Dosya eksik",
  unchecked: "Denetlenmedi",
  missingAnchor: "Başlık bağlantısı bulunamadı",
  diagramError: "Diyagram oluşturulamadı",
  checked: "Denetlenen",
  partial: "Belgenin yalnızca bir bölümü denetlendi",
  busy: "Denetleniyor…",
} satisfies Record<keyof typeof zh, string>
