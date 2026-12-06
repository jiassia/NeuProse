import type zh from './zh'

const labels = {
  section: "Harici bilgi",
  enable: "Zhihu’yu etkinleştir",
  keyLink: "Erişim anahtarı al",
  docsLink: "Resmî belgeler",
  testHint: "Kotayı kontrol etmek ücretsizdir. Aramalar ve diğer istekler ücretli olabilir.",
  draftTest: "Girilen anahtarı sına",
  savedTest: "Kayıtlı kimlik bilgisini sına",
  sessionStorage: "Yalnızca bu oturumda. Yeniden başlattıktan sonra anahtarı girin.",
  systemStorage: "Sistem tarafından şifrelendi",
  refreshQuota: "Kotayı yenile",
  quota: "Bugünün ücretsiz kotası",
  unknown: "Bilinmiyor",
  off: "Devre dışı",
  pending: "Doğrulanmadı",
  connected: "Bağlı",
  unavailable: "Kullanılamıyor",
  restricted: "İzin yok",
  exhausted: "Kota tükendi",
  unsupported: "Bu sürümde yok",
  clockHint: "Erişim anahtarını ve sistem saatini denetleyin.",
  search: "Zhihu araması",
  answers: "Cevap alıntıları",
  questions: "Konuya göre sorular",
  webSearch: "Web araması",
  hotList: "Zhihu gündemi",
  creator: "İçeriklerim ve yorumlarım",
  zhida: "Zhihu Zhida",
  connection: "Bağlantı",
} satisfies Record<keyof typeof zh, string>

export default labels
