import type zh from './zh'

const labels = {
  heading: "Yayımlanmış eserlerinizin yorumları",
  description: "Yorumlar erişim anahtarının sahibi olan hesaptaki seçili esere aittir. Bunları bu taslağa kaynak olarak ekleyebilirsiniz.",
  list: "Yayımlanmış eserlerimi oku",
  comments: "Yorumları oku",
  clear: "Erişimi iptal et",
  partial: "Platform geçerli bir sonraki sayfa vermedi.",
  emptyWorks: "Uygun eser bulunamadı.",
  emptyComments: "Bu sayfada yorum yok.",
} satisfies Record<keyof typeof zh, string>

export default labels
