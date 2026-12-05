import type zh from './zh'

const labels = {
  heading: "Ohlasy na vaše publikace",
  description: "Komentáře pocházejí z vybrané publikace na účtu vlastníka přístupového klíče. Můžete je přidat k návrhu jako podklad.",
  list: "Přečíst moje publikace",
  comments: "Přečíst komentáře",
  clear: "Odvolat přístup",
  partial: "Platforma neposkytla použitelnou další stránku.",
  emptyWorks: "Žádné vhodné publikace.",
  emptyComments: "Tato stránka neobsahuje komentáře.",
} satisfies Record<keyof typeof zh, string>

export default labels
