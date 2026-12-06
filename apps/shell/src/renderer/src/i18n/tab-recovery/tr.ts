import type zh from './zh'

const labels = {
  crashed: "Bu sekmedeki düzenleyici beklenmedik şekilde durdu",
  loadFailed: "Bu sekme yüklenemedi",
  stalled: "Bu sekmenin yüklenmesi her zamankinden uzun sürüyor",
  hint: "Yeniden yüklemek genellikle sorunu çözer.",
  stalledHint: "Beklemeye devam edebilir veya yeniden yükleyebilirsiniz.",
  reload: "Yeniden yükle",
  close: "Sekmeyi kapat",
} satisfies Record<keyof typeof zh, string>

export default labels
