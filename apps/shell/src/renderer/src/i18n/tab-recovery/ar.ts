import type zh from './zh'

const labels = {
  crashed: "توقف المحرر في علامة التبويب هذه بشكل غير متوقع",
  loadFailed: "تعذر تحميل علامة التبويب هذه",
  stalled: "يستغرق تحميل علامة التبويب هذه وقتًا أطول من المعتاد",
  hint: "إعادة التحميل تحل المشكلة عادةً.",
  stalledHint: "يمكنك الانتظار أو إعادة التحميل.",
  reload: "إعادة التحميل",
  close: "إغلاق علامة التبويب",
} satisfies Record<keyof typeof zh, string>

export default labels
