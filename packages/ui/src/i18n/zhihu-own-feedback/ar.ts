import type zh from './zh'

const labels = {
  heading: "التعليقات على منشوراتك",
  description: "التعليقات من العمل المنشور الذي اخترته من الحساب المالك لمفتاح الوصول. يمكنك إضافتها إلى هذه المسودة كمرجع.",
  list: "قراءة منشوراتي",
  comments: "قراءة التعليقات",
  clear: "إلغاء الوصول",
  partial: "لم توفر المنصة صفحة تالية صالحة.",
  emptyWorks: "لم تُرجع المنصة منشورات مؤهلة.",
  emptyComments: "لا توجد تعليقات في هذه الصفحة.",
} satisfies Record<keyof typeof zh, string>

export default labels
