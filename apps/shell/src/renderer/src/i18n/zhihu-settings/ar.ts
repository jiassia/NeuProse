import type zh from './zh'

const labels = {
  section: "مصادر معرفة خارجية",
  enable: "تفعيل Zhihu",
  keyLink: "الحصول على مفتاح الوصول",
  docsLink: "التوثيق الرسمي",
  testHint: "التحقق من الحصة مجاني. قد تُحتسب رسوم على البحث والطلبات الأخرى.",
  draftTest: "اختبار المفتاح المدخل",
  savedTest: "اختبار بيانات الاعتماد المحفوظة",
  sessionStorage: "لهذه الجلسة فقط. أدخل المفتاح مجددًا بعد إعادة التشغيل.",
  systemStorage: "مشفّر بواسطة النظام",
  refreshQuota: "تحديث الحصة",
  quota: "الحصة المجانية اليوم",
  unknown: "غير معروف",
  off: "معطّل",
  pending: "لم يتم التحقق",
  connected: "متصل",
  unavailable: "غير متاح",
  restricted: "لا توجد صلاحية",
  exhausted: "نفدت الحصة",
  unsupported: "غير متاح في هذا الإصدار",
  clockHint: "تحقق من مفتاح الوصول وساعة النظام.",
  search: "بحث Zhihu",
  answers: "مقتطفات الإجابات",
  questions: "أسئلة حسب الموضوع",
  webSearch: "بحث الويب",
  hotList: "الرائج في Zhihu",
  creator: "محتواي وتعليقاتي",
  zhida: "Zhihu Zhida",
  connection: "حالة الاتصال",
} satisfies Record<keyof typeof zh, string>

export default labels
