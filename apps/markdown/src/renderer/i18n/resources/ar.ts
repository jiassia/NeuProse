import type zh from './zh'

export default {
  check: "فحص الموارد",
  missing: "الملف مفقود",
  unchecked: "غير مفحوص",
  missingAnchor: "تعذّر العثور على مرساة العنوان",
  diagramError: "تعذّر عرض المخطط",
  checked: "تم الفحص",
  partial: "فُحص جزء من المستند فقط",
  busy: "جارٍ الفحص…",
} satisfies Record<keyof typeof zh, string>
