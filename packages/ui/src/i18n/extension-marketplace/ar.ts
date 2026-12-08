import type zh from './zh'

export default {
  title: 'سوق الإضافات',
  all: 'الكل',
  official: 'رسمي',
  community: 'المجتمع',
  search: 'ابحث عن المهارات أو خوادم MCP أو الناشرين',
  submit: 'إرسال إضافة',
  source: 'عرض المصدر',
  install: 'تثبيت',
  installed: 'مثبّت',
  manage: 'إدارة',
  offline: 'يتم عرض النسخة المتاحة من الكتالوج.',
  empty: 'لا توجد إضافات مطابقة.',
  tokenRequired: 'أضف رمز مصادقة في إعدادات MCP قبل الاتصال.',
  loading: 'جارٍ تحميل السوق…',
  failed: 'تعذر إكمال العملية.',
  refresh: 'تحديث',
} satisfies Record<keyof typeof zh, string>
