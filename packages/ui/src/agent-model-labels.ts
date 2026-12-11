import { normalizeLang, type Lang } from '@neuprose/i18n'

const labels = {
  zh: ['任务模型', '写作', '长文规划', '请求模型', '支持图片', '仅文本', '未记录模型'],
  'zh-TW': ['任務模型', '寫作', '長文規劃', '請求模型', '支援圖片', '僅文字', '未記錄模型'],
  en: ['Task model', 'Writing', 'Long-form planning', 'Request models', 'Supports images', 'Text only', 'Model unrecorded'],
} as const satisfies Record<Lang, readonly [string, string, string, string, string, string, string]>

export function agentModelLabels(lang?: Lang) {
  const [task, writing, planning, usage, vision, text, unknown] = labels[lang ?? normalizeLang(typeof document === 'undefined' ? 'en' : document.documentElement.lang || 'zh')]
  return { task, writing, planning, usage, vision, text, unknown }
}
