import type { Lang } from '@neuprose/i18n'

export interface AiModelPickerStrings {

  title: string

  choose: string

  manage: string
}

export const AI_MODEL_PICKER_STRINGS: Record<Lang, AiModelPickerStrings> = {
  zh: { title: '模型', choose: '选择模型', manage: '管理模型…' },
  en: { title: 'Model', choose: 'Choose model', manage: 'Manage models…' },
  'zh-TW': { title: '模型', choose: '選擇模型', manage: '管理模型…' },
}
