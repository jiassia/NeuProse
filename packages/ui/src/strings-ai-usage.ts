import type { Lang } from '@neuprose/i18n'

export interface AiUsageLabels {

  runTitle: string

  sessionTitle: string
}

export const AI_USAGE_LABELS: Record<Lang, AiUsageLabels> = {
  zh: {
    runTitle: '本回复 token 用量',
    sessionTitle: '本次会话累计用量',
  },
  en: {
    runTitle: 'Token usage for this reply',
    sessionTitle: 'Session token usage',
  },
  'zh-TW': {
    runTitle: '本回覆 token 用量',
    sessionTitle: '本次工作階段累計用量',
  },
}
