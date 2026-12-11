import type { Lang } from '@neuprose/i18n'
import type { AiPanelSide } from './ai-panel-prefs'

export const AI_PANEL_SIDE_LABELS: Record<Lang, Record<AiPanelSide, string>> = {
  zh: { left: '将 AI 面板移到左侧', right: '将 AI 面板移到右侧' },
  en: { left: 'Move AI panel to the left', right: 'Move AI panel to the right' },
  'zh-TW': { left: '將 AI 面板移到左側', right: '將 AI 面板移到右側' },
}
