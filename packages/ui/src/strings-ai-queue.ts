import type { Lang } from '@neuprose/i18n'

export interface AiQueueStripLabels {

  queuedCount: (n: number) => string
  clearTitle: string
  editTitle: string
  removeTitle: string

  pauseTitle: string

  resumeTitle: string

  pausedHint: string

  moveTitle: string

  queuePlaceholder: string
}

export const AI_QUEUE_LABELS: Record<Lang, AiQueueStripLabels> = {
  zh: {
    queuedCount: (n) => `${n} 条排队中`,
    clearTitle: '清空排队消息',
    editTitle: '编辑排队消息',
    removeTitle: '移除排队消息',
    pauseTitle: '暂停排队',
    resumeTitle: '继续排队',
    pausedHint: '已暂停',
    moveTitle: '拖动调整顺序（或 Alt+↑/↓）',
    queuePlaceholder: 'Enter 排队 · Esc 停止',
  },
  en: {
    queuedCount: (n) => `${n} queued`,
    clearTitle: 'Clear queued messages',
    editTitle: 'Edit queued message',
    removeTitle: 'Remove queued message',
    pauseTitle: 'Pause the queue',
    resumeTitle: 'Resume the queue',
    pausedHint: 'Paused',
    moveTitle: 'Drag to reorder (or Alt+↑/↓)',
    queuePlaceholder: 'Enter to queue · Esc to stop',
  },
  'zh-TW': {
    queuedCount: (n) => `${n} 則排隊中`,
    clearTitle: '清空排隊訊息',
    editTitle: '編輯排隊訊息',
    removeTitle: '移除排隊訊息',
    pauseTitle: '暫停排隊',
    resumeTitle: '繼續排隊',
    pausedHint: '已暫停',
    moveTitle: '拖曳調整順序（或 Alt+↑/↓）',
    queuePlaceholder: 'Enter 排隊 · Esc 停止',
  },
}
