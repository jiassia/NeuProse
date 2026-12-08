import type zh from './zh'

export default {
  title: '擴充功能市集',
  all: '全部',
  official: '官方',
  community: '社群',
  search: '搜尋 Skill、MCP 或發行者',
  submit: '提交擴充功能',
  source: '查看來源',
  install: '安裝',
  installed: '已安裝',
  manage: '管理',
  offline: '目前顯示可用的目錄副本。',
  empty: '沒有符合條件的擴充功能。',
  tokenRequired: '連線前請在 MCP 設定中新增驗證權杖。',
  loading: '正在載入市集…',
  failed: '無法完成市集操作。',
  refresh: '重新整理',
} satisfies Record<keyof typeof zh, string>
