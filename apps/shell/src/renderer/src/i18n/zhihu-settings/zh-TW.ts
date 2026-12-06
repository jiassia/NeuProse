import type zh from './zh'

const labels = {
  section: "外部知識服務",
  enable: "啟用知乎",
  keyLink: "取得存取金鑰",
  docsLink: "官方文件",
  testHint: "額度測試不消耗業務額度。搜尋等業務查詢可能收費。",
  draftTest: "測試目前草稿",
  savedTest: "測試已儲存憑證",
  sessionStorage: "僅儲存於此工作階段，重啟後需重新輸入。",
  systemStorage: "由系統加密儲存",
  refreshQuota: "重新整理額度",
  quota: "今日免費額度",
  unknown: "未知",
  off: "已停用",
  pending: "待驗證",
  connected: "已連線",
  unavailable: "暫時無法使用",
  restricted: "無權限",
  exhausted: "已達額度限制",
  unsupported: "尚未實作",
  clockHint: "請檢查 Access Secret 與系統時間。",
  search: "知乎搜尋",
  answers: "問題回答摘要",
  questions: "主題問題推薦",
  webSearch: "全網搜尋",
  hotList: "知乎熱門榜",
  creator: "本人作品與留言",
  zhida: "知乎直答",
  connection: "連線狀態",
} satisfies Record<keyof typeof zh, string>

export default labels
