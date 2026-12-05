import type zh from './zh'

export default {
  check: "檢查資源",
  missing: "缺少檔案",
  unchecked: "未核對",
  missingAnchor: "找不到標題錨點",
  diagramError: "圖表繪製失敗",
  checked: "已檢查",
  partial: "僅檢查了部分內容",
  busy: "正在檢查…",
} satisfies Record<keyof typeof zh, string>
