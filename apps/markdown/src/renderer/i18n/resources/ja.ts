import type zh from './zh'

export default {
  check: "リソースを確認",
  missing: "ファイルがありません",
  unchecked: "未確認",
  missingAnchor: "見出しアンカーが見つかりません",
  diagramError: "図の描画に失敗",
  checked: "確認済み",
  partial: "一部のみ確認しました",
  busy: "確認中…",
} satisfies Record<keyof typeof zh, string>
