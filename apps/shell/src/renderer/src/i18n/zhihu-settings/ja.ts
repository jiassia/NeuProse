import type zh from './zh'

const labels = {
  section: "外部ナレッジ",
  enable: "知乎を有効にする",
  keyLink: "アクセスシークレットを取得",
  docsLink: "公式ドキュメント",
  testHint: "利用枠の確認は無料です。検索などは有料の場合があります。",
  draftTest: "入力中のシークレットをテスト",
  savedTest: "保存済みの認証情報をテスト",
  sessionStorage: "このセッションのみ。再起動後に入力してください。",
  systemStorage: "システムで暗号化",
  refreshQuota: "クォータを更新",
  quota: "本日の無料利用枠",
  unknown: "不明",
  off: "無効",
  pending: "未確認",
  connected: "接続済み",
  unavailable: "利用不可",
  restricted: "権限なし",
  exhausted: "利用枠を消費済み",
  unsupported: "この版では利用不可",
  clockHint: "アクセスシークレットとシステム時刻を確認してください。",
  search: "知乎検索",
  answers: "回答の抜粋",
  questions: "トピック別の質問",
  webSearch: "ウェブ検索",
  hotList: "知乎の人気ランキング",
  creator: "自分の投稿とコメント",
  zhida: "知乎直答",
  connection: "接続状態",
} satisfies Record<keyof typeof zh, string>

export default labels
