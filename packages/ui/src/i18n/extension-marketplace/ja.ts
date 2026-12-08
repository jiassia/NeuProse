import type zh from './zh'

export default {
  title: 'マーケットプレイス',
  all: 'すべて',
  official: '公式',
  community: 'コミュニティ',
  search: 'Skill、MCP サーバー、公開元を検索',
  submit: '拡張機能を投稿',
  source: '配布元を表示',
  install: 'インストール',
  installed: 'インストール済み',
  manage: '管理',
  offline: '利用可能なカタログのコピーを表示しています。',
  empty: '一致する拡張機能がありません。',
  tokenRequired: '接続前に MCP 設定で認証トークンを追加してください。',
  loading: 'マーケットプレイスを読み込み中…',
  failed: '操作を完了できませんでした。',
  refresh: '更新',
} satisfies Record<keyof typeof zh, string>
