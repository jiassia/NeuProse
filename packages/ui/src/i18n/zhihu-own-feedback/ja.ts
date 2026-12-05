import type zh from './zh'

const labels = {
  heading: "自分の公開作品への反応",
  description: "アクセスシークレットを所有するアカウントの公開作品を取得します。選んだ作品のコメントをこの下書きの参考にできます。",
  list: "自分の公開作品を取得",
  comments: "作品のコメントを読む",
  clear: "アクセスを取り消す",
  partial: "次のページに必要な情報がありません。",
  emptyWorks: "対象の公開作品がありません。",
  emptyComments: "このページにコメントはありません。",
} satisfies Record<keyof typeof zh, string>

export default labels
