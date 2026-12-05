import type zh from './zh'

const labels = {
  heading: "本人歷史作品的回饋",
  description: "讀取目前 Access Secret 所屬帳號的歷史作品。留言只來自明確選取的舊作品，可作為本稿參考。",
  list: "讀取本人作品",
  comments: "讀取此作品留言",
  clear: "撤銷存取",
  partial: "官方分頁資訊不完整，已停止繼續讀取。",
  emptyWorks: "沒有可讀取留言的本人作品。",
  emptyComments: "此頁沒有回傳留言。",
} satisfies Record<keyof typeof zh, string>

export default labels
