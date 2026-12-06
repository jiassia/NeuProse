import type zh from './zh'

const labels = {
  crashed: "這個分頁的編輯器意外停止了",
  loadFailed: "這個分頁沒能載入",
  stalled: "這個分頁載入得比平常慢",
  hint: "重新載入通常可以恢復。",
  stalledHint: "可以繼續等待，或重新載入。",
  reload: "重新載入",
  close: "關閉分頁",
} satisfies Record<keyof typeof zh, string>

export default labels
