import type zh from './zh'

const labels = {
  crashed: "このタブのエディターが予期せず停止しました",
  loadFailed: "このタブを読み込めませんでした",
  stalled: "このタブの読み込みに時間がかかっています",
  hint: "再読み込みで通常は復旧します。",
  stalledHint: "このまま待つか、再読み込みしてください。",
  reload: "再読み込み",
  close: "タブを閉じる",
} satisfies Record<keyof typeof zh, string>

export default labels
