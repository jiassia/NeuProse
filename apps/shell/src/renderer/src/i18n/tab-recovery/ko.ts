import type zh from './zh'

const labels = {
  crashed: "이 탭의 편집기가 예기치 않게 중지되었습니다",
  loadFailed: "이 탭을 불러오지 못했습니다",
  stalled: "이 탭을 불러오는 데 평소보다 오래 걸립니다",
  hint: "다시 불러오면 대개 복구됩니다.",
  stalledHint: "계속 기다리거나 다시 불러오세요.",
  reload: "다시 불러오기",
  close: "탭 닫기",
} satisfies Record<keyof typeof zh, string>

export default labels
