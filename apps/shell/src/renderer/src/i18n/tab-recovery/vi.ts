import type zh from './zh'

const labels = {
  crashed: "Trình soạn thảo trong thẻ này đã dừng đột ngột",
  loadFailed: "Không tải được thẻ này",
  stalled: "Thẻ này tải lâu hơn bình thường",
  hint: "Tải lại thường sẽ khắc phục được.",
  stalledHint: "Bạn có thể tiếp tục chờ hoặc tải lại.",
  reload: "Tải lại",
  close: "Đóng thẻ",
} satisfies Record<keyof typeof zh, string>

export default labels
