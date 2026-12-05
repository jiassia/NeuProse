import type zh from './zh'

export default {
  check: "Kiểm tra tài nguyên",
  missing: "Thiếu tệp",
  unchecked: "Chưa kiểm tra",
  missingAnchor: "Không tìm thấy neo tiêu đề",
  diagramError: "Không thể hiển thị sơ đồ",
  checked: "Đã kiểm tra",
  partial: "Chỉ kiểm tra một phần tài liệu",
  busy: "Đang kiểm tra…",
} satisfies Record<keyof typeof zh, string>
