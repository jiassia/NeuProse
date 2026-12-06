import type zh from './zh'

const labels = {
  section: "Kiến thức bên ngoài",
  enable: "Bật Zhihu",
  keyLink: "Lấy khóa truy cập",
  docsLink: "Tài liệu chính thức",
  testHint: "Kiểm tra hạn mức miễn phí. Tìm kiếm và yêu cầu khác có thể bị tính phí.",
  draftTest: "Kiểm tra khóa đã nhập",
  savedTest: "Kiểm tra khóa đã lưu",
  sessionStorage: "Chỉ dùng trong phiên này. Nhập lại khóa sau khi khởi động lại.",
  systemStorage: "Được hệ thống mã hóa",
  refreshQuota: "Làm mới hạn mức",
  quota: "Hạn mức miễn phí hôm nay",
  unknown: "Không rõ",
  off: "Đã tắt",
  pending: "Chưa xác minh",
  connected: "Đã kết nối",
  unavailable: "Không khả dụng",
  restricted: "Không có quyền",
  exhausted: "Hết hạn mức",
  unsupported: "Không có trong phiên bản này",
  clockHint: "Kiểm tra khóa truy cập và giờ hệ thống.",
  search: "Tìm kiếm Zhihu",
  answers: "Trích đoạn câu trả lời",
  questions: "Câu hỏi theo chủ đề",
  webSearch: "Tìm trên web",
  hotList: "Xu hướng Zhihu",
  creator: "Nội dung và bình luận của tôi",
  zhida: "Zhihu Zhida",
  connection: "Kết nối",
} satisfies Record<keyof typeof zh, string>

export default labels
