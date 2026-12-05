import type zh from './zh'

const labels = {
  heading: "Phản hồi về tác phẩm đã xuất bản",
  description: "Bình luận thuộc về tác phẩm được chọn trong tài khoản sở hữu khóa truy cập. Bạn có thể thêm chúng làm tài liệu tham khảo cho bản nháp.",
  list: "Đọc tác phẩm đã xuất bản",
  comments: "Đọc bình luận",
  clear: "Thu hồi quyền truy cập",
  partial: "Nền tảng không cung cấp trang tiếp theo hợp lệ.",
  emptyWorks: "Không có tác phẩm phù hợp.",
  emptyComments: "Trang này không trả về bình luận.",
} satisfies Record<keyof typeof zh, string>

export default labels
