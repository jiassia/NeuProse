import type zh from './zh'

const labels = {
  heading: "내 게시물의 피드백",
  description: "액세스 시크릿 소유 계정의 이전 게시물만 조회합니다. 선택한 게시물의 댓글을 이 초안에 참고로 추가할 수 있습니다.",
  list: "내 게시물 읽기",
  comments: "댓글 읽기",
  clear: "접근 철회",
  partial: "다음 페이지를 불러올 정보가 없습니다.",
  emptyWorks: "대상 게시물이 없습니다.",
  emptyComments: "이 페이지에 댓글이 없습니다.",
} satisfies Record<keyof typeof zh, string>

export default labels
