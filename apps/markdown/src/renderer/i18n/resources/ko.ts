import type zh from './zh'

export default {
  check: "리소스 검사",
  missing: "파일 누락",
  unchecked: "미확인",
  missingAnchor: "제목 앵커를 찾을 수 없음",
  diagramError: "다이어그램 렌더링 실패",
  checked: "검사 완료",
  partial: "문서 일부만 검사됨",
  busy: "검사 중…",
} satisfies Record<keyof typeof zh, string>
