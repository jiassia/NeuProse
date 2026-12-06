import type zh from './zh'

const labels = {
  section: "외부 지식 서비스",
  enable: "즈후 사용",
  keyLink: "액세스 시크릿 받기",
  docsLink: "공식 문서",
  testHint: "할당량 확인은 무료입니다. 검색 등의 요청은 과금될 수 있습니다.",
  draftTest: "입력 중인 키 테스트",
  savedTest: "저장된 자격 증명 테스트",
  sessionStorage: "이 세션에만 저장됩니다. 다시 시작하면 새로 입력하세요.",
  systemStorage: "시스템에서 암호화",
  refreshQuota: "할당량 새로 고침",
  quota: "오늘의 무료 할당량",
  unknown: "알 수 없음",
  off: "사용 안 함",
  pending: "확인되지 않음",
  connected: "연결됨",
  unavailable: "일시적으로 사용 불가",
  restricted: "권한 없음",
  exhausted: "할당량 소진",
  unsupported: "이 버전에서 사용 불가",
  clockHint: "액세스 시크릿과 시스템 시계를 확인하세요.",
  search: "즈후 검색",
  answers: "질문 답변 발췌",
  questions: "주제별 질문",
  webSearch: "웹 검색",
  hotList: "즈후 인기 목록",
  creator: "내 콘텐츠 및 댓글",
  zhida: "Zhihu Zhida",
  connection: "연결 상태",
} satisfies Record<keyof typeof zh, string>

export default labels
