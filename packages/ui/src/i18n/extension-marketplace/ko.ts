import type zh from './zh'

export default {
  title: '마켓플레이스',
  all: '전체',
  official: '공식',
  community: '커뮤니티',
  search: 'Skill, MCP 서버 또는 게시자 검색',
  submit: '확장 기능 제출',
  source: '출처 보기',
  install: '설치',
  installed: '설치됨',
  manage: '관리',
  offline: '사용 가능한 카탈로그 사본을 표시합니다.',
  empty: '일치하는 확장 기능이 없습니다.',
  tokenRequired: '연결하기 전에 MCP 설정에서 인증 토큰을 추가하세요.',
  loading: '마켓플레이스를 불러오는 중…',
  failed: '작업을 완료할 수 없습니다.',
  refresh: '새로 고침',
} satisfies Record<keyof typeof zh, string>
