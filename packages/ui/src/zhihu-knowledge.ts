export type ZhihuCapability = 'search' | 'answers' | 'quota' | 'questions' | 'webSearch' | 'hotList'
  | 'myWorks' | 'myContent' | 'myComments' | 'zhida'

export type ZhihuFailureCode = 'forbidden' | 'invalidInput' | 'notConfigured' | 'disabled' | 'auth' | 'permission'
  | 'rateLimited' | 'quotaExceeded' | 'offline' | 'unavailable' | 'timeout' | 'cancelled' | 'invalidResponse' | 'storage'

export type ZhihuResult<T> = { ok: true; value: T } | { ok: false; error: { code: ZhihuFailureCode; retryAfterSeconds?: number } }

type ZhihuJson = null | boolean | number | string | ZhihuJson[] | { [key: string]: ZhihuJson }

export interface ZhihuComment {
  id?: string
  author?: string
  excerpt?: string
  url?: string
  fields?: Record<string, ZhihuJson>
}

export interface ZhihuSource {
  provider: 'zhihu'
  id?: string
  kind: string
  title?: string
  url?: string
  questionUrl?: string
  questionTitle?: string
  excerpt?: string
  author?: string
  coverage: 'summary' | 'selected-comments' | 'own-comments' | 'full' | 'unknown'
  fetchedAt: string
  selectedComments?: ZhihuComment[]
  fields?: Record<string, ZhihuJson>
}

export interface ZhihuPage {
  items: ZhihuSource[]
  nextCursor?: string
  complete: boolean
  fetchedAt: string
  fields?: Record<string, ZhihuJson>
}

export interface ZhihuOwnWork {
  selectionId: string
  url: string
  kind: string
  title?: string
  excerpt?: string
}

export interface ZhihuOwnWorks extends Omit<ZhihuPage, 'items'> {
  items: ZhihuOwnWork[]
}

export interface ZhihuQuota {
  id: string
  name?: string
  total?: number
  used?: number
  remaining?: number
}

export interface ZhihuQuotaReport {
  items: ZhihuQuota[]
  checkedAt: string
}

export interface ZhihuStatus {
  enabled: boolean
  configured: boolean
  storage: 'system' | 'session' | 'none'
  connection: 'notConfigured' | 'unverified' | 'connected' | 'auth' | 'unavailable'
  connectionError?: ZhihuFailureCode
  capabilities: Partial<Record<ZhihuCapability,
    'notImplemented' | 'notConfigured' | 'disabled' | 'unverified' | 'available' | 'permission' | 'quotaExceeded' | 'unavailable'>>
  quota?: ZhihuQuotaReport
}

export interface ZhihuKnowledgeApi {
  status(): Promise<ZhihuStatus>
  search(query: string, requestId?: string): Promise<ZhihuResult<ZhihuPage>>
  answers(questionUrl: string, cursor?: string, requestId?: string): Promise<ZhihuResult<ZhihuPage>>
  questions(query: string, requestId?: string): Promise<ZhihuResult<ZhihuPage>>
  webSearch(query: string, requestId?: string): Promise<ZhihuResult<ZhihuPage>>
  hotList(requestId?: string): Promise<ZhihuResult<ZhihuPage>>
  ownWorks(cursor?: string, requestId?: string): Promise<ZhihuResult<ZhihuOwnWorks>>
  ownComments(selectionId: string, cursor?: string, requestId?: string): Promise<ZhihuResult<ZhihuPage>>
  revokeOwn(): Promise<boolean>
  cancel(requestId: string): Promise<boolean>
  openSettings(): Promise<boolean>
  openExternal?(url: string): Promise<boolean>
}

export interface ZhihuKnowledgeSettingsApi {
  status(): Promise<ZhihuStatus>
  test(draftSecret?: string, requestId?: string): Promise<ZhihuResult<ZhihuQuotaReport>>
  save(secret: string, enabled: boolean): Promise<ZhihuResult<ZhihuStatus>>
  setEnabled(enabled: boolean): Promise<ZhihuResult<ZhihuStatus>>
  remove(): Promise<ZhihuResult<ZhihuStatus>>
  cancel(requestId: string): Promise<boolean>
}

declare global {
  interface Window {
    zhihuKnowledge?: ZhihuKnowledgeApi
    zhihuKnowledgeSettings?: ZhihuKnowledgeSettingsApi
  }
}
