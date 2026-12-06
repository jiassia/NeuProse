/** Renderer-safe shapes for the Zhihu OAuth account. Tokens and secrets never appear here. */

export type ZhihuGender = 'male' | 'female' | 'unknown'

export interface ZhihuProfile {
  /** Lossless string form of the int64 `uid`. */
  uid: string
  hashId: string
  fullname: string
  gender: ZhihuGender
  headline: string
  description: string
  /** Validated https avatar on zhimg.com / zhihu.com. */
  avatar?: string
  /** Public profile page on www.zhihu.com. */
  homepage?: string
  email?: string
  phone?: string
}

export type ZhihuAccountState = 'notConfigured' | 'loggedOut' | 'pending' | 'loggedIn' | 'expired'

export interface ZhihuAccountStatus {
  state: ZhihuAccountState
  loggedIn: boolean
  /** Epoch milliseconds; present while logged in. */
  expiresAt?: number
  /** Present while logged in, and kept after expiry so the UI can greet the user by name. */
  profile?: ZhihuProfile
  /** Whether a developer Access Secret exists for the followee / creation lists. */
  lists: 'available' | 'needsSecret'
  /** Where the session lives: encrypted on disk, or memory only when safeStorage is unavailable. */
  storage: 'system' | 'memory' | 'none'
}

export type ZhihuLoginError =
  | 'notConfigured'
  | 'portInUse'
  | 'listenFailed'
  | 'browser'
  | 'timeout'
  | 'cancelled'
  | 'denied'
  | 'exchange'
  | 'profile'
  | 'network'

export type ZhihuLoginResult =
  | { ok: true; status: ZhihuAccountStatus }
  | { ok: false; error: ZhihuLoginError; detail?: string; status: ZhihuAccountStatus }

export interface ZhihuFollowee {
  name: string
  urlToken?: string
  url?: string
  avatar?: string
  headline: string
  gender: ZhihuGender
  followers?: number
}

export type ZhihuContentType = 'answer' | 'article' | 'pin' | 'zvideo' | 'question' | 'other'

export interface ZhihuCreation {
  type: ZhihuContentType
  url?: string
  title: string
  summary: string
  /** Epoch seconds. */
  createdAt?: number
  likes?: number
  comments?: number
  favorites?: number
}

export type ZhihuListError =
  | 'needsSecret'
  | 'loggedOut'
  | 'expired'
  | 'auth'
  | 'rateLimited'
  | 'quota'
  | 'network'
  | 'invalid'
  | 'forbidden'

export interface ZhihuListPage<T> {
  ok: true
  items: T[]
  isEnd: boolean
  nextOffset?: number
  total?: number
}

export type ZhihuListResult<T> = ZhihuListPage<T> | { ok: false; error: ZhihuListError }

export interface ZhihuListQuery {
  offset?: number
  limit?: number
}
