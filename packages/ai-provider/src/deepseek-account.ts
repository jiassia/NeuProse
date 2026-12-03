import type { AiChatResponse } from './types'

export type DeepSeekAccountChat = (input: {
  model: string
  system: string
  user: string
  signal?: AbortSignal
}) => Promise<AiChatResponse>

let accountChat: DeepSeekAccountChat | undefined

/** Register the host-owned account route. No renderer or settings file receives the grant. */
export function registerDeepSeekAccountChat(handler: DeepSeekAccountChat): () => void {
  accountChat = handler
  return () => { if (accountChat === handler) accountChat = undefined }
}

export function chatWithDeepSeekAccount(input: Parameters<DeepSeekAccountChat>[0]): Promise<AiChatResponse> {
  return accountChat?.(input) ?? Promise.resolve({ ok: false, error: '请在应用设置中登录 DeepSeek 账号。' })
}
