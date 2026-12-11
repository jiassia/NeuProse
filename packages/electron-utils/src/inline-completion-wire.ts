export const INLINE_COMPLETION_CHANNELS = {
  status: 'inline-completion:status',
  request: 'inline-completion:request',
  cancel: 'inline-completion:cancel',
} as const

export type InlineCompletionMode = 'markdown' | 'word' | 'prompt'

export interface InlineCompletionRequest {
  requestId: string
  prefix: string
  suffix: string
  context: string
  mode: InlineCompletionMode
}

export interface InlineCompletionApi {
  getStatus(): Promise<{ enabled: boolean; configKey: string; promptEnabled?: boolean; acceptKey?: 'Tab' | 'Alt+Enter' }>
  request(input: InlineCompletionRequest): Promise<{ text: string; configKey?: string }>
  cancel(requestId: string): Promise<void>
  onSettingsChanged(handler: () => void): () => void
}
