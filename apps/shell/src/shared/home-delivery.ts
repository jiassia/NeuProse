export interface HomeDeliveryInput {
  root: string
  mode: 'preview' | 'create'
  files: { path: string; version?: string }[]
  references?: { path: string; version?: string; page?: number }[]
  rootVersion?: string
  output?: string
}

export interface HomeDeliveryResult {
  status: 'ready' | 'needs-review' | 'saved'
  rootVersion: string
  files: { path: string; version: string; bytes: number; pendingWordThreads?: number; vbaProject?: boolean; charts?: number; externalLinks?: number }[]
  references: { path: string; version: string; page?: number }[]
  issues: { path: string; check: string; message: string }[]
  savedPath?: string
}
