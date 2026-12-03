export type ModuleKind = 'docs' | 'sheets' | 'slides' | 'pdf' | 'markdown'

export type VisualPhase =
  | 'preparing'
  | 'waiting'
  | 'executing'
  | 'committed'
  | 'saved'
  | 'partial'
  | 'stopping'
  | 'stopped'
  | 'failed'
  | 'unknown'

export interface VisualIdentity {
  readonly documentId: string
  readonly conversationId: string
  readonly runId: string
  readonly rendererEpoch: number
  readonly toolCallId?: string
  readonly operationId?: string
  readonly childSessionId?: string
}

export interface CanvasAnchor {
  readonly module: ModuleKind
  readonly targetKey: string
  readonly revision: string
  readonly origin: 'native-request' | 'native-result' | 'validated-citation'
  readonly rects: readonly {
    readonly x: number
    readonly y: number
    readonly width: number
    readonly height: number
  }[]
  readonly visibility: 'visible' | 'offscreen' | 'unresolved'
  readonly stable: boolean
}

export interface VisualOperation {
  readonly identity: VisualIdentity
  readonly localVisualId: string
  readonly kind: 'read' | 'write' | 'calculate' | 'render' | 'export' | 'navigate'
  readonly phase: VisualPhase
  readonly certainty: 'intent' | 'preview' | 'observed' | 'committed'
  readonly summary: string
  readonly anchor?: CanvasAnchor
  readonly progress?: { readonly completed: number; readonly total: number; readonly unit: string }
  readonly outcome?: {
    readonly receiptId?: string
    readonly revision?: string
    readonly stillDirty?: boolean
    readonly sideEffect?: 'none' | 'may-have-occurred'
  }
}

export interface CanvasMotionAdapter {
  resolveTarget(op: VisualOperation): CanvasAnchor | undefined
  measure(anchor: CanvasAnchor): CanvasAnchor | undefined
  reveal(anchor: CanvasAnchor, reason: 'user' | 'follow'): Promise<boolean>
  clear(reason: 'scope-change' | 'permission' | 'stale' | 'user-input'): void
}

export function diagonalCellDelayMs(row: number, col: number): number {
  const safeRow = Number.isFinite(row) ? Math.max(0, Math.floor(row)) : 0
  const safeCol = Number.isFinite(col) ? Math.max(0, Math.floor(col)) : 0
  return Math.min(180, (safeRow + safeCol) * 15)
}
