import type { WorkbookCellEdit, WorkbookSaveEditsBegin } from '../shared/desktop-api'
import { MAX_SAVE_EDITS_TOTAL } from '../shared/ipc-channels'

const MAX_OPEN_TRANSFERS = 4

const TRANSFER_IDLE_EXPIRY_MS = 120_000

interface PendingTransfer {
  readonly sessionId: string
  readonly total: number
  readonly chunks: (readonly WorkbookCellEdit[])[]
  received: number
  lastActivityMs: number
}

export class SaveEditsTransferStore {
  private readonly transfers = new Map<string, PendingTransfer>()

  private sweepTimer: ReturnType<typeof setInterval> | null = null

  begin(request: WorkbookSaveEditsBegin, nowMs = Date.now()): void {
    this.sweep(nowMs)
    if (this.transfers.has(request.transferId)) {
      throw new Error('Save transfer already exists.')
    }
    if (this.transfers.size >= MAX_OPEN_TRANSFERS) {
      throw new Error('Too many open save transfers.')
    }
    this.transfers.set(request.transferId, {
      sessionId: request.sessionId,
      total: request.total,
      chunks: [],
      received: 0,
      lastActivityMs: nowMs,
    })
    this.syncSweepTimer()
  }

  addChunk(
    request: {
      readonly sessionId: string
      readonly transferId: string
      readonly seq: number
      readonly edits: readonly WorkbookCellEdit[]
    },
    nowMs = Date.now(),
  ): void {
    this.sweep(nowMs)
    const transfer = this.transfers.get(request.transferId)
    if (!transfer || transfer.sessionId !== request.sessionId) {
      throw new Error('Unknown save transfer.')
    }
    if (request.seq !== transfer.chunks.length) {
      this.discard(request.transferId, request.sessionId)
      throw new Error('Save transfer chunk out of order.')
    }
    if (
      transfer.received + request.edits.length > transfer.total ||
      transfer.received + request.edits.length > MAX_SAVE_EDITS_TOTAL
    ) {
      this.discard(request.transferId, request.sessionId)
      throw new Error('Save transfer exceeds its declared size.')
    }
    transfer.chunks.push(internSheetIds(request.edits))
    transfer.received += request.edits.length
    transfer.lastActivityMs = nowMs
  }

  take(transferId: string, sessionId: string): WorkbookCellEdit[] {
    const transfer = this.transfers.get(transferId)
    if (!transfer || transfer.sessionId !== sessionId) {
      throw new Error('Unknown save transfer.')
    }
    this.discard(transferId, sessionId)
    if (transfer.received !== transfer.total) {
      throw new Error('Save transfer is incomplete.')
    }
    const edits: WorkbookCellEdit[] = []
    for (const chunk of transfer.chunks) {
      for (const edit of chunk) edits.push(edit)
    }
    return edits
  }

  discard(transferId: string, sessionId: string): void {
    const transfer = this.transfers.get(transferId)
    if (transfer && transfer.sessionId === sessionId) this.transfers.delete(transferId)
    this.syncSweepTimer()
  }

  discardSession(sessionId: string): void {
    for (const [transferId, transfer] of this.transfers) {
      if (transfer.sessionId === sessionId) this.transfers.delete(transferId)
    }
    this.syncSweepTimer()
  }

  sweep(nowMs = Date.now(), idleExpiryMs = TRANSFER_IDLE_EXPIRY_MS): void {
    for (const [transferId, transfer] of this.transfers) {
      if (nowMs - transfer.lastActivityMs > idleExpiryMs) this.transfers.delete(transferId)
    }
    this.syncSweepTimer()
  }

  dispose(): void {
    this.transfers.clear()
    this.syncSweepTimer()
  }

  get openTransferCount(): number {
    return this.transfers.size
  }

  private syncSweepTimer(): void {
    if (this.transfers.size > 0 && this.sweepTimer === null) {
      this.sweepTimer = setInterval(() => this.sweep(), TRANSFER_IDLE_EXPIRY_MS / 4)

      this.sweepTimer.unref?.()
    } else if (this.transfers.size === 0 && this.sweepTimer !== null) {
      clearInterval(this.sweepTimer)
      this.sweepTimer = null
    }
  }
}

function internSheetIds(edits: readonly WorkbookCellEdit[]): readonly WorkbookCellEdit[] {
  const interned = new Map<string, string>()
  for (const edit of edits) {
    const existing = interned.get(edit.sheetId)
    if (existing === undefined) {
      interned.set(edit.sheetId, edit.sheetId)
    } else {
      ;(edit as { sheetId: string }).sheetId = existing
    }
  }
  return edits
}
