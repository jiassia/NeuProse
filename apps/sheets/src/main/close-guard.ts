export function closeGuardDecision(state: {

  pendingEdits: number

  destroyed: boolean

  shuttingDown: boolean
}): 'proceed' | 'prompt' {
  if (state.pendingEdits <= 0) return 'proceed'
  if (state.destroyed) return 'proceed'
  if (state.shuttingDown) return 'proceed'
  return 'prompt'
}

export class ShutdownLatch {
  private shuttingDown = false

  mark(): void {
    this.shuttingDown = true
  }

  reset(): void {
    this.shuttingDown = false
  }

  get active(): boolean {
    return this.shuttingDown
  }
}
