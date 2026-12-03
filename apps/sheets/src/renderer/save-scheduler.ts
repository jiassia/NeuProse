export interface SaveGate {
  readonly busy: boolean
  run<T>(task: () => Promise<T>): Promise<T>

  reserve(): () => void
}

export function createSaveGate(): SaveGate {
  let inFlight: Promise<unknown> | null = null
  return {
    get busy() {
      return inFlight !== null
    },
    reserve() {
      if (inFlight) throw new Error('SAVE_BUSY: a native workbook save is already running')
      let settle!: () => void
      const reservation = new Promise<void>((resolve) => {
        settle = resolve
      })
      inFlight = reservation
      let released = false
      return () => {
        if (released) return
        released = true
        if (inFlight === reservation) inFlight = null
        settle()
      }
    },
    run(task) {
      const next = (inFlight ?? Promise.resolve()).catch(() => undefined).then(task)
      inFlight = next
      next
        .finally(() => {
          if (inFlight === next) inFlight = null
        })
        .catch(() => undefined)
      return next
    },
  }
}

export interface SaveTickState {

  saveInFlight: boolean

  hasWorkbook: boolean

  journalEmpty: boolean

  redactionsPendingSave: boolean

  editingCell: boolean

  needsSaveAsNotUnsavedNew: boolean

  isCsv: boolean
  kind: 'save' | 'recovery'

  restoredFromRecovery: boolean

  automaticRecoveryDisabled: boolean
}

export function shouldRunSaveTick(s: SaveTickState): boolean {
  if (s.saveInFlight || !s.hasWorkbook) return false
  if (s.journalEmpty && !s.redactionsPendingSave) return false
  if (s.editingCell || s.needsSaveAsNotUnsavedNew || s.isCsv) return false
  if (s.kind === 'recovery' && (s.restoredFromRecovery || s.automaticRecoveryDisabled)) return false
  return true
}
