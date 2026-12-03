import { CustomCommandExecutionError, ICommandService } from '@univerjs/core'
import { TriggerCalculationController } from '@univerjs/sheets-formula'

import type { UniverRuntime } from './univer-state'

const START_MUTATION = 'formula.mutation.set-formula-calculation-start'
const STOP_MUTATION = 'formula.mutation.set-formula-calculation-stop'
const NOTIFICATION_MUTATION = 'formula.mutation.set-formula-calculation-notification'

export const FORMULA_STREAM_HOLD_MS = 1000

interface TriggerControllerInternals {
  _executingDirtyData?: Record<string, unknown>
  _executionInProgressParams?: unknown
  _restartCalculation?: boolean
}

interface HoldState {
  lastChunkAt: number
  vetoed: boolean
  inProgress: boolean
  timer: ReturnType<typeof setTimeout> | null
  fullRecalc: boolean
  schedule: (() => void) | null
}

const states = new WeakMap<UniverRuntime, HoldState>()
let current: HoldState | null = null

export function hasDirtyData(dirty: Record<string, unknown> | undefined): boolean {
  if (!dirty) return false
  return Object.values(dirty).some((value) =>
    Array.isArray(value)
      ? value.length > 0
      : value && typeof value === 'object'
        ? Object.keys(value).length > 0
        : Boolean(value),
  )
}

export function noteFormulaStreamChunk(): void {
  if (!current) return
  current.lastChunkAt = Date.now()
}

export function requestFullRecalcAfterStream(): void {
  if (!current) return
  current.fullRecalc = true
  current.schedule?.()
}

export function installFormulaStreamHold(runtime: UniverRuntime): void {
  if (states.has(runtime)) {
    current = states.get(runtime) ?? null
    return
  }
  const state: HoldState = {
    lastChunkAt: 0,
    vetoed: false,
    inProgress: false,
    timer: null,
    fullRecalc: false,
    schedule: null,
  }
  states.set(runtime, state)
  current = state
  const injector = runtime.univer.__getInjector()
  const commandService = injector.get(ICommandService)
  const holding = () => Date.now() - state.lastChunkAt < FORMULA_STREAM_HOLD_MS

  const flush = () => {
    state.timer = null
    if (holding() || state.inProgress) {
      schedule()
      return
    }
    state.vetoed = false
    const controller = injector.get(TriggerCalculationController) as unknown as
      TriggerControllerInternals | undefined
    if (!controller) return

    controller._executionInProgressParams = null
    controller._restartCalculation = false
    const fullRecalc = state.fullRecalc
    state.fullRecalc = false
    if (!fullRecalc && !hasDirtyData(controller._executingDirtyData)) return
    void commandService.executeCommand(
      START_MUTATION,
      { ...controller._executingDirtyData, ...(fullRecalc ? { forceCalculation: true } : {}) },
      {
        onlyLocal: true,
      },
    )
  }
  const schedule = () => {
    if (state.timer) clearTimeout(state.timer)
    state.timer = setTimeout(flush, FORMULA_STREAM_HOLD_MS + 20)
  }
  state.schedule = schedule

  commandService.beforeCommandExecuted((command) => {
    if (command.id !== START_MUTATION || !holding()) return
    const params = command.params as { forceCalculation?: boolean } | undefined
    if (params?.forceCalculation) return

    const stack = (commandService as unknown as { _commandExecutionStack?: unknown[] })
      ._commandExecutionStack
    const index = stack?.indexOf(command) ?? -1
    if (index >= 0) stack?.splice(index, 1)
    state.vetoed = true
    schedule()
    throw new CustomCommandExecutionError('formula calculation held while file data streams in')
  })
  commandService.onCommandExecuted((command) => {
    if (command.id === STOP_MUTATION) state.inProgress = false
    if (command.id !== NOTIFICATION_MUTATION) return
    const params = command.params as { stageInfo?: unknown } | undefined
    state.inProgress = params?.stageInfo != null
  })
}
