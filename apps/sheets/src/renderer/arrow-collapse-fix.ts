import { ICommandService, IUniverInstanceService, RANGE_TYPE } from '@univerjs/core'
import type { IRange } from '@univerjs/core'
import {
  SelectionMoveType,
  SetSelectionsOperation,
  SheetsSelectionsService,
  getSheetCommandTarget,
} from '@univerjs/sheets'

import { MOVE_SELECTION_COMMAND } from './selection-wrap-fix'
import type { UniverRuntime } from './univer-state'

const JUMP_MOVE_COMMAND = 'neuprose.command.move-selection-excel-jump'

export interface PrimaryBlock {
  startRow: number
  startColumn: number
  endRow: number
  endColumn: number
}

export function collapseRange(
  range: IRange,
  primary: PrimaryBlock | null | undefined,
): IRange | null {
  if (!primary) return null
  if (
    range.startRow === primary.startRow &&
    range.endRow === primary.endRow &&
    range.startColumn === primary.startColumn &&
    range.endColumn === primary.endColumn
  ) {
    return null
  }
  return {
    startRow: primary.startRow,
    startColumn: primary.startColumn,
    endRow: primary.endRow,
    endColumn: primary.endColumn,
    rangeType: RANGE_TYPE.NORMAL,
  }
}

export function installArrowCollapse(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  let replaying = false
  return runtime.univerAPI.addEvent(runtime.univerAPI.Event.BeforeCommandExecute, (event) => {
    if (replaying) return
    if (event.id !== MOVE_SELECTION_COMMAND && event.id !== JUMP_MOVE_COMMAND) return
    const params = (event.params ?? {}) as {
      direction?: unknown
      extra?: string
      fromCurrentSelection?: boolean
    }
    if (params.direction === undefined) return

    if (params.extra === 'formula-editor' || params.fromCurrentSelection) return
    const target = getSheetCommandTarget(injector.get(IUniverInstanceService))
    if (!target) return
    const selection = injector.get(SheetsSelectionsService).getCurrentLastSelection()
    if (!selection) return
    const collapsed = collapseRange(selection.range, selection.primary)
    if (!collapsed) return
    event.cancel = true

    const commandId = event.id
    queueMicrotask(() => {
      const commandService = injector.get(ICommandService)
      commandService.syncExecuteCommand(SetSelectionsOperation.id, {
        unitId: target.unitId,
        subUnitId: target.subUnitId,
        type: SelectionMoveType.MOVE_END,
        selections: [{ range: collapsed, primary: selection.primary }],
      })

      replaying = true
      try {
        void commandService.executeCommand(commandId, params)
      } finally {
        replaying = false
      }
    })
  })
}
