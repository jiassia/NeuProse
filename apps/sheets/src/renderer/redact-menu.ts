import { CommandType, ICommandService, UniverInstanceType, toDisposable } from '@univerjs/core'
import {
  ContextMenuGroup,
  ContextMenuPosition,
  IMenuManagerService,
  MenuItemType,
  getMenuHiddenObservable,
  type IMenuButtonItem,
} from '@univerjs/ui'

import type { UniverRuntime } from './univer-state'

export const HIDE_SELECTION_COMMAND_ID = 'neuprose.sheets.command.hide-selection-from-ai'

export interface SelectionRequest {
  readonly sheetId: string
  readonly startRow: number
  readonly endRow: number
  readonly startColumn: number
  readonly endColumn: number
  readonly isSingleCell: boolean
}

export function installRedactMenu(
  runtime: UniverRuntime,
  onRequest: (selection: SelectionRequest) => void,
) {
  const injector = runtime.univer.__getInjector()
  const commandService = injector.get(ICommandService)

  const commandDisposable = commandService.registerCommand({
    id: HIDE_SELECTION_COMMAND_ID,
    type: CommandType.COMMAND,
    handler: () => {
      const workbook = runtime.univerAPI.getActiveWorkbook()
      const worksheet = workbook?.getActiveSheet()

      const range = worksheet?.getActiveRange()?.getRange()
      if (!worksheet || !range) return false
      onRequest({
        sheetId: worksheet.getSheetId(),
        startRow: range.startRow,
        endRow: range.endRow,
        startColumn: range.startColumn,
        endColumn: range.endColumn,
        isSingleCell: range.startRow === range.endRow && range.startColumn === range.endColumn,
      })
      return true
    },
  })

  injector.get(IMenuManagerService).mergeMenu({
    [ContextMenuPosition.MAIN_AREA]: {
      [ContextMenuGroup.OTHERS]: {
        [HIDE_SELECTION_COMMAND_ID]: {
          order: 100,
          menuItemFactory: (accessor): IMenuButtonItem => ({
            id: HIDE_SELECTION_COMMAND_ID,
            type: MenuItemType.BUTTON,
            title: 'sheets-ui.rightClick.hideSelectionFromAi',
            hidden$: getMenuHiddenObservable(accessor, UniverInstanceType.UNIVER_SHEET),
          }),
        },
      },
    },
  })

  return toDisposable(() => {
    commandDisposable.dispose()

  })
}
