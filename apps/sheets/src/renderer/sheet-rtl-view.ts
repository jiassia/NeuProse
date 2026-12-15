import { BooleanNumber, ICommandService } from '@univerjs/core'
import { IRenderManagerService } from '@univerjs/engine-render'
import { SetWorksheetRightToLeftCommand, SetWorksheetRightToLeftMutation } from '@univerjs/sheets'
import { HeaderFreezeRenderController, SheetSkeletonManagerService } from '@univerjs/sheets-ui'

import type { UniverRuntime } from './univer-state'

interface RtlWorksheetLike {
  getSheet(): { getConfig(): { rightToLeft?: BooleanNumber } }
}

interface InjectorLike {
  get<T>(token: unknown): T
}

export function sheetIsRightToLeft(worksheet: RtlWorksheetLike | null | undefined): boolean {
  try {
    return worksheet?.getSheet().getConfig().rightToLeft === BooleanNumber.TRUE
  } catch {
    return false
  }
}

const installedRuntimes = new WeakSet<object>()

export function installRightToLeftCommand(runtime: UniverRuntime): void {
  if (installedRuntimes.has(runtime.univer)) return
  try {
    const injector = (
      runtime.univer as unknown as { __getInjector(): InjectorLike }
    ).__getInjector()
    const commands = injector.get<{
      registerCommand(command: unknown): unknown
    }>(ICommandService)
    commands.registerCommand(SetWorksheetRightToLeftCommand)
    commands.registerCommand(SetWorksheetRightToLeftMutation)
    installedRuntimes.add(runtime.univer)
  } catch {

  }
}

export async function applyRightToLeftView(runtime: UniverRuntime, rtl: boolean): Promise<boolean> {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getActiveSheet()
  if (!workbook || !worksheet) return false
  return runtime.univerAPI.executeCommand(SetWorksheetRightToLeftCommand.id, {
    unitId: workbook.getId(),
    subUnitId: worksheet.getSheetId(),
    rightToLeft: rtl ? BooleanNumber.TRUE : BooleanNumber.FALSE,
  })
}

export function refreshSheetRender(runtime: UniverRuntime, sheetId: string): void {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  if (!workbook) return
  const render = runtime.univer
    .__getInjector()
    .get(IRenderManagerService)
    .getRenderById(workbook.getId())
  if (!render) return
  // Direction changes move the header viewports even without frozen panes.
  // Reuse the same controller hook as sheet activation, then notify selection
  // renderers of the new coordinates. reCalculate() alone emits no change.
  const panes = render.with(HeaderFreezeRenderController) as unknown as { _refreshCurrent(): void }
  panes._refreshCurrent()
  const manager = render.with(SheetSkeletonManagerService)
  const target = { sheetId, commandId: SetWorksheetRightToLeftMutation.id }
  manager.makeDirty(target)
  manager.setCurrent(target)
}
