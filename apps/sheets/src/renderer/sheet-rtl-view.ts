import { BooleanNumber, ICommandService } from '@univerjs/core'
import { IRenderManagerService } from '@univerjs/engine-render'
import { SetWorksheetRightToLeftCommand, SetWorksheetRightToLeftMutation } from '@univerjs/sheets'
import { SheetSkeletonManagerService } from '@univerjs/sheets-ui'

import type { UniverRuntime } from './univer-state'

interface RtlWorksheetLike {
  getSheet(): { getConfig(): { rightToLeft?: BooleanNumber } }
}

interface InjectorLike {
  get<T>(token: unknown): T
}

interface SkeletonManagerLike {
  reCalculate(): void
}

interface RenderUnitLike {
  with<T>(token: unknown): T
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

export function applyRightToLeftView(runtime: UniverRuntime, rtl: boolean): void {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getActiveSheet()
  if (!workbook || !worksheet) return
  runtime.univerAPI.syncExecuteCommand('sheet.command.set-worksheet-right-to-left', {
    unitId: workbook.getId(),
    subUnitId: worksheet.getSheetId(),
    rightToLeft: rtl ? BooleanNumber.TRUE : BooleanNumber.FALSE,
  })
}

export function refreshSheetRender(runtime: UniverRuntime | null | undefined): void {
  if (!runtime) return
  try {
    const workbook = runtime.univerAPI.getActiveWorkbook()
    if (!workbook) return
    const injector = (
      runtime.univer as unknown as { __getInjector(): InjectorLike }
    ).__getInjector()
    const render = injector
      .get<{ getRenderById(id: string): RenderUnitLike | null }>(IRenderManagerService)
      .getRenderById(workbook.getId())
    render?.with<SkeletonManagerLike>(SheetSkeletonManagerService).reCalculate()
  } catch {

  }
}
