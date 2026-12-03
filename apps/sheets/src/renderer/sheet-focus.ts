interface Sheet {
  getSheetId(): string
}
interface Workbook {
  getActiveSheet(allowNull: true): Sheet | null
  setActiveSheet(sheet: unknown): void
}
interface SheetTarget extends Sheet {
  getWorkbook?: () => Workbook
  _fWorkbook?: { setActiveSheet(sheetId: string): unknown }
}

const focusVersions = new WeakMap<object, number>()

export function keepActiveSheet<T>(worksheet: Sheet, run: () => T): T {
  const facade = worksheet as SheetTarget
  const workbook = facade.getWorkbook?.()
  const version = workbook ? focusVersions.get(workbook) : undefined
  const before = workbook?.getActiveSheet(true)
  const patchedId = worksheet.getSheetId()
  const restore = (): void => {
    if (!workbook || !before || before.getSheetId() === patchedId) return
    if (focusVersions.get(workbook) !== version) return
    const current = workbook.getActiveSheet(true)
    if (current && current !== before && current.getSheetId() === patchedId) {

      const fWorkbook = facade._fWorkbook
      if (fWorkbook) fWorkbook.setActiveSheet(before.getSheetId())
      else workbook.setActiveSheet(before)
    }
  }
  try {
    return run()
  } finally {
    restore()
    queueMicrotask(restore)
    setTimeout(restore, 0)
    setTimeout(restore, 60)
  }
}

export function focusWorksheet(worksheet: Sheet, activate: () => void): void {
  const workbook = (worksheet as SheetTarget).getWorkbook?.()
  if (workbook) focusVersions.set(workbook, (focusVersions.get(workbook) ?? 0) + 1)
  activate()
}
