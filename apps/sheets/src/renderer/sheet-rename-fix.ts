import { Workbook } from '@univerjs/core'

interface SheetLike {
  getName(): string
}

export interface WorkbookProtoLike {
  getActiveSheet(allowNull: true): SheetLike | null | undefined
  getSheets(): SheetLike[]
  checkSheetName(name: string): boolean
  uniqueSheetName(name?: string): string
  generateNewSheetName(name: string): string
}

export function patchCheckSheetName(proto: WorkbookProtoLike): { dispose(): void } {
  const originalCheck = proto.checkSheetName
  const originalUnique = proto.uniqueSheetName
  const originalGenerate = proto.generateNewSheetName

  let minting = false
  proto.uniqueSheetName = function (name?: string) {
    minting = true
    try {
      return originalUnique.call(this, name)
    } finally {
      minting = false
    }
  }
  proto.generateNewSheetName = function (name: string) {
    minting = true
    try {
      return originalGenerate.call(this, name)
    } finally {
      minting = false
    }
  }
  proto.checkSheetName = function (name: string) {
    if (!minting) {
      const active = this.getActiveSheet(true)
      const activeName = active?.getName()
      if (
        activeName !== undefined &&
        activeName !== name &&
        activeName.toLowerCase() === name.toLowerCase()
      ) {
        return this.getSheets().some(
          (sheet) => sheet !== active && sheet.getName().toLowerCase() === name.toLowerCase(),
        )
      }
    }
    return originalCheck.call(this, name)
  }
  return {
    dispose() {
      proto.checkSheetName = originalCheck
      proto.uniqueSheetName = originalUnique
      proto.generateNewSheetName = originalGenerate
    },
  }
}

export function installSheetRenameFix(): { dispose(): void } {

  return patchCheckSheetName(Workbook.prototype as unknown as WorkbookProtoLike)
}
