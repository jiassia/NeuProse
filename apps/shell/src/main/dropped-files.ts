import { partitionDropPayload } from '@neuprose/electron-utils'

export interface DroppedFilesDeps {

  openDocumentPath: (path: string) => boolean

  revealShellWindow: () => void

  showWarning: (message: string) => void

  unsupportedMessage: (exts: string[]) => string
}

export function handleDroppedFiles(raw: unknown, deps: DroppedFilesDeps): void {
  const { supported, unsupportedExts } = partitionDropPayload(raw)
  let opened = false
  for (const path of supported) opened = deps.openDocumentPath(path) || opened
  if (opened) deps.revealShellWindow()
  if (unsupportedExts.length > 0) deps.showWarning(deps.unsupportedMessage(unsupportedExts))
}
