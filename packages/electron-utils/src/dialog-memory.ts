import { basename, dirname, join } from 'node:path'

import type {
  BrowserWindow,
  Dialog,
  OpenDialogOptions,
  OpenDialogReturnValue,
  SaveDialogOptions,
  SaveDialogReturnValue,
} from 'electron'

const lastUsedDirectoryByDialog = new WeakMap<Dialog, string>()

function withRememberedDirectory<T extends OpenDialogOptions | SaveDialogOptions>(
  dialog: Dialog,
  options: T,
  fallbackDir?: string | (() => string),
): T {

  if (options.defaultPath !== undefined && basename(options.defaultPath) !== options.defaultPath) {
    return options
  }
  let lastDir = lastUsedDirectoryByDialog.get(dialog)
  if (!lastDir) {
    try {
      lastDir = typeof fallbackDir === 'function' ? fallbackDir() : fallbackDir
    } catch {

    }
  }
  if (!lastDir) return options
  if (options.defaultPath === undefined) return { ...options, defaultPath: lastDir }

  if (basename(options.defaultPath) === options.defaultPath) {
    return { ...options, defaultPath: join(lastDir, options.defaultPath) }
  }
  return options
}

export async function showOpenDialogWithMemory(
  dialog: Dialog,
  parent: BrowserWindow | null | undefined,
  options: OpenDialogOptions,
  fallbackDir?: string,
): Promise<OpenDialogReturnValue> {
  const withDir = withRememberedDirectory(dialog, options, fallbackDir)
  const result = parent
    ? await dialog.showOpenDialog(parent, withDir)
    : await dialog.showOpenDialog(withDir)
  const picked = result.filePaths[0]
  if (!result.canceled && picked) {
    lastUsedDirectoryByDialog.set(
      dialog,
      options.properties?.includes('openDirectory') ? picked : dirname(picked),
    )
  }
  return result
}

export function saveAsSuggestion(
  sourcePath: string | null | undefined,
  defaultName: string,
): string {
  return sourcePath ? join(dirname(sourcePath), defaultName) : defaultName
}

export async function showSaveDialogWithMemory(
  dialog: Dialog,
  parent: BrowserWindow | null | undefined,
  options: SaveDialogOptions,
  fallbackDir?: string | (() => string),
): Promise<SaveDialogReturnValue> {
  const withDir = withRememberedDirectory(dialog, options, fallbackDir)
  const result = parent
    ? await dialog.showSaveDialog(parent, withDir)
    : await dialog.showSaveDialog(withDir)
  if (!result.canceled && result.filePath) {
    lastUsedDirectoryByDialog.set(dialog, dirname(result.filePath))
  }
  return result
}
