import { dialog } from 'electron'
import type { BrowserWindow } from 'electron'

let showing = false

export function showErrorDialog(win: BrowserWindow | null, message: string, err: unknown): void {
  if (showing) return
  showing = true
  const options = {
    type: 'error' as const,
    message,
    detail: err instanceof Error ? err.message : String(err),
  }
  const shown =
    win && !win.isDestroyed() ? dialog.showMessageBox(win, options) : dialog.showMessageBox(options)
  void shown.finally(() => {
    showing = false
  })
}
