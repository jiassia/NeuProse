import { join } from 'node:path'
import { WebContentsView, ipcMain, type BrowserWindow, type WebContents } from 'electron'
import { HOME_CHANNELS, type SettingsSection } from '../shared/home-api'
import { isSettledRect } from '../shared/tab-drag-geometry'

interface SettingsOverlay {
  view: WebContentsView
  ready: boolean
  section: SettingsSection
  dismiss: () => void
  onDismiss: Set<(loaded: boolean) => void>
}

const overlays = new Map<BrowserWindow, SettingsOverlay>()

export function isSettingsOverlay(contents: WebContents): boolean {
  return [...overlays.values()].some(({ view }) => view.webContents === contents)
}

/** Hand off the last edits while the parent window can still host beforeunload. */
export async function finishSettingsOverlayClose(host: BrowserWindow): Promise<void> {
  const overlay = overlays.get(host)
  const contents = overlay?.view.webContents
  if (!overlay?.ready || !contents || contents.isDestroyed()) return
  const closed = await new Promise<boolean>(done => {
    const onClosed = () => {
      clearTimeout(timer)
      done(true)
    }
    const timer = setTimeout(() => {
      contents.off('destroyed', onClosed)
      done(false)
    }, 750)
    contents.once('destroyed', onClosed)
    try { contents.close({ waitForBeforeUnload: true }) } catch {
      clearTimeout(timer)
      contents.off('destroyed', onClosed)
      done(false)
    }
  })
  if (closed) overlay.dismiss()
}

export function focusSettingsOverlay(host: BrowserWindow): boolean {
  const overlay = overlays.get(host)
  if (!overlay?.ready || overlay.view.webContents.isDestroyed()) return false
  overlay.view.webContents.focus()
  return true
}

export function raiseSettingsOverlay(host: BrowserWindow): void {
  const overlay = overlays.get(host)
  if (!overlay || host.isDestroyed()) return
  host.contentView.addChildView(overlay.view)
  if (host.isFocused()) focusSettingsOverlay(host)
}

export function registerSettingsOverlayIpc(): void {
  ipcMain.on(HOME_CHANNELS.closeSettingsOverlay, (event) => {
    if (event.senderFrame !== event.sender.mainFrame) return
    for (const overlay of overlays.values()) {
      if (overlay.view.webContents !== event.sender) continue
      overlay.dismiss()
      break
    }
  })
}

export function showSettingsOverlay(
  host: BrowserWindow,
  section: SettingsSection,
  restoreFocus: () => void,
  onDismiss?: (loaded: boolean) => void,
): void {
  const existing = overlays.get(host)
  if (existing) {
    existing.section = section
    if (onDismiss) existing.onDismiss.add(onDismiss)
    if (existing.ready) {
      existing.view.webContents.send(HOME_CHANNELS.openSettings, { section })
      raiseSettingsOverlay(host)
    }
    return
  }

  const view = new WebContentsView({
    webPreferences: {
      preload: join(__dirname, '../preload/index.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })
  view.setBackgroundColor('#00000000')
  view.setVisible(false)
  host.contentView.addChildView(view)

  const layout = () => {
    if (host.isDestroyed()) return
    const { width, height } = host.getContentBounds()
    const bounds = { x: 0, y: 0, width, height }
    if (isSettledRect(bounds)) view.setBounds(bounds)
  }
  const resize = () => {
    layout()
    setImmediate(() => {
      if (overlays.get(host) === overlay) layout()
    })
  }
  const focus = () => focusSettingsOverlay(host)
  const dismiss = () => {
    if (overlays.get(host) !== overlay) return
    overlays.delete(host)
    host.off('resize', resize).off('restore', resize).off('focus', focus).off('closed', dismiss)
    if (!host.isDestroyed()) host.contentView.removeChildView(view)
    if (!view.webContents.isDestroyed()) view.webContents.close()
    if (!host.isDestroyed() && host.isFocused()) restoreFocus()
    for (const callback of overlay.onDismiss) callback(overlay.ready)
  }
  const overlay: SettingsOverlay = {
    view,
    ready: false,
    section,
    dismiss,
    onDismiss: new Set(onDismiss ? [onDismiss] : []),
  }
  overlays.set(host, overlay)
  host.on('resize', resize).on('restore', resize).on('focus', focus).once('closed', dismiss)
  view.webContents.once('render-process-gone', dismiss)
  layout()

  const devUrl = process.env.ELECTRON_RENDERER_URL
  const extensions = section === 'extensions'
  const file = extensions ? 'extensions-overlay.html' : 'index.html'
  const loaded = devUrl
    ? view.webContents.loadURL(extensions ? `${devUrl}/${file}` : `${devUrl}/?settingsOverlay=1`)
    : view.webContents.loadFile(join(__dirname, '../renderer', file),
        extensions ? undefined : { query: { settingsOverlay: '1' } })
  void loaded.then(() => {
    if (overlays.get(host) !== overlay) return
    overlay.ready = true
    view.webContents.send(HOME_CHANNELS.openSettings, { section: overlay.section })
    view.setVisible(true)
    raiseSettingsOverlay(host)
  }, dismiss)
}
