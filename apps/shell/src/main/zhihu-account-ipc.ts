import type { IpcMain, IpcMainInvokeEvent, WebContents } from 'electron'
import { HOME_CHANNELS } from '../shared/home-api'
import type { ZhihuAccount } from './zhihu-account'
import { zhihuSiteUrl } from './zhihu-account'

/** Account IPC for shell windows only (the Home window and the settings overlay). */
export function installZhihuAccountIpc(options: {
  ipcMain: IpcMain
  account: ZhihuAccount
  allowed(sender: WebContents): boolean
  openExternal(url: string): Promise<void>
}) {
  const { ipcMain, account } = options
  const allowed = (event: IpcMainInvokeEvent) => !event.sender.isDestroyed()
    && !!event.senderFrame && event.senderFrame === event.sender.mainFrame && options.allowed(event.sender)
  const guard = <T>(handler: (event: IpcMainInvokeEvent, ...args: unknown[]) => T) =>
    (event: IpcMainInvokeEvent, ...args: unknown[]) => {
      if (!allowed(event)) throw new Error('ZHIHU_ACCOUNT_FORBIDDEN')
      return handler(event, ...args)
    }
  const channels = [
    HOME_CHANNELS.zhihuAccountStatus, HOME_CHANNELS.zhihuLogin, HOME_CHANNELS.zhihuLoginCancel,
    HOME_CHANNELS.zhihuLogout, HOME_CHANNELS.zhihuFollowees, HOME_CHANNELS.zhihuContents, HOME_CHANNELS.zhihuOpenExternal,
  ]
  ipcMain.handle(HOME_CHANNELS.zhihuAccountStatus, guard(() => account.status()))
  ipcMain.handle(HOME_CHANNELS.zhihuLogin, guard(() => account.login()))
  ipcMain.handle(HOME_CHANNELS.zhihuLoginCancel, guard(() => account.cancel()))
  ipcMain.handle(HOME_CHANNELS.zhihuLogout, guard(() => account.logout()))
  ipcMain.handle(HOME_CHANNELS.zhihuFollowees, guard((_event, query) => account.followees(query)))
  ipcMain.handle(HOME_CHANNELS.zhihuContents, guard((_event, query) => account.contents(query)))
  ipcMain.handle(HOME_CHANNELS.zhihuOpenExternal, guard(async (_event, value) => {
    const url = zhihuSiteUrl(value)
    if (!url) return false
    try { await options.openExternal(url); return true }
    catch { return false }
  }))
  return () => {
    account.close()
    for (const channel of channels) ipcMain.removeHandler(channel)
  }
}
