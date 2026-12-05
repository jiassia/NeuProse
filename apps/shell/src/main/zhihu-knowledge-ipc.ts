import type { IpcMain, IpcMainInvokeEvent, WebContents } from 'electron'
import { ZHIHU_CHANNELS as channels } from '../../../../packages/electron-utils/src/zhihu-knowledge-wire'
import type { ZhihuKnowledgeService } from './zhihu-knowledge-service'
import { zhihuExternalUrl, zhihuFailure } from './zhihu-transport'

export function installZhihuKnowledgeIpc(options: {
  ipcMain: IpcMain
  service: ZhihuKnowledgeService
  canLookup(sender: WebContents): boolean
  canManage(sender: WebContents): boolean
  openSettings(sender: WebContents): void
  openExternal(url: string): Promise<void>
}) {
  const { ipcMain, service } = options
  const observed = new WeakSet<WebContents>()
  const valid = (event: IpcMainInvokeEvent) => !event.sender.isDestroyed()
    && !!event.senderFrame && event.senderFrame === event.sender.mainFrame

  function owner(sender: WebContents): string {
    const id = `ipc:${sender.id}`
    if (!observed.has(sender)) {
      observed.add(sender)
      const cancel = () => service.cancelOwner(id)
      sender.once('destroyed', cancel)
      sender.on('did-navigate', cancel)
    }
    return id
  }

  const manage = (event: IpcMainInvokeEvent) => valid(event) && options.canManage(event.sender)
  const lookup = (event: IpcMainInvokeEvent) => valid(event) && options.canLookup(event.sender)
  ipcMain.handle(channels.status, event => {
    if (!manage(event) && !lookup(event)) throw new Error('ZHIHU_FORBIDDEN')
    return service.status()
  })
  ipcMain.handle(channels.openSettings, event => {
    if (!manage(event) && !lookup(event)) return false
    options.openSettings(event.sender)
    return true
  })
  ipcMain.handle(channels.openExternal, async (event, value: unknown) => {
    if (!manage(event) && !lookup(event)) return false
    const url = zhihuExternalUrl(value)
    if (!url) return false
    try { await options.openExternal(url); return true }
    catch { return false }
  })
  ipcMain.handle(channels.cancel, (event, requestId: unknown) =>
    (manage(event) || lookup(event)) && service.cancel(owner(event.sender), requestId))
  for (const route of ['search', 'questions', 'webSearch'] as const) {
    ipcMain.handle(channels[route], (event, query: unknown, requestId?: unknown) => lookup(event)
      ? service.query(owner(event.sender), route, query, undefined, requestId) : zhihuFailure('forbidden'))
  }
  ipcMain.handle(channels.answers, (event, url: unknown, cursor?: unknown, requestId?: unknown) => lookup(event)
    ? service.query(owner(event.sender), 'answers', url, cursor, requestId) : zhihuFailure('forbidden'))
  ipcMain.handle(channels.hotList, (event, requestId?: unknown) => lookup(event)
    ? service.query(owner(event.sender), 'hotList', undefined, undefined, requestId) : zhihuFailure('forbidden'))
  ipcMain.handle(channels.ownWorks, (event, cursor?: unknown, requestId?: unknown) => lookup(event)
    ? service.ownWorks(owner(event.sender), cursor, requestId) : zhihuFailure('forbidden'))
  ipcMain.handle(channels.ownComments, (event, selectionId: unknown, cursor?: unknown, requestId?: unknown) => lookup(event)
    ? service.ownComments(owner(event.sender), selectionId, cursor, requestId) : zhihuFailure('forbidden'))
  ipcMain.handle(channels.revokeOwn, event => lookup(event) && service.revokeOwn(owner(event.sender)))
  ipcMain.handle(channels.test, (event, draft: unknown, requestId?: unknown) => manage(event)
    ? service.test(owner(event.sender), draft, requestId) : zhihuFailure('forbidden'))
  ipcMain.handle(channels.save, (event, secret: unknown, enable: unknown) => manage(event)
    ? service.save(secret, enable) : zhihuFailure('forbidden'))
  ipcMain.handle(channels.setEnabled, (event, enabled: unknown) => manage(event)
    ? service.setEnabled(enabled) : zhihuFailure('forbidden'))
  ipcMain.handle(channels.remove, event => manage(event) ? service.remove() : zhihuFailure('forbidden'))
  return () => {
    service.close()
    for (const channel of Object.values(channels)) ipcMain.removeHandler(channel)
  }
}
