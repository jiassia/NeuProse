import { contextBridge, ipcRenderer } from 'electron'
import type { WritingBridge } from '../../ui/src/zhihu-writing'

const call = (action: string, ...args: unknown[]) =>
  ipcRenderer.invoke('neuprose:zhihu-writing', action, ...args)
const api: WritingBridge = {
  load: () => call('load'),
  store: (...args) => call('store', ...args),
  attachment: (...args) => call('attachment', ...args),
  suggest: (...args) => call('suggest', ...args),
  reviewGaps: (...args) => call('reviewGaps', ...args),
  cancelModelRequest: (...args) => call('cancelModelRequest', ...args),
  compose: (...args) => call('compose', ...args),
  exportDraft: (...args) => call('export', ...args),
  openFile: (...args) => call('open', ...args),
  openSource: (...args) => call('source', ...args),
}
contextBridge.exposeInMainWorld('zhihuWriting', api)
