import { contextBridge, ipcRenderer } from 'electron'
import type { ZhihuKnowledgeApi, ZhihuKnowledgeSettingsApi } from '../../ui/src/zhihu-knowledge'
import { ZHIHU_CHANNELS as channels } from './zhihu-knowledge-wire'

export function installZhihuKnowledgeBridge(settings = false): void {
  const api: ZhihuKnowledgeApi = {
    status: () => ipcRenderer.invoke(channels.status),
    search: (query, requestId) => ipcRenderer.invoke(channels.search, query, requestId),
    answers: (question, cursor, requestId) => ipcRenderer.invoke(channels.answers, question, cursor, requestId),
    questions: (query, requestId) => ipcRenderer.invoke(channels.questions, query, requestId),
    webSearch: (query, requestId) => ipcRenderer.invoke(channels.webSearch, query, requestId),
    hotList: requestId => ipcRenderer.invoke(channels.hotList, requestId),
    ownWorks: (cursor, requestId) => ipcRenderer.invoke(channels.ownWorks, cursor, requestId),
    ownComments: (selectionId, cursor, requestId) => ipcRenderer.invoke(channels.ownComments, selectionId, cursor, requestId),
    revokeOwn: () => ipcRenderer.invoke(channels.revokeOwn),
    cancel: requestId => ipcRenderer.invoke(channels.cancel, requestId),
    openSettings: () => ipcRenderer.invoke(channels.openSettings),
    openExternal: url => ipcRenderer.invoke(channels.openExternal, url),
  }
  contextBridge.exposeInMainWorld('zhihuKnowledge', api)
  if (!settings) return
  const settingsApi: ZhihuKnowledgeSettingsApi = {
    status: api.status,
    test: (draft, requestId) => ipcRenderer.invoke(channels.test, draft, requestId),
    save: (secret, enabled) => ipcRenderer.invoke(channels.save, secret, enabled),
    setEnabled: enabled => ipcRenderer.invoke(channels.setEnabled, enabled),
    remove: () => ipcRenderer.invoke(channels.remove),
    cancel: api.cancel,
  }
  contextBridge.exposeInMainWorld('zhihuKnowledgeSettings', settingsApi)
}
