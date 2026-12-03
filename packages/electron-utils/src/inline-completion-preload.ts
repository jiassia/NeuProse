import { contextBridge, ipcRenderer } from 'electron'
import { INLINE_COMPLETION_CHANNELS, type InlineCompletionApi } from './inline-completion-wire'

export function installInlineCompletionBridge(): void {
  const api: InlineCompletionApi = {
    getStatus: () => ipcRenderer.invoke(INLINE_COMPLETION_CHANNELS.status),
    request: input => ipcRenderer.invoke(INLINE_COMPLETION_CHANNELS.request, input),
    cancel: requestId => ipcRenderer.invoke(INLINE_COMPLETION_CHANNELS.cancel, requestId),
    onSettingsChanged: handler => {
      const listener = () => handler()
      ipcRenderer.on('ai:settings-changed', listener)
      return () => ipcRenderer.removeListener('ai:settings-changed', listener)
    },
  }
  contextBridge.exposeInMainWorld('inlineCompletion', api)
}
