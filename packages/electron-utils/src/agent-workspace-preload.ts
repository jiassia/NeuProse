import { contextBridge, ipcRenderer } from 'electron'
import type { IpcRendererEvent } from 'electron'
import {
  AGENT_WORKSPACE_CHANNELS,
  type AgentWorkspaceApi,
  type AgentWorkspaceRequest,
} from './agent-workspace-wire'
import { AGENT_UI_CHANNELS } from '../../agent-runtime/src/ui-contracts'
import { installAgentImagePaste } from './agent-image-paste'
import { installAgentExtensionsBridge } from './agent-extensions-preload'

export function installAgentWorkspaceBridge(): void {
  installAgentExtensionsBridge()
  installAgentImagePaste()
  let active = false
  ipcRenderer.on(AGENT_WORKSPACE_CHANNELS.probeReady, () =>
    ipcRenderer.send(AGENT_WORKSPACE_CHANNELS.ready, { ready: active }),
  )
  const api: AgentWorkspaceApi = {
    onRequest(handler, dispose) {
      if (active) throw new Error('A live workspace authority is already registered')
      active = true
      const listener = (_event: IpcRendererEvent, request: AgentWorkspaceRequest) => {
        Promise.resolve()
          .then(() => handler(request))
          .then(
            (result) => {
              if ('kind' in result && result.kind === 'agent-workspace-handler-error') {
                ipcRenderer.send(AGENT_WORKSPACE_CHANNELS.response, {
                  requestId: request.requestId,
                  ok: false,
                  error: result.error,
                })
              } else {
                ipcRenderer.send(AGENT_WORKSPACE_CHANNELS.response, {
                  requestId: request.requestId,
                  ok: true,
                  result,
                })
              }
            },
            (error: unknown) =>
              ipcRenderer.send(AGENT_WORKSPACE_CHANNELS.response, {
                requestId: request.requestId,
                ok: false,
                error: {
                  code:
                    error &&
                    typeof error === 'object' &&
                    typeof (error as { code?: unknown }).code === 'string'
                      ? (error as { code: string }).code
                      : 'INTERNAL_ERROR',
                  message: error instanceof Error ? error.message : 'Authority operation failed',
                  sideEffect:
                    error &&
                    typeof error === 'object' &&
                    (error as { sideEffect?: unknown }).sideEffect === 'none'
                      ? 'none'
                      : 'may-have-occurred',
                },
              }),
          )
      }
      ipcRenderer.on(AGENT_WORKSPACE_CHANNELS.request, listener)
      ipcRenderer.send(AGENT_WORKSPACE_CHANNELS.ready, { ready: true })
      return () => {
        active = false
        let disposed = false
        try {
          if (dispose) {
            dispose()
            disposed = true
          }
        } finally {
          ipcRenderer.removeListener(AGENT_WORKSPACE_CHANNELS.request, listener)
          ipcRenderer.send(AGENT_WORKSPACE_CHANNELS.ready, { ready: false, disposed })
        }
      }
    },
  }
  contextBridge.exposeInMainWorld('agentWorkspace', api)
  contextBridge.exposeInMainWorld('agentRuntime', {
    invoke: (command: unknown) => ipcRenderer.invoke(AGENT_UI_CHANNELS.invoke, command),
    onConfigurationChanged: (handler: () => void) => {
      const listener = () => handler()
      ipcRenderer.on('ai:settings-changed', listener)
      return () => ipcRenderer.removeListener('ai:settings-changed', listener)
    },
    subscribe: (handler: (event: unknown) => void) => {
      const listener = (_event: IpcRendererEvent, event: unknown) => handler(event)
      ipcRenderer.on(AGENT_UI_CHANNELS.event, listener)
      return () => ipcRenderer.removeListener(AGENT_UI_CHANNELS.event, listener)
    },
  })
}
