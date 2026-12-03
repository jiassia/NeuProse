import { contextBridge, ipcRenderer } from 'electron'
import type {
  AgentExtensionCommand,
  AgentExtensionReply,
} from '../../agent-runtime/src/extension-contracts'

export const AGENT_EXTENSIONS_CHANGED_CHANNEL = 'neuprose:extensions:changed'

export interface AgentExtensionsBridge {
  openManager(): Promise<boolean>
  invoke(command: AgentExtensionCommand): Promise<AgentExtensionReply>
  onChanged?(listener: () => void): () => void
}

export function installAgentExtensionsBridge(): void {
  const bridge: AgentExtensionsBridge = {
    openManager: () => ipcRenderer.invoke('neuprose:open-extensions'),
    invoke: (command) => ipcRenderer.invoke('neuprose:extensions', command),
    onChanged(listener) {
      let active = true
      const wrapper = () => { if (active) listener() }
      ipcRenderer.on(AGENT_EXTENSIONS_CHANGED_CHANNEL, wrapper)
      return () => {
        if (!active) return
        active = false
        ipcRenderer.removeListener(AGENT_EXTENSIONS_CHANGED_CHANNEL, wrapper)
      }
    },
  }
  contextBridge.exposeInMainWorld('agentExtensions', bridge)
}

declare global {
  interface Window {
    agentExtensions?: AgentExtensionsBridge
  }
}
