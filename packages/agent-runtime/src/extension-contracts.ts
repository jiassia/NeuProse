import type { Lang } from '../../i18n/src/index'

export interface AgentMcpConfiguration {
  extensionId: string
  version: string
  enabled: boolean
  transport:
    | { kind: 'http'; url: string }
    | {
        kind: 'stdio'
        command: string
        args: string[]
        cwd: string
        environment?: Record<string, string>
      }
}

export type AgentToolScope = 'builtin' | 'app' | 'user'
export type AgentToolKind = 'native' | 'macro' | 'script'
export type AgentToolEffect = 'read' | 'write'

export interface AgentToolMacroStep {
  tool: string
  input: Record<string, unknown>
}

export interface AgentToolCatalogEntry {
  toolId: string
  name: string
  description: string
  scope: AgentToolScope
  kind: AgentToolKind
  enabled: boolean
  sourceLabel?: string
  version?: string
  effect?: AgentToolEffect
  inputSchema?: unknown
  definitionPreview?: string
  scriptCode?: string
  tags?: string[]
}

export interface AgentUserToolCreateInput {
  toolId: string
  name: string
  description: string
  kind: 'macro' | 'script'
  effect?: AgentToolEffect
  version?: string
  inputSchema?: Record<string, unknown>
  steps?: AgentToolMacroStep[]
  entryRuntime?: 'python' | 'node' | 'powershell'
  scriptCode?: string
  tags?: string[]
}

export type AgentExtensionCatalogScope = 'tools' | 'skills' | 'mcp'

export type AgentExtensionCommand =
  | { type: 'list'; scope?: AgentExtensionCatalogScope; offset?: number; limit?: number; query?: string }
  | { type: 'marketplace-list'; refresh?: boolean }
  | { type: 'marketplace-install'; id: string; revision: string }
  | { type: 'marketplace-open'; id?: string }
  | { type: 'skill-enable'; skillId: string; enabled: boolean }
  | { type: 'skill-import'; sourceKind: 'folder' | 'markdown' | 'zip' }
  | { type: 'skill-delete'; skillId: string }
  | { type: 'mcp-register'; config: AgentMcpConfiguration }
  | { type: 'mcp-connect' | 'mcp-disconnect' | 'mcp-health' | 'mcp-delete'; extensionId: string }
  | { type: 'mcp-enable'; extensionId: string; enabled: boolean }
  | { type: 'mcp-credential-set'; extensionId: string; bearerToken: string }
  | { type: 'mcp-credential-clear'; extensionId: string }
  | { type: 'tool-create'; tool: AgentUserToolCreateInput }
  | { type: 'tool-enable'; toolId: string; enabled: boolean }
  | { type: 'tool-delete'; toolId: string }

export type AgentExtensionReply =
  | { ok: true; value: unknown }
  | { ok: false; error: { code: string; message: string } }

export interface MarketplaceCopy {
  name: string
  description: string
}

export type MarketplaceLocalizations = Partial<Record<Lang, MarketplaceCopy>>

export interface MarketplaceItem extends MarketplaceCopy {
  id: string
  kind: 'skill' | 'mcp'
  localizations?: MarketplaceLocalizations
  publisher: string
  official: boolean
  version: string
  revision: string
  installed: boolean
  endpoint?: string
  requiresToken?: boolean
}

export interface MarketplaceListing {
  items: MarketplaceItem[]
  offline: boolean
}
