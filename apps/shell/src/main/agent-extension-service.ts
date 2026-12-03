import { randomUUID } from 'node:crypto'
import {
  closeSync,
  existsSync,
  fsyncSync,
  mkdirSync,
  openSync,
  readFileSync,
  renameSync,
  writeFileSync,
} from 'node:fs'
import { join } from 'node:path'
import type { IpcMain, IpcMainInvokeEvent } from 'electron'
import type {
  AgentExtensionCommand,
  AgentExtensionReply,
  AgentUserToolCreateInput,
} from '../../../../packages/agent-runtime/src/extension-contracts'
import { SkillCatalog } from './skill-catalog'
import { importSkillDir, importSkillMd, importSkillZip, removeSkill } from './imported-skills'
import type { createAgentMcpCredentials } from './agent-mcp-credentials'
import {
  ExplicitMcpClientRegistry,
  type ExplicitMcpConfig,
  type ExplicitMcpOptions,
} from './explicit-mcp-client'
import {
  USER_TOOL_ID_PATTERN, DSH_RESERVED_TOOL_IDS,
  createTool,
  deleteTool,
  listTools,
  readExtensionState,
  setToolEnabled,
  writeExtensionState,
  type AgentExtensionsState,
  type ScriptSourceApprover,
} from './agent-user-tools'

export const AGENT_EXTENSIONS_CHANNEL = 'neuprose:extensions'
export type { AgentExtensionCommand, AgentExtensionReply, AgentUserToolCreateInput }

export interface AgentExtensionServiceOptions {
  ipcMain: Pick<IpcMain, 'handle' | 'removeHandler'>
  userData: string
  builtinSkillsDirectory: string
  authorizeSender: (event: IpcMainInvokeEvent, command: AgentExtensionCommand) => boolean
  authorizeMcpCall?: ExplicitMcpOptions['authorizeCall']
  resolveHttpHeaders?: ExplicitMcpOptions['resolveHttpHeaders']
  recordMcpEvent?: ExplicitMcpOptions['recordEvent']
  httpCredentials?: Pick<
    ReturnType<typeof createAgentMcpCredentials>,
    'setBearerToken' | 'clear' | 'has'
  >

  chooseSkillSource?: (
    kind: 'folder' | 'markdown' | 'zip',
    event: IpcMainInvokeEvent,
  ) => Promise<string | undefined>

  onExtensionsChanged?(): void
  approveScriptSource?: ScriptSourceApprover
}
interface SavedConfig {
  config: ExplicitMcpConfig
  authorizationEvidenceRef: string
}
function record(value: unknown): value is Record<string, unknown> {
  return (
    value !== null &&
    typeof value === 'object' &&
    !Array.isArray(value) &&
    (Object.getPrototypeOf(value) === Object.prototype || Object.getPrototypeOf(value) === null)
  )
}
function string(value: unknown, max = 512): value is string {
  return (
    typeof value === 'string' &&
    value.trim().length > 0 &&
    value.length <= max &&
    !value.includes('\0')
  )
}
function exact(value: Record<string, unknown>, allowed: string[]): void {
  if (Object.keys(value).some((key) => !allowed.includes(key)))
    throw new Error('EXTENSION_COMMAND_INVALID')
}
export function parseAgentExtensionCommand(value: unknown): AgentExtensionCommand {
  if (
    !record(value) ||
    !string(value.type, 64) ||
    Buffer.byteLength(JSON.stringify(value)) > 256 * 1024
  )
    throw new Error('EXTENSION_COMMAND_INVALID')
  switch (value.type) {
    case 'list':
      exact(value, ['type', 'offset', 'limit', 'query'])
      if (
        (value.offset !== undefined &&
          (!Number.isSafeInteger(value.offset) || (value.offset as number) < 0)) ||
        (value.limit !== undefined &&
          (!Number.isSafeInteger(value.limit) ||
            (value.limit as number) < 1 ||
            (value.limit as number) > 1000)) ||
        (value.query !== undefined && (typeof value.query !== 'string' || value.query.length > 512))
      )
        throw new Error('EXTENSION_COMMAND_INVALID')
      break
    case 'skill-enable':
      exact(value, ['type', 'skillId', 'enabled'])
      if (!string(value.skillId) || typeof value.enabled !== 'boolean')
        throw new Error('EXTENSION_COMMAND_INVALID')
      break
    case 'skill-import':
      exact(value, ['type', 'sourceKind'])
      if (!['folder', 'markdown', 'zip'].includes(String(value.sourceKind)))
        throw new Error('EXTENSION_COMMAND_INVALID')
      break
    case 'skill-delete':
      exact(value, ['type', 'skillId'])
      if (!string(value.skillId, 512)) throw new Error('EXTENSION_COMMAND_INVALID')
      break
    case 'tool-create': {
      exact(value, ['type', 'tool'])
      if (!record(value.tool)) throw new Error('EXTENSION_COMMAND_INVALID')
      const tool = value.tool
      exact(tool, [
        'toolId',
        'name',
        'description',
        'kind',
        'effect',
        'version',
        'inputSchema',
        'steps',
        'entryRuntime',
        'scriptCode',
        'tags',
      ])
      if (
        typeof tool.toolId !== 'string' ||
        !USER_TOOL_ID_PATTERN.test(tool.toolId) ||
        !string(tool.name, 128) ||
        typeof tool.description !== 'string' ||
        tool.description.length > 2048 ||
        tool.description.includes('\0') ||
        (tool.kind !== 'macro' && tool.kind !== 'script') ||
        (tool.effect !== undefined && tool.effect !== 'read' && tool.effect !== 'write') ||
        (tool.version !== undefined && !string(tool.version, 64)) ||
        (tool.inputSchema !== undefined && !record(tool.inputSchema)) ||
        (tool.tags !== undefined &&
          (!Array.isArray(tool.tags) ||
            tool.tags.length > 20 ||
            tool.tags.some((item) => !string(item, 64))))
      )
        throw new Error('EXTENSION_COMMAND_INVALID')
      if (tool.kind === 'macro') {
        if (
          tool.entryRuntime !== undefined ||
          tool.scriptCode !== undefined ||
          !Array.isArray(tool.steps) ||
          tool.steps.length === 0 ||
          tool.steps.length > 50 ||
          tool.steps.some(
            (step) =>
              !record(step) ||
              Object.keys(step).some((k) => k !== 'tool' && k !== 'input') ||
              !string(step.tool, 128) ||
              (step.input !== undefined && !record(step.input)),
          )
        )
          throw new Error('EXTENSION_COMMAND_INVALID')
      } else {
        if (tool.entryRuntime === 'powershell') throw new Error('TOOL_RUNTIME_DISABLED')
        if (
          tool.steps !== undefined ||
          (tool.entryRuntime !== undefined && tool.entryRuntime !== 'node' && tool.entryRuntime !== 'python') ||
          !string(tool.scriptCode, 128 * 1024)
        )
          throw new Error('EXTENSION_COMMAND_INVALID')
      }
      break
    }
    case 'tool-enable':
      exact(value, ['type', 'toolId', 'enabled'])
      if (!string(value.toolId, 128) || typeof value.enabled !== 'boolean')
        throw new Error('EXTENSION_COMMAND_INVALID')
      break
    case 'tool-delete':
      exact(value, ['type', 'toolId'])
      if (!string(value.toolId, 128)) throw new Error('EXTENSION_COMMAND_INVALID')
      break
    case 'mcp-register':
      exact(value, ['type', 'config'])
      if (!record(value.config)) throw new Error('EXTENSION_COMMAND_INVALID')
      exact(value.config, ['extensionId', 'version', 'enabled', 'transport'])
      if (
        !string(value.config.extensionId, 128) ||
        !string(value.config.version, 128) ||
        typeof value.config.enabled !== 'boolean' ||
        !record(value.config.transport)
      )
        throw new Error('EXTENSION_COMMAND_INVALID')
      if (value.config.transport.kind === 'http') {
        exact(value.config.transport, ['kind', 'url'])
        if (!string(value.config.transport.url, 32768)) throw new Error('EXTENSION_COMMAND_INVALID')
      } else if (value.config.transport.kind === 'stdio') {
        exact(value.config.transport, ['kind', 'command', 'args', 'cwd', 'environment'])
        if (
          !string(value.config.transport.command, 32768) ||
          !string(value.config.transport.cwd, 32768) ||
          !Array.isArray(value.config.transport.args) ||
          value.config.transport.args.length > 128 ||
          value.config.transport.args.some(
            (a) => typeof a !== 'string' || a.length > 32768 || a.includes('\0'),
          ) ||
          (value.config.transport.environment !== undefined &&
            (!record(value.config.transport.environment) ||
              Object.values(value.config.transport.environment).some(
                (v) => typeof v !== 'string' || v.length > 32768,
              )))
        )
          throw new Error('EXTENSION_COMMAND_INVALID')
      } else throw new Error('EXTENSION_COMMAND_INVALID')
      break
    case 'mcp-credential-set':
      exact(value, ['type', 'extensionId', 'bearerToken'])
      if (
        !string(value.extensionId, 128) ||
        !string(value.bearerToken, 16384) ||
        /\s/.test(value.bearerToken)
      )
        throw new Error('EXTENSION_COMMAND_INVALID')
      break
    case 'mcp-credential-clear':
    case 'mcp-connect':
    case 'mcp-disconnect':
    case 'mcp-health':
    case 'mcp-delete':
      exact(value, ['type', 'extensionId'])
      if (!string(value.extensionId, 128)) throw new Error('EXTENSION_COMMAND_INVALID')
      break
    case 'mcp-enable':
      exact(value, ['type', 'extensionId', 'enabled'])
      if (!string(value.extensionId, 128) || typeof value.enabled !== 'boolean')
        throw new Error('EXTENSION_COMMAND_INVALID')
      break
    default:
      throw new Error('EXTENSION_COMMAND_INVALID')
  }
  return value as AgentExtensionCommand
}

export function installAgentExtensionIpc(options: AgentExtensionServiceOptions) {
  const skills = new SkillCatalog(options.userData, options.builtinSkillsDirectory)
  const mcp = new ExplicitMcpClientRegistry({
    authorizeCall: options.authorizeMcpCall ?? (() => false),
    resolveHttpHeaders: options.resolveHttpHeaders,
    recordEvent: options.recordMcpEvent,
  })
  const configPath = join(options.userData, 'agent-mcp-config.v1.json')
  const saved = new Map<string, SavedConfig>()
  const diagnostics: string[] = []
  if (existsSync(configPath)) {
    try {
      const bytes = readFileSync(configPath)
      if (bytes.length > 1024 * 1024) throw new Error('MCP_CONFIG_SIZE_LIMIT')
      const state: unknown = JSON.parse(bytes.toString('utf8'))
      if (
        !record(state) ||
        state.version !== 1 ||
        !Array.isArray(state.entries) ||
        state.entries.length > 100
      )
        throw new Error('MCP_CONFIG_INVALID')
      for (const entry of state.entries) {
        if (!record(entry) || !string(entry.authorizationEvidenceRef))
          throw new Error('MCP_CONFIG_INVALID')
        const parsed = parseAgentExtensionCommand({ type: 'mcp-register', config: entry.config })
        if (parsed.type !== 'mcp-register') throw new Error('MCP_CONFIG_INVALID')
        mcp.register(parsed.config, entry.authorizationEvidenceRef)
        saved.set(parsed.config.extensionId, {
          config: structuredClone(parsed.config),
          authorizationEvidenceRef: entry.authorizationEvidenceRef,
        })
      }
    } catch {
      diagnostics.push('MCP_CONFIG_INVALID')
    }
  }
  const syncExtensionState = (mutator: (state: AgentExtensionsState) => void) => {
    let current: AgentExtensionsState
    try {
      current = readExtensionState(options.userData)
    } catch {
      current = { version: 1, tools: {}, skills: {}, mcp: {} }
    }
    mutator(current)
    writeExtensionState(options.userData, current)
  }
  const persist = (entries: Map<string, SavedConfig>) => {
    mkdirSync(options.userData, { recursive: true })
    const snapshot = JSON.stringify({ version: 1, entries: [...entries.values()] })
    if (Buffer.byteLength(snapshot) > 1024 * 1024) throw new Error('MCP_CONFIG_SIZE_LIMIT')
    const temp = `${configPath}.${randomUUID()}.tmp`,
      fd = openSync(temp, 'wx', 0o600)
    try {
      writeFileSync(fd, snapshot)
      fsyncSync(fd)
    } finally {
      closeSync(fd)
    }
    renameSync(temp, configPath)
  }
  let disposed = false
  const execute = async (
    event: IpcMainInvokeEvent,
    input: unknown,
  ): Promise<AgentExtensionReply> => {
    try {
      if (disposed) throw new Error('EXTENSION_SERVICE_CLOSED')
      const command = parseAgentExtensionCommand(input)
      if (!options.authorizeSender(event, command)) throw new Error('EXTENSION_SENDER_DENIED')
      let value: unknown
      switch (command.type) {
        case 'list': {
          const listDiagnostics: string[] = []
          const tools = listTools(options.userData, {
            includeDisabled: true,
            offset: command.offset,
            limit: command.limit,
            query: command.query,
            diagnostics: listDiagnostics,
          })
          value = {
            tools,
            skills: skills.list({
              includeDisabled: true,
              offset: command.offset,
              limit: command.limit,
              query: command.query,
            }),
            mcp: mcp
              .list()
              .filter((status) => saved.has(status.extensionId))
              .map((status) => ({
                ...status,
                ...(saved.get(status.extensionId)?.config.transport.kind === 'http'
                  ? {
                      httpCredentialConfigured:
                        options.httpCredentials?.has(status.extensionId) ?? false,
                    }
                  : {}),
              })),
            diagnostics: [...new Set([...diagnostics, ...listDiagnostics])],
          }
          break
        }
        case 'tool-create': {
          const entry = await createTool(options.userData, command.tool, {
            reservedToolIds: DSH_RESERVED_TOOL_IDS,
            approveScriptSource: options.approveScriptSource,
          })
          value = { toolId: entry.toolId, entry }
          break
        }
        case 'tool-enable': {
          const enabled = setToolEnabled(options.userData, command.toolId, command.enabled)
          value = { toolId: command.toolId, enabled }
          break
        }
        case 'tool-delete':
          deleteTool(options.userData, command.toolId)
          value = { toolId: command.toolId, deleted: true }
          break
        case 'skill-enable':
          skills.setEnabled(command.skillId, command.enabled)
          syncExtensionState((state) => {
            state.skills[command.skillId] = command.enabled
          })
          value = { skillId: command.skillId, enabled: command.enabled }
          break
        case 'skill-import': {
          if (!options.chooseSkillSource) throw new Error('SKILL_IMPORT_PICKER_UNAVAILABLE')
          const path = await options.chooseSkillSource(command.sourceKind, event)
          if (!path) {
            value = { cancelled: true }
            break
          }
          const imported =
            command.sourceKind === 'folder'
              ? importSkillDir(path, options.userData)
              : command.sourceKind === 'markdown'
                ? importSkillMd(path, options.userData)
                : await importSkillZip(path, options.userData)
          value = { skillId: `imported:${imported.name}`, name: imported.name }
          break
        }
        case 'skill-delete': {
          const matched = skills
            .list({ includeDisabled: true, limit: 1000 })
            .find((item) => item.skillId === command.skillId)
          if (command.skillId.startsWith('builtin:') || matched?.source === 'builtin') {
            throw new Error('SKILL_BUILTIN_CANNOT_DELETE')
          }
          if (!command.skillId.startsWith('imported:')) {
            throw new Error('SKILL_NOT_FOUND')
          }
          const folderName = command.skillId.slice('imported:'.length)
          try {
            removeSkill(folderName, options.userData)
          } catch (error) {
            if (error instanceof Error && /unknown skill/i.test(error.message)) {
              throw new Error('SKILL_NOT_FOUND', { cause: error })
            }
            throw error
          }
          syncExtensionState((state) => {
            delete state.skills[command.skillId]
          })
          value = { skillId: command.skillId, deleted: true }
          break
        }
        case 'mcp-register': {
          if (saved.size >= 100) throw new Error('MCP_CONFIG_COUNT_LIMIT')
          if (saved.has(command.config.extensionId)) throw new Error('MCP_EXTENSION_CONFLICT')

          const validator = new ExplicitMcpClientRegistry({ authorizeCall: () => false })
          const evidence = `host-user-config:${randomUUID()}`
          validator.register(command.config, evidence)
          const entry = {
            config: structuredClone(command.config),
            authorizationEvidenceRef: evidence,
          }
          const next = new Map(saved)
          next.set(command.config.extensionId, entry)
          persist(next)
          saved.set(command.config.extensionId, entry)
          syncExtensionState((state) => {
            state.mcp[command.config.extensionId] = command.config.enabled
          })
          value = mcp.register(command.config, evidence)
          break
        }
        case 'mcp-connect':
          if (!saved.has(command.extensionId)) throw new Error('MCP_EXTENSION_NOT_FOUND')
          value = await mcp.connect(command.extensionId)
          break
        case 'mcp-disconnect':
          if (!saved.has(command.extensionId)) throw new Error('MCP_EXTENSION_NOT_FOUND')
          await mcp.disconnect(command.extensionId)
          value = mcp.status(command.extensionId)
          break
        case 'mcp-health':
          if (!saved.has(command.extensionId)) throw new Error('MCP_EXTENSION_NOT_FOUND')
          value = await mcp.health(command.extensionId)
          break
        case 'mcp-enable': {
          const entry = saved.get(command.extensionId)
          if (!entry) throw new Error('MCP_EXTENSION_NOT_FOUND')

          value = await mcp.setEnabled(command.extensionId, command.enabled)
          entry.config.enabled = mcp.status(command.extensionId).enabled
          persist(saved)
          syncExtensionState((state) => {
            state.mcp[command.extensionId] = entry.config.enabled
          })
          break
        }
        case 'mcp-delete': {
          if (!saved.has(command.extensionId)) throw new Error('MCP_EXTENSION_NOT_FOUND')
          await mcp.setEnabled(command.extensionId, false)
          const next = new Map(saved)
          next.delete(command.extensionId)
          persist(next)
          saved.delete(command.extensionId)
          options.httpCredentials?.clear(command.extensionId)
          syncExtensionState((state) => {
            delete state.mcp[command.extensionId]
          })
          value = { extensionId: command.extensionId, deleted: true }
          break
        }
        case 'mcp-credential-set':
        case 'mcp-credential-clear': {
          const entry = saved.get(command.extensionId)
          if (!entry || entry.config.transport.kind !== 'http')
            throw new Error('MCP_HTTP_CONFIGURATION_REQUIRED')
          if (!options.httpCredentials) throw new Error('MCP_CREDENTIALS_UNAVAILABLE')
          if (command.type === 'mcp-credential-set')
            options.httpCredentials.setBearerToken(
              command.extensionId,
              entry.config.transport.url,
              command.bearerToken,
            )
          else options.httpCredentials.clear(command.extensionId)
          await mcp.disconnect(command.extensionId)
          value = {
            extensionId: command.extensionId,
            httpCredentialConfigured: options.httpCredentials.has(command.extensionId),
            reconnectRequired: true,
          }
          break
        }
      }
      if (command.type !== 'list' && command.type !== 'mcp-health') options.onExtensionsChanged?.()
      return { ok: true, value }
    } catch (error) {
      const message = error instanceof Error ? error.message : ''
      const code = /^[A-Z][A-Z0-9_]+$/.test(message)
        ? message
        : /skill of that name is already there/i.test(message)
          ? 'SKILL_NAME_CONFLICT'
          : /symlink|unsafe entry name/i.test(message)
            ? 'SKILL_PATH_DENIED'
            : /10 MB import cap/i.test(message)
              ? 'SKILL_SIZE_LIMIT'
              : /SKILL\.md|frontmatter/i.test(message)
                ? 'SKILL_FORMAT_INVALID'
                : 'EXTENSION_OPERATION_FAILED'
      return { ok: false, error: { code, message: code } }
    }
  }
  options.ipcMain.handle(AGENT_EXTENSIONS_CHANNEL, execute)
  return {
    skills,
    mcp,
    execute,
    async dispose() {
      disposed = true
      options.ipcMain.removeHandler(AGENT_EXTENSIONS_CHANNEL)
      await mcp.shutdown()
    },
  }
}
