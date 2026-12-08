import { createHash, randomUUID } from 'node:crypto'
import { dirname, isAbsolute } from 'node:path'
import { Client } from '@modelcontextprotocol/sdk/client/index.js'
import {
  DEFAULT_INHERITED_ENV_VARS,
  StdioClientTransport,
} from '@modelcontextprotocol/sdk/client/stdio.js'
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js'
import type { Transport } from '@modelcontextprotocol/sdk/shared/transport.js'
import { ToolListChangedNotificationSchema, type Tool } from '@modelcontextprotocol/sdk/types.js'

export type ExplicitMcpConfig = {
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
export type McpConnectionState = 'disabled' | 'disconnected' | 'connecting' | 'connected' | 'error'
export interface ExplicitMcpStatus {
  extensionId: string
  version: string
  enabled: boolean
  state: McpConnectionState
  generation: number
  catalogHash?: string
  toolCount: number
  pendingCalls: number
  lastErrorCode?: string
  isolation: 'external-service-permissions'
}
export interface PinnedMcpTool {
  toolId: string
  extensionId: string
  name: string
  description?: string
  inputSchema: Tool['inputSchema']
  catalogHash: string
  generation: number
}
export interface McpCallEvent {
  eventId: string
  runId: string
  callId: string
  extensionId: string
  toolId: string
  catalogHash: string
  generation: number
  state: 'started' | 'completed' | 'failed' | 'unknown'
  timestamp: string
  resultHash?: string
  errorCode?: string
  resultIsError?: boolean
}
export interface McpCallAuthority {
  runId: string
  extensionId: string
  toolId: string
  catalogHash: string
  generation: number
  authorizationEvidenceRef: string
}
export interface ExplicitMcpOptions {

  authorizeCall: (request: McpCallAuthority, signal: AbortSignal) => boolean | Promise<boolean>

  resolveHttpHeaders?: (
    extensionId: string,
    endpointUrl: string,
  ) => Promise<Record<string, string>> | Record<string, string>
  recordEvent?: (event: McpCallEvent) => void
}
interface Connection {
  config: ExplicitMcpConfig
  authorizationEvidenceRef: string
  state: McpConnectionState
  generation: number
  catalogHash?: string
  tools: Tool[]
  client?: Client
  transport?: Transport
  pending: Set<AbortController>
  lastErrorCode?: string
  connecting?: Promise<ExplicitMcpStatus>
}
interface RunPin {
  tools: PinnedMcpTool[]
}
interface ActiveMcpCall {
  abort: AbortController
  callId: string
  dispatched: boolean
  event(state: McpCallEvent['state'], extras?: Partial<McpCallEvent>): void
}
const idPattern = /^[A-Za-z0-9][A-Za-z0-9_.-]{0,127}$/
const hash = (value: unknown) => createHash('sha256').update(JSON.stringify(value)).digest('hex')
const copy = <T>(value: T): T => structuredClone(value)
function requireString(value: unknown, code: string, max = 2048): asserts value is string {
  if (typeof value !== 'string' || !value.trim() || value.length > max || value.includes('\0'))
    throw new Error(code)
}
function assertJson(value: unknown, depth = 0, seen = new Set<object>()): void {
  if (depth > 32) throw new Error('MCP_PAYLOAD_DEPTH_LIMIT')
  if (value === null || typeof value === 'string' || typeof value === 'boolean') return
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) throw new Error('MCP_NONFINITE_NUMBER')
    return
  }
  if (typeof value !== 'object') throw new Error('MCP_INVALID_JSON')
  if (seen.has(value)) throw new Error('MCP_INVALID_JSON')
  seen.add(value)
  if (Array.isArray(value)) for (const child of value) assertJson(child, depth + 1, seen)
  else {
    if (Object.getPrototypeOf(value) !== Object.prototype && Object.getPrototypeOf(value) !== null)
      throw new Error('MCP_INVALID_JSON')
    for (const child of Object.values(value)) assertJson(child, depth + 1, seen)
  }
  seen.delete(value)
}
function boundedJson(value: unknown): void {
  assertJson(value)
  if (Buffer.byteLength(JSON.stringify(value)) > 2 * 1024 * 1024)
    throw new Error('MCP_PAYLOAD_SIZE_LIMIT')
}
function validateConfig(config: ExplicitMcpConfig): void {
  if (!idPattern.test(config.extensionId)) throw new Error('MCP_INVALID_EXTENSION_ID')
  requireString(config.version, 'MCP_INVALID_VERSION', 128)
  if (typeof config.enabled !== 'boolean') throw new Error('MCP_INVALID_ENABLED')
  if (config.transport.kind === 'http') {
    const url = new URL(config.transport.url)
    if (!['http:', 'https:'].includes(url.protocol) || url.username || url.password || url.hash)
      throw new Error('MCP_INVALID_URL')
  } else if (config.transport.kind === 'stdio') {
    const { command, args, cwd, environment } = config.transport
    requireString(command, 'MCP_INVALID_COMMAND', 32768)
    requireString(cwd, 'MCP_INVALID_CWD', 32768)
    if (!isAbsolute(command) || !isAbsolute(cwd) || !Array.isArray(args) || args.length > 128)
      throw new Error('MCP_ABSOLUTE_COMMAND_REQUIRED')
    for (const arg of args) {
      if (typeof arg !== 'string' || arg.length > 32768 || arg.includes('\0'))
        throw new Error('MCP_INVALID_ARGUMENT')
    }
    for (const [key, value] of Object.entries(environment ?? {})) {
      if (
        !/^[A-Za-z_][A-Za-z0-9_]*$/.test(key) ||
        /^(NODE_OPTIONS|NODE_PATH|LD_PRELOAD|LD_LIBRARY_PATH|DYLD_.*|DSH_.*|DEEPSEEK_.*|OPENAI_.*|ANTHROPIC_.*|GEMINI_.*)$/i.test(
          key,
        )
      )
        throw new Error('MCP_ENVIRONMENT_DENIED')
      if (typeof value !== 'string' || value.length > 32768 || value.includes('\0'))
        throw new Error('MCP_INVALID_ENVIRONMENT')
    }
  } else throw new Error('MCP_INVALID_TRANSPORT')
}

export class ExplicitMcpClientRegistry {
  private readonly connections = new Map<string, Connection>()
  private readonly runs = new Map<string, RunPin>()
  private readonly closedRuns = new Set<string>()
  private readonly activeCalls = new Map<string, Set<ActiveMcpCall>>()
  private closed = false
  private generation = 0
  constructor(private readonly options: ExplicitMcpOptions) {
    if (typeof options.authorizeCall !== 'function') throw new Error('MCP_AUTHORITY_REQUIRED')
  }
  register(config: ExplicitMcpConfig, authorizationEvidenceRef: string): ExplicitMcpStatus {
    validateConfig(config)
    requireString(authorizationEvidenceRef, 'MCP_AUTHORIZATION_REQUIRED')
    if (this.connections.has(config.extensionId)) throw new Error('MCP_EXTENSION_CONFLICT')
    this.connections.set(config.extensionId, {
      config: copy(config),
      authorizationEvidenceRef,
      state: config.enabled ? 'disconnected' : 'disabled',
      generation: 0,
      tools: [],
      pending: new Set(),
    })
    return this.status(config.extensionId)
  }
  private connection(id: string): Connection {
    const c = this.connections.get(id)
    if (!c) throw new Error('MCP_EXTENSION_NOT_FOUND')
    return c
  }
  status(id: string): ExplicitMcpStatus {
    const c = this.connection(id)
    return {
      extensionId: id,
      version: c.config.version,
      enabled: c.config.enabled,
      state: c.state,
      generation: c.generation,
      ...(c.catalogHash ? { catalogHash: c.catalogHash } : {}),
      toolCount: c.tools.length,
      pendingCalls: c.pending.size,
      ...(c.lastErrorCode ? { lastErrorCode: c.lastErrorCode } : {}),
      isolation: 'external-service-permissions',
    }
  }
  list(): ExplicitMcpStatus[] {
    return [...this.connections.keys()].sort().map((id) => this.status(id))
  }
  connect(id: string): Promise<ExplicitMcpStatus> {
    const c = this.connection(id)
    if (!c.config.enabled) return Promise.reject(new Error('MCP_EXTENSION_DISABLED'))
    if (c.connecting) return c.connecting
    if (c.state === 'connected') return Promise.resolve(this.status(id))
    const pending = this.connectNow(id, c)
    c.connecting = pending
    void pending
      .finally(() => {
        if (c.connecting === pending) c.connecting = undefined
      })
      .catch(() => undefined)
    return pending
  }
  private async connectNow(id: string, c: Connection): Promise<ExplicitMcpStatus> {
    const generation = (c.generation = ++this.generation)
    c.state = 'connecting'
    delete c.lastErrorCode
    const oldClient = c.client
    c.client = undefined
    c.transport = undefined
    if (oldClient) {
      for (const abort of c.pending) abort.abort(new Error('MCP_CONNECTION_REPLACED'))
      await oldClient.close().catch(() => undefined)
      if (!c.config.enabled || c.generation !== generation)
        throw new Error('MCP_CONNECTION_REVOKED')
    }
    const client = new Client({ name: 'Neuprose', version: '0.1.0' }, { capabilities: {} })
    let transport: Transport
    if (c.config.transport.kind === 'http') {
      let headers: Record<string, string> | undefined
      try {
        headers = await this.options.resolveHttpHeaders?.(id, c.config.transport.url)
      } catch {
        if (c.generation === generation) {
          c.state = 'error'
          c.lastErrorCode = 'MCP_CREDENTIALS_UNAVAILABLE'
        }
        throw new Error('MCP_CREDENTIALS_UNAVAILABLE')
      }
      if (!c.config.enabled || c.generation !== generation)
        throw new Error('MCP_CONNECTION_REVOKED')
      transport = new StreamableHTTPClientTransport(new URL(c.config.transport.url), {
        requestInit: { redirect: 'error', ...(headers ? { headers } : {}) },
        reconnectionOptions: {
          maxRetries: 0,
          initialReconnectionDelay: 1000,
          maxReconnectionDelay: 1000,
          reconnectionDelayGrowFactor: 1,
        },
      })
    } else {
      const spec = c.config.transport

      const env: Record<string, string> = Object.fromEntries(
        DEFAULT_INHERITED_ENV_VARS.map((key) => [key, '']),
      )
      for (const key of ['SYSTEMROOT', 'SystemRoot', 'WINDIR', 'TEMP', 'TMP'])
        if (process.env[key]) env[key] = process.env[key]!
      env.PATH = dirname(spec.command)
      Object.assign(env, spec.environment ?? {})
      transport = new StdioClientTransport({
        command: spec.command,
        args: [...spec.args],
        cwd: spec.cwd,
        env,
        stderr: 'pipe',
        maxBufferSize: 2 * 1024 * 1024,
      })

      ;(transport as StdioClientTransport).stderr?.on('data', () => undefined)
    }
    c.client = client
    c.transport = transport
    client.setNotificationHandler(ToolListChangedNotificationSchema, async () => {
      if (c.generation !== generation) return
      c.generation = ++this.generation
      c.state = 'error'
      c.lastErrorCode = 'MCP_CATALOG_CHANGED'
      c.tools = []
      delete c.catalogHash
      for (const abort of c.pending) abort.abort(new Error('MCP_CATALOG_CHANGED'))
      await client.close().catch(() => undefined)
    })
    client.onclose = () => {
      if (c.generation === generation && c.state === 'connected') {
        c.state = c.config.enabled ? 'disconnected' : 'disabled'
        c.tools = []
        delete c.catalogHash
        for (const abort of c.pending) abort.abort(new Error('MCP_CONNECTION_CLOSED'))
      }
    }
    try {
      await client.connect(transport, { timeout: 15000 })
      const tools: Tool[] = []
      const seenCursors = new Set<string>()
      let cursor: string | undefined
      do {
        const page = await client.listTools(cursor ? { cursor } : undefined, { timeout: 15000 })
        if (page.tools.length + tools.length > 1000) throw new Error('MCP_TOOL_LIMIT')
        tools.push(...page.tools)
        cursor = page.nextCursor
        if (cursor) {
          if (seenCursors.has(cursor)) throw new Error('MCP_CURSOR_LOOP')
          seenCursors.add(cursor)
        }
      } while (cursor)
      boundedJson(tools)
      const names = new Set<string>()
      for (const tool of tools) {
        requireString(tool.name, 'MCP_INVALID_TOOL_NAME', 128)
        if (!idPattern.test(tool.name) || names.has(tool.name))
          throw new Error('MCP_TOOL_NAME_CONFLICT')
        names.add(tool.name)
      }
      if (!c.config.enabled || c.generation !== generation)
        throw new Error('MCP_CONNECTION_REVOKED')
      c.tools = copy(tools)
      c.catalogHash = hash({ extensionId: id, version: c.config.version, tools })
      c.state = 'connected'
      return this.status(id)
    } catch {
      await client.close().catch(() => undefined)
      if (c.generation === generation) {
        c.state = c.config.enabled ? 'error' : 'disabled'
        c.lastErrorCode = 'MCP_CONNECT_FAILED'
        c.tools = []
        delete c.catalogHash
        c.client = undefined
        c.transport = undefined
      }
      throw new Error('MCP_CONNECT_FAILED')
    }
  }
  async health(id: string): Promise<ExplicitMcpStatus> {
    const c = this.connection(id)
    if (c.state !== 'connected' || !c.client) return this.status(id)
    const generation = c.generation
    try {
      await c.client.ping({ timeout: 5000 })
    } catch {
      if (c.generation === generation) {
        c.state = 'error'
        c.lastErrorCode = 'MCP_HEALTH_FAILED'
      }
    }
    return this.status(id)
  }
  async disconnect(id: string): Promise<void> {
    const c = this.connection(id)
    c.generation = ++this.generation
    c.state = c.config.enabled ? 'disconnected' : 'disabled'
    for (const abort of c.pending) abort.abort(new Error('MCP_CONNECTION_REVOKED'))
    const client = c.client
    c.client = undefined
    c.transport = undefined
    c.tools = []
    delete c.catalogHash
    if (client) await client.close()
  }
  async unregister(id: string): Promise<void> {
    const closing = this.disconnect(id)
    this.connections.delete(id)
    await closing.catch(() => undefined)
  }
  async setEnabled(id: string, enabled: boolean): Promise<ExplicitMcpStatus> {
    if (typeof enabled !== 'boolean') throw new Error('MCP_INVALID_ENABLED')
    const c = this.connection(id)
    c.config.enabled = enabled
    if (!enabled) await this.disconnect(id)
    else if (c.state === 'disabled') c.state = 'disconnected'
    return this.status(id)
  }
  private collectConnectedTools(): PinnedMcpTool[] {
    const tools: PinnedMcpTool[] = []
    for (const [id, c] of this.connections)
      if (c.config.enabled && c.state === 'connected' && c.catalogHash)
        for (const tool of c.tools)
          tools.push({
            toolId: `mcp:${id}:${tool.name}`,
            extensionId: id,
            name: tool.name,
            ...(tool.description ? { description: tool.description } : {}),
            inputSchema: copy(tool.inputSchema),
            catalogHash: c.catalogHash,
            generation: c.generation,
          })
    return tools
  }

  previewConnectedTools(): PinnedMcpTool[] {
    if (this.closed) return []
    return this.collectConnectedTools()
  }
  pinRun(runId: string): PinnedMcpTool[] {
    requireString(runId, 'MCP_INVALID_RUN')
    if (this.closed || this.closedRuns.has(runId)) throw new Error('MCP_RUN_RELEASED')
    const old = this.runs.get(runId)
    if (old) return copy(old.tools)
    const tools = this.collectConnectedTools()
    this.runs.set(runId, { tools: copy(tools) })
    return tools
  }
  pinnedRun(runId: string): PinnedMcpTool[] {
    const pin = this.runs.get(runId)
    if (!pin || this.closedRuns.has(runId)) throw new Error('MCP_TOOL_NOT_PINNED')
    return copy(pin.tools)
  }
  fenceRun(runId: string): { state: 'revoked' | 'unknown'; pendingCallIds: string[] } {
    this.closedRuns.add(runId)
    while (this.closedRuns.size > 2000)
      this.closedRuns.delete(this.closedRuns.values().next().value!)
    let unknown = false
    const pendingCallIds: string[] = []
    for (const call of this.activeCalls.get(runId) ?? []) {
      pendingCallIds.push(call.callId)
      unknown ||= call.dispatched
      try {
        call.event(call.dispatched ? 'unknown' : 'failed', { errorCode: 'MCP_CALL_CANCELLED' })
      } catch {
        unknown = true
      }
      call.abort.abort(new Error('MCP_CALL_CANCELLED'))
    }
    return { state: unknown ? 'unknown' : 'revoked', pendingCallIds }
  }
  releaseRun(runId: string): { state: 'revoked' | 'unknown'; pendingCallIds: string[] } {
    const result = this.fenceRun(runId)
    this.runs.delete(runId)
    return result
  }
  async call(input: {
    runId: string
    toolId: string
    args: Record<string, unknown>
    signal?: AbortSignal
    timeoutMs?: number
    callId?: string
    expectedCatalogHash?: string
    expectedGeneration?: number
  }): Promise<Awaited<ReturnType<Client['callTool']>>> {
    if (
      !input.args ||
      typeof input.args !== 'object' ||
      Array.isArray(input.args) ||
      (Object.getPrototypeOf(input.args) !== Object.prototype &&
        Object.getPrototypeOf(input.args) !== null)
    )
      throw new Error('MCP_ARGUMENTS_OBJECT_REQUIRED')
    boundedJson(input.args)
    const timeout = input.timeoutMs ?? 30000
    if (!Number.isSafeInteger(timeout) || timeout < 1 || timeout > 300000)
      throw new Error('MCP_INVALID_TIMEOUT')
    const runPin = this.runs.get(input.runId)
    const pin = runPin?.tools.find((tool) => tool.toolId === input.toolId)
    if (!pin) throw new Error('MCP_TOOL_NOT_PINNED')
    if (
      (input.expectedGeneration !== undefined || input.expectedCatalogHash !== undefined) &&
      (input.expectedGeneration !== pin.generation || input.expectedCatalogHash !== pin.catalogHash)
    )
      throw new Error('MCP_CATALOG_STALE')
    const callId = input.callId ?? randomUUID()
    requireString(callId, 'MCP_INVALID_CALL_ID', 512)
    const c = this.connection(pin.extensionId)
    const check = () => {
      if (this.closed || this.closedRuns.has(input.runId) || this.runs.get(input.runId) !== runPin)
        throw new Error('MCP_RUN_RELEASED')
      if (!c.config.enabled || c.state !== 'connected' || !c.client)
        throw new Error('MCP_EXTENSION_UNAVAILABLE')
      if (c.generation !== pin.generation || c.catalogHash !== pin.catalogHash)
        throw new Error('MCP_CATALOG_STALE')
    }
    check()
    const abort = new AbortController()
    c.pending.add(abort)
    const externalAbort = () => abort.abort(input.signal?.reason)
    input.signal?.addEventListener('abort', externalAbort, { once: true })
    if (input.signal?.aborted) externalAbort()
    const activeCall: ActiveMcpCall = { abort, callId, dispatched: false, event: () => undefined }
    const event = (state: McpCallEvent['state'], extras: Partial<McpCallEvent> = {}) =>
      this.options.recordEvent?.({
        eventId: randomUUID(),
        runId: input.runId,
        callId,
        extensionId: pin.extensionId,
        toolId: input.toolId,
        catalogHash: pin.catalogHash,
        generation: pin.generation,
        state,
        timestamp: new Date().toISOString(),
        ...extras,
      })
    activeCall.event = event
    const ownedCalls = this.activeCalls.get(input.runId) ?? new Set<ActiveMcpCall>()
    ownedCalls.add(activeCall)
    this.activeCalls.set(input.runId, ownedCalls)
    try {
      if (abort.signal.aborted) throw new Error('MCP_CALL_CANCELLED')
      const approved = await new Promise<boolean>((resolve, reject) => {
        const cancelled = () => reject(new Error('MCP_CALL_CANCELLED'))
        abort.signal.addEventListener('abort', cancelled, { once: true })
        const settle = () => abort.signal.removeEventListener('abort', cancelled)
        Promise.resolve(
          this.options.authorizeCall(
            {
              runId: input.runId,
              extensionId: pin.extensionId,
              toolId: input.toolId,
              catalogHash: pin.catalogHash,
              generation: pin.generation,
              authorizationEvidenceRef: c.authorizationEvidenceRef,
            },
            abort.signal,
          ),
        ).then(
          (value) => {
            settle()
            resolve(value)
          },
          (error) => {
            settle()
            reject(error)
          },
        )
      })
      check()
      if (abort.signal.aborted) throw new Error('MCP_CALL_CANCELLED')
      if (!approved) throw new Error('MCP_CALL_DENIED')
      event('started')
      activeCall.dispatched = true
      const result = await c.client!.callTool(
        { name: pin.name, arguments: copy(input.args) },
        undefined,
        { signal: abort.signal, timeout },
      )
      check()
      if (abort.signal.aborted) throw new Error('MCP_CALL_CANCELLED')
      boundedJson(result)
      event('completed', {
        resultHash: hash(result),
        ...(result.isError === true ? { resultIsError: true } : {}),
      })
      return result
    } catch (error) {
      const knownCode =
        error instanceof Error && /^MCP_[A-Z_]+$/.test(error.message)
          ? error.message
          : 'MCP_CALL_FAILED'
      event(activeCall.dispatched ? 'unknown' : 'failed', { errorCode: knownCode })

      throw new Error(activeCall.dispatched ? 'MCP_CALL_OUTCOME_UNKNOWN' : knownCode, {
        // eslint-disable-next-line preserve-caught-error -- Raw external causes may expose authorization headers.
        cause: new Error(knownCode),
      })
    } finally {
      input.signal?.removeEventListener('abort', externalAbort)
      c.pending.delete(abort)
      ownedCalls.delete(activeCall)
      if (!ownedCalls.size) this.activeCalls.delete(input.runId)
    }
  }
  async shutdown(): Promise<void> {
    this.closed = true
    for (const runId of this.runs.keys()) this.releaseRun(runId)
    try {
      await Promise.all([...this.connections.keys()].map((id) => this.disconnect(id)))
    } finally {
      this.runs.clear()
    }
  }
}
