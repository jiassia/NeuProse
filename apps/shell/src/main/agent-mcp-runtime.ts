import { createHash, randomUUID } from 'node:crypto'
import {
  closeSync,
  existsSync,
  fsyncSync,
  mkdirSync,
  openSync,
  readFileSync,
  renameSync,
  statSync,
  writeFileSync,
} from 'node:fs'
import { join } from 'node:path'
import { canonicalWorkspaceInput } from '../../../../packages/electron-utils/src/agent-workspace-journal'
import {
  RuntimeError,
  type ConversationScope,
  type ResolvedScope,
  type RuntimeRun,
  type RuntimeToolContext,
  type RuntimeToolDefinition,
} from '../../../../packages/agent-runtime/src/types'
import type { ExplicitMcpClientRegistry, McpCallEvent, PinnedMcpTool } from './explicit-mcp-client'

interface McpRuntimeLedger {
  getControl<T>(collection: string, key: string): T | undefined
  putControl<T>(collection: string, key: string, value: T): void
}
interface PinnedRunCatalog {
  version: 1
  runId: string
  scope: ConversationScope
  tools: PinnedMcpTool[]
  catalogHash: string
  state: 'pinned' | 'released'
  callIds: string[]
}
interface McpRequestRecord {
  callId: string
  runId: string
  extensionId: string
  toolId: string
  catalogHash: string
  generation: number
  argsHash: string
  state: 'prepared' | McpCallEvent['state']
  resultHash?: string
  resultBytes?: number
  resultIsError?: boolean
  errorCode?: string
}
const sha = (value: string | Uint8Array) => createHash('sha256').update(value).digest('hex')
const scopeKey = (scope: ConversationScope) =>
  JSON.stringify([scope.accountScope, scope.documentId, scope.workspaceId, scope.conversationId])
function fail(code: string, message: string, uncertain = false): never {
  throw new RuntimeError(code, message, uncertain ? 'may-have-occurred' : 'none')
}
export interface AgentMcpRuntimeOptions {
  registry: ExplicitMcpClientRegistry
  ledger: McpRuntimeLedger
  userData: string
  authorizeRun(runId: string): boolean
  isExtensionEnabled?(extensionId: string): boolean
}

export function createAgentMcpRuntime(options: AgentMcpRuntimeOptions) {
  const activeRuns = new Set<string>()
  const pending = new Map<string, { digest: string; promise: Promise<unknown> }>()
  const resultRoot = join(options.userData, 'agent-mcp-results')
  const catalog = (runId: string) =>
    options.ledger.getControl<PinnedRunCatalog>('external-mcp-catalogs', runId)
  const request = (callId: string) =>
    options.ledger.getControl<McpRequestRecord>('external-mcp-requests', callId)
  function isExtensionAllowed(extensionId: string): boolean {
    return options.isExtensionEnabled ? options.isExtensionEnabled(extensionId) : true
  }
  function pinRun(run: RuntimeRun) {
    const tools = options.registry.pinRun(run.runId).filter((tool) => isExtensionAllowed(tool.extensionId))
    const catalogHash = sha(canonicalWorkspaceInput(tools))
    const existing = catalog(run.runId)
    if (
      existing &&
      (existing.state !== 'pinned' ||
        existing.catalogHash !== catalogHash ||
        scopeKey(existing.scope) !== scopeKey(run.scope))
    )
      fail('MCP_CATALOG_STALE', 'The admitted MCP catalog cannot be replaced for this run.')
    if (!existing)
      options.ledger.putControl<PinnedRunCatalog>('external-mcp-catalogs', run.runId, {
        version: 1,
        runId: run.runId,
        scope: { ...run.scope },
        tools,
        catalogHash,
        state: 'pinned',
        callIds: [],
      })
    activeRuns.add(run.runId)
  }
  function recordEvent(event: McpCallEvent) {
    const pinned = catalog(event.runId),
      current = request(event.callId)
    if (
      !pinned ||
      !current ||
      current.runId !== event.runId ||
      current.toolId !== event.toolId ||
      current.extensionId !== event.extensionId ||
      current.catalogHash !== event.catalogHash ||
      current.generation !== event.generation
    )
      fail('MCP_EVENT_UNBOUND', 'The MCP event has no matching admitted call.')

    options.ledger.putControl('external-mcp-events', event.eventId, event)
    options.ledger.putControl<McpRequestRecord>('external-mcp-requests', event.callId, {
      ...current,
      state: current.state === 'unknown' ? 'unknown' : event.state,
      ...(event.resultHash ? { resultHash: event.resultHash } : {}),
      ...(event.resultIsError ? { resultIsError: true } : {}),
      ...(event.errorCode ? { errorCode: event.errorCode } : {}),
    })
  }
  function authorized(context: RuntimeToolContext) {
    if (
      typeof context.toolCallId !== 'string' ||
      !context.toolCallId.trim() ||
      context.toolCallId.length > 512 ||
      context.toolCallId.includes('\0')
    )
      fail('INVALID_ARGUMENT', 'A stable MCP tool call identity is required.')
    const pinned = catalog(context.runId)
    if (
      !pinned ||
      pinned.state !== 'pinned' ||
      !activeRuns.has(context.runId) ||
      scopeKey(pinned.scope) !== scopeKey(context.scope) ||
      context.signal.aborted ||
      !options.authorizeRun(context.runId)
    )
      fail('MCP_RUN_RELEASED', 'The MCP task no longer has live call authority.')
    return pinned
  }
  function resultPath(callId: string) {
    if (!/^[a-f0-9]{64}$/.test(callId))
      fail('MCP_INVALID_CALL_ID', 'The MCP result identity is invalid.')
    return join(resultRoot, `${callId}.json`)
  }
  function readResult(record: McpRequestRecord): unknown {
    const path = resultPath(record.callId)
    if (!record.resultBytes || !record.resultHash || !existsSync(path))
      fail(
        'MCP_RESULT_UNAVAILABLE',
        'The earlier MCP call completed, but its private result is unavailable. It will not be replayed.',
        true,
      )
    const info = statSync(path)
    if (!info.isFile() || info.size !== record.resultBytes || info.size > 2 * 1024 * 1024)
      fail('MCP_RESULT_UNAVAILABLE', 'The stored MCP result no longer matches its receipt.', true)
    const bytes = readFileSync(path)
    if (sha(bytes) !== record.resultHash)
      fail('MCP_RESULT_UNAVAILABLE', 'The stored MCP result no longer matches its receipt.', true)
    return JSON.parse(bytes.toString('utf8')) as unknown
  }
  function persistResult(callId: string, result: unknown) {
    const bytes = Buffer.from(JSON.stringify(result), 'utf8')
    if (bytes.length > 2 * 1024 * 1024)
      fail('MCP_PAYLOAD_SIZE_LIMIT', 'The MCP result exceeds the permitted byte budget.')
    mkdirSync(resultRoot, { recursive: true, mode: 0o700 })
    const path = resultPath(callId),
      temp = `${path}.${randomUUID()}.tmp`,
      fd = openSync(temp, 'wx', 0o600)
    try {
      writeFileSync(fd, bytes)
      fsyncSync(fd)
    } finally {
      closeSync(fd)
    }
    renameSync(temp, path)
    return { resultBytes: bytes.length, resultHash: sha(bytes) }
  }
  async function execute(
    tool: PinnedMcpTool,
    args: Record<string, unknown>,
    context: RuntimeToolContext,
  ) {
    const owner = authorized(context)
    const admitted = owner.tools.find((entry) => entry.toolId === tool.toolId)
    const livePin = options.registry
      .pinnedRun(context.runId)
      .find((entry) => entry.toolId === tool.toolId)
    if (
      !admitted ||
      !livePin ||
      !isExtensionAllowed(tool.extensionId) ||
      admitted.generation !== tool.generation ||
      admitted.catalogHash !== tool.catalogHash ||
      livePin.generation !== tool.generation ||
      livePin.catalogHash !== tool.catalogHash
    )
      fail(
        'MCP_CATALOG_STALE',
        'The model tool definition does not match the catalog fixed at task admission.',
      )
    const canonical = canonicalWorkspaceInput(args)
    if (Buffer.byteLength(canonical) > 2 * 1024 * 1024)
      fail('MCP_PAYLOAD_SIZE_LIMIT', 'The MCP arguments exceed the permitted byte budget.')
    const callId = sha(JSON.stringify([context.runId, context.toolCallId])),
      argsHash = sha(canonical)
    const digest = sha(JSON.stringify([tool.toolId, tool.generation, tool.catalogHash, argsHash]))
    const inFlight = pending.get(callId)
    if (inFlight) {
      if (inFlight.digest !== digest)
        fail('IDEMPOTENCY_MISMATCH', 'The MCP call ID already names a different payload.')
      const result = await inFlight.promise
      authorized(context)
      return result
    }
    const previous = request(callId)
    if (previous) {
      if (
        previous.runId !== context.runId ||
        previous.toolId !== tool.toolId ||
        previous.argsHash !== argsHash ||
        previous.generation !== tool.generation ||
        previous.catalogHash !== tool.catalogHash
      )
        fail('IDEMPOTENCY_MISMATCH', 'The MCP call ID already names a different payload.')
      if (previous.state === 'completed') return readResult(previous)
      if (previous.state === 'failed')
        fail(
          previous.errorCode ?? 'MCP_CALL_FAILED',
          'The earlier MCP call was refused. A new explicit call is required.',
        )
      fail(
        'COMMIT_OUTCOME_UNKNOWN',
        'The previous MCP call may have reached the external server and will not be replayed automatically.',
        true,
      )
    }
    if (owner.callIds.length >= 512)
      fail('BUDGET_EXCEEDED', 'The task MCP call budget is exhausted.')
    options.ledger.putControl<McpRequestRecord>('external-mcp-requests', callId, {
      callId,
      runId: context.runId,
      extensionId: tool.extensionId,
      toolId: tool.toolId,
      catalogHash: tool.catalogHash,
      generation: tool.generation,
      argsHash,
      state: 'prepared',
    })
    options.ledger.putControl<PinnedRunCatalog>('external-mcp-catalogs', context.runId, {
      ...owner,
      callIds: [...owner.callIds, callId],
    })
    const promise = (async () => {
      try {
        const result = await options.registry.call({
          runId: context.runId,
          callId,
          toolId: tool.toolId,
          args,
          signal: context.signal,
          expectedCatalogHash: tool.catalogHash,
          expectedGeneration: tool.generation,
        })
        const durable = request(callId)
        if (!durable || durable.state !== 'completed')
          fail(
            'COMMIT_OUTCOME_UNKNOWN',
            'The MCP completion event did not durably settle the admitted call.',
            true,
          )
        const stored = persistResult(callId, result)
        options.ledger.putControl<McpRequestRecord>('external-mcp-requests', callId, {
          ...durable,
          ...stored,
        })
        authorized(context)
        return result
      } catch (error) {
        const current = request(callId)
        const code =
          error instanceof RuntimeError
            ? error.code
            : error instanceof Error && /^MCP_[A-Z_]+$/.test(error.message)
              ? error.message
              : 'MCP_CALL_FAILED'
        const uncertain =
          current?.state === 'started' ||
          current?.state === 'unknown' ||
          code === 'MCP_CALL_OUTCOME_UNKNOWN' ||
          code === 'COMMIT_OUTCOME_UNKNOWN'
        if (current && current.state !== 'completed')
          options.ledger.putControl<McpRequestRecord>('external-mcp-requests', callId, {
            ...current,
            state: uncertain ? 'unknown' : 'failed',
            errorCode: code,
          })
        if (uncertain)
          fail(
            'MCP_CALL_OUTCOME_UNKNOWN',
            'The external MCP call may have been dispatched and its terminal receipt is not durable.',
            true,
          )
        if (error instanceof RuntimeError) throw error
        fail(
          code,
          code === 'MCP_CALL_OUTCOME_UNKNOWN'
            ? 'The external MCP call outcome is unknown and requires reconciliation.'
            : 'The external MCP call did not finish with an authorized result.',
          code === 'MCP_CALL_OUTCOME_UNKNOWN',
        )
      }
    })()
    pending.set(callId, { digest, promise })
    try {
      return await promise
    } finally {
      pending.delete(callId)
    }
  }
  function mapToolDefinition(
    tool: PinnedMcpTool,
    runExecute: RuntimeToolDefinition['execute'],
  ): RuntimeToolDefinition {
    return {
      name: `mcp_${sha(tool.toolId).slice(0, 24)}`,
      description: `${tool.extensionId}/${tool.name}: ${tool.description ?? 'Explicitly configured external MCP tool.'}`,
      inputSchema: tool.inputSchema as Record<string, unknown>,
      effect: 'write',
      catalogVersion: `mcp:${tool.generation}:${tool.catalogHash}`,
      execute: runExecute,
    }
  }

  function previewTools(): RuntimeToolDefinition[] {
    return options.registry
      .previewConnectedTools()
      .filter((tool) => isExtensionAllowed(tool.extensionId))
      .map((tool) =>
        mapToolDefinition(tool, async () => {
          fail('MCP_TOOL_NOT_PINNED', 'The runtime catalog requires the admitted run identity.')
        }),
      )
  }
  function tools(target: ResolvedScope, run: RuntimeRun): RuntimeToolDefinition[] {
    const pinned = catalog(run.runId)
    if (
      !pinned ||
      pinned.state !== 'pinned' ||
      scopeKey(pinned.scope) !== scopeKey(target) ||
      scopeKey(run.scope) !== scopeKey(target)
    )
      fail('MCP_TOOL_NOT_PINNED', 'The runtime catalog requires the admitted run identity.')
    const live = options.registry
      .pinnedRun(run.runId)
      .filter((tool) => isExtensionAllowed(tool.extensionId))
    if (sha(canonicalWorkspaceInput(live)) !== pinned.catalogHash)
      fail('MCP_CATALOG_STALE', 'The live runtime pin differs from the admitted MCP catalog.')
    return pinned.tools.map((tool) =>
      mapToolDefinition(tool, (args, context) => execute(tool, args, context)),
    )
  }
  function verifyRun(runId: string): { status: 'completed' | 'partial'; detail?: string } {
    const pinned = catalog(runId)
    if (!pinned) return { status: 'completed' }
    const calls = pinned.callIds.map((id) => request(id))
    return calls.every(
      (call) => call?.state === 'completed' && call.resultBytes && !call.resultIsError,
    )
      ? { status: 'completed' }
      : { status: 'partial', detail: '外部 MCP 调用存在未决、失败或尚未持久保存的结果。' }
  }
  function releaseRun(runId: string) {
    const fenced = options.registry.releaseRun(runId)
    const pinned = catalog(runId)
    if (pinned)
      options.ledger.putControl<PinnedRunCatalog>('external-mcp-catalogs', runId, {
        ...pinned,
        state: 'released',
      })
    activeRuns.delete(runId)
    return fenced
  }
  function fenceRun(runId: string) {
    const fenced = releaseRun(runId),
      pinned = catalog(runId)
    const unknown = pinned?.callIds.some((id) => {
      const call = request(id)
      return !call || ['prepared', 'started', 'unknown'].includes(call.state)
    })
    return {
      state: fenced.state === 'unknown' || unknown ? ('unknown' as const) : ('revoked' as const),
    }
  }
  function close() {
    for (const runId of [...activeRuns]) fenceRun(runId)
  }
  return { pinRun, previewTools, tools, recordEvent, verifyRun, releaseRun, fenceRun, close }
}
