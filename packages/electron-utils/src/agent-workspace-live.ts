import {
  AgentWorkspaceAuthorityError,
  AgentWorkspaceGate,
  handleNativeCheckpointRequest,
  type AgentNativeCheckpointAdapter,
  type AgentDocumentKind,
  type AgentVisualCaptureRequest,
  type AgentVisualCaptureResult,
  type AgentVisualRenderStatus,
  type AgentWorkspaceBinding,
  type AgentWorkspaceRequest,
  type AgentWorkspaceResult,
  type AgentWorkspaceTool,
  type AgentWorkspaceApi,
  type AgentWorkspaceHandlerFailure,
} from './agent-workspace-wire'
import { handleNativeSaveRequest, type AgentNativeSaveAdapter } from './agent-workspace-save-wire'
import { animateDomLayoutTransition } from './ai-layout-transition'

export function registerAgentWorkspaceAuthority(
  api: AgentWorkspaceApi,
  handler: (request: AgentWorkspaceRequest) => AgentWorkspaceResult | Promise<AgentWorkspaceResult>,
  dispose?: () => void,
): () => void {
  return api.onRequest(async (request) => {
    try {
      return await handler(request)
    } catch (error) {
      const value = error && typeof error === 'object' ? (error as Record<string, unknown>) : {}
      const failure: AgentWorkspaceHandlerFailure = {
        kind: 'agent-workspace-handler-error',
        error: {
          code:
            typeof value.code === 'string' && /^[A-Z][A-Z0-9_]{0,63}$/.test(value.code)
              ? value.code
              : 'INTERNAL_ERROR',
          message: error instanceof Error ? error.message : 'Authority operation failed',
          ...(value.code === 'REVISION_CONFLICT' && typeof value.currentRevision === 'string' && value.currentRevision.length <= 512
            ? { currentRevision: value.currentRevision } : {}),
          sideEffect: value.sideEffect === 'none' ? 'none' : 'may-have-occurred',
        },
      }
      return failure
    }
  }, dispose)
}

export interface LiveAuthoritySource {
  text: string

  complete?: boolean
  unavailableReasons?: readonly string[]
  assets?: readonly unknown[]
  assetCoverage?: unknown
  datasets?: readonly unknown[]
  requiredTexts?: readonly string[]
}
export interface LiveAuthorityReadTool {
  definition: AgentWorkspaceTool & { effect: 'read' }
  validate?(input: unknown): void
  read(input: unknown, request: AgentWorkspaceRequest): unknown | Promise<unknown>
}
export interface LiveAuthorityWriteTool {
  definition: AgentWorkspaceTool & { effect: 'write' }
  validate?(input: unknown): void

  prepare?(input: unknown, request: AgentWorkspaceRequest): unknown | Promise<unknown>

  commit(prepared: unknown, request: AgentWorkspaceRequest): unknown
}
export interface LiveAuthorityVisualHandler {
  status(
    request: AgentWorkspaceRequest,
  ): AgentVisualRenderStatus | Promise<AgentVisualRenderStatus>
  capturePages(
    input: AgentVisualCaptureRequest,
    request: AgentWorkspaceRequest,
  ): AgentVisualCaptureResult | Promise<AgentVisualCaptureResult>
}
export interface LiveAuthorityDependencies {
  kind: AgentDocumentKind
  currentRevision(): string
  snapshot(
    binding: AgentWorkspaceBinding,
    request: AgentWorkspaceRequest,
  ): Record<string, unknown> | Promise<Record<string, unknown>>
  source?(
    binding: AgentWorkspaceBinding,
  ): string | LiveAuthoritySource | Promise<string | LiveAuthoritySource>
  readTools?: readonly LiveAuthorityReadTool[]
  writeTools?: readonly LiveAuthorityWriteTool[]
  visual?: LiveAuthorityVisualHandler
  compile?(
    input: { waitOnly?: boolean; timeoutMs?: number },
    request: AgentWorkspaceRequest,
  ): unknown | Promise<unknown>
  checkpoint?: AgentNativeCheckpointAdapter
  save?: AgentNativeSaveAdapter
}

const sourceDefinition: AgentWorkspaceTool = {
  name: 'office_source_read',
  description:
    'Read the complete authorized live source in revision-bound UTF-16 continuation pages. Continue until complete. Hidden content remains excluded by the native source projection.',
  effect: 'read',
  capturesLiveState: true,
  inputSchema: {
    type: 'object',
    additionalProperties: false,
    properties: {
      cursor: { type: 'string', maxLength: 2048 },
      limit: { type: 'integer', minimum: 1, maximum: 128000 },
    },
  },
}
function fail(code: string, message: string): never {
  throw new AgentWorkspaceAuthorityError(code, message)
}
function inputObject(input: unknown): Record<string, unknown> {
  if (!input || typeof input !== 'object' || Array.isArray(input))
    fail('INVALID_ARGUMENT', 'Expected object tool arguments')
  return input as Record<string, unknown>
}
function inputJson(value: unknown, depth = 0, budget = { nodes: 0 }): void {
  if (++budget.nodes > 100000 || depth > 48)
    fail('PAYLOAD_LIMIT', 'Tool JSON exceeds depth or node limits')
  if (value === null || typeof value === 'boolean' || typeof value === 'string') return
  if (typeof value === 'number' && Number.isFinite(value)) return
  if (Array.isArray(value)) {
    for (const item of value) inputJson(item, depth + 1, budget)
    return
  }
  if (
    value &&
    typeof value === 'object' &&
    (Object.getPrototypeOf(value) === Object.prototype || Object.getPrototypeOf(value) === null)
  ) {
    for (const item of Object.values(value)) inputJson(item, depth + 1, budget)
    return
  }
  fail('INVALID_ARGUMENT', 'Tool input must contain only finite plain JSON')
}

function validateSchema(value: unknown, schema: Record<string, unknown>, path = '$'): void {
  const matches = (candidate: unknown) => {
    if (!candidate || typeof candidate !== 'object' || Array.isArray(candidate)) return false
    try {
      validateSchema(value, candidate as Record<string, unknown>, path)
      return true
    } catch {
      return false
    }
  }
  if (schema.$ref)
    fail(
      'CAPABILITY_UNSUPPORTED',
      'Native tool schemas must resolve references before registration',
    )
  if (Array.isArray(schema.anyOf) && !schema.anyOf.some(matches))
    fail('INVALID_ARGUMENT', `${path}: no schema alternative matches`)
  if (Array.isArray(schema.oneOf) && schema.oneOf.filter(matches).length !== 1)
    fail('INVALID_ARGUMENT', `${path}: expected exactly one schema alternative`)
  if (Array.isArray(schema.allOf) && !schema.allOf.every(matches))
    fail('INVALID_ARGUMENT', `${path}: a required schema constraint failed`)
  if (schema.const !== undefined && JSON.stringify(schema.const) !== JSON.stringify(value))
    fail('INVALID_ARGUMENT', `${path}: unexpected constant (expected ${JSON.stringify(schema.const)})`)
  if (
    Array.isArray(schema.enum) &&
    !schema.enum.some((item) => JSON.stringify(item) === JSON.stringify(value))
  )
    fail(
      'INVALID_ARGUMENT',
      `${path}: unexpected enum value (allowed: ${schema.enum.map((item) => JSON.stringify(item)).join(', ')})`,
    )
  const types =
    typeof schema.type === 'string' ? [schema.type] : Array.isArray(schema.type) ? schema.type : []
  const type = value === null ? 'null' : Array.isArray(value) ? 'array' : typeof value
  if (
    types.length &&
    !types.some(
      (allowed) => allowed === type || (allowed === 'integer' && Number.isSafeInteger(value)),
    )
  )
    fail('INVALID_ARGUMENT', `${path}: invalid value type (expected ${types.join(' | ')}, got ${type})`)
  if (typeof value === 'number') {
    // 分别报告数值上下界越界，便于调用方定位具体约束阈值
    if (typeof schema.minimum === 'number' && value < schema.minimum)
      fail('INVALID_ARGUMENT', `${path}: number exceeds bounds (minimum: ${schema.minimum})`)
    if (typeof schema.maximum === 'number' && value > schema.maximum)
      fail('INVALID_ARGUMENT', `${path}: number exceeds bounds (maximum: ${schema.maximum})`)
    if (typeof schema.exclusiveMinimum === 'number' && value <= schema.exclusiveMinimum)
      fail(
        'INVALID_ARGUMENT',
        `${path}: number exceeds exclusive bounds (exclusiveMinimum: ${schema.exclusiveMinimum})`,
      )
    if (typeof schema.exclusiveMaximum === 'number' && value >= schema.exclusiveMaximum)
      fail(
        'INVALID_ARGUMENT',
        `${path}: number exceeds exclusive bounds (exclusiveMaximum: ${schema.exclusiveMaximum})`,
      )
  }
  if (typeof value === 'string') {
    // 只输出长度约束与实际长度，不回显字符串原文以避免泄露敏感内容
    if (typeof schema.minLength === 'number' && value.length < schema.minLength)
      fail(
        'INVALID_ARGUMENT',
        `${path}: invalid string length (minLength: ${schema.minLength}, actual: ${value.length})`,
      )
    if (typeof schema.maxLength === 'number' && value.length > schema.maxLength)
      fail(
        'INVALID_ARGUMENT',
        `${path}: invalid string length (maxLength: ${schema.maxLength}, actual: ${value.length})`,
      )
    if (typeof schema.pattern === 'string' && !new RegExp(schema.pattern).test(value))
      fail('INVALID_ARGUMENT', `${path}: invalid string pattern`)
  }
  if (Array.isArray(value)) {
    if (typeof schema.minItems === 'number' && value.length < schema.minItems)
      fail(
        'INVALID_ARGUMENT',
        `${path}: invalid array length (minItems: ${schema.minItems}, actual: ${value.length})`,
      )
    if (typeof schema.maxItems === 'number' && value.length > schema.maxItems)
      fail(
        'INVALID_ARGUMENT',
        `${path}: invalid array length (maxItems: ${schema.maxItems}, actual: ${value.length})`,
      )
    if (
      schema.uniqueItems === true &&
      new Set(value.map((item) => JSON.stringify(item))).size !== value.length
    )
      fail('INVALID_ARGUMENT', `${path}: duplicate array items`)
    if (schema.items && typeof schema.items === 'object' && !Array.isArray(schema.items))
      value.forEach((item, index) =>
        validateSchema(item, schema.items as Record<string, unknown>, `${path}[${index}]`),
      )
  }
  if (value && typeof value === 'object' && !Array.isArray(value)) {
    const object = value as Record<string, unknown>
    const properties =
      schema.properties && typeof schema.properties === 'object'
        ? (schema.properties as Record<string, Record<string, unknown>>)
        : {}
    if (Array.isArray(schema.required))
      for (const key of schema.required) {
        if (typeof key !== 'string')
          fail('INVALID_ARGUMENT', `${path}: missing required property`)
        if (!Object.hasOwn(object, key))
          fail('INVALID_ARGUMENT', `${path}: missing required property "${key}"`)
      }
    const allowedKeys = Object.keys(properties)
    // 键数量较短时附带允许的字段列表，避免无提示猜字段名
    const allowedHint =
      allowedKeys.length > 0 && allowedKeys.length <= 12
        ? ` (allowed: ${allowedKeys.join(', ')})`
        : ''
    for (const [key, item] of Object.entries(object)) {
      if (Object.hasOwn(properties, key)) validateSchema(item, properties[key]!, `${path}.${key}`)
      else if (schema.additionalProperties === false)
        fail('INVALID_ARGUMENT', `${path}: unknown property ${key}${allowedHint}`)
      else if (schema.additionalProperties && typeof schema.additionalProperties === 'object')
        validateSchema(
          item,
          schema.additionalProperties as Record<string, unknown>,
          `${path}.${key}`,
        )
    }
  }
}

export function createLiveAuthorityHandler(
  deps: LiveAuthorityDependencies,
): ((request: AgentWorkspaceRequest) => Promise<AgentWorkspaceResult>) & { dispose(): void } {
  const readers = new Map((deps.readTools ?? []).map((tool) => [tool.definition.name, tool]))
  const writers = new Map((deps.writeTools ?? []).map((tool) => [tool.definition.name, tool]))
  const definitions: AgentWorkspaceTool[] = [
    ...[...readers.values()].map((tool) => tool.definition),
    ...[...writers.values()].map((tool) => tool.definition),
  ]
  const names = definitions.map((tool) => tool.name)
  if (new Set(names).size !== names.length || (deps.source && names.includes('office_source_read')))
    fail('INVALID_ARGUMENT', 'Duplicate live authority tool name')
  for (const tool of writers.values())
    if (['AsyncFunction', 'AsyncGeneratorFunction'].includes(tool.commit.constructor.name))
      fail('INVALID_ARGUMENT', 'Native write callbacks must be synchronous')
  let bindingKey = ''
  let gate = new AgentWorkspaceGate(deps.currentRevision, deps.checkpoint)
  let sourceCache: { revision: string; source: LiveAuthoritySource } | undefined
  let disposed = false
  const revision = () => {
    const value = deps.currentRevision()
    if (typeof value !== 'string' || !value || value.length > 512)
      fail('INVALID_ARGUMENT', 'The native editor must provide a bounded nonempty revision')
    return value
  }
  const handler = async (request: AgentWorkspaceRequest): Promise<AgentWorkspaceResult> => {
    if (disposed) fail('DOCUMENT_CLOSED', 'Live editor authority has been disposed')
    if (request.binding.kind !== deps.kind)
      fail('CAPABILITY_DENIED', 'Wrong document kind for this live editor')
    const nextBinding = JSON.stringify([
      request.binding.documentId,
      request.binding.workspaceId,
      request.binding.hostEpoch,
    ])
    if (bindingKey && bindingKey !== nextBinding) {
      if (request.method !== 'snapshot')
        fail('HOST_EPOCH_STALE', 'Read a fresh host snapshot before rebinding the live editor')
      gate = new AgentWorkspaceGate(deps.currentRevision, deps.checkpoint)
      sourceCache = undefined
    }
    bindingKey = nextBinding

    const authority = gate
    const checkpointResult = handleNativeCheckpointRequest(
      request,
      authority,
      deps.checkpoint,
      deps.currentRevision,
    )
    if (checkpointResult) return checkpointResult
    const sameBinding = () => {
      if (disposed) fail('DOCUMENT_CLOSED', 'Live editor authority was disposed during preparation')
      if (bindingKey !== nextBinding)
        fail('HOST_EPOCH_STALE', 'The native document binding changed during preparation')
    }
    if (request.method.startsWith('save-')) {
      const nativeSaveResult = await handleNativeSaveRequest(
        request,
        deps.save,
        deps.currentRevision,
        sameBinding,
      )
      if (nativeSaveResult) return nativeSaveResult
    }
    if (request.method === 'fence') {
      deps.save?.revoke?.(request.guard?.runId)
      return authority.fence(request)
    }
    if (request.method === 'receipt') return authority.receipt(request.params.operationId ?? '')
    const before = revision()
    if (request.method === 'snapshot') {
      for (let attempt = 0; attempt < 3; attempt++) {
        const snapRevision = attempt === 0 ? before : revision()
        const raw = deps.snapshot(request.binding, request)
        const snapshot =
          raw && typeof (raw as PromiseLike<Record<string, unknown>>).then === 'function'
            ? await raw
            : raw
        sameBinding()
        if (revision() === snapRevision) {
          return {
            revision: snapRevision,
            value: {
              ...snapshot,
              tools: [...definitions, ...(deps.source ? [sourceDefinition] : [])],
              ...(deps.checkpoint
                ? {
                    checkpointSpec: {
                      adapterVersion: deps.checkpoint.adapterVersion,
                      components: [...deps.checkpoint.components],
                      restorable: true,
                    },
                  }
                : {}),
            },
          }
        }
        await Promise.resolve()
      }
      fail('REVISION_CONFLICT', 'Document changed while preparing its snapshot')
    }
    const input = request.params.input ?? {}
    inputJson(input)
    if (request.method === 'read' && request.params.tool === 'office_source_read' && deps.source) {
      const args = inputObject(input)
      if (Object.keys(args).some((key) => !['cursor', 'limit'].includes(key)))
        fail('INVALID_ARGUMENT', 'Unknown source pagination argument')
      const limit = args.limit ?? 32000
      if (!Number.isSafeInteger(limit) || (limit as number) < 1 || (limit as number) > 128000)
        fail('INVALID_ARGUMENT', 'Source page limit must be 1 to 128000 UTF-16 units')
      let offset = 0
      if (args.cursor !== undefined) {
        if (typeof args.cursor !== 'string' || args.cursor.length > 2048)
          fail('INVALID_ARGUMENT', 'Invalid source continuation cursor')
        let cursor: unknown
        try {
          cursor = JSON.parse(args.cursor)
        } catch {
          fail('INVALID_ARGUMENT', 'Invalid source continuation cursor')
        }
        if (
          !Array.isArray(cursor) ||
          cursor.length !== 2 ||
          cursor[0] !== before ||
          !Number.isSafeInteger(cursor[1]) ||
          cursor[1] < 0
        )
          fail('REVISION_CONFLICT', 'Source changed between continuation pages')
        offset = cursor[1] as number
      }
      if (!sourceCache || sourceCache.revision !== before) {
        const value = await deps.source(request.binding)
        sameBinding()
        if (revision() !== before) fail('REVISION_CONFLICT', 'Source changed during extraction')
        const source = typeof value === 'string' ? { text: value } : value
        if (!source || typeof source.text !== 'string')
          fail('CAPABILITY_UNSUPPORTED', 'Editor did not provide canonical source text')
        if (source.complete === false)
          fail(
            'CAPABILITY_UNSUPPORTED',
            `Complete source is unavailable: ${(source.unavailableReasons ?? ['Native extraction has gaps']).join('; ')}`,
          )
        if (source.text.length > 8000000)
          fail('PAYLOAD_LIMIT', 'Complete source exceeds the 8 million UTF-16 unit task budget')
        sourceCache = { revision: before, source }
      }
      const { source } = sourceCache
      if (
        offset > source.text.length ||
        (offset > 0 &&
          /[\uD800-\uDBFF]/.test(source.text[offset - 1] ?? '') &&
          /[\uDC00-\uDFFF]/.test(source.text[offset] ?? ''))
      )
        fail('INVALID_ARGUMENT', 'Source cursor is outside a valid UTF-16 boundary')
      let end = Math.min(source.text.length, offset + (limit as number))
      if (
        end < source.text.length &&
        /[\uD800-\uDBFF]/.test(source.text[end - 1] ?? '') &&
        /[\uDC00-\uDFFF]/.test(source.text[end] ?? '')
      )
        end--
      if (end === offset && end < source.text.length) end = Math.min(source.text.length, end + 2)
      const complete = end === source.text.length
      return {
        revision: before,
        value: {
          text: source.text.slice(offset, end),
          offset,
          totalLength: source.text.length,
          unit: 'utf16',
          sourceKind: 'live-editor',
          complete,
          coverage: { complete, omitted: false },
          ...(!complete ? { nextCursor: JSON.stringify([before, end]) } : {}),
          ...(offset === 0
            ? {
                ...(source.assets ? { assets: source.assets } : {}),
                ...(source.assetCoverage ? { assetCoverage: source.assetCoverage } : {}),
                ...(source.datasets ? { datasets: source.datasets } : {}),
                ...(source.requiredTexts ? { requiredTexts: source.requiredTexts } : {}),
              }
            : {}),
        },
      }
    }
    if (request.method === 'visual-status') {
      if (!deps.visual)
        fail('CAPABILITY_UNSUPPORTED', 'Live page visual inspection is unavailable for this document')
      const status = await deps.visual.status(request)
      sameBinding()
      return { revision: revision(), value: status }
    }
    if (request.method === 'visual-capture') {
      if (!deps.visual)
        fail('CAPABILITY_UNSUPPORTED', 'Live page visual capture is unavailable for this document')
      const raw = request.params.visual ?? {}
      const pages = raw.pages
      if (pages !== undefined) {
        if (
          !Array.isArray(pages) ||
          pages.length < 1 ||
          pages.length > 4 ||
          pages.some((p) => !Number.isSafeInteger(p) || p < 1)
        )
          fail('INVALID_ARGUMENT', 'visual.pages must contain 1 to 4 positive 1-based page numbers')
      }
      if (raw.dpi !== undefined && (typeof raw.dpi !== 'number' || !Number.isFinite(raw.dpi) || raw.dpi < 36 || raw.dpi > 300))
        fail('INVALID_ARGUMENT', 'visual.dpi must be between 36 and 300')
      const captured = await deps.visual.capturePages(
        {
          pages: pages ?? [1],
          dpi: raw.dpi ?? 144,
          ...(raw.annotated !== undefined ? { annotated: Boolean(raw.annotated) } : {}),
        },
        request,
      )
      sameBinding()
      return { revision: revision(), value: captured }
    }
    if (request.method === 'compile') {
      if (!deps.compile)
        fail('CAPABILITY_UNSUPPORTED', 'Live compilation is unavailable for this document')
      const outcome = await deps.compile(request.params.compile ?? {}, request)
      sameBinding()
      return { revision: revision(), value: outcome }
    }
    if (request.method === 'read') {
      const tool = readers.get(request.params.tool ?? '')
      if (!tool) fail('CAPABILITY_UNSUPPORTED', 'Native read tool is unavailable')
      validateSchema(input, tool.definition.inputSchema)
      tool.validate?.(input)
      const value = await tool.read(input, request)
      sameBinding()
      if (revision() !== before)
        fail('REVISION_CONFLICT', 'Document changed during the native read')
      return { revision: before, value }
    }
    if (request.method === 'apply') {
      const tool = writers.get(request.params.tool ?? '')
      if (!tool) fail('CAPABILITY_UNSUPPORTED', 'Native write tool is unavailable')
      validateSchema(input, tool.definition.inputSchema)
      tool.validate?.(input)
      const prepared = tool.prepare ? await tool.prepare(input, request) : input
      sameBinding()
      return authority.apply(request, () =>
        animateDomLayoutTransition(() => tool.commit(prepared, request)),
      )
    }
    fail('CAPABILITY_UNSUPPORTED', 'Unsupported live authority operation')
  }
  return Object.assign(handler, {
    dispose() {
      disposed = true
      sourceCache = undefined
      deps.save?.dispose?.()
    },
  })
}
