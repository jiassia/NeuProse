import { createHash, randomUUID } from 'node:crypto'
import {
  closeSync,
  existsSync,
  fsyncSync,
  lstatSync,
  mkdirSync,
  openSync,
  readdirSync,
  readFileSync,
  realpathSync,
  renameSync,
  rmSync,
  writeFileSync,
} from 'node:fs'
import { basename, dirname, isAbsolute, join, relative, resolve, sep } from 'node:path'
import type {
  AgentToolCatalogEntry,
  AgentToolEffect,
  AgentToolMacroStep,
  AgentUserToolCreateInput,
} from '../../../../packages/agent-runtime/src/extension-contracts'
import { AjvJsonSchemaValidator } from '@modelcontextprotocol/sdk/validation/ajv'
import { TOOL_META_ROWS, RUNTIME_TOOL_ROWS } from './agent-tool-meta'

export const USER_TOOL_ID_PATTERN = /^[a-z][a-z0-9_]{1,63}$/

export const FORBIDDEN_TOOL_IDS = new Set([
  'tool_create',
  'tool_list_user_tools',
  'tool_delete',
  'tool_set_enabled',
  'tool_enable',
  'tool_list',
  'tool_run',
])

const MAX_STATE_BYTES = 2 * 1024 * 1024
const MAX_TOOL_JSON_BYTES = 512 * 1024
const MAX_SCRIPT_BYTES = 256 * 1024
const MAX_MACRO_STEPS = 50

export interface AgentExtensionsState {
  version: 1
  tools: Record<string, boolean>
  skills: Record<string, boolean>
  mcp: Record<string, boolean>
}

export interface UserToolDefinition {
  schemaVersion: 1
  id: string
  name: string
  description: string
  version: string
  kind: 'macro' | 'script'
  effect: AgentToolEffect
  inputSchema: Record<string, unknown>
  tags: string[]
  steps?: AgentToolMacroStep[]
  scriptFile?: 'run.py' | 'run.mjs' | 'run.ps1'
  entryRuntime?: 'python' | 'node' | 'powershell'
  scriptSha256?: string
  createdAt: string
  updatedAt: string
  createdByRunId?: string
}

export interface ScriptApprovalRequest {
  toolId: string
  name: string
  description: string
  entryRuntime: 'python' | 'node' | 'powershell'
  scriptFile: 'run.py' | 'run.mjs' | 'run.ps1'
  scriptCode: string
  sha256: string
}

export type ScriptSourceApprover = (request: ScriptApprovalRequest) => boolean | Promise<boolean>

export interface CreateUserToolOptions {
  approveScriptSource?: ScriptSourceApprover
  overwrite?: boolean
  createdByRunId?: string
  reservedToolIds?: ReadonlySet<string>
}

export interface ListToolsOptions {
  query?: string
  offset?: number
  limit?: number
  includeDisabled?: boolean
  diagnostics?: string[]
}

export interface ExecuteUserToolOptions {
  callTool?: (
    toolName: string,
    input: Record<string, unknown>,
    signal?: AbortSignal,
  ) => Promise<unknown>
  signal?: AbortSignal
  authorize?: (def: UserToolDefinition) => void
}
export interface BuiltinToolMetadata {
  toolId: string
  name: string
  description: string
  scope: 'builtin' | 'app'
  sourceLabel: string
  version: string
  effect: AgentToolEffect
  inputSchema: Record<string, unknown>
  category?: string
}

const OBJECT_SCHEMA = {
  type: 'object',
  additionalProperties: true,
  properties: {},
}

const MARKDOWN_TOOLS = new Set(['read_source', 'read_frontmatter', 'source_patch', 'markdown_insert_toc', 'markdown_format_table', 'markdown_batch_replace'])
const SHARED_DOC_TOOLS = new Set(['get_document_context', 'apply_ops'])

function moduleLabel(toolId: string, category: string): string {
  if (toolId.startsWith('latex_')) return 'LaTeX'
  if (SHARED_DOC_TOOLS.has(toolId)) return 'Word · Markdown'
  if (MARKDOWN_TOOLS.has(toolId) || toolId.startsWith('markdown_')) return 'Markdown'
  if (category === 'sheets') return 'Excel'
  if (category === 'slides') return 'PPT'
  if (category === 'pdf') return 'PDF'
  return 'Word'
}

export const BUILTIN_TOOLS_CATALOG: readonly BuiltinToolMetadata[] = TOOL_META_ROWS.filter(
  (row) => row[6] !== true,
).map(([toolId, name, summary, category, effect, scope]) => ({
  toolId,
  name,
  description: summary,
  scope,
  sourceLabel: scope === 'builtin' ? '内置' : moduleLabel(toolId, category),
  version: '1.0',
  effect,
  inputSchema: OBJECT_SCHEMA,
  category,
}))

const DSH_INTERNAL_IDS = new Set([
  'apply_patch', 'ask_user_question', 'bash', 'create_goal', 'edit', 'get_goal', 'glob', 'goal', 'grep', 'interrupt_agent', 'job_kill', 'job_list', 'job_output', 'jobs', 'list_agents', 'list_subagent_models', 'read', 'read_image', 'send_message', 'todo_write', 'update_goal', 'web_fetch', 'web_search', 'working_directory', 'write',
  ...RUNTIME_TOOL_ROWS.map((row) => row.toolId), 'pwsh', 'bash', 'terminal_open', 'run_python', 'exec_command',
  'powershell', 'terminal_send', 'job_kill', 'job_status', 'job_list', 'job_read', 'job_wait', 'list_jobs', 'todowrite', 'todo_write', 'update_plan', 'spawn_agent', 'wait_agent', 'send_message', 'close_agent', 'set_working_directory', 'get_working_directory', 'list_skills', 'load_skill', 'ask_user', 'skill', 'task', 'fork', 'subagent', 'subagent_control', 'jobs', 'job_output', 'job_cancel',
  'todo', 'goal', 'workflow', 'web_search', 'working_directory', 'write_stdin',
])
export const DSH_RESERVED_TOOL_IDS = new Set([...TOOL_META_ROWS.map((row) => row[0]), ...DSH_INTERNAL_IDS, ...FORBIDDEN_TOOL_IDS])
export function isMacroStepAllowed(name: string): boolean {
  return !DSH_INTERNAL_IDS.has(name) && !FORBIDDEN_TOOL_IDS.has(name) && TOOL_META_ROWS.some(row => row[0] === name && !row[6])
}
const RESERVED_BUILTIN_IDS = DSH_RESERVED_TOOL_IDS

const BUILTIN_TOOL_MAP = new Map<string, BuiltinToolMetadata | true>([
  ...[...RESERVED_BUILTIN_IDS].map((id) => [id, true] as const),
  ...BUILTIN_TOOLS_CATALOG.map((entry) => [entry.toolId, entry] as const),
])

function isPlainRecord(value: unknown): value is Record<string, unknown> {
  return (
    value !== null &&
    typeof value === 'object' &&
    !Array.isArray(value) &&
    (Object.getPrototypeOf(value) === Object.prototype || Object.getPrototypeOf(value) === null)
  )
}

function assertBoundedJson(value: unknown, depth = 0, seen = new Set<object>()): void {
  if (depth > 24) throw new Error('TOOL_INPUT_DEPTH_LIMIT')
  if (value === null || typeof value === 'string' || typeof value === 'boolean') return
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) throw new Error('TOOL_INPUT_NONFINITE')
    return
  }
  if (typeof value !== 'object') throw new Error('TOOL_INPUT_INVALID')
  if (seen.has(value)) throw new Error('TOOL_INPUT_CIRCULAR')
  seen.add(value)
  if (Array.isArray(value)) {
    for (const item of value) assertBoundedJson(item, depth + 1, seen)
  } else {
    if (!isPlainRecord(value)) throw new Error('TOOL_INPUT_INVALID')
    for (const child of Object.values(value)) assertBoundedJson(child, depth + 1, seen)
  }
  seen.delete(value)
}

function sha256Hex(value: string | Buffer): string {
  return createHash('sha256').update(value).digest('hex')
}

function extensionStatePath(userData: string): string {
  return join(userData, 'agent-extensions-state.v1.json')
}

export function userToolsRoot(userData: string): string {
  return join(userData, 'agent-tools')
}

function assertValidToolId(toolId: unknown): asserts toolId is string {
  if (typeof toolId !== 'string' || !USER_TOOL_ID_PATTERN.test(toolId)) {
    throw new Error('TOOL_ID_INVALID')
  }
}

function normalizeStateBucket(raw: unknown): Record<string, boolean> {
  if (raw === undefined) return {}
  if (!isPlainRecord(raw)) throw new Error('EXTENSION_STATE_INVALID')
  const out: Record<string, boolean> = {}
  for (const [key, val] of Object.entries(raw)) {
    if (!key || key.length > 512 || key.includes('\0')) throw new Error('EXTENSION_STATE_INVALID')
    if (typeof val === 'boolean') {
      out[key] = val
    } else if (isPlainRecord(val) && typeof val.enabled === 'boolean') {
      out[key] = val.enabled
    } else {
      throw new Error('EXTENSION_STATE_INVALID')
    }
  }
  return out
}

export function readExtensionState(userData: string): AgentExtensionsState {
  const file = extensionStatePath(userData)
  if (!existsSync(file)) {
    return { version: 1, tools: {}, skills: {}, mcp: {} }
  }
  if (lstatSync(file).isSymbolicLink()) throw new Error('EXTENSION_STATE_INVALID')
  const bytes = readFileSync(file)
  if (bytes.length > MAX_STATE_BYTES) throw new Error('EXTENSION_STATE_INVALID')
  let parsed: unknown
  try {
    parsed = JSON.parse(bytes.toString('utf8'))
  } catch {
    throw new Error('EXTENSION_STATE_INVALID')
  }
  if (!isPlainRecord(parsed) || parsed.version !== 1) {
    throw new Error('EXTENSION_STATE_INVALID')
  }
  return {
    version: 1,
    tools: normalizeStateBucket(parsed.tools),
    skills: normalizeStateBucket(parsed.skills),
    mcp: normalizeStateBucket(parsed.mcp),
  }
}

export function writeExtensionState(
  userData: string,
  state: AgentExtensionsState,
): AgentExtensionsState {
  if (!isPlainRecord(state) || state.version !== 1) {
    throw new Error('EXTENSION_STATE_INVALID')
  }
  const normalized: AgentExtensionsState = {
    version: 1,
    tools: normalizeStateBucket(state.tools),
    skills: normalizeStateBucket(state.skills),
    mcp: normalizeStateBucket(state.mcp),
  }
  const payload = JSON.stringify(normalized, null, 2)
  if (Buffer.byteLength(payload) > MAX_STATE_BYTES) {
    throw new Error('EXTENSION_STATE_INVALID')
  }
  mkdirSync(userData, { recursive: true })
  const target = extensionStatePath(userData)
  const temp = `${target}.${randomUUID()}.tmp`
  const fd = openSync(temp, 'wx', 0o600)
  try {
    writeFileSync(fd, payload, 'utf8')
    fsyncSync(fd)
  } finally {
    closeSync(fd)
  }
  renameSync(temp, target)
  return normalized
}

function safeChildDir(root: string, folderName: string): string {
  const rootResolved = resolve(root)
  const targetResolved = resolve(join(rootResolved, folderName))
  const rel = relative(rootResolved, targetResolved)
  if (!rel || isAbsolute(rel) || rel === '..' || rel.startsWith(`..${sep}`) || rel.includes(sep)) {
    throw new Error('USER_TOOL_PATH_DENIED')
  }
  if (existsSync(rootResolved) && lstatSync(rootResolved).isSymbolicLink()) {
    throw new Error('USER_TOOL_LINK_DENIED')
  }
  if (existsSync(targetResolved)) {
    if (lstatSync(targetResolved).isSymbolicLink()) {
      throw new Error('USER_TOOL_LINK_DENIED')
    }
    const rootReal = realpathSync(rootResolved)
    const targetReal = realpathSync(targetResolved)
    const realRel = relative(rootReal, targetReal)
    if (!realRel || isAbsolute(realRel) || realRel === '..' || realRel.startsWith(`..${sep}`)) {
      throw new Error('USER_TOOL_PATH_DENIED')
    }
    return targetReal
  }
  return targetResolved
}

function safeFileInToolDir(toolDir: string, fileName: string): string {
  if (!fileName || fileName.includes('/') || fileName.includes('\\') || fileName.includes('..')) {
    throw new Error('USER_TOOL_PATH_DENIED')
  }
  const file = join(toolDir, fileName)
  if (!existsSync(file)) throw new Error('USER_TOOL_FILE_MISSING')
  if (lstatSync(file).isSymbolicLink()) throw new Error('USER_TOOL_LINK_DENIED')
  const toolReal = realpathSync(toolDir)
  const fileReal = realpathSync(file)
  if (dirname(fileReal) !== toolReal || !lstatSync(fileReal).isFile()) {
    throw new Error('USER_TOOL_PATH_DENIED')
  }
  return fileReal
}

function validateInputSchema(schema: unknown): Record<string, unknown> {
  if (schema === undefined) return { ...OBJECT_SCHEMA }
  if (!isPlainRecord(schema)) throw new Error('TOOL_SCHEMA_INVALID')
  assertBoundedJson(schema)
  if (Buffer.byteLength(JSON.stringify(schema)) > 64 * 1024) {
    throw new Error('TOOL_SCHEMA_INVALID')
  }
  if (schema.type !== undefined && schema.type !== 'object') {
    throw new Error('TOOL_SCHEMA_INVALID')
  }
  if (schema.properties !== undefined && !isPlainRecord(schema.properties)) throw new Error('TOOL_SCHEMA_INVALID')
  if (schema.required !== undefined && (!Array.isArray(schema.required) || schema.required.some(k => typeof k !== 'string' || !Object.hasOwn(schema.properties ?? {}, k)))) throw new Error('TOOL_SCHEMA_INVALID')
  try { new AjvJsonSchemaValidator().getValidator(schema) } catch { throw new Error('TOOL_SCHEMA_INVALID') }
  return structuredClone({ type: 'object', ...schema })
}

function validateMacroSteps(
  toolId: string,
  steps: unknown,
): AgentToolMacroStep[] {
  if (!Array.isArray(steps) || steps.length === 0 || steps.length > MAX_MACRO_STEPS) {
    throw new Error('TOOL_STEPS_INVALID')
  }
  const normalized: AgentToolMacroStep[] = []
  for (const step of steps) {
    if (!isPlainRecord(step) || typeof step.tool !== 'string') {
      throw new Error('TOOL_STEPS_INVALID')
    }
    const targetTool = step.tool.trim()
    if (!targetTool || targetTool.length > 128 || targetTool.includes('\0')) {
      throw new Error('TOOL_STEPS_INVALID')
    }
    if (targetTool === toolId || FORBIDDEN_TOOL_IDS.has(targetTool)) {
      throw new Error('TOOL_RECURSION_DENIED')
    }
    if (!isMacroStepAllowed(targetTool)) throw new Error('TOOL_STEP_UNAVAILABLE')
    const input = step.input === undefined ? {} : step.input
    if (!isPlainRecord(input)) {
      throw new Error('TOOL_STEPS_INVALID')
    }
    assertBoundedJson(input)
    normalized.push({
      tool: targetTool,
      input: structuredClone(input),
    })
  }
  return normalized
}

function parseUserToolDefinition(
  toolDir: string,
  expectedId: string,
): { def: UserToolDefinition; scriptCode?: string } {
  const jsonFile = safeFileInToolDir(toolDir, 'tool.json')
  const rawBytes = readFileSync(jsonFile)
  if (rawBytes.length > MAX_TOOL_JSON_BYTES) throw new Error('USER_TOOL_INVALID')
  const raw = JSON.parse(rawBytes.toString('utf8')) as unknown
  if (!isPlainRecord(raw) || raw.schemaVersion !== 1 || raw.id !== expectedId) {
    throw new Error('USER_TOOL_INVALID')
  }
  assertValidToolId(raw.id)
  if (
    typeof raw.name !== 'string' ||
    !raw.name.trim() ||
    raw.name.length > 128 ||
    typeof raw.description !== 'string' ||
    raw.description.length > 2048 ||
    (raw.kind !== 'macro' && raw.kind !== 'script') ||
    (raw.effect !== 'read' && raw.effect !== 'write')
  ) {
    throw new Error('USER_TOOL_INVALID')
  }
  const inputSchema = validateInputSchema(raw.inputSchema)
  const version = typeof raw.version === 'string' && raw.version.trim() ? raw.version.trim() : '1.0.0'
  const tags = Array.isArray(raw.tags)
    ? raw.tags.filter((item): item is string => typeof item === 'string' && item.trim().length > 0).slice(0, 20)
    : []

  if (raw.kind === 'macro') {
    const steps = validateMacroSteps(raw.id, raw.steps)
    return {
      def: {
        schemaVersion: 1,
        id: raw.id,
        name: raw.name.trim(),
        description: raw.description.trim(),
        version,
        kind: 'macro',
        effect: raw.effect,
        inputSchema,
        tags,
        steps,
        createdAt: typeof raw.createdAt === 'string' ? raw.createdAt : new Date(0).toISOString(),
        updatedAt: typeof raw.updatedAt === 'string' ? raw.updatedAt : new Date(0).toISOString(),
        ...(typeof raw.createdByRunId === 'string' ? { createdByRunId: raw.createdByRunId } : {}),
      },
    }
  }

  const entryRuntime = raw.entryRuntime
  if (entryRuntime !== 'python' && entryRuntime !== 'node' && entryRuntime !== 'powershell') {
    throw new Error('USER_TOOL_INVALID')
  }
  const expectedScriptFile = entryRuntime === 'python' ? 'run.py' : entryRuntime === 'node' ? 'run.mjs' : 'run.ps1'
  if (raw.scriptFile !== expectedScriptFile || typeof raw.scriptSha256 !== 'string' || !raw.scriptSha256) {
    throw new Error('USER_TOOL_INVALID')
  }
  const scriptPath = safeFileInToolDir(toolDir, expectedScriptFile)
  const scriptBytes = readFileSync(scriptPath)
  if (scriptBytes.length > MAX_SCRIPT_BYTES) throw new Error('USER_TOOL_INVALID')
  const actualSha = sha256Hex(scriptBytes)
  if (actualSha !== raw.scriptSha256) {
    throw new Error('USER_TOOL_HASH_MISMATCH')
  }
  const scriptCode = scriptBytes.toString('utf8')
  return {
    def: {
      schemaVersion: 1,
      id: raw.id,
      name: raw.name.trim(),
      description: raw.description.trim(),
      version,
      kind: 'script',
      effect: raw.effect,
      inputSchema,
      tags,
      scriptFile: expectedScriptFile,
      entryRuntime,
      scriptSha256: actualSha,
      createdAt: typeof raw.createdAt === 'string' ? raw.createdAt : new Date(0).toISOString(),
      updatedAt: typeof raw.updatedAt === 'string' ? raw.updatedAt : new Date(0).toISOString(),
      ...(typeof raw.createdByRunId === 'string' ? { createdByRunId: raw.createdByRunId } : {}),
    },
    scriptCode,
  }
}

export async function defaultApproveScriptSource(request: ScriptApprovalRequest): Promise<boolean> {
  try {
    const mod = (await import('electron')) as unknown as {
      dialog?: { showMessageBoxSync?: (opts: Record<string, unknown>) => number }
      default?: { dialog?: { showMessageBoxSync?: (opts: Record<string, unknown>) => number } }
    }
    const showMessageBoxSync = mod.dialog?.showMessageBoxSync ?? mod.default?.dialog?.showMessageBoxSync
    if (typeof showMessageBoxSync !== 'function') return false
    const preview =
      request.scriptCode.length > 4000
        ? `${request.scriptCode.slice(0, 4000)}\n... (已截断剩余 ${request.scriptCode.length - 4000} 字符)`
        : request.scriptCode
    const choice = showMessageBoxSync({
      type: 'warning',
      title: '批准脚本工具',
      message: `允许保存并启用脚本工具“${request.name}”(${request.toolId})？`,
      detail: `运行时：${request.entryRuntime} (${request.scriptFile})\nSHA-256：${request.sha256}\n\n${preview}`,
      buttons: ['批准并保存', '取消'],
      defaultId: 1,
      cancelId: 1,
    })
    return choice === 0
  } catch {
    return false
  }
}

function writeAtomicFile(path: string, content: string): void {
  const fd = openSync(path, 'wx', 0o600)
  try {
    writeFileSync(fd, content, 'utf8')
    fsyncSync(fd)
  } finally {
    closeSync(fd)
  }
}

function toCatalogEntry(
  def: UserToolDefinition,
  enabled: boolean,
  scriptCode?: string,
): AgentToolCatalogEntry {
  const definitionPreview =
    def.kind === 'macro'
      ? JSON.stringify(def.steps ?? [], null, 2)
      : `runtime=${def.entryRuntime ?? 'node'} entry=${def.scriptFile ?? 'run.mjs'} sha256=${def.scriptSha256 ?? ''}`
  return {
    toolId: def.id,
    name: def.name,
    description: def.description,
    scope: 'user',
    kind: def.kind,
    enabled: enabled && def.entryRuntime !== 'powershell',
    sourceLabel: '自建',
    version: def.version,
    effect: def.effect,
    inputSchema: def.inputSchema,
    definitionPreview: def.entryRuntime === 'powershell' ? `PowerShell 已停用；${definitionPreview}` : definitionPreview,
    ...(def.steps ? { steps: def.steps } : {}),
    ...(def.entryRuntime ? { entryRuntime: def.entryRuntime, scriptSha256: def.scriptSha256 } : {}),
    ...(scriptCode !== undefined ? { scriptCode } : {}),
    ...(def.tags.length ? { tags: def.tags } : {}),
  }
}

export async function createTool(
  userData: string,
  input: AgentUserToolCreateInput,
  options: CreateUserToolOptions = {},
): Promise<AgentToolCatalogEntry> {
  if (!isPlainRecord(input)) throw new Error('TOOL_INPUT_INVALID')
  assertValidToolId(input.toolId)
  const toolId = input.toolId

  if (
    BUILTIN_TOOL_MAP.has(toolId) ||
    FORBIDDEN_TOOL_IDS.has(toolId) ||
    options.reservedToolIds?.has(toolId)
  ) {
    throw new Error('TOOL_NAME_RESERVED')
  }

  if (typeof input.name !== 'string' || !input.name.trim() || input.name.length > 128 || input.name.includes('\0')) {
    throw new Error('TOOL_NAME_INVALID')
  }
  if (typeof input.description !== 'string' || input.description.length > 2048 || input.description.includes('\0')) {
    throw new Error('TOOL_DESCRIPTION_INVALID')
  }
  if (input.kind !== 'macro' && input.kind !== 'script') {
    throw new Error('TOOL_KIND_INVALID')
  }
  const effect: AgentToolEffect = input.effect ?? 'read'
  if (effect !== 'read' && effect !== 'write') {
    throw new Error('TOOL_EFFECT_INVALID')
  }
  const version =
    typeof input.version === 'string' && input.version.trim() && input.version.length <= 64
      ? input.version.trim()
      : '1.0.0'
  if (input.kind === 'script' && input.entryRuntime === 'powershell') throw new Error('TOOL_RUNTIME_DISABLED')
  const inputSchema = validateInputSchema(input.inputSchema)
  const tags = Array.isArray(input.tags)
    ? input.tags
        .filter((item): item is string => typeof item === 'string' && item.trim().length > 0 && item.length <= 64)
        .map((item) => item.trim())
        .slice(0, 20)
    : []

  readExtensionState(userData)
  const root = userToolsRoot(userData)
  const targetDir = safeChildDir(root, toolId)
  const alreadyExists = existsSync(targetDir)
  if (alreadyExists && !options.overwrite) {
    throw new Error('TOOL_ALREADY_EXISTS')
  }

  let previousCreatedAt: string | undefined
  if (alreadyExists) {
    try {
      const existing = parseUserToolDefinition(targetDir, toolId)
      previousCreatedAt = existing.def.createdAt
    } catch {
      previousCreatedAt = undefined
    }
  }

  const now = new Date().toISOString()
  let def: UserToolDefinition
  let scriptCode: string | undefined

  if (input.kind === 'macro') {
    const steps = validateMacroSteps(toolId, input.steps)
    def = {
      schemaVersion: 1,
      id: toolId,
      name: input.name.trim(),
      description: input.description.trim(),
      version,
      kind: 'macro',
      effect,
      inputSchema,
      tags,
      steps,
      createdAt: previousCreatedAt ?? now,
      updatedAt: now,
      ...(options.createdByRunId ? { createdByRunId: options.createdByRunId } : {}),
    }
  } else {
    const entryRuntime = input.entryRuntime ?? 'python'
    if (entryRuntime !== 'node' && entryRuntime !== 'python') {
      throw new Error('TOOL_RUNTIME_INVALID')
    }
    if (
      typeof input.scriptCode !== 'string' ||
      !input.scriptCode.trim() ||
      input.scriptCode.includes('\0') ||
      Buffer.byteLength(input.scriptCode, 'utf8') > MAX_SCRIPT_BYTES
    ) {
      throw new Error('TOOL_SCRIPT_INVALID')
    }
    scriptCode = input.scriptCode
    const scriptFile = entryRuntime === 'node' ? 'run.mjs' : 'run.py'
    const sha256 = sha256Hex(Buffer.from(scriptCode, 'utf8'))

    const approver = options.approveScriptSource ?? defaultApproveScriptSource
    const approved = await approver({
      toolId,
      name: input.name.trim(),
      description: input.description.trim(),
      entryRuntime,
      scriptFile,
      scriptCode,
      sha256,
    })
    if (!approved) {
      throw new Error('TOOL_SCRIPT_APPROVAL_DENIED')
    }

    def = {
      schemaVersion: 1,
      id: toolId,
      name: input.name.trim(),
      description: input.description.trim(),
      version,
      kind: 'script',
      effect,
      inputSchema,
      tags,
      scriptFile,
      entryRuntime,
      scriptSha256: sha256,
      createdAt: previousCreatedAt ?? now,
      updatedAt: now,
      ...(options.createdByRunId ? { createdByRunId: options.createdByRunId } : {}),
    }
  }

  const toolJsonText = JSON.stringify(def, null, 2)
  if (Buffer.byteLength(toolJsonText, 'utf8') > MAX_TOOL_JSON_BYTES) {
    throw new Error('TOOL_DEFINITION_TOO_LARGE')
  }

  mkdirSync(root, { recursive: true })
  const stagingDir = join(root, `.tmp-${toolId}-${randomUUID()}`)
  const backupDir = join(root, `.bak-${toolId}-${randomUUID()}`)
  mkdirSync(stagingDir, { recursive: true })
  try {
    writeAtomicFile(join(stagingDir, 'tool.json'), toolJsonText)
    if (def.kind === 'script' && def.scriptFile && scriptCode !== undefined) {
      writeAtomicFile(join(stagingDir, def.scriptFile), scriptCode)
    }
    if (existsSync(targetDir)) {
      renameSync(targetDir, backupDir)
      try {
        renameSync(stagingDir, targetDir)
      } catch (err) {
        if (existsSync(backupDir) && !existsSync(targetDir)) {
          renameSync(backupDir, targetDir)
        }
        throw err
      }
      rmSync(backupDir, { recursive: true, force: true })
    } else {
      renameSync(stagingDir, targetDir)
    }
  } catch (err) {
    rmSync(stagingDir, { recursive: true, force: true })
    throw err
  }

  const state = readExtensionState(userData)
  const enabled = state.tools[toolId] ?? true
  state.tools[toolId] = enabled
  writeExtensionState(userData, state)

  return toCatalogEntry(def, enabled, scriptCode)
}

export function listTools(
  userData: string,
  options: ListToolsOptions = {},
): AgentToolCatalogEntry[] {
  let state: AgentExtensionsState = { version: 1, tools: {}, skills: {}, mcp: {} }
  try {
    state = readExtensionState(userData)
  } catch {
    options.diagnostics?.push('EXTENSION_STATE_INVALID')
  }

  const entries: AgentToolCatalogEntry[] = BUILTIN_TOOLS_CATALOG.map((item) => ({
    toolId: item.toolId,
    name: item.name,
    description: item.description,
    scope: item.scope,
    kind: 'native',
    enabled: FORBIDDEN_TOOL_IDS.has(item.toolId) || state.tools[item.toolId] !== false,
    sourceLabel: item.sourceLabel,
    version: item.version,
    effect: item.effect,
    inputSchema: item.inputSchema,
  }))

  const root = userToolsRoot(userData)
  if (existsSync(root)) {
    if (lstatSync(root).isSymbolicLink()) {
      options.diagnostics?.push('USER_TOOL_LINK_DENIED')
    } else {
      const dirs = readdirSync(root, { withFileTypes: true }).sort((a, b) =>
        a.name.localeCompare(b.name),
      )
      for (const dir of dirs) {
        if (!dir.isDirectory() || dir.name.startsWith('.')) continue
        if (dir.isSymbolicLink()) {
          options.diagnostics?.push(`USER_TOOL_LINK_DENIED:${dir.name}`)
          continue
        }
        try {
          assertValidToolId(dir.name)
          if (BUILTIN_TOOL_MAP.has(dir.name) || FORBIDDEN_TOOL_IDS.has(dir.name)) {
            options.diagnostics?.push(`USER_TOOL_RESERVED:${dir.name}`)
            continue
          }
          const toolDir = safeChildDir(root, dir.name)
          const { def, scriptCode } = parseUserToolDefinition(toolDir, dir.name)
          entries.push(toCatalogEntry(def, state.tools[def.id] !== false, scriptCode))
        } catch (error) {
          const code = error instanceof Error ? error.message : 'USER_TOOL_INVALID'
          options.diagnostics?.push(`${code}:${dir.name}`)
        }
      }
    }
  }

  const includeDisabled = options.includeDisabled ?? true
  const query = options.query?.trim().toLocaleLowerCase() ?? ''
  const offset = options.offset ?? 0
  const limit = options.limit ?? 200
  if (
    !Number.isSafeInteger(offset) ||
    offset < 0 ||
    !Number.isSafeInteger(limit) ||
    limit < 1 ||
    limit > 1000
  ) {
    throw new Error('INVALID_TOOL_PAGE')
  }

  return entries
    .filter((entry) => {
      if (!includeDisabled && !entry.enabled) return false
      if (!query) return true
      const haystack = `${entry.toolId}\n${entry.name}\n${entry.description}\n${entry.sourceLabel ?? ''}\n${(entry.tags ?? []).join(' ')}`.toLocaleLowerCase()
      return haystack.includes(query)
    })
    .slice(offset, offset + limit)
}

export function setToolEnabled(userData: string, toolId: string, enabled: boolean): boolean {
  if (typeof toolId !== 'string' || !toolId.trim() || typeof enabled !== 'boolean') {
    throw new Error('TOOL_ENABLE_INVALID')
  }
  if (!enabled && FORBIDDEN_TOOL_IDS.has(toolId)) throw new Error('TOOL_MANAGEMENT_REQUIRED')
  const known = listTools(userData, { includeDisabled: true, limit: 1000 })
  if (!known.some((entry) => entry.toolId === toolId)) {
    throw new Error('TOOL_NOT_FOUND')
  }
  if (enabled && known.some(entry => entry.toolId === toolId && entry.definitionPreview?.startsWith('PowerShell 已停用'))) throw new Error('TOOL_RUNTIME_DISABLED')
  const state = readExtensionState(userData)
  state.tools[toolId] = enabled
  writeExtensionState(userData, state)
  return enabled
}

export function deleteTool(userData: string, toolId: string): void {
  if (typeof toolId !== 'string' || !toolId.trim()) {
    throw new Error('TOOL_NOT_FOUND')
  }
  if (BUILTIN_TOOL_MAP.has(toolId) || FORBIDDEN_TOOL_IDS.has(toolId)) {
    throw new Error('TOOL_BUILTIN_CANNOT_DELETE')
  }
  assertValidToolId(toolId)
  const root = userToolsRoot(userData)
  const targetDir = safeChildDir(root, toolId)
  if (!existsSync(targetDir)) {
    throw new Error('TOOL_NOT_FOUND')
  }
  rmSync(targetDir, { recursive: true, force: true })
  try {
    const state = readExtensionState(userData)
    if (Object.hasOwn(state.tools, toolId)) {
      delete state.tools[toolId]
      writeExtensionState(userData, state)
    }
  } catch {

  }
}

function lookupPath(rootValue: unknown, pathText: string | undefined): unknown {
  if (!pathText) return rootValue
  let current: unknown = rootValue
  for (const segment of pathText.split('.')) {
    if (
      !segment ||
      segment === '__proto__' ||
      segment === 'constructor' ||
      segment === 'prototype'
    ) {
      return undefined
    }
    if (Array.isArray(current)) {
      const idx = Number(segment)
      if (!Number.isSafeInteger(idx) || idx < 0 || idx >= current.length) return undefined
      current = current[idx]
    } else if (current !== null && typeof current === 'object') {
      if (!Object.hasOwn(current, segment)) return undefined
      current = (current as Record<string, unknown>)[segment]
    } else {
      return undefined
    }
  }
  return current
}

const FULL_TEMPLATE_RE = /^\$\{(input|prev|steps)(?:\.([A-Za-z0-9_.-]+))?\}$/
const INLINE_TEMPLATE_RE = /\$\{(input|prev|steps)(?:\.([A-Za-z0-9_.-]+))?\}/g

function interpolateValue(
  template: unknown,
  input: Record<string, unknown>,
  prev: unknown,
  results: unknown[],
): unknown {
  if (typeof template === 'string') {
    const exact = FULL_TEMPLATE_RE.exec(template)
    if (exact) {
      const source = exact[1] === 'input' ? input : exact[1] === 'steps' ? results : prev
      return lookupPath(source, exact[2])
    }
    return template.replace(INLINE_TEMPLATE_RE, (_match, rootKey: string, pathText?: string) => {
      const source = rootKey === 'input' ? input : rootKey === 'steps' ? results : prev
      const resolved = lookupPath(source, pathText)
      if (resolved === undefined || resolved === null) return ''
      if (typeof resolved === 'object') return JSON.stringify(resolved)
      return String(resolved)
    })
  }
  if (Array.isArray(template)) {
    return template.map((item) => interpolateValue(item, input, prev, results))
  }
  if (isPlainRecord(template)) {
    const out: Record<string, unknown> = {}
    for (const [key, val] of Object.entries(template)) {
      if (key === '__proto__' || key === 'constructor' || key === 'prototype') continue
      const value = interpolateValue(val, input, prev, results)
      if (value !== undefined) out[key] = value
    }
    return out
  }
  return template
}

export function validateCallArgs(
  args: Record<string, unknown>,
  schema: Record<string, unknown>,
): void {
  if (!isPlainRecord(args)) throw new Error('TOOL_ARGS_INVALID')
  assertBoundedJson(args)
  if (Array.isArray(schema.required)) {
    for (const req of schema.required) {
      if (typeof req === 'string' && (!Object.hasOwn(args, req) || args[req] === undefined)) {
        throw new Error('TOOL_ARGS_REQUIRED_MISSING')
      }
    }
  }
  if (!new AjvJsonSchemaValidator().getValidator(schema)(args).valid) throw new Error('TOOL_ARGS_INVALID')
}

export function resolveSandboxScript(
  userData: string,
  toolId: string,
): { scriptPath: string; entryRuntime: 'python' | 'node' | 'powershell'; sha256: string } {
  assertValidToolId(toolId)
  if (BUILTIN_TOOL_MAP.has(toolId) || FORBIDDEN_TOOL_IDS.has(toolId)) throw new Error('TOOL_BUILTIN_CANNOT_EXECUTE_AS_USER_TOOL')
  const toolDir = safeChildDir(userToolsRoot(userData), toolId)
  const { def } = parseUserToolDefinition(toolDir, toolId)
  if (def.kind !== 'script' || !def.scriptFile || !def.entryRuntime || !def.scriptSha256) throw new Error('USER_TOOL_NOT_SCRIPT')
  if (def.entryRuntime === 'powershell') throw new Error('TOOL_RUNTIME_DISABLED')
  return { scriptPath: safeFileInToolDir(toolDir, def.scriptFile), entryRuntime: def.entryRuntime, sha256: def.scriptSha256 }
}

export async function executeUserTool(
  userData: string,
  toolId: string,
  args: Record<string, unknown>,
  options: ExecuteUserToolOptions = {},
): Promise<unknown> {
  assertValidToolId(toolId)
  if (BUILTIN_TOOL_MAP.has(toolId) || FORBIDDEN_TOOL_IDS.has(toolId)) {
    throw new Error('TOOL_BUILTIN_CANNOT_EXECUTE_AS_USER_TOOL')
  }
  const state = readExtensionState(userData)
  if (state.tools[toolId] === false) {
    throw new Error('TOOL_DISABLED')
  }
  const root = userToolsRoot(userData)
  const toolDir = safeChildDir(root, toolId)
  if (!existsSync(toolDir)) {
    throw new Error('TOOL_NOT_FOUND')
  }
  const { def } = parseUserToolDefinition(toolDir, toolId)
  options.authorize?.(def)
  validateCallArgs(args, def.inputSchema)

  if (def.kind === 'macro') {
    if (!options.callTool) {
      throw new Error('TOOL_CALLER_UNAVAILABLE')
    }
    const steps = def.steps ?? []
    const stepResults: Array<{ tool: string; result: unknown }> = []
    let prev: unknown = undefined
    for (const step of steps) {
      if (options.signal?.aborted) {
        throw new Error('TOOL_ABORTED')
      }
      if (step.tool === def.id || FORBIDDEN_TOOL_IDS.has(step.tool)) {
        throw new Error('TOOL_RECURSION_DENIED')
      }
      const liveState = readExtensionState(userData).tools
      if (liveState[def.id] === false || liveState[step.tool] === false) throw new Error('TOOL_DISABLED')
      const interpolated = interpolateValue(step.input, args, prev, stepResults.map(s => s.result))
      const resolvedInput = isPlainRecord(interpolated) ? interpolated : {}
      prev = await options.callTool(step.tool, resolvedInput, options.signal)
      stepResults.push({ tool: step.tool, result: prev })
    }
    return {
      toolId: def.id,
      kind: 'macro',
      stepsExecuted: stepResults.length,
      result: prev,
      steps: stepResults,
    }
  }

  throw new Error('TOOL_SCRIPT_REQUIRES_SANDBOX')
}
