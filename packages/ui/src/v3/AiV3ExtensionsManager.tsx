import { onExtensionChanges } from './extension-changes'
import { createPortal } from 'react-dom'
import React, { useCallback, useEffect, useId, useMemo, useRef, useState } from 'react'
import {
  AlertCircle,
  AlertTriangle,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  Circle,
  Clock,
  Info,
  Plus,
  Trash2,
  X,
} from 'lucide-react'
import type {
  AgentExtensionCommand,
  AgentExtensionReply,
  AgentMcpConfiguration,
  AgentToolCatalogEntry,
  AgentToolMacroStep,
  AgentUserToolCreateInput,
} from '../../../agent-runtime/src/extension-contracts'
import { Dropdown } from '../dropdown'
import { normalizeLang, type Lang } from '@neuprose/i18n'
import { marketplaceLabels } from '../i18n/strings-extension-marketplace'
import { AiV3Marketplace } from './AiV3Marketplace'
import './extensions-manager.css'

function ExtIcon({
  name,
  size = 14,
}: {
  name:
    | 'close'
    | 'error'
    | 'info'
    | 'warning'
    | 'plus'
    | 'trash'
    | 'chevron-right'
    | 'chevron-down'
    | 'success'
    | 'pending'
    | 'offline'
  size?: number
}): React.JSX.Element {
  const props = { size, strokeWidth: 1.75, 'aria-hidden': true as const }
  switch (name) {
    case 'close':
      return <X {...props} />
    case 'error':
      return <AlertCircle {...props} />
    case 'info':
      return <Info {...props} />
    case 'warning':
      return <AlertTriangle {...props} />
    case 'plus':
      return <Plus {...props} />
    case 'trash':
      return <Trash2 {...props} />
    case 'chevron-right':
      return <ChevronRight {...props} />
    case 'chevron-down':
      return <ChevronDown {...props} />
    case 'success':
      return <CheckCircle2 {...props} />
    case 'pending':
      return <Clock {...props} />
    case 'offline':
      return <Circle {...props} />
  }
}

export interface AgentExtensionsUiBridge {
  invoke(command: AgentExtensionCommand): Promise<AgentExtensionReply>
}

const DEFAULT_LABELS = {
  title: '扩展管理',
  tools: '工具',
  skills: '全局 Skills',
  mcp: 'MCP 连接',
  close: '关闭扩展管理',
  refresh: '刷新',
  search: '搜索 Skills',
  searchPlaceholder: '按名称或描述搜索',
  searchTools: '搜索工具',
  searchToolsPlaceholder: '按工具名、标识或描述搜索',
  createTool: '新建工具',
  noTools: '没有匹配的工具。',
  noUserToolsHint: '暂无自建工具，可点击“新建工具”创建声明式宏或脚本工具。',
  builtinToolsGroup: '内置工具',
  appToolsGroup: '当前模块',
  userToolsGroup: '我的自建工具',
  kindNative: '原生',
  kindMacro: '宏工具',
  kindScript: '脚本工具',
  effectRead: '只读',
  effectWrite: '写入',
  details: '详情',
  delete: '删除',
  confirmDeleteTitle: '确认删除',
  confirmDeleteTool: '确定删除自建工具“{name}”？该工具目录与源码将被永久移除。',
  confirmDeleteSkill: '确定删除已导入的 Skill“{name}”？本地技能目录将被移除。',
  confirmDeleteMcp: '确定删除 MCP 连接“{name}”？将断开连接、移除配置并清除关联认证令牌。',
  builtinToolCannotDelete: '内置或模块工具不可删除，仅可停用。',
  builtinSkillCannotDelete: '内置 Skill 不可删除，仅可停用。',
  deletedNotice: '扩展已删除。',
  toolSavedNotice: '自建工具已保存。',
  toolDetailTitle: '工具详情',
  toolSchemaLabel: '输入参数 Schema',
  toolDefinitionLabel: '宏步骤 / 定义预览',
  toolScriptLabel: '脚本源码（只读）',
  toolScopeLabel: '作用域',
  toolKindLabel: '类型',
  toolEffectLabel: '权限影响',
  toolIdentifier: '工具标识',
  toolName: '工具名称',
  toolDescription: '功能说明',
  toolKindMacro: '声明式宏工具',
  toolKindScript: '受限脚本工具',
  toolEffect: '操作类型',
  toolInputSchema: '输入参数 Schema (JSON)',
  toolSteps: '执行步骤编排',
  toolAddStep: '添加步骤',
  toolRemoveStep: '移除步骤',
  toolStepName: '调用工具名',
  toolStepInput: '步骤参数模板 (JSON)',
  toolStepsPreview: '步骤编排预览',
  toolRuntime: '脚本运行时',
  toolRuntimeNode: 'Node.js (run.mjs)',
  toolRuntimePython: 'Python (run.py)',
  toolScriptCode: '脚本源码',
  toolScriptNotice: '保存脚本工具前将弹出宿主原生审批确认，并强制环境变量隔离与 60 秒超时限制。',
  saveTool: '保存工具',
  approveAndSaveTool: '批准并保存',
  invalidToolId: '工具标识须以小写字母开头，仅含小写字母、数字和下划线（2-64 位）。',
  requiredToolName: '请填写工具名称。',
  invalidToolSchema: '输入参数 Schema 必须是合法的 JSON 对象。',
  invalidToolSteps: '宏工具至少需要 1 个有效步骤，且参数模板必须是合法 JSON 对象。',
  requiredScriptCode: '请填写脚本文本源码。',
  importFolder: '导入文件夹',
  importMarkdown: '导入 Markdown',
  importZip: '导入 ZIP',
  more: '加载更多 Skills',
  loading: '正在读取扩展状态…',
  working: '正在处理扩展操作…',
  noSkills: '没有匹配的 Skill。',
  noMcp: '尚未配置 MCP 连接。',
  enable: '启用',
  disable: '停用',
  enabled: '已启用',
  disabled: '已停用',
  missing: '未提供',
  builtin: '内置',
  imported: '导入',
  userScoped: '自建',
  appScoped: '模块',
  contentOnly: '内容 Skill',
  source: '来源',
  version: '版本',
  permission: '权限模式',
  qualifiedId: '完整标识',
  configuration: '新增 MCP 配置',
  identifier: '连接标识',
  transport: '连接方式',
  http: 'HTTP 服务',
  stdio: '本地程序',
  url: '服务地址',
  command: '程序路径',
  args: '启动参数',
  argsHint: '每行填写一个参数，按原样传给程序。',
  cwd: '工作目录',
  environment: '环境变量',
  environmentHint: '可选，填写名称和值均为字符串的 JSON 对象。',
  enableConfiguration: '启用此配置',
  save: '保存配置',
  cancel: '取消',
  saveHint: '保存配置后，点击“连接”启动服务。',
  connect: '连接',
  disconnect: '断开',
  localPermission: '连接后，程序使用当前本机账户权限。',
  externalPermission: '外部服务权限',
  health: '检查状态',
  toolCount: '工具',
  pendingCalls: '进行中的调用',
  disconnected: '未连接',
  connecting: '正在连接',
  connected: '已连接',
  error: '连接异常',
  unavailable: '当前窗口未提供扩展管理接口。',
  invalidReply: '扩展状态数据无法读取。',
  operationFailed: '扩展操作未完成，请重试。',
  importedNotice: 'Skill 已导入。',
  importCancelled: '已取消导入。',
  savedNotice: 'MCP 配置已保存，尚未连接。',
  changedNotice: '扩展状态已更新。',
  conflictNotice: '存在同名 Skill，请使用完整标识选择。',
  invalidIdentifier: '连接标识须以字母或数字开头，仅含字母、数字、点、下划线或短横线。',
  requiredVersion: '请填写配置对应的版本。',
  invalidUrl: '请填写有效的 HTTP 或 HTTPS 地址。',
  requiredCommand: '请填写程序路径和工作目录。',
  invalidEnvironment: '环境变量须为字符串名称和值组成的 JSON 对象。',
  httpAuthentication: 'HTTP 认证',
  httpToken: '认证令牌',
  saveAuthentication: '保存认证',
  clearAuthentication: '清除认证',
  authenticationConfigured: '已配置认证',
  authenticationMissing: '未配置认证',
  credentialUpdatedNotice: 'HTTP 认证已更新，请点击“连接”重新连接。',
}

export type AiV3ExtensionsLabels = { [Key in keyof typeof DEFAULT_LABELS]: string }
export interface AiV3ExtensionsManagerProps {
  onClose(): void
  onChanged?(): void
  documentKind?: string
  lang?: Lang
  initialTab?: (typeof tabOrder)[number]
  bridge?: AgentExtensionsUiBridge | undefined
  labels?: Partial<AiV3ExtensionsLabels> | undefined
}

interface SkillRow {
  skillId: string
  name: string
  description?: string | undefined
  version?: string | undefined
  source?: string | undefined
  trust?: string | undefined
  enabled?: boolean | undefined
  diagnostic?: string | undefined
}
interface McpRow {
  extensionId: string
  version?: string | undefined
  enabled?: boolean | undefined
  state?: string | undefined
  toolCount?: number | undefined
  pendingCalls?: number | undefined
  lastErrorCode?: string | undefined
  isolation?: string | undefined
  httpCredentialConfigured?: boolean | undefined
}
interface Catalog {
  tools: AgentToolCatalogEntry[]
  skills: SkillRow[]
  mcp: McpRow[]
  diagnostics: string[]
}

type DeleteTarget =
  | { kind: 'tool'; id: string; name: string }
  | { kind: 'skill'; id: string; name: string }
  | { kind: 'mcp'; id: string; name: string }

interface MacroStepDraft {
  id: string
  tool: string
  inputJson: string
}

const PAGE_SIZE = 200
const tabOrder = ['tools', 'skills', 'mcp', 'marketplace'] as const
const DEFAULT_SCHEMA_JSON = '{\n  "type": "object",\n  "properties": {\n    "query": { "type": "string" }\n  },\n  "required": []\n}'
const DEFAULT_PYTHON_SCRIPT = 'import json, sys\nprint(json.dumps({"ok": True, "input": json.load(sys.stdin)}, ensure_ascii=False))\n'
const DEFAULT_NODE_SCRIPT =
  "import { readFileSync } from 'node:fs'\nconst input = JSON.parse(readFileSync(0, 'utf8') || '{}')\nconsole.log(JSON.stringify({ ok: true, input }))\n"

const object = (value: unknown): value is Record<string, unknown> =>
  value !== null && typeof value === 'object' && !Array.isArray(value)
const optionalText = (value: unknown): string | undefined =>
  typeof value === 'string' && value.length ? value : undefined
const optionalCount = (value: unknown): number | undefined =>
  typeof value === 'number' && Number.isSafeInteger(value) && value >= 0 ? value : undefined

function readCatalog(value: unknown): Catalog {
  if (!object(value) || !Array.isArray(value.skills) || !Array.isArray(value.mcp))
    throw new Error('EXTENSION_REPLY_INVALID')
  const tools = Array.isArray(value.tools)
    ? value.tools.map((item): AgentToolCatalogEntry => {
        if (
          !object(item) ||
          typeof item.toolId !== 'string' ||
          !item.toolId ||
          typeof item.name !== 'string'
        )
          throw new Error('EXTENSION_REPLY_INVALID')
        const scope =
          item.scope === 'builtin' || item.scope === 'app' || item.scope === 'user'
            ? item.scope
            : 'builtin'
        const kind =
          item.kind === 'native' || item.kind === 'macro' || item.kind === 'script'
            ? item.kind
            : 'native'
        const sourceLabel = optionalText(item.sourceLabel)
        const version = optionalText(item.version)
        const effect =
          item.effect === 'read' || item.effect === 'write' ? item.effect : undefined
        const definitionPreview = optionalText(item.definitionPreview)
        const scriptCode = optionalText(item.scriptCode)
        return {
          toolId: item.toolId,
          name: item.name,
          description: typeof item.description === 'string' ? item.description : '',
          scope,
          kind,
          enabled: typeof item.enabled === 'boolean' ? item.enabled : true,
          ...(sourceLabel !== undefined ? { sourceLabel } : {}),
          ...(version !== undefined ? { version } : {}),
          ...(effect !== undefined ? { effect } : {}),
          ...(item.inputSchema !== undefined ? { inputSchema: item.inputSchema } : {}),
          ...(definitionPreview !== undefined ? { definitionPreview } : {}),
          ...(scriptCode !== undefined ? { scriptCode } : {}),
          ...(Array.isArray(item.tags)
            ? { tags: item.tags.filter((x): x is string => typeof x === 'string') }
            : {}),
        }
      })
    : []
  const skills = value.skills.map((item): SkillRow => {
    if (
      !object(item) ||
      typeof item.skillId !== 'string' ||
      !item.skillId ||
      typeof item.name !== 'string'
    )
      throw new Error('EXTENSION_REPLY_INVALID')
    return {
      skillId: item.skillId,
      name: item.name,
      description: optionalText(item.description),
      version: optionalText(item.version),
      source: optionalText(item.source),
      trust: optionalText(item.trust),
      enabled: typeof item.enabled === 'boolean' ? item.enabled : undefined,
      diagnostic: optionalText(item.diagnostic),
    }
  })
  const mcp = value.mcp.map((item): McpRow => {
    if (!object(item) || typeof item.extensionId !== 'string' || !item.extensionId)
      throw new Error('EXTENSION_REPLY_INVALID')
    return {
      extensionId: item.extensionId,
      version: optionalText(item.version),
      state: optionalText(item.state),
      enabled: typeof item.enabled === 'boolean' ? item.enabled : undefined,
      toolCount: optionalCount(item.toolCount),
      pendingCalls: optionalCount(item.pendingCalls),
      lastErrorCode: optionalText(item.lastErrorCode),
      isolation: optionalText(item.isolation),
      httpCredentialConfigured:
        typeof item.httpCredentialConfigured === 'boolean'
          ? item.httpCredentialConfigured
          : undefined,
    }
  })
  return {
    tools,
    skills,
    mcp,
    diagnostics: Array.isArray(value.diagnostics)
      ? value.diagnostics.filter((x): x is string => typeof x === 'string')
      : [],
  }
}

function CapsuleSwitch({
  checked,
  disabled,
  ariaLabel,
  onClick,
  missingText,
  enableText,
  disableText,
}: {
  checked: boolean | undefined
  disabled: boolean
  ariaLabel: string
  onClick(): void
  missingText: string
  enableText: string
  disableText: string
}) {
  return (
    <button
      type="button"
      role="switch"
      className={`ai-v3-ext-switch${checked ? ' is-checked' : ''}`}
      aria-checked={checked === true}
      disabled={disabled}
      aria-label={ariaLabel}
      onClick={onClick}
    >
      <span className="ai-v3-ext-switch-track" aria-hidden="true">
        <span className="ai-v3-ext-switch-thumb" />
      </span>
      <span className="ai-v3-ext-sr-only">
        {checked === undefined ? missingText : checked ? disableText : enableText}
      </span>
    </button>
  )
}

function HttpMcpCredentials({
  extensionId,
  configured,
  disabled,
  labels: l,
  operate,
}: {
  extensionId: string
  configured: boolean
  disabled: boolean
  labels: AiV3ExtensionsLabels
  operate(input: AgentExtensionCommand, success?: keyof AiV3ExtensionsLabels): Promise<boolean>
}) {
  const [token, setToken] = useState('')
  return (
    <form
      className="ai-v3-extensions-config"
      aria-label={`${l.httpAuthentication} ${extensionId}`}
      onSubmit={(event) => {
        event.preventDefault()
        const bearerToken = token.trim()
        if (disabled || !bearerToken) return
        setToken('')
        void operate(
          { type: 'mcp-credential-set', extensionId, bearerToken },
          'credentialUpdatedNotice',
        )
      }}
    >
      <label>
        {l.httpToken}
        <input
          type="password"
          value={token}
          maxLength={16384}
          autoComplete="new-password"
          spellCheck={false}
          disabled={disabled}
          onChange={(event) => setToken(event.target.value)}
        />
      </label>
      <div className="ai-v3-extensions-toolbar">
        <button disabled={disabled || !token.trim()}>{l.saveAuthentication}</button>
        <button
          type="button"
          disabled={disabled || !configured}
          onClick={() => {
            setToken('')
            void operate({ type: 'mcp-credential-clear', extensionId }, 'credentialUpdatedNotice')
          }}
        >
          {l.clearAuthentication}
        </button>
        <span>{configured ? l.authenticationConfigured : l.authenticationMissing}</span>
      </div>
    </form>
  )
}

export function AiV3ExtensionsManager({
  onClose,
  onChanged,
  documentKind,
  lang,
  initialTab = 'skills',
  bridge: suppliedBridge,
  labels,
}: AiV3ExtensionsManagerProps): React.JSX.Element {
  const l: AiV3ExtensionsLabels = { ...DEFAULT_LABELS, ...labels }
  const marketLang = lang ?? normalizeLang(typeof document === 'undefined' ? null : document.documentElement.lang)
  const bridge =
    suppliedBridge ??
    (typeof window === 'undefined'
      ? undefined
      : (window as Window & { agentExtensions?: AgentExtensionsUiBridge }).agentExtensions)
  const [tab, setTab] = useState(initialTab)
  const [catalog, setCatalog] = useState<Catalog>({
    tools: [],
    skills: [],
    mcp: [],
    diagnostics: [],
  })
  const [loading, setLoading] = useState(false)
  const [loaded, setLoaded] = useState(false)
  const [pending, setPending] = useState(false)
  const [errorCode, setErrorCode] = useState<string | null>(null)
  const [notice, setNotice] = useState<string | null>(null)
  const [search, setSearch] = useState('')
  const [toolSearch, setToolSearch] = useState('')
  const [collapsedGroups, setCollapsedGroups] = useState<Record<string, boolean>>({})
  const [recentToolId, setRecentToolId] = useState<string | null>(null)
  const [detailTool, setDetailTool] = useState<AgentToolCatalogEntry | null>(null)
  const [deleteTarget, setDeleteTarget] = useState<DeleteTarget | null>(null)
  const [hasMore, setHasMore] = useState(false)

  const [formOpen, setFormOpen] = useState(false)
  const [extensionId, setExtensionId] = useState('')
  const [version, setVersion] = useState('')
  const [kind, setKind] = useState<'http' | 'stdio'>('http')
  const [url, setUrl] = useState('')
  const [command, setCommand] = useState('')
  const [args, setArgs] = useState('')
  const [cwd, setCwd] = useState('')
  const [environment, setEnvironment] = useState('')
  const [enabled, setEnabled] = useState(true)
  const [formError, setFormError] = useState<keyof AiV3ExtensionsLabels | null>(null)

  const [toolCreatorOpen, setToolCreatorOpen] = useState(false)
  const [toolId, setToolId] = useState('')
  const [toolName, setToolName] = useState('')
  const [toolDesc, setToolDesc] = useState('')
  const [toolKind, setToolKind] = useState<'macro' | 'script'>('macro')
  const [toolEffect, setToolEffect] = useState<'read' | 'write'>('read')
  const [toolSchemaJson, setToolSchemaJson] = useState(DEFAULT_SCHEMA_JSON)
  const firstStep = ({ docs: 'get_document_context', sheets: 'get_workbook_context', slides: 'slides_read', latex: 'latex_get_context', markdown: 'read_source' } as Record<string,string>)[documentKind ?? ''] ?? 'office_get_context'
  const [macroSteps, setMacroSteps] = useState<MacroStepDraft[]>([
    { id: 'step-1', tool: firstStep, inputJson: '{}' },
  ])
  const [scriptRuntime, setScriptRuntime] = useState<'python' | 'node'>('python')
  const [scriptCode, setScriptCode] = useState(DEFAULT_PYTHON_SCRIPT)
  const [toolFormError, setToolFormError] = useState<keyof AiV3ExtensionsLabels | null>(null)

  const mounted = useRef(false)
  const generation = useRef(0)
  const mutationPending = useRef(false)
  const query = useRef('')
  const offset = useRef(0)
  const dialog = useRef<HTMLElement>(null)
  const closeButton = useRef<HTMLButtonElement>(null)
  const id = useId()

  const load = useCallback(
    async (text: string, pageOffset = 0, append = false) => {
      if (!bridge) return
      const request = ++generation.current
      setLoading(true)
      setErrorCode(null)
      try {
        const reply = await bridge.invoke({
          type: 'list',
          offset: pageOffset,
          limit: PAGE_SIZE,
          ...(text ? { query: text } : {}),
        })
        if (!mounted.current || request !== generation.current) return
        if (!reply.ok) {
          setErrorCode(reply.error.code)
          return
        }
        const next = readCatalog(reply.value)
        setLoaded(true)
        setCatalog((old) => ({
          ...next,
          skills: append
            ? [
                ...new Map(
                  [...old.skills, ...next.skills].map((skill) => [skill.skillId, skill]),
                ).values(),
              ]
            : next.skills,
        }))
        offset.current = pageOffset + next.skills.length
        setHasMore(next.skills.length === PAGE_SIZE)
      } catch (error) {
        if (mounted.current && request === generation.current)
          setErrorCode(
            error instanceof Error && error.message === 'EXTENSION_REPLY_INVALID'
              ? 'EXTENSION_REPLY_INVALID'
              : 'EXTENSION_OPERATION_FAILED',
          )
      } finally {
        if (mounted.current && request === generation.current) setLoading(false)
      }
    },
    [bridge],
  )

  useEffect(() => {
    mounted.current = true
    setLoaded(false)
    setCatalog({ tools: [], skills: [], mcp: [], diagnostics: [] })
    const previous = document.activeElement
    closeButton.current?.focus()
    const off = onExtensionChanges(() => void load(query.current))
    void load('')
    return () => {
      off?.()
      mounted.current = false

      // eslint-disable-next-line react-hooks/exhaustive-deps
      generation.current++
      if (previous instanceof HTMLElement && previous.isConnected) previous.focus()
    }
  }, [load])

  const operate = async (
    input: AgentExtensionCommand,
    success: keyof AiV3ExtensionsLabels = 'changedNotice',
  ) => {
    if (!bridge || mutationPending.current) return false
    mutationPending.current = true
    setPending(true)
    setErrorCode(null)
    setNotice(null)
    try {
      const reply = await bridge.invoke(input)
      if (!mounted.current) return false
      if (!reply.ok) {
        setErrorCode(reply.error.code)
        return false
      }
      const cancelled = object(reply.value) && reply.value.cancelled === true
      setNotice(cancelled ? 'importCancelled' : success)
      if (!cancelled) onChanged?.()
      await load(query.current)
      return !cancelled
    } catch {
      if (mounted.current) setErrorCode('EXTENSION_OPERATION_FAILED')
      return false
    } finally {
      mutationPending.current = false
      if (mounted.current) setPending(false)
    }
  }

  const saveConfiguration = async (event: React.FormEvent) => {
    event.preventDefault()
    setFormError(null)
    if (!/^[A-Za-z0-9][A-Za-z0-9_.-]{0,127}$/.test(extensionId.trim())) {
      setFormError('invalidIdentifier')
      return
    }
    if (!version.trim()) {
      setFormError('requiredVersion')
      return
    }
    let transport: AgentMcpConfiguration['transport']
    if (kind === 'http') {
      try {
        const parsed = new URL(url.trim())
        if (
          !['http:', 'https:'].includes(parsed.protocol) ||
          parsed.username ||
          parsed.password ||
          parsed.hash
        )
          throw new Error()
      } catch {
        setFormError('invalidUrl')
        return
      }
      transport = { kind: 'http', url: url.trim() }
    } else {
      if (!command.trim() || !cwd.trim()) {
        setFormError('requiredCommand')
        return
      }
      let variables: Record<string, string> | undefined
      if (environment.trim()) {
        try {
          const parsed: unknown = JSON.parse(environment)
          if (
            !object(parsed) ||
            Object.keys(parsed).some((key) => !key || key.includes('\0')) ||
            Object.values(parsed).some((value) => typeof value !== 'string')
          )
            throw new Error()
          variables = parsed as Record<string, string>
        } catch {
          setFormError('invalidEnvironment')
          return
        }
      }
      transport = {
        kind: 'stdio',
        command: command.trim(),
        cwd: cwd.trim(),
        args: args ? args.split(/\r?\n/) : [],
        ...(variables ? { environment: variables } : {}),
      }
    }
    const saved = await operate(
      {
        type: 'mcp-register',
        config: { extensionId: extensionId.trim(), version: version.trim(), enabled, transport },
      },
      'savedNotice',
    )
    if (saved && mounted.current) {
      setFormOpen(false)
      setExtensionId('')
      setVersion('')
      setUrl('')
      setCommand('')
      setArgs('')
      setCwd('')
      setEnvironment('')
    }
  }

  const macroStepsPreview = useMemo(() => {
    try {
      const compiled = macroSteps.map((step) => ({
        tool: step.tool.trim(),
        input: JSON.parse(step.inputJson || '{}') as Record<string, unknown>,
      }))
      return JSON.stringify(compiled, null, 2)
    } catch {
      return '// Invalid step input JSON'
    }
  }, [macroSteps])

  const saveUserTool = async (event: React.FormEvent) => {
    event.preventDefault()
    setToolFormError(null)
    const normalizedId = toolId.trim()
    if (!/^[a-z][a-z0-9_]{1,63}$/.test(normalizedId)) {
      setToolFormError('invalidToolId')
      return
    }
    if (!toolName.trim()) {
      setToolFormError('requiredToolName')
      return
    }
    let parsedSchema: Record<string, unknown>
    try {
      const candidate: unknown = JSON.parse(toolSchemaJson.trim() || '{}')
      if (!object(candidate)) throw new Error()
      parsedSchema = candidate
    } catch {
      setToolFormError('invalidToolSchema')
      return
    }

    let payload: AgentUserToolCreateInput
    if (toolKind === 'macro') {
      const parsedSteps: AgentToolMacroStep[] = []
      if (!macroSteps.length) {
        setToolFormError('invalidToolSteps')
        return
      }
      for (const step of macroSteps) {
        if (!step.tool.trim()) {
          setToolFormError('invalidToolSteps')
          return
        }
        try {
          const parsedInput: unknown = JSON.parse(step.inputJson.trim() || '{}')
          if (!object(parsedInput)) throw new Error()
          parsedSteps.push({ tool: step.tool.trim(), input: parsedInput })
        } catch {
          setToolFormError('invalidToolSteps')
          return
        }
      }
      payload = {
        toolId: normalizedId,
        name: toolName.trim(),
        description: toolDesc.trim(),
        kind: 'macro',
        effect: toolEffect,
        inputSchema: parsedSchema,
        steps: parsedSteps,
      }
    } else {
      if (!scriptCode.trim()) {
        setToolFormError('requiredScriptCode')
        return
      }
      payload = {
        toolId: normalizedId,
        name: toolName.trim(),
        description: toolDesc.trim(),
        kind: 'script',
        effect: toolEffect,
        inputSchema: parsedSchema,
        entryRuntime: scriptRuntime,
        scriptCode,
      }
    }

    const saved = await operate({ type: 'tool-create', tool: payload }, 'toolSavedNotice')
    if (saved && mounted.current) {
      setRecentToolId(normalizedId)
      setToolCreatorOpen(false)
      setToolId('')
      setToolName('')
      setToolDesc('')
      setToolSchemaJson(DEFAULT_SCHEMA_JSON)
      setMacroSteps([{ id: 'step-1', tool: firstStep, inputJson: '{}' }])
      setScriptCode(scriptRuntime === 'node' ? DEFAULT_NODE_SCRIPT : DEFAULT_PYTHON_SCRIPT)
    }
  }

  const confirmDelete = async () => {
    if (!deleteTarget) return
    const target = deleteTarget
    setDeleteTarget(null)
    if (target.kind === 'tool') {
      await operate({ type: 'tool-delete', toolId: target.id }, 'deletedNotice')
    } else if (target.kind === 'skill') {
      await operate({ type: 'skill-delete', skillId: target.id }, 'deletedNotice')
    } else {
      await operate({ type: 'mcp-delete', extensionId: target.id }, 'deletedNotice')
    }
  }

  const filteredTools = useMemo(() => {
    const q = toolSearch.trim().toLocaleLowerCase()
    if (!q) return catalog.tools
    return catalog.tools.filter((tool) =>
      `${tool.toolId}\n${tool.name}\n${tool.description}\n${tool.sourceLabel ?? ''}`
        .toLocaleLowerCase()
        .includes(q),
    )
  }, [catalog.tools, toolSearch])

  const toolGroups = useMemo(
    () =>
      [
        {
          key: 'builtin' as const,
          title: l.builtinToolsGroup,
          items: filteredTools.filter((item) => item.scope === 'builtin'),
        },
        {
          key: 'app' as const,
          title: l.appToolsGroup,
          items: filteredTools.filter((item) => item.scope === 'app'),
        },
        {
          key: 'user' as const,
          title: l.userToolsGroup,
          items: filteredTools.filter((item) => item.scope === 'user'),
        },
      ] as const,
    [filteredTools, l.appToolsGroup, l.builtinToolsGroup, l.userToolsGroup],
  )

  const busy = pending || loading
  const stateLabel = (state?: string) =>
    state && ['disabled', 'disconnected', 'connecting', 'connected', 'error'].includes(state)
      ? l[state as 'disabled' | 'disconnected' | 'connecting' | 'connected' | 'error']
      : l.missing
  const mcpStateIcon = (state?: string) =>
    state === 'connected'
      ? 'success'
      : state === 'error'
        ? 'error'
        : state === 'connecting'
          ? 'pending'
          : 'offline'
  const sourceLabel = (source?: string) =>
    source === 'builtin' ? l.builtin : source === 'imported' ? l.imported : l.missing
  const toolKindLabel = (toolKind: AgentToolCatalogEntry['kind']) =>
    toolKind === 'macro' ? l.kindMacro : toolKind === 'script' ? l.kindScript : l.kindNative
  const toolScopeLabel = (scope: AgentToolCatalogEntry['scope']) =>
    scope === 'user' ? l.userScoped : scope === 'app' ? l.appScoped : l.builtin
  const errorText = errorCode === 'EXTENSION_REPLY_INVALID' ? l.invalidReply : l.operationFailed

  return createPortal(
    <div
      className="as-v2-backdrop ai-v3-extensions-backdrop"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) onClose()
      }}
    >
      <section
        className="as-v2-modal ai-v3-extensions"
        role="dialog"
        aria-modal="true"
        aria-labelledby={`${id}-title`}
        ref={dialog}
        data-testid="agent-extensions-manager"
        onKeyDown={(event) => {
          if (event.key === 'Escape') {
            event.stopPropagation()
            if (deleteTarget) {
              setDeleteTarget(null)
              return
            }
            if (detailTool) {
              setDetailTool(null)
              return
            }
            if (toolCreatorOpen) {
              setToolCreatorOpen(false)
              return
            }
            onClose()
            return
          }
          if (event.key !== 'Tab') return
          const focusable = [
            ...(dialog.current?.querySelectorAll<HTMLElement>(
              'button:not(:disabled):not([tabindex="-1"]), input:not(:disabled), select:not(:disabled), textarea:not(:disabled), [tabindex="0"]',
            ) ?? []),
          ]
          const first = focusable[0],
            last = focusable.at(-1)
          if (event.shiftKey && document.activeElement === first && last) {
            event.preventDefault()
            last.focus()
          } else if (!event.shiftKey && document.activeElement === last && first) {
            event.preventDefault()
            first.focus()
          }
        }}
      >
        <header className="ai-v3-extensions-header">
          <h2 id={`${id}-title`}>{l.title}</h2>
          <button
            type="button"
            className="ai-v3-extensions-icon-btn"
            ref={closeButton}
            onClick={onClose}
            aria-label={l.close}
            data-tip={l.close}
          >
            <ExtIcon name="close" size={16} />
          </button>
        </header>
        <div className="ai-v3-extensions-tabs">
          <div className="ai-v3-extensions-segmented" role="tablist" aria-label={l.title}>
            {tabOrder.map((value) => (
              <button
                key={value}
                type="button"
                role="tab"
                id={`${id}-${value}-tab`}
                aria-selected={tab === value}
                tabIndex={tab === value ? 0 : -1}
                aria-controls={`${id}-${value}`}
                onClick={() => setTab(value)}
                onKeyDown={(event) => {
                  if (['ArrowLeft', 'ArrowRight'].includes(event.key)) {
                    event.preventDefault()
                    const index = tabOrder.indexOf(value)
                    const delta = event.key === 'ArrowRight' ? 1 : -1
                    const next = tabOrder[(index + delta + tabOrder.length) % tabOrder.length]
                    if (next) {
                      setTab(next)
                      document.getElementById(`${id}-${next}-tab`)?.focus()
                    }
                  }
                }}
              >
                {value === 'marketplace' ? marketplaceLabels[marketLang].title : l[value]}
              </button>
            ))}
          </div>
          {tab !== 'marketplace' && <button
            type="button"
            className="ai-v3-extensions-refresh"
            disabled={busy || !bridge}
            onClick={() => void load(query.current)}
          >
            {l.refresh}
          </button>}
        </div>
        <div key={tab} className="ai-v3-extensions-content" aria-busy={busy}>
          {!bridge && <p role="status">{l.unavailable}</p>}
          {errorCode && (
            <p role="alert" className="ai-v3-extensions-error">
              <ExtIcon name="error" size={16} />
              <span>
                {errorText} <code>{errorCode}</code>
              </span>
            </p>
          )}
          {notice && (
            <p role="status" className="ai-v3-extensions-notice">
              <ExtIcon name="info" size={14} />
              <span>{l[notice as keyof AiV3ExtensionsLabels]}</span>
            </p>
          )}
          {loading && <p role="status">{l.loading}</p>}
          {pending && <p role="status">{l.working}</p>}
          {catalog.diagnostics.map((code) => (
            <p key={code} role="status" className="ai-v3-extensions-error">
              <ExtIcon name="warning" size={14} />
              <code>{code}</code>
            </p>
          ))}

          {tab === 'marketplace' ? (
            <AiV3Marketplace
              bridge={bridge}
              lang={marketLang}
              busy={busy}
              panelId={`${id}-marketplace`}
              onInstall={({ id, revision }) => operate({ type: 'marketplace-install', id, revision })}
              onManage={(kind) => {
                if (kind === 'skill') {
                  setSearch('')
                  void load('')
                }
                setTab(kind === 'skill' ? 'skills' : 'mcp')
              }}
            />
          ) : tab === 'tools' ? (
            <div role="tabpanel" id={`${id}-tools`} aria-labelledby={`${id}-tools-tab`}>
              <div className="ai-v3-extensions-toolbar">
                <input
                  aria-label={l.searchTools}
                  placeholder={l.searchToolsPlaceholder}
                  value={toolSearch}
                  maxLength={512}
                  onChange={(event) => setToolSearch(event.target.value)}
                />
                <button
                  type="button"
                  className="ai-v3-extensions-primary"
                  disabled={busy || !bridge}
                  onClick={() => {
                    setToolFormError(null)
                    setToolCreatorOpen(true)
                  }}
                >
                  <ExtIcon name="plus" size={14} />
                  {l.createTool}
                </button>
              </div>
              {loaded && !loading && filteredTools.length === 0 && <p>{l.noTools}</p>}
              {toolGroups.map((group) => {
                if (group.key !== 'user' && group.items.length === 0) return null
                const collapsed = collapsedGroups[group.key] === true
                return (
                  <section key={group.key} className="ai-v3-extensions-group">
                    <button
                      type="button"
                      className="ai-v3-extensions-group-toggle"
                      aria-expanded={!collapsed}
                      onClick={() =>
                        setCollapsedGroups((prev) => ({
                          ...prev,
                          [group.key]: !prev[group.key],
                        }))
                      }
                    >
                      <span className="ai-v3-extensions-group-toggle-left">
                        <ExtIcon
                          name={collapsed ? 'chevron-right' : 'chevron-down'}
                          size={14}
                        />
                        <span>{group.title}</span>
                      </span>
                      <span className="ai-v3-extensions-count">{group.items.length}</span>
                    </button>
                    {!collapsed &&
                      (group.items.length === 0 ? (
                        <p className="ai-v3-extensions-meta">{l.noUserToolsHint}</p>
                      ) : (
                        <ul className="ai-v3-extensions-list">
                          {group.items.map((tool) => {
                            const canDelete = tool.scope === 'user'
                            return (
                              <li
                                key={tool.toolId}
                                className={
                                  recentToolId === tool.toolId
                                    ? 'ai-v3-extensions-card-new'
                                    : undefined
                                }
                              >
                                <div className="ai-v3-extensions-row">
                                  <div className="ai-v3-extensions-title-wrap">
                                    <h3>{tool.name}</h3>
                                    <span className="ai-v3-extensions-badge">
                                      {toolKindLabel(tool.kind)}
                                    </span>
                                    {tool.effect && (
                                      <span
                                        className={`ai-v3-extensions-badge${
                                          tool.effect === 'write' ? ' is-write' : ''
                                        }`}
                                      >
                                        {tool.effect === 'write' ? l.effectWrite : l.effectRead}
                                      </span>
                                    )}
                                  </div>
                                  <div className="ai-v3-extensions-actions">
                                    <CapsuleSwitch
                                      checked={tool.enabled}
                                      disabled={busy || !bridge}
                                      ariaLabel={`${tool.enabled ? l.disable : l.enable} Tool ${tool.name}`}
                                      missingText={l.missing}
                                      enableText={l.enable}
                                      disableText={l.disable}
                                      onClick={() =>
                                        void operate({
                                          type: 'tool-enable',
                                          toolId: tool.toolId,
                                          enabled: !tool.enabled,
                                        })
                                      }
                                    />
                                    <button
                                      type="button"
                                      disabled={busy}
                                      aria-label={`${l.details} ${tool.name}`}
                                      onClick={() => setDetailTool(tool)}
                                    >
                                      <ExtIcon name="info" size={14} />
                                      {l.details}
                                    </button>
                                    <button
                                      type="button"
                                      className="ai-v3-extensions-danger-ghost"
                                      disabled={busy || !bridge || !canDelete}
                                      title={canDelete ? l.delete : l.builtinToolCannotDelete}
                                      aria-label={`${l.delete} ${tool.name}`}
                                      onClick={() =>
                                        setDeleteTarget({
                                          kind: 'tool',
                                          id: tool.toolId,
                                          name: tool.name,
                                        })
                                      }
                                    >
                                      <ExtIcon name="trash" size={14} />
                                      {l.delete}
                                    </button>
                                  </div>
                                </div>
                                {tool.description && (
                                  <p className="ai-v3-extensions-desc">{tool.description}</p>
                                )}
                                <p className="ai-v3-extensions-meta">
                                  <code>{tool.toolId}</code> · {l.source}：
                                  {tool.sourceLabel ?? toolScopeLabel(tool.scope)} · {l.version}：
                                  {tool.version ?? l.missing} ·{' '}
                                  {tool.enabled ? l.enabled : l.disabled}
                                </p>
                                {!canDelete && (
                                  <p className="ai-v3-extensions-hint">
                                    {l.builtinToolCannotDelete}
                                  </p>
                                )}
                              </li>
                            )
                          })}
                        </ul>
                      ))}
                  </section>
                )
              })}
            </div>
          ) : tab === 'skills' ? (
            <div role="tabpanel" id={`${id}-skills`} aria-labelledby={`${id}-skills-tab`}>
              <form
                className="ai-v3-extensions-toolbar"
                onSubmit={(event) => {
                  event.preventDefault()
                  query.current = search.trim()
                  void load(query.current)
                }}
              >
                <input
                  aria-label={l.search}
                  placeholder={l.searchPlaceholder}
                  value={search}
                  maxLength={512}
                  onChange={(event) => setSearch(event.target.value)}
                />
                <button disabled={busy || !bridge}>{l.search}</button>
              </form>
              <div className="ai-v3-extensions-toolbar">
                {(['folder', 'markdown', 'zip'] as const).map((sourceKind) => (
                  <button
                    key={sourceKind}
                    type="button"
                    disabled={busy || !bridge}
                    onClick={() =>
                      void operate({ type: 'skill-import', sourceKind }, 'importedNotice')
                    }
                  >
                    {sourceKind === 'folder'
                      ? l.importFolder
                      : sourceKind === 'markdown'
                        ? l.importMarkdown
                        : l.importZip}
                  </button>
                ))}
              </div>
              {loaded && !loading && !catalog.skills.length && <p>{l.noSkills}</p>}
              <ul className="ai-v3-extensions-list">
                {catalog.skills.map((skill) => {
                  const isImported =
                    skill.source === 'imported' || skill.skillId.startsWith('imported:')
                  const isBuiltin = skill.source === 'builtin' || skill.skillId.startsWith('builtin:')
                  return (
                    <li key={skill.skillId}>
                      <div className="ai-v3-extensions-row">
                        <h3>{skill.name}</h3>
                        <div className="ai-v3-extensions-actions">
                          <CapsuleSwitch
                            checked={skill.enabled}
                            disabled={busy || !bridge || skill.enabled === undefined}
                            ariaLabel={`${skill.enabled ? l.disable : l.enable} Skill ${skill.name}`}
                            missingText={l.missing}
                            enableText={l.enable}
                            disableText={l.disable}
                            onClick={() =>
                              void operate({
                                type: 'skill-enable',
                                skillId: skill.skillId,
                                enabled: !skill.enabled,
                              })
                            }
                          />
                          <button
                            type="button"
                            className="ai-v3-extensions-danger-ghost"
                            disabled={busy || !bridge || !isImported}
                            title={isBuiltin ? l.builtinSkillCannotDelete : l.delete}
                            aria-label={`${l.delete} Skill ${skill.name}`}
                            onClick={() =>
                              setDeleteTarget({
                                kind: 'skill',
                                id: skill.skillId,
                                name: skill.name,
                              })
                            }
                          >
                            <ExtIcon name="trash" size={14} />
                            {l.delete}
                          </button>
                        </div>
                      </div>
                      {skill.description && (
                        <p className="ai-v3-extensions-desc">{skill.description}</p>
                      )}
                      <p className="ai-v3-extensions-meta">
                        {l.source}：{sourceLabel(skill.source)} · {l.version}：
                        {skill.version && skill.version !== 'unversioned'
                          ? skill.version
                          : l.missing}{' '}
                        · {l.permission}：
                        {skill.trust === 'content-only' ? l.contentOnly : l.missing} ·{' '}
                        {skill.enabled === undefined
                          ? l.missing
                          : skill.enabled
                            ? l.enabled
                            : l.disabled}
                      </p>
                      {isBuiltin && (
                        <p className="ai-v3-extensions-hint">{l.builtinSkillCannotDelete}</p>
                      )}
                      {skill.diagnostic && (
                        <p className="ai-v3-extensions-error">
                          {skill.diagnostic === 'SKILL_NAME_CONFLICT_USE_QUALIFIED_ID'
                            ? l.conflictNotice
                            : skill.diagnostic}
                        </p>
                      )}
                      {skill.diagnostic === 'SKILL_NAME_CONFLICT_USE_QUALIFIED_ID' && (
                        <p className="ai-v3-extensions-meta">
                          {l.qualifiedId}：<code>{skill.skillId}</code>
                        </p>
                      )}
                    </li>
                  )
                })}
              </ul>
              {hasMore && (
                <button
                  type="button"
                  disabled={busy || !bridge}
                  onClick={() => void load(query.current, offset.current, true)}
                >
                  {l.more}
                </button>
              )}
            </div>
          ) : (
            <div role="tabpanel" id={`${id}-mcp`} aria-labelledby={`${id}-mcp-tab`}>
              <div className="ai-v3-extensions-toolbar">
                <button
                  type="button"
                  disabled={busy || !bridge}
                  onClick={() => {
                    setFormOpen(true)
                    setFormError(null)
                  }}
                >
                  {l.configuration}
                </button>
              </div>
              {formOpen && (
                <form
                  className="ai-v3-extensions-config"
                  onSubmit={(event) => void saveConfiguration(event)}
                  aria-label={l.configuration}
                >
                  <label>
                    {l.identifier}
                    <input
                      required
                      maxLength={128}
                      value={extensionId}
                      onChange={(event) => setExtensionId(event.target.value)}
                    />
                  </label>
                  <label>
                    {l.version}
                    <input
                      required
                      maxLength={128}
                      value={version}
                      onChange={(event) => setVersion(event.target.value)}
                    />
                  </label>
                  <label>
                    {l.transport}
                    <Dropdown
                      ariaLabel={l.transport}
                      value={kind}
                      onPick={setKind}
                      options={[
                        { value: 'http', label: l.http },
                        { value: 'stdio', label: l.stdio },
                      ]}
                    />
                  </label>
                  {kind === 'http' ? (
                    <label>
                      {l.url}
                      <input
                        required
                        type="url"
                        value={url}
                        maxLength={32768}
                        onChange={(event) => setUrl(event.target.value)}
                        autoComplete="off"
                      />
                    </label>
                  ) : (
                    <>
                      <label>
                        {l.command}
                        <input
                          required
                          value={command}
                          maxLength={32768}
                          onChange={(event) => setCommand(event.target.value)}
                          autoComplete="off"
                        />
                      </label>
                      <label>
                        {l.cwd}
                        <input
                          required
                          value={cwd}
                          maxLength={32768}
                          onChange={(event) => setCwd(event.target.value)}
                          autoComplete="off"
                        />
                      </label>
                      <label>
                        {l.args}
                        <textarea
                          value={args}
                          maxLength={65536}
                          onChange={(event) => setArgs(event.target.value)}
                        />
                      </label>
                      <small>{l.argsHint}</small>
                      <label>
                        {l.environment}
                        <textarea
                          value={environment}
                          maxLength={65536}
                          onChange={(event) => setEnvironment(event.target.value)}
                          autoComplete="off"
                          spellCheck={false}
                        />
                      </label>
                      <small>{l.environmentHint}</small>
                    </>
                  )}
                  <label className="ai-v3-extensions-checkbox">
                    <input
                      type="checkbox"
                      checked={enabled}
                      onChange={(event) => setEnabled(event.target.checked)}
                    />
                    {l.enableConfiguration}
                  </label>
                  <p>{l.saveHint}</p>
                  {kind === 'stdio' && <p>{l.localPermission}</p>}
                  {formError && (
                    <p role="alert" className="ai-v3-extensions-error">
                      {l[formError]}
                    </p>
                  )}
                  <div className="ai-v3-extensions-toolbar">
                    <button disabled={busy || !bridge}>{l.save}</button>
                    <button
                      type="button"
                      disabled={pending}
                      onClick={() => {
                        setFormOpen(false)
                        setEnvironment('')
                        setFormError(null)
                      }}
                    >
                      {l.cancel}
                    </button>
                  </div>
                </form>
              )}
              {loaded && !loading && !catalog.mcp.length && <p>{l.noMcp}</p>}
              <ul className="ai-v3-extensions-list">
                {catalog.mcp.map((connection) => (
                  <li key={connection.extensionId}>
                    <div className="ai-v3-extensions-row">
                      <div className="ai-v3-extensions-title-wrap">
                        <h3>{connection.extensionId}</h3>
                        <span
                          className={`ai-v3-extensions-badge${
                            connection.state === 'connected'
                              ? ' is-connected'
                              : connection.state === 'error'
                                ? ' is-error'
                                : ''
                          }`}
                        >
                          <ExtIcon name={mcpStateIcon(connection.state)} size={12} />
                          <span>{stateLabel(connection.state)}</span>
                        </span>
                      </div>
                      <div className="ai-v3-extensions-actions">
                        <CapsuleSwitch
                          checked={connection.enabled}
                          disabled={busy || !bridge || connection.enabled === undefined}
                          ariaLabel={`${connection.enabled ? l.disable : l.enable} MCP ${connection.extensionId}`}
                          missingText={l.missing}
                          enableText={l.enable}
                          disableText={l.disable}
                          onClick={() =>
                            void operate({
                              type: 'mcp-enable',
                              extensionId: connection.extensionId,
                              enabled: !connection.enabled,
                            })
                          }
                        />
                        <button
                          type="button"
                          className="ai-v3-extensions-danger-ghost"
                          disabled={busy || !bridge}
                          aria-label={`${l.delete} MCP ${connection.extensionId}`}
                          onClick={() =>
                            setDeleteTarget({
                              kind: 'mcp',
                              id: connection.extensionId,
                              name: connection.extensionId,
                            })
                          }
                        >
                          <ExtIcon name="trash" size={14} />
                          {l.delete}
                        </button>
                      </div>
                    </div>
                    <p className="ai-v3-extensions-meta">
                      {l.version}：{connection.version ?? l.missing} · {l.toolCount}：
                      {connection.toolCount ?? l.missing} · {l.pendingCalls}：
                      {connection.pendingCalls ?? l.missing} · {l.permission}：
                      {connection.isolation === 'external-service-permissions'
                        ? l.externalPermission
                        : l.missing}
                    </p>
                    {connection.lastErrorCode && (
                      <p className="ai-v3-extensions-error">{connection.lastErrorCode}</p>
                    )}
                    {connection.httpCredentialConfigured !== undefined && (
                      <HttpMcpCredentials
                        extensionId={connection.extensionId}
                        configured={connection.httpCredentialConfigured}
                        disabled={busy || !bridge}
                        labels={l}
                        operate={operate}
                      />
                    )}
                    <div className="ai-v3-extensions-toolbar">
                      <button
                        type="button"
                        disabled={
                          busy ||
                          !bridge ||
                          !connection.enabled ||
                          connection.state === 'connected' ||
                          connection.state === 'connecting'
                        }
                        onClick={() =>
                          void operate({ type: 'mcp-connect', extensionId: connection.extensionId })
                        }
                      >
                        {l.connect}
                      </button>
                      <button
                        type="button"
                        disabled={
                          busy ||
                          !bridge ||
                          !['connected', 'connecting', 'error'].includes(connection.state ?? '')
                        }
                        onClick={() =>
                          void operate({
                            type: 'mcp-disconnect',
                            extensionId: connection.extensionId,
                          })
                        }
                      >
                        {l.disconnect}
                      </button>
                      <button
                        type="button"
                        disabled={busy || !bridge}
                        onClick={() =>
                          void operate({ type: 'mcp-health', extensionId: connection.extensionId })
                        }
                      >
                        {l.health}
                      </button>
                    </div>
                  </li>
                ))}
              </ul>
            </div>
          )}
        </div>

        {detailTool && (
          <div
            className="ai-v3-extensions-sheet-backdrop"
            onMouseDown={(event) => {
              if (event.target === event.currentTarget) setDetailTool(null)
            }}
          >
            <div
              className="ai-v3-extensions-sheet"
              role="dialog"
              aria-modal="true"
              aria-label={l.toolDetailTitle}
            >
              <div className="ai-v3-extensions-sheet-header">
                <h3>{detailTool.name}</h3>
                <button
                  type="button"
                  className="ai-v3-extensions-icon-btn"
                  aria-label={l.close}
                  onClick={() => setDetailTool(null)}
                >
                  <ExtIcon name="close" size={16} />
                </button>
              </div>
              <p className="ai-v3-extensions-meta">
                <code>{detailTool.toolId}</code> · {l.toolScopeLabel}：
                {toolScopeLabel(detailTool.scope)} · {l.toolKindLabel}：
                {toolKindLabel(detailTool.kind)}
                {detailTool.effect
                  ? ` · ${l.toolEffectLabel}：${
                      detailTool.effect === 'write' ? l.effectWrite : l.effectRead
                    }`
                  : ''}
              </p>
              {detailTool.description && <p>{detailTool.description}</p>}
              {detailTool.inputSchema !== undefined && (
                <div>
                  <h4>{l.toolSchemaLabel}</h4>
                  <pre className="ai-v3-extensions-code">
                    {JSON.stringify(detailTool.inputSchema, null, 2)}
                  </pre>
                </div>
              )}
              {detailTool.definitionPreview && (
                <div>
                  <h4>{l.toolDefinitionLabel}</h4>
                  <pre className="ai-v3-extensions-code">{detailTool.definitionPreview}</pre>
                </div>
              )}
              {detailTool.scriptCode && (
                <div>
                  <h4>{l.toolScriptLabel}</h4>
                  <pre className="ai-v3-extensions-code">{detailTool.scriptCode}</pre>
                </div>
              )}
              <div className="ai-v3-extensions-sheet-footer">
                <button type="button" onClick={() => setDetailTool(null)}>
                  {l.cancel}
                </button>
              </div>
            </div>
          </div>
        )}

        {toolCreatorOpen && (
          <div
            className="ai-v3-extensions-sheet-backdrop"
            onMouseDown={(event) => {
              if (event.target === event.currentTarget) setToolCreatorOpen(false)
            }}
          >
            <form
              className="ai-v3-extensions-sheet"
              role="dialog"
              aria-modal="true"
              aria-label={l.createTool}
              onSubmit={(event) => void saveUserTool(event)}
            >
              <div className="ai-v3-extensions-sheet-header">
                <h3>{l.createTool}</h3>
                <button
                  type="button"
                  className="ai-v3-extensions-icon-btn"
                  aria-label={l.cancel}
                  onClick={() => setToolCreatorOpen(false)}
                >
                  <ExtIcon name="close" size={16} />
                </button>
              </div>

              <div className="ai-v3-extensions-segmented" role="group" aria-label={l.toolKindLabel}>
                <button
                  type="button"
                  aria-pressed={toolKind === 'macro'}
                  aria-selected={toolKind === 'macro'}
                  role="tab"
                  onClick={() => setToolKind('macro')}
                >
                  {l.toolKindMacro}
                </button>
                <button
                  type="button"
                  aria-pressed={toolKind === 'script'}
                  aria-selected={toolKind === 'script'}
                  role="tab"
                  onClick={() => setToolKind('script')}
                >
                  {l.toolKindScript}
                </button>
              </div>

              <label>
                {l.toolIdentifier}
                <input
                  required
                  maxLength={64}
                  placeholder="daily_summary"
                  value={toolId}
                  onChange={(event) => setToolId(event.target.value)}
                />
              </label>
              <label>
                {l.toolName}
                <input
                  required
                  maxLength={128}
                  value={toolName}
                  onChange={(event) => setToolName(event.target.value)}
                />
              </label>
              <label>
                {l.toolDescription}
                <input
                  maxLength={2048}
                  value={toolDesc}
                  onChange={(event) => setToolDesc(event.target.value)}
                />
              </label>
              <label>
                {l.toolEffect}
                <Dropdown
                  ariaLabel={l.toolEffect}
                  value={toolEffect}
                  onPick={setToolEffect}
                  options={[
                    { value: 'read', label: l.effectRead },
                    { value: 'write', label: l.effectWrite },
                  ]}
                />
              </label>
              <label>
                {l.toolInputSchema}
                <textarea
                  className="ai-v3-extensions-mono"
                  value={toolSchemaJson}
                  onChange={(event) => setToolSchemaJson(event.target.value)}
                  spellCheck={false}
                />
              </label>

              {toolKind === 'macro' ? (
                <>
                  <h4>{l.toolSteps}</h4>
                  {macroSteps.map((step, index) => (
                    <div key={step.id} className="ai-v3-extensions-step-card">
                      <label>
                        {`${l.toolStepName} #${index + 1}`}
                        <input
                          value={step.tool}
                          maxLength={128}
                          onChange={(event) =>
                            setMacroSteps((prev) =>
                              prev.map((item) =>
                                item.id === step.id ? { ...item, tool: event.target.value } : item,
                              ),
                            )
                          }
                        />
                      </label>
                      <label>
                        {`${l.toolStepInput} #${index + 1}`}
                        <textarea
                          className="ai-v3-extensions-mono"
                          value={step.inputJson}
                          onChange={(event) =>
                            setMacroSteps((prev) =>
                              prev.map((item) =>
                                item.id === step.id
                                  ? { ...item, inputJson: event.target.value }
                                  : item,
                              ),
                            )
                          }
                          spellCheck={false}
                        />
                      </label>
                      {macroSteps.length > 1 && (
                        <button
                          type="button"
                          onClick={() =>
                            setMacroSteps((prev) => prev.filter((item) => item.id !== step.id))
                          }
                        >
                          {l.toolRemoveStep}
                        </button>
                      )}
                    </div>
                  ))}
                  <div className="ai-v3-extensions-toolbar">
                    <button
                      type="button"
                      onClick={() =>
                        setMacroSteps((prev) => [
                          ...prev,
                          { id: `step-${Date.now()}-${prev.length + 1}`, tool: '', inputJson: '{}' },
                        ])
                      }
                    >
                      <ExtIcon name="plus" size={14} />
                      {l.toolAddStep}
                    </button>
                  </div>
                  <div>
                    <h4>{l.toolStepsPreview}</h4>
                    <pre className="ai-v3-extensions-code">{macroStepsPreview}</pre>
                  </div>
                </>
              ) : (
                <>
                  <label>
                    {l.toolRuntime}
                    <Dropdown
                      ariaLabel={l.toolRuntime}
                      value={scriptRuntime}
                      onPick={(next) => {
                        setScriptRuntime(next)
                        if (scriptCode === DEFAULT_NODE_SCRIPT || scriptCode === DEFAULT_PYTHON_SCRIPT) setScriptCode(next === 'node' ? DEFAULT_NODE_SCRIPT : DEFAULT_PYTHON_SCRIPT)
                      }}
                      options={[
                        { value: 'node', label: l.toolRuntimeNode },
                        { value: 'python', label: l.toolRuntimePython },
                      ]}
                    />
                  </label>
                  <label>
                    {l.toolScriptCode}
                    <textarea
                      className="ai-v3-extensions-mono"
                      value={scriptCode}
                      onChange={(event) => setScriptCode(event.target.value)}
                      spellCheck={false}
                    />
                  </label>
                  <p className="ai-v3-extensions-notice">
                    <ExtIcon name="warning" size={14} />
                    <span>{l.toolScriptNotice}</span>
                  </p>
                </>
              )}

              {toolFormError && (
                <p role="alert" className="ai-v3-extensions-error">
                  <ExtIcon name="error" size={14} />
                  <span>{l[toolFormError]}</span>
                </p>
              )}

              <div className="ai-v3-extensions-sheet-footer">
                <button
                  type="button"
                  disabled={pending}
                  onClick={() => setToolCreatorOpen(false)}
                >
                  {l.cancel}
                </button>
                <button
                  type="submit"
                  className="ai-v3-extensions-primary"
                  disabled={busy || !bridge}
                >
                  {toolKind === 'script' ? l.approveAndSaveTool : l.saveTool}
                </button>
              </div>
            </form>
          </div>
        )}

        {deleteTarget && (
          <div
            className="ai-v3-extensions-sheet-backdrop"
            onMouseDown={(event) => {
              if (event.target === event.currentTarget) setDeleteTarget(null)
            }}
          >
            <div
              className="ai-v3-extensions-sheet"
              role="alertdialog"
              aria-modal="true"
              aria-label={l.confirmDeleteTitle}
            >
              <div className="ai-v3-extensions-sheet-header">
                <h3>{l.confirmDeleteTitle}</h3>
              </div>
              <p>
                {(deleteTarget.kind === 'tool'
                  ? l.confirmDeleteTool
                  : deleteTarget.kind === 'skill'
                    ? l.confirmDeleteSkill
                    : l.confirmDeleteMcp
                ).replace('{name}', deleteTarget.name)}
              </p>
              <div className="ai-v3-extensions-sheet-footer">
                <button type="button" disabled={pending} onClick={() => setDeleteTarget(null)}>
                  {l.cancel}
                </button>
                <button
                  type="button"
                  className="ai-v3-extensions-danger"
                  disabled={pending}
                  onClick={() => void confirmDelete()}
                >
                  <ExtIcon name="trash" size={14} />
                  {l.delete}
                </button>
              </div>
            </div>
          </div>
        )}
      </section>
    </div>,
    document.body,
  )
}
