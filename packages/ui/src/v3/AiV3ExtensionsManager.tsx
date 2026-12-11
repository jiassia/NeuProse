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
  AgentExtensionCatalogScope,
  AgentExtensionCommand,
  AgentExtensionReply,
  AgentMcpConfiguration,
  AgentToolCatalogEntry,
  AgentToolMacroStep,
  AgentUserToolCreateInput,
} from '../../../agent-runtime/src/extension-contracts'
import { Dropdown } from '../dropdown'
import { SwitchToggle } from '../settings-controls'
import { format, htmlDir, normalizeLang, type Lang } from '@neuprose/i18n'
import { extensionManagerLabels, type AiV3ExtensionsLabels } from '../i18n/strings-extension-manager'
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
  onChanged?(listener: () => void): () => void
}

export type { AiV3ExtensionsLabels } from '../i18n/strings-extension-manager'
export interface AiV3ExtensionsManagerProps {
  onClose(): void
  /** 仅在旧版自定义桥接不提供变更订阅时通知父级刷新 */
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

const EMPTY_CATALOG: Catalog = { tools: [], skills: [], mcp: [], diagnostics: [] }

type CatalogRequest = { scope: AgentExtensionCatalogScope; query: string }
interface CatalogPage extends CatalogRequest {
  catalog: Catalog
  nextOffset: number | null
}

function mergePage<T>(previous: T[], current: T[], id: (item: T) => string): T[] {
  return [...new Map([...previous, ...current].map((item) => [id(item), item])).values()]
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
      aria-label={format(l.itemAction, { action: l.httpAuthentication, target: extensionId })}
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
  const activeLang = lang ?? normalizeLang(typeof document === 'undefined' ? 'zh' : document.documentElement.lang || 'zh')
  const l: AiV3ExtensionsLabels = { ...extensionManagerLabels(activeLang), ...labels }
  const itemName = (kind: string, name: string) => format(l.itemName, { kind, name })
  const itemAction = (action: string, target: string) => format(l.itemAction, { action, target })
  // 中文界面保留全角冒号，英文及其他语言使用半角冒号与空格
  const metaColon = activeLang === 'zh' || activeLang === 'zh-TW' ? '：' : ': '
  const bridge =
    suppliedBridge ??
    (typeof window === 'undefined'
      ? undefined
      : (window as Window & { agentExtensions?: AgentExtensionsUiBridge }).agentExtensions)
  const [tab, setTab] = useState(initialTab)
  const [page, setPage] = useState<CatalogPage | null>(null)
  const [loading, setLoading] = useState(false)
  const [pending, setPending] = useState(false)
  const [errorCode, setErrorCode] = useState<string | null>(null)
  const [notice, setNotice] = useState<keyof AiV3ExtensionsLabels | null>(null)
  const [search, setSearch] = useState('')
  const [skillQuery, setSkillQuery] = useState('')
  const [toolSearch, setToolSearch] = useState('')
  const [collapsedGroups, setCollapsedGroups] = useState<Record<string, boolean>>({})
  const [recentToolId, setRecentToolId] = useState<string | null>(null)
  const [detailTool, setDetailTool] = useState<AgentToolCatalogEntry | null>(null)
  const [deleteTarget, setDeleteTarget] = useState<DeleteTarget | null>(null)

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
  const activeRequest = useRef<CatalogRequest | null>(null)
  const readTimer = useRef<ReturnType<typeof setTimeout> | null>(null)
  const dialog = useRef<HTMLElement>(null)
  const closeButton = useRef<HTMLButtonElement>(null)
  const id = useId()

  const activeQuery = tab === 'skills' ? skillQuery.trim() : tab === 'tools' ? toolSearch.trim() : ''
  const desired = useMemo<CatalogRequest | null>(
    () => (tab === 'marketplace' ? null : { scope: tab, query: activeQuery }),
    [tab, activeQuery],
  )
  const activePage = page && page.scope === tab && page.query === activeQuery ? page : null
  const loaded = activePage !== null
  const catalog = activePage ? activePage.catalog : EMPTY_CATALOG
  const nextOffset = activePage ? activePage.nextOffset : null

  const load = useCallback(
    async ({ scope, query }: CatalogRequest, offset = 0) => {
      if (!bridge) return
      const request = ++generation.current
      setLoading(true)
      setErrorCode(null)
      try {
        const reply = await bridge.invoke({
          type: 'list',
          scope,
          ...(scope === 'mcp' ? {} : { offset, limit: PAGE_SIZE + 1 }),
          ...(query ? { query } : {}),
        })
        if (!mounted.current || request !== generation.current) return
        if (!reply.ok) {
          setErrorCode(reply.error.code)
          return
        }
        const next = readCatalog(reply.value)
        setPage((old) => {
          const prior =
            offset > 0 && old?.scope === scope && old.query === query ? old.catalog : EMPTY_CATALOG
          return {
            scope,
            query,
            nextOffset:
              scope !== 'mcp' && next[scope].length > PAGE_SIZE ? offset + PAGE_SIZE : null,
            catalog: {
              diagnostics: next.diagnostics,
              tools:
                scope === 'tools'
                  ? mergePage(prior.tools, next.tools.slice(0, PAGE_SIZE), (row) => row.toolId)
                  : [],
              skills:
                scope === 'skills'
                  ? mergePage(prior.skills, next.skills.slice(0, PAGE_SIZE), (row) => row.skillId)
                  : [],
              mcp: scope === 'mcp' ? next.mcp : [],
            },
          }
        })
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

  const cancelScheduledRead = useCallback(() => {
    if (readTimer.current !== null) clearTimeout(readTimer.current)
    readTimer.current = null
  }, [])

  const refresh = useCallback(() => {
    cancelScheduledRead()
    const request = activeRequest.current
    return request ? load(request) : undefined
  }, [cancelScheduledRead, load])

  useEffect(() => {
    mounted.current = true
    setPage(null)
    const previous = document.activeElement
    closeButton.current?.focus()
    const off = bridge?.onChanged?.(() => void refresh())
    return () => {
      off?.()
      mounted.current = false
      if (previous instanceof HTMLElement && previous.isConnected) previous.focus()
    }
  }, [bridge, refresh])

  useEffect(() => {
    const previous = activeRequest.current
    activeRequest.current = desired
    if (!desired || !bridge) {
      setLoading(false)
    } else if (
      desired.scope === 'tools' &&
      previous?.scope === 'tools' &&
      previous.query !== desired.query
    ) {
      // 工具搜索在输入停顿后再向宿主查询，避免逐字触发请求
      setLoading(true)
      readTimer.current = setTimeout(() => void refresh(), 140)
    } else {
      void refresh()
    }
    return () => {
      cancelScheduledRead()
      // 丢弃旧标签页、旧搜索词、旧桥接或已卸载实例的延迟返回
      // eslint-disable-next-line react-hooks/exhaustive-deps
      generation.current++
    }
  }, [bridge, cancelScheduledRead, desired, refresh])

  function loadMore() {
    if (desired && nextOffset !== null) void load(desired, nextOffset)
  }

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
      if (cancelled) return false
      // 宿主在变更提交后会主动广播变更事件；存在订阅时避免重复拉取列表
      if (input.type === 'mcp-health') {
        if (activeRequest.current?.scope === 'mcp') await refresh()
      } else if (!bridge.onChanged) {
        onChanged?.()
        await refresh()
      }
      return true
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

  const toolGroups = useMemo(
    () =>
      [
        {
          key: 'builtin' as const,
          title: l.builtinToolsGroup,
          items: catalog.tools.filter((item) => item.scope === 'builtin'),
        },
        {
          key: 'app' as const,
          title: l.appToolsGroup,
          items: catalog.tools.filter((item) => item.scope === 'app'),
        },
        {
          key: 'user' as const,
          title: l.userToolsGroup,
          items: catalog.tools.filter((item) => item.scope === 'user'),
        },
      ] as const,
    [catalog.tools, l.appToolsGroup, l.builtinToolsGroup, l.userToolsGroup],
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
  const toolSourceLabel = (tool: AgentToolCatalogEntry) => {
    if (!tool.sourceLabel) return toolScopeLabel(tool.scope)
    if (
      (tool.scope === 'builtin' && tool.sourceLabel === '内置') ||
      (tool.scope === 'user' && tool.sourceLabel === '自建')
    ) {
      return toolScopeLabel(tool.scope)
    }
    return tool.sourceLabel
  }
  const errorText =
    errorCode === 'EXTENSION_REPLY_INVALID'
      ? l.invalidReply
      : errorCode === 'SKILL_NAME_CONFLICT_USE_QUALIFIED_ID'
        ? l.conflictNotice
        : l.operationFailed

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
        dir={htmlDir(activeLang)}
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
                {value === 'marketplace' ? marketplaceLabels[activeLang].title : l[value]}
              </button>
            ))}
          </div>
          {tab !== 'marketplace' && <button
            type="button"
            className="ai-v3-extensions-refresh"
            disabled={busy || !bridge}
            onClick={() => void refresh()}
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
                {errorText} <code dir="ltr">{errorCode}</code>
              </span>
            </p>
          )}
          {notice && (
            <p role="status" className="ai-v3-extensions-notice">
              <ExtIcon name="info" size={14} />
              <span>{l[notice]}</span>
            </p>
          )}
          {loading && <p role="status">{l.loading}</p>}
          {pending && <p role="status">{l.working}</p>}
          {catalog.diagnostics.map((code) => (
            <p key={code} role="status" className="ai-v3-extensions-error">
              <ExtIcon name="warning" size={14} />
              <span>
                {code === 'SKILL_NAME_CONFLICT_USE_QUALIFIED_ID'
                  ? l.conflictNotice
                  : l.catalogWarning}{' '}
                <code dir="ltr">{code}</code>
              </span>
            </p>
          ))}

          {tab === 'marketplace' ? (
            <AiV3Marketplace
              bridge={bridge}
              lang={activeLang}
              busy={busy}
              panelId={`${id}-marketplace`}
              onInstall={({ id, revision }) => operate({ type: 'marketplace-install', id, revision })}
              onManage={(kind) => {
                if (kind === 'skill') {
                  setSearch('')
                  setSkillQuery('')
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
              {loaded && !loading && catalog.tools.length === 0 && <p>{l.noTools}</p>}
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
                                    <SwitchToggle
                                      checked={tool.enabled}
                                      disabled={busy || !bridge}
                                      ariaLabel={itemName(l.toolItem, tool.name)}
                                      title={tool.enabled ? l.disable : l.enable}
                                      onChange={(nextEnabled) =>
                                        void operate({
                                          type: 'tool-enable',
                                          toolId: tool.toolId,
                                          enabled: nextEnabled,
                                        })
                                      }
                                    />
                                    <button
                                      type="button"
                                      disabled={busy}
                                      aria-label={itemAction(l.details, itemName(l.toolItem, tool.name))}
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
                                      aria-label={itemAction(l.delete, itemName(l.toolItem, tool.name))}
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
                                  <code>{tool.toolId}</code> · {l.source}{metaColon}
                                  {toolSourceLabel(tool)} · {l.version}{metaColon}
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
              {nextOffset !== null && (
                <button type="button" disabled={busy || !bridge} onClick={loadMore}>
                  {l.more}
                </button>
              )}
            </div>
          ) : tab === 'skills' ? (
            <div role="tabpanel" id={`${id}-skills`} aria-labelledby={`${id}-skills-tab`}>
              <form
                className="ai-v3-extensions-toolbar"
                onSubmit={(event) => {
                  event.preventDefault()
                  const next = search.trim()
                  if (next === skillQuery) void refresh()
                  else setSkillQuery(next)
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
                  const diagnostics = skill.diagnostic?.split(/;\s*/).filter(Boolean) ?? []
                  const conflict = 'SKILL_NAME_CONFLICT_USE_QUALIFIED_ID'
                  return (
                    <li key={skill.skillId}>
                      <div className="ai-v3-extensions-row">
                        <h3>{skill.name}</h3>
                        <div className="ai-v3-extensions-actions">
                          <SwitchToggle
                            checked={skill.enabled === true}
                            disabled={busy || !bridge || skill.enabled === undefined}
                            ariaLabel={itemName(l.skillItem, skill.name)}
                            title={
                              skill.enabled === undefined
                                ? l.missing
                                : skill.enabled
                                  ? l.disable
                                  : l.enable
                            }
                            onChange={(nextEnabled) =>
                              void operate({
                                type: 'skill-enable',
                                skillId: skill.skillId,
                                enabled: nextEnabled,
                              })
                            }
                          />
                          <button
                            type="button"
                            className="ai-v3-extensions-danger-ghost"
                            disabled={busy || !bridge || !isImported}
                            title={isBuiltin ? l.builtinSkillCannotDelete : l.delete}
                            aria-label={itemAction(l.delete, itemName(l.skillItem, skill.name))}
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
                        {l.source}{metaColon}{sourceLabel(skill.source)} · {l.version}{metaColon}
                        {skill.version && skill.version !== 'unversioned'
                          ? skill.version
                          : l.missing}{' '}
                        · {l.permission}{metaColon}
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
                      {[...new Set(diagnostics)].map((code) => (
                        <p key={code} className="ai-v3-extensions-error">
                          {code === conflict ? l.conflictNotice : <>{l.catalogWarning} <code dir="ltr">{code}</code></>}
                        </p>
                      ))}
                      {diagnostics.includes(conflict) && (
                        <p className="ai-v3-extensions-meta">
                          {l.qualifiedId}{metaColon}<code>{skill.skillId}</code>
                        </p>
                      )}
                    </li>
                  )
                })}
              </ul>
              {nextOffset !== null && (
                <button type="button" disabled={busy || !bridge} onClick={loadMore}>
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
                        <SwitchToggle
                          checked={connection.enabled === true}
                          disabled={busy || !bridge || connection.enabled === undefined}
                          ariaLabel={itemName(l.mcpItem, connection.extensionId)}
                          title={
                            connection.enabled === undefined
                              ? l.missing
                              : connection.enabled
                                ? l.disable
                                : l.enable
                          }
                          onChange={(nextEnabled) =>
                            void operate({
                              type: 'mcp-enable',
                              extensionId: connection.extensionId,
                              enabled: nextEnabled,
                            })
                          }
                        />
                        <button
                          type="button"
                          className="ai-v3-extensions-danger-ghost"
                          disabled={busy || !bridge}
                          aria-label={itemAction(l.delete, itemName(l.mcpItem, connection.extensionId))}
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
                      {l.version}{metaColon}{connection.version ?? l.missing} · {l.toolCount}{metaColon}
                      {connection.toolCount ?? l.missing} · {l.pendingCalls}{metaColon}
                      {connection.pendingCalls ?? l.missing} · {l.permission}{metaColon}
                      {connection.isolation === 'external-service-permissions'
                        ? l.externalPermission
                        : l.missing}
                    </p>
                    {connection.lastErrorCode && (
                      <p className="ai-v3-extensions-error">
                        {l.error} <code dir="ltr">{connection.lastErrorCode}</code>
                      </p>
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
                <code>{detailTool.toolId}</code> · {l.toolScopeLabel}{metaColon}
                {toolScopeLabel(detailTool.scope)} · {l.toolKindLabel}{metaColon}
                {toolKindLabel(detailTool.kind)}
                {detailTool.effect
                  ? ` · ${l.toolEffectLabel}${metaColon}${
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
                {format(
                  deleteTarget.kind === 'tool'
                    ? l.confirmDeleteTool
                    : deleteTarget.kind === 'skill'
                      ? l.confirmDeleteSkill
                      : l.confirmDeleteMcp,
                  { name: deleteTarget.name },
                )}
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
