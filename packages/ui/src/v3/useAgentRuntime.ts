import { onExtensionChanges } from './extension-changes'
import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { normalizeLang, type Lang } from '@neuprose/i18n'
import { tV3Panel } from './i18n/strings-panel'
import { AI_CHANGE_EVENT, type AiChangeEventDetail } from '../ai-review/review'
import type { MarkdownNav } from '../Markdown'
import type {
  AgentRuntimeSnapshot,
  AgentUiCommand,
  AgentUiEvent,
  AgentUiReply,
  AgentRunStatus,
  AgentConversationView,
  AgentConversationProjection,
  AgentSkillProjection,
  AgentSubtaskTranscript,
  AgentMessageProjection,
  AgentSelectionQuote,
  AgentToolArgumentProjection,
} from '../../../../packages/agent-runtime/src/ui-contracts'
import { prepareAgentSelectionQuote, projectCitationScheme, workspaceFactSourceKey } from '../../../../packages/agent-runtime/src/ui-contracts'
import type {
  AiV3PanelProps,
  QuotedMessageItem,
  SubagentTask,
  TaskStatus,
  TaskCardState,
} from './types'
import { RuntimeStreamProjection } from './runtime-stream-projection'
import { inferTaskModel, type AgentTaskModel } from './infer-task-model'
import { projectMessages } from './message-projection'

export interface UseAgentRuntimeOptions {
  initialPrompt?: string
  presetPrompt?: string
  presetKey?: string | number
  autoRun?: boolean
  scopeQuote?: AiV3PanelProps['scopeQuote']
  onOpenModelSettings?: AiV3PanelProps['onOpenModelSettings']
  renderModelPicker?: AiV3PanelProps['renderModelPicker']
  navs?: readonly MarkdownNav[]
  onCollapse?: () => void
  onExpand?: () => void
  open?: boolean
  hideRail?: boolean
  className?: string
  onQuickTask?: (taskName: string) => void
  captureFocus?: () => string | undefined
  captureUnquotedFocus?: boolean
  beforeRun?: () => void | Promise<void>
  onRunDone?: () => void

  onActiveRunChange?: (active: boolean) => void
  onUndo?: () => void
  undoDocumentRun?: (runId: string) => boolean
  renderWordTemplateResult?: (draft: string) => React.ReactNode
  lang?: Lang | undefined

  onToolArgumentStreams?: (
    streams: readonly AgentToolArgumentProjection[],
    snapshot: AgentRuntimeSnapshot | null,
  ) => void
}

export interface BackgroundDocumentWorkflow {
  documentId: string
  conversationId: string
  runId: string
}

interface OptimisticSend {
  readonly scope: string
  readonly requestId: string
  readonly runId?: string | undefined
  readonly text: string
  readonly scopeQuote?: AgentSelectionQuote | undefined
  readonly attachmentIds: readonly string[]
  readonly baseUsers: ReadonlySet<string>
}

const noPendingContent = {
  pendingOptimisticMessages: [] as readonly AgentMessageProjection[],
  pendingFiles: new Map<string, string>(),
}

const active = (status: AgentRunStatus) =>
  ['queued', 'running', 'waiting', 'fencing'].includes(status)
const messageOf = (error: unknown) => (error instanceof Error ? error.message : '操作失败')
const keyOf = (documentId: string, conversationId?: string) =>
  documentId + ':' + (conversationId ?? '')

// A workspace conversation keeps its history when the editor binds a different document.
function historyScope(snapshot: AgentRuntimeSnapshot | null): string | undefined {
  if (!snapshot?.selectedConversationId) return undefined
  const { selectedConversationId, projectWorkspaceId, conversationView, document } = snapshot
  return conversationView === 'workspace' && projectWorkspaceId
    ? JSON.stringify(['workspace', projectWorkspaceId, selectedConversationId])
    : JSON.stringify(['document', document.workspaceId, document.documentId, selectedConversationId])
}

const id = () =>
  globalThis.crypto?.randomUUID?.() ??
  String(Date.now()) + '-' + Math.random().toString(36).slice(2)

function afterNextPaint(): Promise<void> {
  return new Promise((resolve) => {
    if (typeof requestAnimationFrame !== 'function' || document.visibilityState === 'hidden') {
      setTimeout(resolve, 0)
      return
    }
    let done = false
    const finish = () => {
      if (done) return
      done = true
      resolve()
    }
    const fallback = setTimeout(finish, 100)
    requestAnimationFrame(() => {
      setTimeout(() => {
        clearTimeout(fallback)
        finish()
      }, 0)
    })
  })
}

function statusOf(task: AgentRuntimeSnapshot['tasks'][number], stopping: boolean): TaskStatus {
  if (stopping || task.status === 'fencing') return 'stopping'
  if (task.status === 'queued' || task.status === 'running' || task.status === 'waiting')
    return 'running'
  if (task.status !== 'completed') return task.status
  return task.artifactState === 'ready' ||
    task.artifactState === 'saved' ||
    task.artifactState === 'partial'
    ? task.artifactState
    : 'completed'
}

export function useAgentRuntime(options: UseAgentRuntimeOptions = {}) {
  const bridge = typeof window === 'undefined' ? undefined : window.agentRuntime
  const [snapshot, setSnapshot] = useState<AgentRuntimeSnapshot | null>(null)
  const [undoneDocumentRuns, setUndoneDocumentRuns] = useState<ReadonlySet<string>>(() => new Set())
  const snapshotRef = useRef<AgentRuntimeSnapshot | null>(null)
  const selected = useRef<{ documentId?: string; conversationId?: string }>({})
  const generation = useRef(0)
  const [bridgeStatus, setBridgeStatus] =
    useState<NonNullable<AiV3PanelProps['bridgeStatus']>>('connecting')
  const [bridgeNotice, setBridgeNotice] = useState<string>()
  const [composerPrompt, setComposerPrompt] = useState(
    options.initialPrompt ?? options.presetPrompt ?? '',
  )
  const promptRef = useRef(composerPrompt)
  const drafts = useRef(new Map<string, string>())
  const commandModeSeqRef = useRef(0)
  const confirmedCommandModeRef = useRef<'ask' | 'auto' | 'full' | undefined>(undefined)
  const appliedPresetIdRef = useRef<string | undefined>(undefined)
  const [attachedSkillIds, setAttachedSkillIds] = useState<readonly string[]>([])
  const [stopping, setStopping] = useState(false)
  const [stoppingSubtasks, setStoppingSubtasks] = useState<ReadonlySet<string>>(() => new Set())
  const [subtaskStopErrors, setSubtaskStopErrors] = useState<ReadonlyMap<string, string>>(
    () => new Map(),
  )
  const [, tickSending] = useState(0)
  const sendPending = useRef(new Map<string, string>())
  const imports = useRef(new Map<string, number>())
  const cancelledRequests = useRef(new Set<string>())
  const pendingStopFallback = useRef<ReturnType<typeof setTimeout> | null>(null)
  const pendingStop = useRef<{ runId: string | undefined } | null>(null)
  const releaseStop = useCallback(() => {
    if (pendingStopFallback.current) clearTimeout(pendingStopFallback.current)
    pendingStopFallback.current = null
    pendingStop.current = null
    setStopping(false)
  }, [])
  const [optimisticSends, setOptimisticSends] = useState<readonly OptimisticSend[]>([])
  const optimisticSendsRef = useRef<readonly OptimisticSend[]>(optimisticSends)
  optimisticSendsRef.current = optimisticSends
  const lastSubmission = useRef<
    | {
        scope: string
        text: string
        skills: string
        taskModel: 'writing' | 'planning'
        quoteKey: string
        editTargetDocumentId?: string
        requestId: string
        focusToken?: string
        scopeQuote?: AgentSelectionQuote
      }
    | undefined
  >(undefined)
  const [streams] = useState(() => new RuntimeStreamProjection())
  const [streamTick, rerenderStreams] = useState(0)
  const [textTick, rerenderText] = useState(0)
  const pendingInteractions = useRef(new Set<string>())
  const answeredInteractions = useRef(new Set<string>())
  const observedActiveRuns = useRef(new Set<string>())
  const replayPending = useRef(false)
  const lastReplay = useRef(0)
  const projectionWatermarks = useRef(new Map<string, number>())
  const [legacyPage, setLegacyPage] = useState<Extract<AgentUiReply, { ok: true }>['legacyPage']>()
  const [legacyTitle, setLegacyTitle] = useState('')
  const [resourcePreview, setResourcePreview] =
    useState<Extract<AgentUiReply, { ok: true }>['resourcePreview']>()
  const legacySelection = useRef<string | undefined>(undefined)
  const [switching, setSwitching] = useState(false)
  const [conversationPage, setConversationPage] = useState<{
    items: AgentConversationProjection[]
    next?: string | undefined
  }>()
  const [skillPage, setSkillPage] = useState<{
    items: AgentSkillProjection[]
    next?: number | undefined
  }>()
  const catalogFilters = useRef({ conversationQuery: '', includeArchived: false, skillQuery: '' })
  const catalogRequests = useRef({ conversations: 0, skills: 0 })
  const [historyPage, setHistoryPage] = useState<{
    scope: string
    messages: AgentMessageProjection[]
    next?: string | undefined
  }>()
  const olderHistory = historyPage && historyPage.scope === historyScope(snapshot) ? historyPage : undefined
  const selectionQuote = useMemo(
    () => options.scopeQuote ? prepareAgentSelectionQuote(options.scopeQuote) : undefined,
    [options.scopeQuote?.label, options.scopeQuote?.excerpt],
  )
  const currentContentKey = useMemo(
    () =>
      selectionQuote
        ? JSON.stringify([selectionQuote.label, selectionQuote.excerpt ?? null, options.scopeQuote?.focusToken ?? null])
        : undefined,
    [selectionQuote, options.scopeQuote?.focusToken],
  )
  const [consumedContentKey, setConsumedContentKey] = useState<string | undefined>()
  const [quotedMessage, setQuotedMessage] = useState<QuotedMessageItem | undefined>()
  const onDismissQuoteRef = useRef(options.scopeQuote?.onDismiss)
  onDismissQuoteRef.current = options.scopeQuote?.onDismiss
  const onActiveRunChangeRef = useRef(options.onActiveRunChange)
  onActiveRunChangeRef.current = options.onActiveRunChange
  const lastActiveRunRef = useRef(false)
  const syncActiveRun = useCallback((nextSnapshot = snapshotRef.current) => {
    const isRunning =
      sendPending.current.size > 0 ||
      Boolean(nextSnapshot?.tasks.some((task) => active(task.status)))
    if (lastActiveRunRef.current === isRunning) return
    lastActiveRunRef.current = isRunning
    onActiveRunChangeRef.current?.(isRunning)
  }, [])
  useEffect(
    () => () => {
      pendingStop.current = null
      if (pendingStopFallback.current) {
        clearTimeout(pendingStopFallback.current)
        pendingStopFallback.current = null
      }
      if (lastActiveRunRef.current) {
        lastActiveRunRef.current = false
        onActiveRunChangeRef.current?.(false)
      }
    },
    [],
  )
  onDismissQuoteRef.current = options.scopeQuote?.onDismiss
  useEffect(() => {
    if (consumedContentKey !== undefined && currentContentKey !== consumedContentKey) {
      setConsumedContentKey(undefined)
    }
  }, [currentContentKey, consumedContentKey])
  const sourceRestricted = Boolean(snapshot?.conversations.find(item => item.conversationId === snapshot.selectedConversationId)?.sourceSelection)
  const visibleSelectionQuote =
    !sourceRestricted && selectionQuote && currentContentKey !== consumedContentKey ? selectionQuote : undefined

  const rememberDraft = useCallback((text: string) => {
    promptRef.current = text
    setComposerPrompt(text)
    const scope = selected.current
    if (!scope.conversationId) return
    drafts.current.set(scope.conversationId, text)
    while (drafts.current.size > 64) drafts.current.delete(drafts.current.keys().next().value!)
  }, [])

  const applySnapshot = useCallback((next: AgentRuntimeSnapshot, allowSelection = false) => {
    const scope = selected.current
    if (scope.documentId && scope.documentId !== next.document.documentId) return false
    if (!allowSelection && scope.conversationId !== next.selectedConversationId) return false
    const key = keyOf(next.document.documentId, next.selectedConversationId)
    const projectionRevision = next.projectionRevision
    const previous = projectionWatermarks.current.get(key)
    if (projectionRevision !== undefined && previous !== undefined && projectionRevision < previous)
      return false
    if (projectionRevision !== undefined) projectionWatermarks.current.set(key, projectionRevision)
    const previousSnapshot = snapshotRef.current
    const documentChanged = previousSnapshot !== null &&
      previousSnapshot.document.documentId !== next.document.documentId
    const conversationChanged = previousSnapshot?.selectedConversationId !== next.selectedConversationId
    if (documentChanged || conversationChanged) {
      releaseStop()
      setStoppingSubtasks(new Set())
      setSubtaskStopErrors(new Map())
      streams.clear()
      pendingInteractions.current.clear()
      answeredInteractions.current.clear()
      setResourcePreview(undefined)
    }
    if (historyScope(previousSnapshot) !== historyScope(next)) setHistoryPage(undefined)
    if (conversationChanged) {
      setLegacyPage(undefined)
      legacySelection.current = undefined
      setQuotedMessage(undefined)
    }

    if (scope.conversationId !== next.selectedConversationId) {
      const nextId = next.selectedConversationId
      if (!previousSnapshot && nextId && !drafts.current.has(nextId) && promptRef.current.length > 0) {
        drafts.current.set(nextId, promptRef.current)
      } else {
        const draft = nextId ? drafts.current.get(nextId) ?? '' : ''
        promptRef.current = draft
        setComposerPrompt(draft)
      }
    }
    const catalogScopeChanged = documentChanged ||
      previousSnapshot?.conversationView !== next.conversationView ||
      previousSnapshot?.projectWorkspaceId !== next.projectWorkspaceId
    if (catalogScopeChanged) catalogRequests.current.conversations++
    selected.current = {
      documentId: next.document.documentId,
      ...(next.selectedConversationId ? { conversationId: next.selectedConversationId } : {}),
    }
    streams.reconcile(next)
    const previousRuntimeState = snapshotRef.current?.runtime.state
    const prevRoots = snapshotRef.current?.tasks.filter((item) => !item.parentTaskId) ?? []
    const prevActiveRoot = prevRoots.find((item) => active(item.status))
    const prevLatestRoot = prevActiveRoot ?? prevRoots.at(-1)
    const nextRoots = next.tasks.filter((item) => !item.parentTaskId)
    const nextActiveRoot = nextRoots.find((item) => active(item.status))
    const nextLatestRoot = nextActiveRoot ?? nextRoots.at(-1)
    if (next.commandMode !== undefined) {
      confirmedCommandModeRef.current = next.commandMode
    }
    snapshotRef.current = next
    syncActiveRun(next)
    setSnapshot(next)
    setConversationPage((previous) => {
      if (!previous || catalogScopeChanged) return undefined
      const byId = new Map(next.conversations.map((item) => [item.conversationId, item]))
      const hasAnyUpdate = previous.items.some((item) => {
        const fresh = byId.get(item.conversationId)
        return fresh && (
          fresh.title !== item.title || fresh.status !== item.status ||
          fresh.updatedAt !== item.updatedAt || fresh.projectWorkspaceId !== item.projectWorkspaceId
        )
      })
      if (!hasAnyUpdate) return previous
      return {
        ...previous,
        items: previous.items.map((item) => byId.get(item.conversationId) ?? item),
      }
    })
    setBridgeStatus(
      next.runtime.state === 'ready'
        ? 'connected'
        : next.runtime.state === 'starting'
          ? 'pending'
          : 'error',
    )
    if (
      next.runtime.state !== previousRuntimeState ||
      (nextActiveRoot && nextActiveRoot.taskId !== prevActiveRoot?.taskId) ||
      (prevLatestRoot?.status !== 'completed' && nextLatestRoot?.status === 'completed')
    ) {

      setBridgeNotice(undefined)
    }
    if (pendingStop.current?.runId && pendingStop.current.runId !== nextActiveRoot?.runId)
      releaseStop()

    while (answeredInteractions.current.size > 256)
      answeredInteractions.current.delete(answeredInteractions.current.values().next().value!)
    while (projectionWatermarks.current.size > 128)
      projectionWatermarks.current.delete(projectionWatermarks.current.keys().next().value!)
    return true
  }, [releaseStop, streams, syncActiveRun])

  const invoke = useCallback(
    async (
      command: AgentUiCommand,
      config: { allowSelection?: boolean; generation?: number; apply?: boolean } = {},
    ): Promise<Extract<AgentUiReply, { ok: true }> | undefined> => {
      if (!bridge) return undefined
      const startedGeneration = config.generation ?? generation.current
      const startedDocument = selected.current.documentId
      const startedConversation = selected.current.conversationId
      const reply = await bridge.invoke(command)
      if (
        startedGeneration !== generation.current ||
        startedDocument !== selected.current.documentId ||
        (!config.allowSelection && startedConversation !== selected.current.conversationId)
      )
        return undefined
      if (!reply.ok) throw Object.assign(new Error(reply.error.message), { code: reply.error.code, sideEffect: reply.error.sideEffect })
      // Keep the late run ID for cancellation without reviving a cancelled submission.
      if (command.type === 'run.start' && cancelledRequests.current.has(command.requestId)) return reply
      if (reply.snapshot && config.apply !== false)
        applySnapshot(reply.snapshot, config.allowSelection)
      if (reply.notice) setBridgeNotice(reply.notice)
      return reply
    },
    [bridge, applySnapshot],
  )

  const synchronize = useCallback(
    async (force = false) => {
      const scope = selected.current
      if (!bridge || !scope.conversationId || replayPending.current) return
      if (!force && Date.now() - lastReplay.current < 1500) return
      replayPending.current = true
      lastReplay.current = Date.now()
      try {
        await invoke({ type: 'events.replay', conversationId: scope.conversationId })
      } catch (error) {
        setBridgeNotice(messageOf(error))
      } finally {
        replayPending.current = false
      }
    },
    [bridge, invoke],
  )

  useEffect(
    () =>
      bridge?.onConfigurationChanged?.(() => {
        void synchronize(true)
      }),
    [bridge, synchronize],
  )

  useEffect(() => {
    if (!bridge) {
      setBridgeStatus('error')
      setBridgeNotice('AI 服务接口不可用')
      return
    }
    let disposed = false
    let bootstrapped = false
    const initialGeneration = generation.current
    const buffered: AgentUiEvent[] = []
    let bufferedText = 0
    let streamRafId: number | undefined
    let streamTimer: ReturnType<typeof setTimeout> | undefined
    let streamPending = false
    let toolsPending = false

    const cancelStreamFrame = () => {
      if (streamRafId !== undefined && typeof cancelAnimationFrame === 'function') {
        cancelAnimationFrame(streamRafId)
      }
      clearTimeout(streamTimer)
      streamRafId = streamTimer = undefined
      streamPending = false
      toolsPending = false
    }

    // First chunk immediately, then one publication per frame. Text-only
    // bursts must not clone tool arguments or notify document preview hosts.
    const flushStream = () => {
      const publish = toolsPending ? rerenderStreams : rerenderText
      cancelStreamFrame()
      if (disposed) return
      publish((value) => value + 1)
      const next = () => streamPending ? flushStream() : cancelStreamFrame()
      if (typeof requestAnimationFrame === 'function' && !document.hidden)
        streamRafId = requestAnimationFrame(next)
      else streamTimer = setTimeout(next, 80)
    }
    const onVisibility = () => {
      if (streamPending) flushStream()
      else cancelStreamFrame()
    }
    document.addEventListener('visibilitychange', onVisibility)

    const process = (event: AgentUiEvent) => {
      if (disposed) return
      const scope = selected.current
      if (event.type === 'snapshot') {
        if (
          event.documentId !== event.snapshot.document.documentId ||
          event.conversationId !== event.snapshot.selectedConversationId
        ) return
        if (event.documentId !== scope.documentId) {
          if (!scope.documentId || event.replacesDocumentId !== scope.documentId) return
          generation.current++
          cancelStreamFrame()
          selected.current = scope.conversationId ? { conversationId: scope.conversationId } : {}
          setSwitching(false)
          setBridgeNotice(undefined)
          applySnapshot(event.snapshot, true)
          return
        }
        if (event.conversationId !== scope.conversationId) {
          if (!scope.conversationId || event.replacesConversationId !== scope.conversationId) return
          generation.current++
          cancelStreamFrame()
          setSwitching(false)
          setQuotedMessage(undefined)
          setBridgeNotice(undefined)
          applySnapshot(event.snapshot, true)
          return
        }
        if (applySnapshot(event.snapshot)) cancelStreamFrame()
      } else if (event.documentId === scope.documentId && event.conversationId === scope.conversationId) {
        if (event.type === 'reset') {
          cancelStreamFrame()
          streams.clear()
          rerenderStreams((value) => value + 1)
          void synchronize(true)
          return
        }
        const current = snapshotRef.current
        if (!current) return

        if (!current.tasks.some((task) => task.runId === event.runId)) {
          void synchronize()
          return
        }
        const result = streams.accept(event, current)
        if (result !== 'ignored') {
          streamPending = true
          toolsPending ||= event.type === 'tool.arguments'
          if ((event.type === 'tool.arguments' && event.kind !== 'delta') ||
              (streamRafId === undefined && streamTimer === undefined)) flushStream()
        }
        if (result === 'replay' || result === 'overflow') void synchronize()
      }
    }
    const unsubscribe = bridge.subscribe((event) => {
      if (!bootstrapped) {
        const size =
          event.type === 'message.delta'
            ? event.text.length
            : event.type === 'tool.arguments' && event.kind === 'delta'
              ? event.argumentsDelta.length
              : event.type === 'tool.arguments' && event.kind === 'complete'
                ? event.argumentsText.length
                : 0
        if (buffered.length < 50 && bufferedText + size <= RuntimeStreamProjection.maxTextUnits) {
          buffered.push(event)
          bufferedText += size
        }
        return
      }
      process(event)
    })
    void bridge
      .invoke({ type: 'bootstrap' })
      .then((reply) => {
        if (disposed || initialGeneration !== generation.current) return
        if (!reply.ok) throw new Error(reply.error.message)
        if (reply.snapshot) applySnapshot(reply.snapshot, true)
        bootstrapped = true
        for (const event of buffered) process(event)
        buffered.length = 0
      })
      .catch((error) => {
        if (disposed || initialGeneration !== generation.current) return
        setBridgeStatus('error')
        setBridgeNotice(messageOf(error))
      })
    return () => {
      disposed = true
      document.removeEventListener('visibilitychange', onVisibility)
      cancelStreamFrame()
      unsubscribe()
      buffered.length = 0
    }
  }, [bridge, applySnapshot, streams, synchronize])

  const selectConversation = useCallback(
    async (conversationId: string) => {
      if (!bridge || !selected.current.documentId || selected.current.conversationId === conversationId) return
      const previous = { ...selected.current }
      if (previous.conversationId) drafts.current.set(previous.conversationId, promptRef.current)
      const currentGeneration = ++generation.current
      setSwitching(true)
      setQuotedMessage(undefined)
      selected.current = { documentId: previous.documentId!, conversationId }
      streams.clear()
      rerenderStreams((value) => value + 1)
      const draft = drafts.current.get(conversationId) ?? ''
      promptRef.current = draft
      setComposerPrompt(draft)
      setBridgeNotice(undefined)
      try {
        await invoke(
          { type: 'conversations.select', conversationId },
          { generation: currentGeneration, allowSelection: true },
        )
      } catch (error) {
        if (currentGeneration !== generation.current) return
        selected.current = previous
        rememberDraft(
          previous.conversationId ? drafts.current.get(previous.conversationId) ?? '' : '',
        )
        setBridgeNotice(messageOf(error))
      } finally {
        if (currentGeneration === generation.current) setSwitching(false)
      }
    },
    [bridge, invoke, rememberDraft, streams],
  )

  const changeConversation = useCallback(
    async (command: AgentUiCommand) => {
      const currentGeneration = ++generation.current
      setSwitching(true)
      try {
        const reply = await invoke(command, { generation: currentGeneration, allowSelection: true })
        if (!reply) return
        setConversationPage((previous) => {
          if (!previous) return previous
          let items = previous.items
          if (command.type === 'conversations.delete')
            items = items.filter((item) => item.conversationId !== command.conversationId)
          if (command.type === 'conversations.archive')
            items = items.map((item) =>
              item.conversationId === command.conversationId
                ? { ...item, status: command.archived ? 'archived' : 'active' }
                : item,
            )
          const chosen = reply.snapshot?.conversations.find(
            (item) => item.conversationId === reply.snapshot?.selectedConversationId,
          )
          if (chosen && !items.some((item) => item.conversationId === chosen.conversationId))
            items = [...items, chosen]
          return { ...previous, items }
        })
      } catch (error) {
        if (currentGeneration === generation.current) setBridgeNotice(messageOf(error))
      } finally {
        if (currentGeneration === generation.current) setSwitching(false)
      }
    },
    [invoke],
  )

  const action = useCallback(
    async (command: AgentUiCommand) => {
      const currentGeneration = generation.current
      try {
        return await invoke(command)
      } catch (error) {
        if (currentGeneration === generation.current) setBridgeNotice(messageOf(error))
        return undefined
      }
    },
    [invoke],
  )

  const selectWorkspaceView = useCallback(
    (view: AgentConversationView, projectWorkspaceId?: string) => {
      const current = snapshotRef.current
      if (
        !current || switching ||
        ((current.conversationView ?? 'document') === view && current.projectWorkspaceId === projectWorkspaceId)
      ) return
      void changeConversation({
        type: 'workspace.select',
        view,
        ...(projectWorkspaceId ? { projectWorkspaceId } : {}),
      })
    },
    [changeConversation, switching],
  )

  const queryConversations = useCallback(
    async (query: string, includeArchived: boolean, cursor?: string) => {
      const request = ++catalogRequests.current.conversations
      catalogFilters.current.conversationQuery = query
      catalogFilters.current.includeArchived = includeArchived
      try {
        const reply = await invoke(
          { type: 'conversations.list', query, includeArchived, ...(cursor ? { cursor } : {}) },
          { apply: false },
        )
        if (request !== catalogRequests.current.conversations || !reply?.snapshot) return
        const page = reply.snapshot
        setConversationPage((previous) => {
          const values = cursor
            ? [...(previous?.items ?? []), ...page.conversations]
            : page.conversations
          const byId = new Map(values.map((item) => [item.conversationId, item]))
          const selectedRecord = snapshotRef.current?.conversations.find(
            (item) => item.conversationId === selected.current.conversationId,
          )
          if (selectedRecord && !byId.has(selectedRecord.conversationId))
            byId.set(selectedRecord.conversationId, selectedRecord)
          return { items: [...byId.values()], next: page.nextConversationCursor }
        })
      } catch (error) {
        if (request === catalogRequests.current.conversations) setBridgeNotice(messageOf(error))
      }
    },
    [invoke],
  )

  useEffect(() => {
    const { conversationQuery, includeArchived } = catalogFilters.current
    if (conversationQuery || includeArchived)
      void queryConversations(conversationQuery, includeArchived)
  }, [
    queryConversations,
    snapshot?.document.documentId,
    snapshot?.conversationView,
    snapshot?.projectWorkspaceId,
  ])

  const querySkills = useCallback(
    async (query: string, offset?: number) => {
      const request = ++catalogRequests.current.skills
      catalogFilters.current.skillQuery = query
      try {
        const reply = await invoke(
          { type: 'skills.list', query, ...(offset !== undefined ? { offset } : {}) },
          { apply: false },
        )
        if (request !== catalogRequests.current.skills || !reply?.snapshot) return
        const page = reply.snapshot
        setSkillPage((previous) => ({
          items: [
            ...new Map(
              (offset ? [...(previous?.items ?? []), ...page.skills] : page.skills).map((item) => [
                item.skillId,
                item,
              ]),
            ).values(),
          ],
          next: page.nextSkillOffset,
        }))
      } catch (error) {
        if (request === catalogRequests.current.skills) setBridgeNotice(messageOf(error))
      }
    },
    [invoke],
  )

  const loadMoreHistory = useCallback(async () => {
    const current = snapshotRef.current
    const scope = historyScope(current)
    if (
      !current?.selectedConversationId || !scope ||
      current.selectedConversationId !== selected.current.conversationId ||
      (olderHistory && olderHistory.scope !== scope)
    ) return
    const cursor = olderHistory ? olderHistory.next : current.nextHistoryCursor
    if (!cursor) return
    try {
      const reply = await invoke(
        { type: 'history', conversationId: current.selectedConversationId, cursor },
        { apply: false },
      )
      if (reply?.snapshot) {
        const page = reply.snapshot
        if (historyScope(page) !== scope || historyScope(snapshotRef.current) !== scope) return
        setHistoryPage((previous) => ({
          scope,
          messages: [
            ...new Map(
              [...page.messages, ...(previous?.scope === scope ? previous.messages : [])].map((item) => [
                item.messageId,
                item,
              ]),
            ).values(),
          ],
          next: page.nextHistoryCursor,
        }))
      }
    } catch (error) {
      setBridgeNotice(messageOf(error))
    }
  }, [invoke, olderHistory])

  const send = useCallback(
    async (text: string, requestedTaskModel?: AgentTaskModel) => {
      // Classify the user's own words (before quote prefixes and host prompt injection). The main
      // process maps 'planning' to the configured planning model and falls back to the writing
      // model when none is set, so an unconfigured planning model leaves the run unchanged.
      const taskModel = requestedTaskModel ?? inferTaskModel(text, { selectionQuoted: Boolean(visibleSelectionQuote) })
      const current = snapshotRef.current
      const conversationId = current?.selectedConversationId
      if (
        !bridge ||
        !current ||
        !conversationId ||
        !text.trim() ||
        current.runtime.state !== 'ready' ||
        current.document.revision === 'unknown' ||
        switching ||
        selected.current.conversationId !== conversationId
      )
        return
      const scope = keyOf(current.document.documentId, conversationId)
      const editTargetDocumentId = current.editTarget?.documentId
      if (pendingStop.current || sendPending.current.has(scope) || imports.current.has(scope)) return
      const currentGeneration = generation.current
      const root = current.tasks.find((task) => !task.parentTaskId && active(task.status))
      if (root?.status === 'fencing') return
      const skillKey = JSON.stringify(attachedSkillIds)
      const activeQuotedMessage = quotedMessage
      const outboundText = activeQuotedMessage
        ? `> 引用${activeQuotedMessage.label}：\n${activeQuotedMessage.excerpt
            .trim()
            .slice(0, 1200)
            .split('\n')
            .map((line) => `> ${line}`)
            .join('\n')}\n\n${text}`
        : text
      const quote = visibleSelectionQuote ? { ...visibleSelectionQuote } : undefined
      const quoteKey = JSON.stringify([quote ?? null, quote ? (options.scopeQuote?.selectionKey ?? null) : null, quote ? (options.scopeQuote?.focusToken ?? null) : null])
      let submission = lastSubmission.current
      let steerFocusToken: string | undefined
      if (
        !root &&
        (!submission ||
          submission.scope !== scope ||
          submission.text !== outboundText ||
          submission.skills !== skillKey ||
          submission.taskModel !== taskModel ||
          submission.editTargetDocumentId !== editTargetDocumentId ||
          submission.quoteKey !== quoteKey)
      ) {
        let focusToken: string | undefined
        try {
          focusToken = quote ? (options.scopeQuote?.focusToken ?? options.captureFocus?.()) :
            options.captureUnquotedFocus ? options.captureFocus?.() : undefined
        } catch (error) {
          setBridgeNotice(messageOf(error))
          return
        }
        if ((quote || options.captureUnquotedFocus) && !focusToken) {
          setBridgeNotice(quote ? '选区引用暂不可用，请重新选择内容后发送' : '文档状态暂不可用，请稍后重试')
          return
        }
        submission = {
          scope,
          text: outboundText,
          skills: skillKey,
          taskModel,
          quoteKey,
          requestId: id(),
          ...(editTargetDocumentId ? { editTargetDocumentId } : {}),
          ...(focusToken ? { focusToken } : {}),
          ...(quote ? { scopeQuote: quote } : {}),
        }
        lastSubmission.current = submission
      }
      if (root && quote) {
        try {
          steerFocusToken = options.scopeQuote?.focusToken ?? options.captureFocus?.()
        } catch (error) {
          setBridgeNotice(messageOf(error))
          return
        }
      }
      if (quote && !(root ? steerFocusToken : submission?.focusToken)) {
        setBridgeNotice('选区引用暂不可用，请重新选择内容后发送')
        return
      }
      const optimisticId = root ? `steer-${id()}` : submission!.requestId
      sendPending.current.set(scope, optimisticId)
      syncActiveRun()
      tickSending((value) => value + 1)
      const baseUsers = new Set(current.messages.filter((item) => item.role === 'user').map((item) => item.messageId))

      setOptimisticSends((previous) => [
        ...previous,
        {
          scope,
          requestId: optimisticId,
          ...(root ? { runId: root.runId } : {}),
          text: outboundText,
          ...(quote ? { scopeQuote: quote } : {}),
          // A steer only sends text. Files added during a run belong to the next draft.
          attachmentIds: root ? [] : (current.references ?? [])
            .filter(ref => ref.status === 'active' && ref.attachment && !ref.attachment.runId)
            .map(ref => ref.referenceId),
          baseUsers,
        },
      ])
      rememberDraft('')
      setQuotedMessage(undefined)

      if (quote && currentContentKey) {
        setConsumedContentKey(currentContentKey)
      }
      const abandonBeforeStart = () => {
        setOptimisticSends((previous) => previous.filter((item) => item.requestId !== optimisticId))
        if (!drafts.current.get(conversationId)) drafts.current.set(conversationId, text)
        if (selected.current.conversationId === conversationId && !promptRef.current) {
          rememberDraft(text)
          setConsumedContentKey(undefined)
          if (activeQuotedMessage) setQuotedMessage(activeQuotedMessage)
        }
        if (lastSubmission.current?.requestId === optimisticId) lastSubmission.current = undefined
      }
      try {
        await afterNextPaint()
        if (currentGeneration !== generation.current) {
          abandonBeforeStart()
          return
        }
        if (cancelledRequests.current.has(optimisticId)) {
          abandonBeforeStart()
          return
        }
        await options.beforeRun?.()
        if (currentGeneration !== generation.current) {
          abandonBeforeStart()
          return
        }
        if (cancelledRequests.current.has(optimisticId)) {
          abandonBeforeStart()
          return
        }
        const reply = await invoke(
          root
            ? {
                type: 'run.steer',
                conversationId,
                runId: root.runId,
                message: outboundText,
                ...(editTargetDocumentId ? { editTargetDocumentId } : {}),
                ...(quote ? { scopeQuote: quote, focusToken: steerFocusToken! } : {}),
              }
            : {
                type: 'run.start',
                conversationId,
                requestId: submission!.requestId,
                prompt: outboundText,
                ...(editTargetDocumentId ? { editTargetDocumentId } : {}),
                ...(submission?.focusToken ? { focusToken: submission.focusToken } : {}),
                ...(submission?.scopeQuote ? { scopeQuote: submission.scopeQuote } : {}),
                ...(attachedSkillIds.length ? { skillIds: [...attachedSkillIds] } : {}),
                ...(submission?.taskModel === 'planning' ? { taskModel: 'planning' as const } : {}),
              },
        )
        if (currentGeneration !== generation.current) {
          setOptimisticSends((previous) => previous.filter((item) => item.requestId !== optimisticId))
          return
        }
        const replyRunId = reply?.runId
        if (cancelledRequests.current.has(optimisticId)) {
          setOptimisticSends((previous) => previous.filter((item) => item.requestId !== optimisticId))
          if (lastSubmission.current?.requestId === optimisticId) lastSubmission.current = undefined
          if (!root && replyRunId) {
            void invoke({
              type: 'run.stop',
              conversationId,
              runId: replyRunId,
              requestId: optimisticId,
            }, { apply: false }).catch(() => {})
          }
          return
        }
        if (replyRunId) {
          observedActiveRuns.current.add(replyRunId)
          setOptimisticSends((previous) =>
            previous.map((item) =>
              item.requestId === optimisticId ? { ...item, runId: replyRunId } : item,
            ),
          )
        }
        lastSubmission.current = undefined
        setBridgeNotice(undefined)

        if (quote) {
          onDismissQuoteRef.current?.()
        }
      } catch (error) {
        setOptimisticSends((previous) => previous.filter((item) => item.requestId !== optimisticId))
        if (!root && options.captureUnquotedFocus && !quote && error && typeof error === 'object' &&
          'code' in error && 'sideEffect' in error && error.sideEffect === 'none' &&
          ['REVISION_CONFLICT', 'HOST_EPOCH_STALE', 'HANDLE_STALE'].includes(String(error.code))) {
          lastSubmission.current = undefined
        }
        if (cancelledRequests.current.has(optimisticId)) {
          if (currentGeneration === generation.current && !promptRef.current) {
            rememberDraft(text)
            setConsumedContentKey(undefined)
            if (activeQuotedMessage) setQuotedMessage(activeQuotedMessage)
          }
          return
        }
        if (!drafts.current.get(conversationId)) {
          drafts.current.set(conversationId, text)
        }
        if (currentGeneration === generation.current) {
          if (!promptRef.current) {
            rememberDraft(text)
            setConsumedContentKey(undefined)
            if (activeQuotedMessage) setQuotedMessage(activeQuotedMessage)
          }
          setBridgeNotice(messageOf(error))
        }
      } finally {
        cancelledRequests.current.delete(optimisticId)
        if (sendPending.current.get(scope) === optimisticId) sendPending.current.delete(scope)
        syncActiveRun()
        tickSending((value) => value + 1)
      }
    },
    [
      bridge,
      invoke,
      attachedSkillIds,
      quotedMessage,
      rememberDraft,
      options.captureFocus,
      options.captureUnquotedFocus,
      options.beforeRun,
      options.scopeQuote?.selectionKey,
      options.scopeQuote?.focusToken,
      visibleSelectionQuote,
      currentContentKey,
      switching,
    ],
  )

  const startDocumentWorkflow = useCallback(async (prompt: string, requestId: string) => {
    const current = snapshotRef.current
    const conversationId = current?.selectedConversationId
    if (!current || !conversationId || switching || current.runtime.state !== 'ready' ||
      current.document.revision === 'unknown' || current.tasks.some(task => active(task.status)) ||
      (current.editTarget && current.editTarget.documentId !== current.document.documentId))
      throw new Error('请在当前文档中等待 Agent 就绪后开始。')
    const scope = keyOf(current.document.documentId, conversationId)
    if (sendPending.current.has(scope)) throw new Error('当前文档已有待发送的任务。')
    sendPending.current.set(scope, requestId)
    try {
      const reply = await invoke({ type: 'run.start', conversationId, requestId, prompt })
      if (!reply?.runId) throw new Error('没有收到排版任务启动回执。')
      return reply.runId
    } finally {
      if (sendPending.current.get(scope) === requestId) sendPending.current.delete(scope)
      cancelledRequests.current.delete(requestId)
    }
  }, [invoke, switching])

  const beginBackgroundWorkflow = useCallback(async (prompt: string, requestId: string, title: string) => {
    const current = snapshotRef.current
    const documentId = current?.document.documentId
    if (!bridge || !current || !documentId || current.runtime.state !== 'ready' ||
      current.document.revision === 'unknown' || current.tasks.some(task => active(task.status)) ||
      (current.editTarget && current.editTarget.documentId !== documentId))
      throw new Error('Agent 尚未就绪，或当前文档已有任务。')
    const created = await bridge.invoke({ type: 'conversations.create', creationKey: requestId, title, background: true })
    if (!created.ok) throw new Error(created.error.message)
    if (!created.conversationId || snapshotRef.current?.document.documentId !== documentId)
      throw new Error('文档已切换，请在目标文档重新开始。')
    const conversationId = created.conversationId
    const reply = await bridge.invoke({ type: 'run.start', conversationId, requestId, prompt, editTargetDocumentId: documentId })
    if (!reply.ok) throw new Error(reply.error.message)
    if (!reply.runId) throw new Error('没有收到任务启动回执。')
    return { conversationId, runId: reply.runId, documentId }
  }, [bridge])

  const readBackgroundWorkflow = useCallback(async (run: BackgroundDocumentWorkflow) => {
    if (!bridge || snapshotRef.current?.document.documentId !== run.documentId) return
    const reply = await bridge.invoke({ type: 'run.status', conversationId: run.conversationId, runId: run.runId })
    if (!reply.ok) throw new Error(reply.error.message)
    if (snapshotRef.current?.document.documentId === run.documentId) return reply.workflowTask
  }, [bridge])

  const stopBackgroundWorkflow = useCallback(async (run: BackgroundDocumentWorkflow) => {
    if (!bridge || snapshotRef.current?.document.documentId !== run.documentId) throw new Error('文档已切换。')
    const reply = await bridge.invoke({ type: 'run.stop', conversationId: run.conversationId, runId: run.runId })
    if (!reply.ok) throw new Error(reply.error.message)
  }, [bridge])

  const steerDocumentWorkflow = useCallback(async (runId: string, message: string) => {
    const conversationId = snapshotRef.current?.selectedConversationId
    if (!conversationId) throw new Error('当前 Agent 会话已关闭。')
    await invoke({ type: 'run.steer', conversationId, runId, message })
  }, [invoke])

  const stop = useCallback(async () => {
    const current = snapshotRef.current
    if (!current?.selectedConversationId || pendingStop.current) return
    const root = current.tasks.find((task) => !task.parentTaskId && active(task.status))
    if (root?.status === 'fencing') return
    const scope = keyOf(current.document.documentId, current.selectedConversationId)
    const inFlight = sendPending.current.get(scope)
    const pendingOptimistic = optimisticSendsRef.current.find(
      (item) => item.scope === scope && (!inFlight || item.requestId === inFlight),
    )
    const requestId = root ? undefined : inFlight ?? pendingOptimistic?.requestId
    const runId = root?.runId ?? pendingOptimistic?.runId
    if (!runId && !requestId) return

    const currentGeneration = generation.current
    const target = { runId }
    pendingStop.current = target
    setStopping(true)
    if (inFlight && (!root || inFlight.startsWith('steer-'))) {
      cancelledRequests.current.add(inFlight)
      if (lastSubmission.current?.requestId === inFlight) lastSubmission.current = undefined
    }

    if (!root) {
      sendPending.current.delete(scope)
      setOptimisticSends((previous) => previous.filter((item) => item.requestId !== requestId))
      syncActiveRun()
      tickSending((value) => value + 1)
    }
    try {
      const reply = await invoke({
        type: 'run.stop',
        conversationId: current.selectedConversationId,
        ...(runId ? { runId } : {}),
        ...(requestId ? { requestId } : {}),
      }, { apply: false })
      if (pendingStop.current === target && reply?.snapshot) applySnapshot(reply.snapshot)
      if (pendingStop.current !== target) return
      if (!root || currentGeneration !== generation.current) {
        releaseStop()
        return
      }
      pendingStopFallback.current = setTimeout(() => {
        if (pendingStop.current !== target) return
        releaseStop()
        void synchronize(true)
      }, 4500)
    } catch (error) {
      if (pendingStop.current !== target) return
      releaseStop()
      if (currentGeneration === generation.current) setBridgeNotice(messageOf(error))
    }
  }, [invoke, applySnapshot, releaseStop, syncActiveRun, synchronize])

  const stopSubtask = useCallback(
    async (subagent: SubagentTask) => {
      const current = snapshotRef.current
      const childSessionId = subagent.childSessionId || subagent.id
      const runId =
        subagent.runId ||
        current?.tasks.find((item) => item.taskId === subagent.id || item.childSessionId === childSessionId)
          ?.runId ||
        current?.tasks.find((item) => !item.parentTaskId && active(item.status))?.runId
      if (!current?.selectedConversationId || !runId || !childSessionId) return
      const currentGeneration = generation.current
      setStoppingSubtasks((prev) => new Set(prev).add(subagent.id))
      setSubtaskStopErrors((prev) => {
        if (!prev.has(subagent.id)) return prev
        const next = new Map(prev)
        next.delete(subagent.id)
        return next
      })
      try {
        await invoke({
          type: 'subtask.stop',
          conversationId: current.selectedConversationId,
          runId,
          childSessionId,
        })
      } catch (error) {
        if (currentGeneration === generation.current) {
          setSubtaskStopErrors((prev) => new Map(prev).set(subagent.id, messageOf(error)))
        }
      } finally {
        if (currentGeneration === generation.current) {
          setStoppingSubtasks((prev) => {
            if (!prev.has(subagent.id)) return prev
            const next = new Set(prev)
            next.delete(subagent.id)
            return next
          })
        }
      }
    },
    [invoke],
  )

  const loadSubtaskTranscript = useCallback(
    async (subagent: SubagentTask): Promise<AgentSubtaskTranscript> => {
      const current = snapshotRef.current
      const childSessionId = subagent.childSessionId || subagent.id
      const runId =
        subagent.runId ||
        current?.tasks.find((item) => item.taskId === subagent.id || item.childSessionId === childSessionId)
          ?.runId ||
        current?.tasks.find((item) => !item.parentTaskId)?.runId
      if (!current?.selectedConversationId || !runId || !childSessionId) {
        throw new Error('SUBTASK_UNAVAILABLE: missing run or child session identity')
      }
      const reply = await invoke({
        type: 'subtask.transcript',
        conversationId: current.selectedConversationId,
        runId,
        childSessionId,
        limit: 100,
      })
      return (
        reply?.subtaskTranscript ?? {
          childSessionId,
          messages: [],
        }
      )
    },
    [invoke],
  )

  const answerInteraction = useCallback(
    async (
      interactionId: string,
      answer: string,
      decision?: 'allow' | 'allow-task' | 'deny' | 'cancel',
    ) => {
      const current = snapshotRef.current
      const interaction = current?.interactions.find((item) => item.interactionId === interactionId)
      if (
        !current?.selectedConversationId ||
        !interaction ||
        pendingInteractions.current.has(interactionId) ||
        answeredInteractions.current.has(interactionId)
      )
        return
      if (
        !Number.isFinite(Date.parse(interaction.expiresAt)) ||
        Date.parse(interaction.expiresAt) <= Date.now()
      ) {
        setBridgeNotice('交互请求已过期')
        return
      }
      const currentGeneration = generation.current
      pendingInteractions.current.add(interactionId)
      try {
        await invoke({
          type: 'interaction.answer',
          conversationId: current.selectedConversationId,
          runId: interaction.runId,
          interactionId,
          answer,
          ...(decision ? { decision } : {}),
        })
        if (currentGeneration === generation.current)
          answeredInteractions.current.add(interactionId)
      } catch (error) {
        if (currentGeneration === generation.current) setBridgeNotice(messageOf(error))
      } finally {
        pendingInteractions.current.delete(interactionId)
      }
    },
    [invoke],
  )

  const currentScope = snapshot?.selectedConversationId
    ? keyOf(snapshot.document.documentId, snapshot.selectedConversationId)
    : undefined
  const scopeOptimisticSends = useMemo(
    () => (currentScope ? optimisticSends.filter((item) => item.scope === currentScope) : []),
    [currentScope, optimisticSends],
  )

  const projectSubagent = useCallback(
    (item: AgentRuntimeSnapshot['tasks'][number]): SubagentTask => {
      const stopPending = active(item.status) && stoppingSubtasks.has(item.taskId)
      const stopError = subtaskStopErrors.get(item.taskId)
      const subStatus: SubagentTask['status'] =
        stopPending || item.status === 'fencing'
          ? 'stopping'
          : item.status === 'completed'
            ? 'completed'
            : item.status === 'failed'
              ? 'failed'
              : item.status === 'unknown' || item.status === 'interrupted'
                ? item.status
                : item.status === 'stopped'
                  ? 'stopped'
                  : active(item.status)
                    ? 'running'
                    : 'idle'
      return {
        id: item.taskId,
        runId: item.runId,
        ...(item.parentTaskId ? { parentTaskId: item.parentTaskId } : {}),
        ...(item.childSessionId ? { childSessionId: item.childSessionId } : {}),
        name: item.title,
        ...(item.role ? { role: item.role } : {}),
        goal: item.goal ?? item.detail ?? item.title,
        ...(item.progressText ? { progressText: item.progressText } : {}),
        ...(item.error ? { error: item.error } : {}),
        ...(item.cancellable !== undefined ? { cancellable: item.cancellable } : {}),
        ...(stopPending ? { stopPending: true } : {}),
        ...(stopError ? { stopError } : {}),
        ...(item.startedAt ? { startedAt: item.startedAt } : {}),
        ...(item.endedAt ? { endedAt: item.endedAt } : {}),
        ...(item.activeTurnStartedAt ? { activeTurnStartedAt: item.activeTurnStartedAt } : {}),
        ...(item.lastTurnCompleted !== undefined ? { lastTurnCompleted: item.lastTurnCompleted } : {}),
        ...(item.finalSummary ? { finalSummary: item.finalSummary } : {}),
        ...(item.tokenUsage ? { tokenUsage: item.tokenUsage } : {}),
        ...(item.toolCalls ? { toolCalls: item.toolCalls } : {}),
        status: subStatus,
      }
    },
    [stoppingSubtasks, subtaskStopErrors],
  )

  const allSubagents = useMemo<SubagentTask[]>(() => {
    if (!snapshot) return []
    return snapshot.tasks
      .filter((item) => Boolean(item.childSessionId || (item.parentTaskId && item.parentTaskId !== item.taskId)))
      .map(projectSubagent)
  }, [snapshot, projectSubagent])

  const task = useMemo<TaskCardState | null>(() => {
    if (!snapshot) return null
    const roots = snapshot.tasks.filter((item) => !item.parentTaskId)
    const activeRoot = roots.find((item) => active(item.status))
    if (!activeRoot && scopeOptimisticSends.length > 0) {
      const lang = options.lang ?? normalizeLang(document.documentElement.lang || 'zh')
      return {
        goal: tV3Panel(lang, 'agentPendingGoal'),
        currentStep: tV3Panel(lang, 'agentPendingSend'),
        status: 'running',
        subagents: [],
      }
    }
    const root = activeRoot ?? roots.at(-1)
    if (!root) return null
    const descendantIds = new Set([root.taskId])
    let changed = true
    while (changed) {
      changed = false
      for (const item of snapshot.tasks)
        if (
          item.parentTaskId &&
          descendantIds.has(item.parentTaskId) &&
          !descendantIds.has(item.taskId)
        ) {
          descendantIds.add(item.taskId)
          changed = true
        }
    }
    const taskStatus = statusOf(root, stopping)
    const phaseLabel = root.runtimePhase && taskStatus === 'running'
      ? tV3Panel(options.lang ?? normalizeLang(document.documentElement.lang || 'zh'), ({
          preparing: 'agentPreparing', waiting: 'agentWaitingModel', generating: 'agentGenerating',
          retrying: 'agentRetrying', verifying: 'agentVerifying',
        } as const)[root.runtimePhase])
      : undefined
    const isSlides = snapshot.document.kind === 'slides'
    const failureNotice = isSlides && ['failed', 'partial', 'blocked', 'interrupted', 'unknown'].includes(taskStatus)
      ? root.error?.trim() || root.detail?.trim()
      : undefined
    const visualReviewFailed = isSlides && root.quality?.failed?.includes('visual-review') ? true : undefined
    const visualReviewed = visualReviewFailed ? true : !isSlides ? undefined : root.quality?.notRun.includes('visual-review')
      ? false
      : root.quality?.checked.includes('visual-review') ? true : undefined
    return {
      goal: root.title,
      currentStep: activeRoot && root.wordReview
        ? `已复核页面 ${root.wordReview.reviewed}/${root.wordReview.total}` : phaseLabel ?? root.detail,
      undoRunId: !activeRoot && root.wordFormatMutated ? root.runId : undefined,
      documentResult: root.wordChatTemplateDraft ? options.renderWordTemplateResult?.(root.wordChatTemplateDraft) : undefined,
      status: taskStatus,
      subagents: snapshot.tasks
        .filter((item) => item.taskId !== root.taskId && descendantIds.has(item.taskId))
        .map(projectSubagent),
      usage: snapshot.usage?.filter((item) => item.runId === root.runId),
      artifactState: root.artifactState,
      quality: root.quality,
      missingDataNotice: failureNotice,
      visualReviewed,
      visualReviewFailed,
      visualReviewNotice: visualReviewFailed
        ? '部分页面未通过视觉检查，请修复并复核。'
        : visualReviewed === false ? '视觉检查未完成，请核对最终页面。' : undefined,
      savedRevision: root.savedRevision,
      stillDirty: root.stillDirty,
      receiptId: root.receiptIds[0],
    }
  }, [snapshot, stopping, scopeOptimisticSends.length, projectSubagent, options.renderWordTemplateResult, options.lang])

  const messageSnapshot = useMemo(() =>
    snapshot && olderHistory
      ? {
          ...snapshot,
          messages: [
            ...new Map(
              [...olderHistory.messages, ...snapshot.messages].map((item) => [
                item.messageId,
                item,
              ]),
            ).values(),
          ],
        }
      : snapshot, [snapshot, olderHistory])
  const messageConversationId = snapshot?.selectedConversationId ?? ''
  const argumentStreams = useMemo(() => streams.arguments(), [streams, snapshot, streamTick])
  const serverMessages = useMemo(() => messageSnapshot
    ? projectMessages(
        streams.messages(messageSnapshot),
        messageConversationId,
        argumentStreams,
      )
    : [], [streams, messageSnapshot, messageConversationId, argumentStreams, textTick])
  const { pendingOptimisticMessages, pendingFiles } = useMemo(() => {
    if (!scopeOptimisticSends.length || !snapshot) return noPendingContent
    const pendingOptimisticMessages: AgentMessageProjection[] = []
    const pendingFiles = new Map<string, string>()
    const users = snapshot.messages.filter(item => item.role === 'user')
    const matched = new Set<string>()
    for (const item of scopeOptimisticSends) {
      if (item.runId && snapshot.tasks.some(
        (task) => !task.parentTaskId && task.runId === item.runId && !active(task.status),
      )) continue
      // A steer shares its parent's run ID. Never bind it to the original
      // prompt, or assume that a paginated message window grows on admission.
      const confirmed = users.find((msg) => {
        if (item.baseUsers.has(msg.messageId) || matched.has(msg.messageId)) return false
        if (item.runId && msg.runId && msg.runId !== item.runId) return false
        return msg.text === item.text ||
          (!!item.runId && msg.runId === item.runId && !item.requestId.startsWith('steer-'))
      })
      if (confirmed) matched.add(confirmed.messageId)
      const messageId = confirmed?.messageId ?? `optimistic:${item.requestId}`
      if (!confirmed) {
        pendingOptimisticMessages.push({
          messageId, role: 'user', text: item.text, completed: true,
          ...(item.scopeQuote ? { scopeQuote: item.scopeQuote } : {}),
        })
      }
      // Admission and attachment binding arrive in separate snapshots on a cold start.
      if (!item.attachmentIds.length) continue
      if (confirmed && !snapshot.tasks.some(t => t.runId === confirmed.runId && active(t.status))) continue
      for (const id of item.attachmentIds) {
        const file = snapshot.references?.find(ref => ref.referenceId === id)
        if (file?.status === 'active' && (!confirmed || !file.attachment?.runId))
          pendingFiles.set(id, messageId)
      }
    }
    return { pendingOptimisticMessages, pendingFiles }
  }, [snapshot, scopeOptimisticSends])

  useEffect(() => {
    if (!currentScope || !scopeOptimisticSends.length || pendingOptimisticMessages.length || pendingFiles.size) return
    setOptimisticSends(previous => previous.filter(item => item.scope !== currentScope))
  }, [currentScope, scopeOptimisticSends.length, pendingOptimisticMessages.length, pendingFiles.size])

  const messages = useMemo(() => pendingOptimisticMessages.length
    ? [...serverMessages, ...projectMessages(pendingOptimisticMessages, messageConversationId)]
    : serverMessages, [serverMessages, pendingOptimisticMessages, messageConversationId])

  const exportConversation = useCallback(
    async (conversationId: string, format: 'markdown' | 'json') => {
      const reply = await action({
        type: 'conversations.export',
        conversationId,
        format,
        includeToolDetails: false,
      })
      if (!reply || reply.exportText === undefined) return
      try {
        const url = URL.createObjectURL(
          new Blob([reply.exportText], {
            type: format === 'json' ? 'application/json' : 'text/markdown;charset=utf-8',
          }),
        )
        const link = document.createElement('a')
        link.href = url
        link.download = 'conversation.' + (format === 'json' ? 'json' : 'md')
        link.click()
        URL.revokeObjectURL(url)
        setBridgeNotice('会话导出完成')
      } catch (error) {
        setBridgeNotice(messageOf(error))
      }
    },
    [action],
  )

  const readLegacy = useCallback(
    async (resourceId: string, cursor?: string) => {
      const current = snapshotRef.current
      if (!current?.selectedConversationId) return
      legacySelection.current = resourceId
      const reply = await action({
        type: 'legacy.read',
        conversationId: current.selectedConversationId,
        resourceId,
        ...(cursor ? { cursor } : {}),
      })
      if (reply?.legacyPage && legacySelection.current === resourceId) {
        setLegacyTitle(
          current.legacyHistories?.find((item) => item.resourceId === resourceId)?.title ??
            '旧会话',
        )
        setLegacyPage((previous) =>
          cursor && previous?.resourceId === resourceId
            ? { ...reply.legacyPage!, records: [...previous.records, ...reply.legacyPage!.records] }
            : reply.legacyPage,
        )
      }
    },
    [action],
  )

  const branchFromMessage = useCallback(
    (messageId: string, excerpt: string) => {
      const current = snapshotRef.current
      if (!current?.selectedConversationId || switching) return
      const cleaned = excerpt.replace(/\s+/g, ' ').trim()
      const title = cleaned ? `${cleaned.slice(0, 16)}${cleaned.length > 16 ? '…' : ''} · 分支` : '新分支会话'
      void changeConversation({
        type: 'conversations.branch',
        conversationId: current.selectedConversationId,
        throughMessageId: messageId,
        creationKey: id(),
        title,
      })
    },
    [changeConversation, switching],
  )

  const activeConversation = snapshot?.conversations.find(
    (item) => item.conversationId === snapshot.selectedConversationId,
  )

  const loadReferenceImage = useCallback(async (referenceId: string) => {
    const conversationId = snapshotRef.current?.selectedConversationId
    if (!conversationId) return
    const reply = await invoke({ type: 'resources.preview', conversationId, referenceId }, { apply: false })
    if (snapshotRef.current?.selectedConversationId === conversationId)
      return reply?.resourcePreview?.dataUrl
  }, [invoke])
  const references = useMemo<AiV3PanelProps['references']>(() =>
    snapshot?.references?.map((reference) => ({
      ...reference,
      pendingMessageId: pendingFiles.get(reference.referenceId),
      sourceKind:
        reference.kind === 'conversation-excerpt'
          ? 'conversation-excerpt'
          : reference.kind === 'shared-preference'
            ? 'shared-preference'
            : 'document-snapshot',
      canRead: reference.status === 'active',
      canWrite: false,
    })), [snapshot?.references, pendingFiles])
  const openingReference = useRef<string | undefined>(undefined)
  const onViewReference = useCallback<NonNullable<AiV3PanelProps['onViewReference']>>((referenceId, imageUrl) => {
    const current = snapshotRef.current
    const conversationId = current?.selectedConversationId
    if (!conversationId || openingReference.current === referenceId) return
    const ref = current.references?.find(item => item.referenceId === referenceId)
    if (ref && ref.status !== 'active') return
    if (ref?.attachment?.image && imageUrl) {
      openingReference.current = undefined
      setResourcePreview({ referenceId, title: ref.attachment.name, dataUrl: imageUrl, mime: imageUrl.slice(5, imageUrl.indexOf(';')) })
      return
    }
    openingReference.current = referenceId
    const type = ref?.attachment && !ref.attachment.image ? 'resources.open' : 'resources.preview'
    void action({ type, conversationId, referenceId }).then(reply => {
      if (openingReference.current !== referenceId) return
      openingReference.current = undefined
      if (reply?.resourcePreview && (!ref || snapshotRef.current?.references?.some(item =>
        item.referenceId === referenceId && item.status === 'active'))) setResourcePreview(reply.resourcePreview)
    })
  }, [action])
  const onRemoveReference = useCallback<NonNullable<AiV3PanelProps['onRemoveReference']>>((referenceId) => {
      const conversationId = snapshotRef.current?.selectedConversationId
      if (conversationId)
        void action({ type: 'references.revoke', conversationId, referenceId }).then((reply) => {
          if (reply && resourcePreview?.referenceId === referenceId) setResourcePreview(undefined)
        })
    }, [action, resourcePreview])
  const onUndoLastAction = useMemo<AiV3PanelProps['onUndoLastAction']>(() => task?.undoRunId && options.undoDocumentRun && !undoneDocumentRuns.has(task.undoRunId)
      ? () => {
        const runId = task.undoRunId!
        if (options.undoDocumentRun?.(runId)) setUndoneDocumentRuns(previous => new Set([...previous, runId]))
      }
      : options.onUndo, [task?.undoRunId, options.undoDocumentRun, options.onUndo, undoneDocumentRuns])
  const onListTools = useCallback<NonNullable<AiV3PanelProps['onListTools']>>(async () => {
      const conversationId = snapshotRef.current?.selectedConversationId
      if (!conversationId) return []
      const reply = await invoke({ type: 'tools.list', conversationId }, { apply: false })
      return reply?.toolPalette ?? []
    }, [invoke, currentScope])
  const navs = useMemo<AiV3PanelProps['navs']>(() => snapshot?.projectWorkspaceId && snapshot.selectedConversationId
      ? [...(options.navs ?? []), { scheme: projectCitationScheme, onNavigate: (href: string) => {
        let sourceKey: string
        try { sourceKey = decodeURIComponent(href.slice(projectCitationScheme.length)) } catch { return }
        void action({ type: 'workspace.openSource', projectWorkspaceId: snapshot.projectWorkspaceId!,
          conversationId: snapshot.selectedConversationId!, sourceKey })
      } }] : options.navs, [snapshot?.projectWorkspaceId, snapshot?.selectedConversationId, options.navs, action])
  const importing = !!currentScope && imports.current.has(currentScope)
  async function attach(command: Extract<AgentUiCommand, { type: 'resources.import' | 'resources.pick' }>) {
    if (!currentScope || command.conversationId !== selected.current.conversationId ||
        snapshot?.document.documentId !== selected.current.documentId) return
    const pending = imports.current
    pending.set(currentScope, (pending.get(currentScope) ?? 0) + 1)
    tickSending(n => n + 1)
    setBridgeNotice(undefined)
    try {
      await action(command)
    } finally {
      const count = pending.get(currentScope)! - 1
      if (count) pending.set(currentScope, count)
      else pending.delete(currentScope)
      tickSending(n => n + 1)
    }
  }
  const panelProps: AiV3PanelProps = {
    document: snapshot
      ? { ...snapshot.document }
      : { documentId: '', kind: 'docs', title: '正在加载文档' },
    ...(options.lang ? { lang: options.lang } : {}),
    conversations: (conversationPage?.items ?? snapshot?.conversations ?? []).map((item) => ({
      ...item,
      documentId: snapshot?.document.documentId ?? '',
    })),
    onOpenProjectSource: snapshot?.projectWorkspaceId && snapshot.selectedConversationId
      ? file => { void action({ type: 'workspace.openSource', projectWorkspaceId: snapshot.projectWorkspaceId!,
          conversationId: snapshot.selectedConversationId!, sourceKey: workspaceFactSourceKey(file) }) } : undefined,
    activeConversationId: snapshot?.selectedConversationId ?? '',
    onSelectConversation: selectConversation,
    onCreateConversation: () =>
      changeConversation({ type: 'conversations.create', creationKey: id(), title: '新会话' }),
    workspaceNavigation: snapshot?.workspaces ? {
      workspaces: snapshot.workspaces,
      projectWorkspaceId: snapshot.projectWorkspaceId,
      view: snapshot.conversationView ?? 'document',
      pending: switching,
      onSelect: selectWorkspaceView,
      onCreate: () => void changeConversation({ type: 'workspace.create' }),
      onPickSourcePaths: async projectWorkspaceId => {
        const reply = await action({ type: 'workspace.pickSources', projectWorkspaceId })
        return reply?.selectedSourcePaths ?? []
      },
      onCreateSourceChat: (projectWorkspaceId, sourcePaths, title) =>
        changeConversation({ type: 'conversations.create', creationKey: id(), title, projectWorkspaceId, sourcePaths }),
      onSaveBrief: (projectWorkspaceId, brief, previous) => void action({ type: 'workspace.brief', projectWorkspaceId, brief, previous }),
      onStyle: command => void action(command),
      factSources: snapshot.tasks.flatMap(task => (task.projectFiles ?? []).filter(file => !file.saved)),
      onFact: command => void action(command),
      onReview: command => {
        if (snapshot.selectedConversationId && snapshot.projectWorkspaceId)
          void action({ type: 'workspace.review', projectWorkspaceId: snapshot.projectWorkspaceId, conversationId: snapshot.selectedConversationId, ...command })
      },
      onRelink: (projectWorkspaceId) => void changeConversation({ type: 'workspace.relink', projectWorkspaceId }),
      onClaimPendingConversation: (projectWorkspaceId, pendingConversationId) => void changeConversation({
        type: 'workspace.claimPendingConversation', projectWorkspaceId, pendingConversationId,
      }),
      ...(activeConversation && !activeConversation.projectWorkspaceId ? {
        onAttachConversation: (projectWorkspaceId: string) => void changeConversation({
          type: 'workspace.attachConversation',
          conversationId: activeConversation.conversationId,
          projectWorkspaceId,
        }),
      } : {}),
    } : undefined,
    editTarget: snapshot?.workspaces ? snapshot.editTarget ?? null : snapshot?.editTarget,
    activeEditTarget: snapshot?.activeEditTarget,
    onRenameConversation: (conversationId, title) =>
      action({ type: 'conversations.rename', conversationId, title }),
    onArchiveConversation: (conversationId, archived) =>
      changeConversation({ type: 'conversations.archive', conversationId, archived }),
    onExportConversation: exportConversation,
    onDeleteConversation: (conversationId) =>
      changeConversation({ type: 'conversations.delete', conversationId, confirmed: true }),
    scopeQuote: options.scopeQuote && visibleSelectionQuote ? { ...options.scopeQuote, ...visibleSelectionQuote } : undefined,
    quotedMessage,
    onQuoteMessage: setQuotedMessage,
    onDismissQuotedMessage: () => setQuotedMessage(undefined),

    onBranchFromMessage: branchFromMessage,
    references,
    onRemoveReference,
    onViewReference,
    onLoadReferenceImage: loadReferenceImage,
    messages,
    task,
    runUsage: snapshot?.usage,
    allSubagents,
    onStopTask: stop,
    onStopSubtask: stopSubtask,
    onLoadSubtaskTranscript: loadSubtaskTranscript,
    onUndoLastAction,
    skillsCatalog: (skillPage?.items ?? snapshot?.skills ?? []).map((skill) => ({
      ...skill,
      source: 'runtime',
    })),
    onSearchConversations: queryConversations,
    onSearchSkills: (query) => {
      void querySkills(query)
    },
    attachedSkillIds,
    onToggleSkill: (skillId) =>
      setAttachedSkillIds((previous) =>
        previous.includes(skillId)
          ? previous.filter((item) => item !== skillId)
          : [...previous, skillId],
      ),
    composerPrompt,
    onComposerPromptChange: rememberDraft,
    onSend: send,
    busy: Boolean(snapshot?.tasks.some((item) => active(item.status))) || stopping || scopeOptimisticSends.length > 0,
    importing,
    canSend:
      !importing && Boolean(
        bridge &&
        snapshot?.selectedConversationId &&
        snapshot.runtime.state === 'ready' &&
        snapshot.document.revision !== 'unknown',
      ) &&
      !sendPending.current.has(
        keyOf(snapshot?.document.documentId ?? '', snapshot?.selectedConversationId),
      ) &&
      !stopping &&
      task?.status !== 'stopping' &&
      !switching,
    bridgeStatus,
    bridgeNotice: bridgeNotice ??
      (snapshot && snapshot.runtime.state !== 'ready' ? snapshot.runtime.detail : undefined) ??
      snapshot?.document.authorityError?.message,
    commandMode: snapshot?.commandMode,
    onChangeCommandMode: (mode: 'ask' | 'auto' | 'full') => {

      const seq = ++commandModeSeqRef.current
      const fallbackMode = confirmedCommandModeRef.current ?? snapshotRef.current?.commandMode
      if (snapshotRef.current) {
        snapshotRef.current = { ...snapshotRef.current, commandMode: mode }
      }
      setSnapshot((prev) => (prev ? { ...prev, commandMode: mode } : prev))
      void action({ type: 'settings.commandMode', commandMode: mode }).then((reply) => {
        if (reply || commandModeSeqRef.current !== seq) return
        if (fallbackMode !== undefined) {
          if (snapshotRef.current) {
            snapshotRef.current = { ...snapshotRef.current, commandMode: fallbackMode }
          }
          setSnapshot((prev) => (prev ? { ...prev, commandMode: fallbackMode } : prev))
        }
        void synchronize(true)
      })
    },
    onImportAttachments: sourceRestricted || switching ? undefined : async files => {
      const conversationId = snapshot?.selectedConversationId
      if (conversationId) await attach({ type: 'resources.import', conversationId, files })
    },
    onPickAttachments: sourceRestricted || switching ? undefined : () => {
      const conversationId = snapshot?.selectedConversationId
      if (conversationId) void attach({ type: 'resources.pick', conversationId })
    },
    onPickDirectory: sourceRestricted || switching ? undefined : () => {
      const conversationId = snapshot?.selectedConversationId
      if (conversationId) void attach({ type: 'resources.pick', conversationId, selection: 'directory' })
    },
    onListTools,
    open: options.open ?? true,
    hideRail: options.hideRail ?? false,
    onCollapse: options.onCollapse,
    onExpand: options.onExpand,
    className: options.className,
    onOpenModelSettings: options.onOpenModelSettings,
    renderModelPicker: options.renderModelPicker,
    navs,
    onExtensionsChanged: () => {
      void querySkills(catalogFilters.current.skillQuery)
      void synchronize(true)
    },
  }

  useEffect(() => onExtensionChanges(() => { void querySkills(catalogFilters.current.skillQuery); void synchronize(true) }), [querySkills, synchronize])
  const autoRunKey = useRef<string | undefined>(undefined)
  const notifiedRuns = useRef(new Set<string>())
  useEffect(() => {
    for (const item of snapshot?.tasks ?? []) {
      if (!item.parentTaskId && active(item.status)) observedActiveRuns.current.add(item.runId)
      if (
        !item.parentTaskId &&
        !active(item.status) &&
        observedActiveRuns.current.has(item.runId) &&
        item.receiptIds.length &&
        !notifiedRuns.current.has(item.runId)
      ) {
        notifiedRuns.current.add(item.runId)
        try {
          options.onRunDone?.()
        } catch (error) {
          setBridgeNotice(messageOf(error))
        }
      }
    }
    while (notifiedRuns.current.size > 64)
      notifiedRuns.current.delete(notifiedRuns.current.values().next().value!)
  }, [snapshot, options.onRunDone])
  useEffect(() => {
    const text = options.presetPrompt ?? options.initialPrompt
    if (
      !options.autoRun ||
      importing ||
      !text ||
      !snapshot?.selectedConversationId ||
      snapshot.runtime.state !== 'ready' ||
      snapshot.document.revision === 'unknown'
    )
      return
    const key = snapshot.document.documentId + ':' + (options.presetKey ?? text)
    if (autoRunKey.current === key) return
    autoRunKey.current = key
    void send(text)
  }, [
    options.autoRun,
    options.presetPrompt,
    options.presetKey,
    options.initialPrompt,
    importing,
    snapshot,
    send,
  ])
  useEffect(() => {
    if (!options.presetPrompt) return
    const presetToken = `${options.presetKey ?? ''}::${options.presetPrompt}`
    if (appliedPresetIdRef.current === presetToken) return

    if (!options.autoRun || (snapshot && snapshot.runtime.state !== 'ready')) {
      appliedPresetIdRef.current = presetToken
      rememberDraft(options.presetPrompt)
    }
  }, [
    options.presetKey,
    options.presetPrompt,
    options.autoRun,
    snapshot?.runtime.state,
    rememberDraft,
  ])

  const reportedReviewsRef = useRef(new Set<string>())
  useEffect(() => {
    if (typeof window === 'undefined' || !bridge) return
    const onAiChange = (event: Event) => {
      const detail = (event as CustomEvent<AiChangeEventDetail>).detail
      if (!detail) return
      if (detail.phase !== 'settling' && detail.phase !== 'idle') return
      if (detail.reason !== 'keep' && detail.reason !== 'revert') return
      const current = snapshotRef.current
      const conversationId = current?.selectedConversationId ?? selected.current.conversationId
      if (!conversationId) return

      const decision = detail.reason === 'keep' ? 'accept' : 'revert'
      const dedupeKey = detail.reviewId
        ? `${conversationId}:${detail.reviewId}:${decision}`
        : detail.callId
          ? `${conversationId}:${detail.callId}:${decision}`
          : `${conversationId}:${decision}:${detail.at}`
      if (reportedReviewsRef.current.has(dedupeKey)) return
      reportedReviewsRef.current.add(dedupeKey)
      while (reportedReviewsRef.current.size > 128) {
        reportedReviewsRef.current.delete(reportedReviewsRef.current.values().next().value!)
      }

      let resolvedRunId = detail.runId
      if (!resolvedRunId && detail.callId && current) {
        const msgWithCall = current.messages.find(
          (m) =>
            m.toolCallId === detail.callId ||
            m.toolCalls?.some((c) => c.toolCallId === detail.callId),
        )
        resolvedRunId = msgWithCall?.runId
      }
      if (!resolvedRunId && current) {
        resolvedRunId = current.tasks.filter((t) => !t.parentTaskId).at(-1)?.runId
      }

      const operationId = detail.operationId ?? detail.callId
      const summary =
        detail.summary ??
        (detail.replace
          ? decision === 'revert'
            ? 'Reverted AI rewrite'
            : 'Accepted AI rewrite'
          : decision === 'revert'
            ? 'Reverted AI insertion'
            : 'Accepted AI insertion')

      void action({
        type: 'review.decision',
        conversationId,
        ...(resolvedRunId ? { runId: resolvedRunId } : {}),
        decision,
        ...(operationId ? { operationId } : {}),
        ...(summary ? { summary } : {}),
      })
    }
    window.addEventListener(AI_CHANGE_EVENT, onAiChange)
    return () => {
      window.removeEventListener(AI_CHANGE_EVENT, onAiChange)
    }
  }, [bridge, action])

  const argumentStreamsCallbackRef = useRef(options.onToolArgumentStreams)
  argumentStreamsCallbackRef.current = options.onToolArgumentStreams
  useEffect(() => {
    argumentStreamsCallbackRef.current?.(argumentStreams, snapshot)
  }, [argumentStreams, snapshot])

  return {
    snapshot,
    startDocumentWorkflow,
    beginBackgroundWorkflow,
    readBackgroundWorkflow,
    stopBackgroundWorkflow,
    steerDocumentWorkflow,
    argumentStreams,
    panelProps,
    answerInteraction,
    refresh: () => synchronize(true),
    action,
    legacyPage,
    legacyTitle,
    readLegacy,
    closeLegacy: () => {
      legacySelection.current = undefined
      setLegacyPage(undefined)
    },
    resourcePreview,
    closeResourcePreview: () => setResourcePreview(undefined),
    nextHistoryCursor: olderHistory ? olderHistory.next : snapshot?.nextHistoryCursor,
    nextConversationCursor: conversationPage
      ? conversationPage.next
      : snapshot?.nextConversationCursor,
    nextSkillOffset: skillPage ? skillPage.next : snapshot?.nextSkillOffset,
    loadMoreHistory,
    loadMoreConversations: () => {
      const cursor = conversationPage ? conversationPage.next : snapshot?.nextConversationCursor
      if (cursor)
        void queryConversations(
          catalogFilters.current.conversationQuery,
          catalogFilters.current.includeArchived,
          cursor,
        )
    },
    loadMoreSkills: () => {
      const offset = skillPage ? skillPage.next : snapshot?.nextSkillOffset
      if (offset !== undefined) void querySkills(catalogFilters.current.skillQuery, offset)
    },
  }
}
