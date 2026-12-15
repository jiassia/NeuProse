import React, { useState, useRef, useLayoutEffect, useMemo, useEffect } from 'react'
import { AgentMark } from './AgentMark'
import { ArrowDown } from 'lucide-react'
import type { Lang } from '@neuprose/i18n'
import type { AgentUsageProjection } from '../../../../packages/agent-runtime/src/ui-contracts'
import type {
  AiV3Message,
  DocumentKind,
  SubagentTask,
  TaskCardState,
  TaskStatus,
} from './types'
import { Markdown, type MarkdownNav } from '../Markdown'
import { aggregateUsage } from './usage-projection'
import { TurnUsagePopover } from './TurnUsagePopover'
import { ActivityRing, PanelIcon, type PanelIconName } from './panel-icons'
import { AiV3ProcessGroup, type AiV3ProcessGroupProps } from './AiV3ProcessGroup'
import { AiV3SubagentGroup } from './AiV3SubagentGroup'
import { resolveToolPhase } from './AiV3ToolCallRow'
import { formatSavedRevision, groupConversationTurns } from './turn-grouping'
import { AiV3TodoChecklist } from './AiV3TodoChecklist'
import { tV3Panel } from './i18n/strings-panel'
import { latestTodoChecklist } from './todo-checklist'

type StatusTone = 'neutral' | 'running' | 'warning' | 'success' | 'error'
const TURN_STATUS_META: Record<TaskStatus, { readonly label: Parameters<typeof tV3Panel>[1]; readonly tone: StatusTone }> = {
  idle: { label: 'agentStateIdle', tone: 'neutral' },
  running: { label: 'agentStateRunning', tone: 'running' },
  stopping: { label: 'agentStateStopping', tone: 'warning' },
  stopped: { label: 'agentStateStopped', tone: 'neutral' },
  completed: { label: 'agentStateCompleted', tone: 'success' },
  partial: { label: 'agentStatePartial', tone: 'warning' },
  ready: { label: 'agentStateReady', tone: 'success' },
  saved: { label: 'agentStateSaved', tone: 'success' },
  blocked: { label: 'agentStateBlocked', tone: 'error' },
  failed: { label: 'agentStateFailed', tone: 'error' },
  interrupted: { label: 'agentStateInterrupted', tone: 'error' },
  unknown: { label: 'agentStateUnknown', tone: 'warning' },
}

const TONE_ICON: Record<StatusTone, PanelIconName | null> = {
  neutral: 'stop-circle',
  running: null,
  warning: 'exclaim-circle',
  success: 'check-circle',
  error: 'exclaim-circle',
}

// Runtime deltas are already frame-batched. Keep the same Markdown tree through settlement.
const MessageMarkdown = React.memo(Markdown)

// Projection rebuilds tool records even when only the assistant text changed.
function sameFields<T extends object>(a: T, b: T): boolean {
  if (a === b) return true
  const keys = Object.keys(a) as (keyof T)[]
  return keys.length === Object.keys(b).length && keys.every(key =>
    Object.prototype.hasOwnProperty.call(b, key) && Object.is(a[key], b[key]))
}

const ProcessGroup = React.memo(AiV3ProcessGroup, (a: AiV3ProcessGroupProps, b: AiV3ProcessGroupProps) => {
  const { tools: left, ...previous } = a
  const { tools: right, ...next } = b
  return sameFields(previous, next) && left.length === right.length &&
    left.every((tool, index) => sameFields(tool, right[index]!))
})

const emptySubagents: readonly SubagentTask[] = []
function byRun<T extends { readonly runId?: string | undefined }>(items: readonly T[]) {
  const groups = new Map<string, T[]>()
  for (const item of items) {
    if (!item.runId) continue
    const group = groups.get(item.runId) ?? []
    group.push(item)
    groups.set(item.runId, group)
  }
  return groups
}

export interface AiV3MessageListProps {
  readonly runUsage?: readonly AgentUsageProjection[] | undefined
  readonly renderAttachments?: (messageId: string) => React.ReactNode
  readonly documentId?: string | undefined
  readonly documentKind?: DocumentKind | 'workspace' | undefined
  readonly conversationId?: string | undefined
  readonly lang?: Lang | undefined
  readonly messages: readonly AiV3Message[]
  readonly conversationExtra?: React.ReactNode | undefined
  readonly task?: TaskCardState | undefined
  readonly allSubagents?: readonly SubagentTask[] | undefined
  readonly navs?: readonly MarkdownNav[] | undefined
  readonly onUndo?: (() => void) | undefined
  readonly onStopTask?: (() => void) | undefined
  readonly onStopSubtask?: ((subagent: SubagentTask) => Promise<void> | void) | undefined
  readonly onOpenTranscript?: ((subagent: SubagentTask) => void) | undefined
  readonly onOpenFile?: ((filePath: string) => void) | undefined
  // 分支对话暂不展示，保留回调接口。
  readonly onBranchFromMessage?: ((messageId: string, excerpt: string) => void) | undefined
}

const scrollPositions = new Map<string, number>()
function rememberPosition(scope: string, top: number) {
  scrollPositions.delete(scope)
  scrollPositions.set(scope, top)
  while (scrollPositions.size > 128) scrollPositions.delete(scrollPositions.keys().next().value!)
}
interface ScrollState {
  scope: string
  top: number
  height: number
  viewportHeight: number
  nearBottom: boolean
  firstId?: string | undefined
  lastUserId?: string | undefined
}
const bottomDistance = 48

function ActionButton({
  icon,
  label,
  doneLabel,
  done,
  onClick,
}: {
  readonly icon: PanelIconName
  readonly label: string
  readonly doneLabel?: string
  readonly done?: boolean
  readonly onClick: () => void
}) {
  const shown = done && doneLabel ? doneLabel : label
  return (
    <button
      type="button"
      className={`ai-v3-msg-action-btn asp-action${done ? ' is-done' : ''}`}
      aria-label={shown}
      title={shown}
      onClick={onClick}
    >
      <PanelIcon name={done ? 'check' : icon} size={15} />
    </button>
  )
}

function TurnOutcome({
  lang,
  task,
  onUndo,
  documentKind,
}: {
  readonly lang: Lang
  readonly task: TaskCardState
  readonly onUndo?: (() => void) | undefined
  readonly documentKind: DocumentKind | 'workspace'
}) {
  const notices: { tone: 'warning' | 'danger' | 'info'; text: string }[] = []
  if (task.status === 'stopping')
    notices.push({ tone: 'warning', text: task.stoppingNotice || tV3Panel(lang, 'agentSafeStop') })
  if ((task.status === 'partial' || task.status === 'failed' ||
    (documentKind === 'slides' && ['blocked', 'interrupted', 'unknown'].includes(task.status))) && task.missingDataNotice)
    notices.push({ tone: task.status === 'failed' ? 'danger' : 'warning', text: task.missingDataNotice })
  if ((task.visualReviewFailed || task.visualReviewed === false) && task.visualReviewNotice)
    notices.push({ tone: task.visualReviewFailed ? 'warning' : 'info', text: task.visualReviewNotice })
  if (task.stillDirty) notices.push({ tone: 'warning', text: tV3Panel(lang, 'agentDirty') })
  const quality = documentKind !== 'slides' && task.quality &&
    (task.quality.checked.length > 0 || task.quality.notRun.length > 0) ? task.quality : undefined
  const saved = task.status === 'saved' && task.savedRevision
  const impacts = task.impacts ?? []
  const canUndoRun = Boolean(task.undoRunId && onUndo)
  if (!notices.length && !quality && !saved && impacts.length === 0 && !canUndoRun && !task.documentResult) return null

  return (
    <div className="ai-turn-extras asp-outcome">
      {task.documentResult}
      {notices.map((n, i) => (
        <div key={i} className={`ai-turn-inline-notice asp-notice ${n.tone}`}>
          <PanelIcon name={n.tone === 'info' ? 'eye' : 'exclaim-circle'} size={15} />
          <span>{n.text}</span>
        </div>
      ))}
      {(impacts.length > 0 || saved || quality || canUndoRun) && (
        <div className="ai-turn-impact-box asp-outcome-card">
          {(impacts.length > 0 || canUndoRun) && (
            <div className="asp-outcome-head">
              <span className="asp-outcome-title">{impacts.length ? tV3Panel(lang, 'agentChanged', { count: impacts.length }) : tV3Panel(lang, 'agentEdited')}</span>
              {onUndo && (
                <button type="button" className="ai-v3-btn-undo asp-text-btn" onClick={onUndo}>
                  <PanelIcon name="undo" size={14} />
                  <span>{tV3Panel(lang, 'agentUndo')}</span>
                </button>
              )}
            </div>
          )}
          {impacts.length > 0 && (
            <ul className="ai-v3-impact-list asp-outcome-list">
              {impacts.map((imp, idx) => (
                <li key={idx}>
                  <span className="asp-outcome-target">{imp.target}</span>
                  <span>{imp.summary}</span>
                </li>
              ))}
            </ul>
          )}
          {saved && (
            <div className="ai-turn-chip success asp-outcome-line">
              <PanelIcon name="check-circle" size={14} />
              <span>
                {tV3Panel(lang, 'agentRevision', {
                  revision: formatSavedRevision(task.savedRevision!) + (task.savedTime ? ' · ' + task.savedTime : ''),
                })}
              </span>
            </div>
          )}
          {quality && quality.checked.length > 0 && (
            <div className="ai-turn-chip success asp-outcome-line">
              <PanelIcon name="check" size={14} />
              <span>{tV3Panel(lang, 'agentChecked', { items: quality.checked.join(lang === 'en' ? ', ' : '、') })}</span>
            </div>
          )}
          {quality && quality.notRun.length > 0 && (
            <div className="ai-turn-chip muted asp-outcome-line is-muted">
              <PanelIcon name="exclaim-circle" size={14} />
              <span>{tV3Panel(lang, 'agentUnchecked', { items: quality.notRun.join(lang === 'en' ? ', ' : '、') })}</span>
            </div>
          )}
        </div>
      )}
    </div>
  )
}

function RunningWaitLine({ label }: { readonly label: string }): React.JSX.Element {
  const [elapsedSec, setElapsedSec] = useState(0)
  useEffect(() => {
    const startedAt = Date.now()
    setElapsedSec(0)
    const timer = window.setInterval(() => setElapsedSec(Math.floor((Date.now() - startedAt) / 1000)), 1000)
    return () => window.clearInterval(timer)
  }, [])
  return (
    <div className="ai-turn-thinking-line asp-thinking" role="status" aria-live="polite">
      <span className="ai-tool-chip-spinner asp-thinking-ring" aria-hidden="true">
        <ActivityRing size={14} />
      </span>
      <span>{label}</span>
      {elapsedSec > 0 && <span className="ai-turn-elapsed asp-elapsed" aria-hidden="true">{elapsedSec}s</span>}
    </div>
  )
}

function TurnStatus({ status, lang }: { readonly status: TaskStatus; readonly lang: Lang }) {
  const meta = TURN_STATUS_META[status]
  const icon = TONE_ICON[meta.tone]
  return (
    <span className={`ai-turn-status-pill asp-status-pill tone-${meta.tone}`}>
      {status === 'running' || status === 'stopping' ? (
        <span className="ai-v3-pulse-dot asp-pulse" aria-hidden="true" />
      ) : icon ? (
        <PanelIcon name={icon} size={13} />
      ) : null}
      <span>{tV3Panel(lang, meta.label)}</span>
    </span>
  )
}

export function AiV3MessageList({
  renderAttachments,
  documentId = '',
  documentKind = 'workspace',
  conversationId = '',
  lang = 'zh',
  messages,
  conversationExtra,
  task,
  runUsage,
  allSubagents = emptySubagents,
  navs,
  onUndo,
  onStopTask: _onStopTask,
  onStopSubtask,
  onOpenTranscript,
  onOpenFile,
}: AiV3MessageListProps): React.JSX.Element {
  const [expandedToolId, setExpandedToolId] = useState<string | null>(null)
  const [copiedKey, setCopiedKey] = useState<string | null>(null)
  const [showLatest, setShowLatest] = useState(false)
  const viewport = useRef<HTMLDivElement>(null)
  const scroll = useRef<ScrollState | undefined>(undefined)
  const scope = JSON.stringify([documentId, conversationId])

  const subagentsByRun = useMemo(() => byRun(allSubagents), [allSubagents])
  const usageByRun = useMemo(() => {
    const summaries = new Map<string, ReturnType<typeof aggregateUsage>>()
    for (const [runId, reports] of byRun(runUsage ?? [])) summaries.set(runId, aggregateUsage(reports))
    return summaries
  }, [runUsage])
  const turns = useMemo(() => groupConversationTurns(messages), [messages])

  const recordPosition = () => {
    const node = viewport.current
    if (!node) return
    const max = Math.max(0, node.scrollHeight - node.clientHeight)
    const top = Math.max(0, Math.min(node.scrollTop, max))
    const away = messages.length > 0 && max - top > bottomDistance
    if (away !== showLatest) setShowLatest(away)
    scroll.current = {
      scope,
      top,
      height: node.scrollHeight,
      viewportHeight: node.clientHeight,
      nearBottom: max - top <= bottomDistance,
      firstId: messages[0]?.id,
      lastUserId: messages.findLast((message) => message.role === 'user')?.id,
    }
    if (documentId && conversationId) rememberPosition(scope, top)
  }

  useLayoutEffect(() => {
    const node = viewport.current
    if (!node || node.clientHeight === 0) return
    const previous = scroll.current
    if (messages.length === 0) {
      if (!previous || previous.scope !== scope || previous.viewportHeight !== node.clientHeight) {
        node.scrollTop = 0
      }
      recordPosition()
      return
    }
    const max = Math.max(0, node.scrollHeight - node.clientHeight)
    if (!previous || previous.scope !== scope) {
      const saved = documentId && conversationId ? scrollPositions.get(scope) : undefined
      node.scrollTop = Math.min(saved ?? max, max)
    } else {
      const prepended =
        previous.firstId !== undefined &&
        previous.firstId !== messages[0]?.id &&
        messages.some((message) => message.id === previous.firstId)
      const target = prepended
        ? previous.top + node.scrollHeight - previous.height
        : previous.nearBottom || (
            messages.at(-1)?.id.startsWith('optimistic:') &&
            messages.at(-1)?.id !== previous.lastUserId
          )
          ? max
          : previous.top
      const next = Math.max(0, Math.min(target, max))
      if (node.scrollTop !== next) node.scrollTop = next
    }
    recordPosition()
  })

  // A growing composer can resize the viewport without re-rendering this memoized feed.
  useLayoutEffect(() => {
    const node = viewport.current
    if (!node || typeof ResizeObserver === 'undefined') return
    const observer = new ResizeObserver(() => {
      const previous = scroll.current
      if (!previous || !node.clientHeight || previous.viewportHeight === node.clientHeight) return
      if (previous.nearBottom) node.scrollTop = node.scrollHeight
      previous.viewportHeight = node.clientHeight
      previous.height = node.scrollHeight
      previous.top = node.scrollTop
      previous.nearBottom = node.scrollHeight - node.clientHeight - node.scrollTop <= bottomDistance
      setShowLatest(!previous.nearBottom)
    })
    observer.observe(node)
    return () => observer.disconnect()
  }, [])

  const toggleToolDetails = React.useCallback((toolKey: string) => {
    setExpandedToolId((prev) => (prev === toolKey ? null : toolKey))
  }, [])

  const handleCopy = React.useCallback((text: string, key?: string) => {
    navigator.clipboard?.writeText(text).catch(() => {})
    if (key) {
      setCopiedKey(key)
      window.setTimeout(() => {
        setCopiedKey((current) => (current === key ? null : current))
      }, 1500)
    }
  }, [])

  const endsWithUser = turns.length > 0 && turns[turns.length - 1]!.role === 'user'
  const showSyntheticLatestTurn =
    Boolean(task) &&
    (turns.length === 0 ||
      (endsWithUser &&
        (task!.status === 'running' ||
          task!.status === 'stopping' ||
          task!.status === 'failed' ||
          task!.status === 'interrupted' ||
          task!.status === 'blocked' ||
          task!.status === 'partial' ||
          task!.status === 'unknown' ||
          task!.subagents.length > 0 ||
          Boolean(task!.missingDataNotice))))

  const subagentGroup = (groupId: string, subs: readonly SubagentTask[]) =>
    subs.length > 0 ? (
      <AiV3SubagentGroup
        groupId={groupId}
        subagents={subs}
        lang={lang}
        expandedToolId={expandedToolId}
        onToggleTool={toggleToolDetails}
        onCopy={handleCopy}
        onStopSubtask={onStopSubtask}
        onOpenTranscript={onOpenTranscript}
        onOpenFile={onOpenFile}
      />
    ) : null

  return (
    <div className="ai-v3-messages asp-feed" ref={viewport} onScroll={recordPosition}>
      {turns.map((turn) => {
        if (turn.role === 'user' && turn.userMessage) {
          const msg = turn.userMessage
          const copyText = msg.scope
            ? [tV3Panel(lang, 'agentQuote', { name: msg.scope.label }), ...(msg.scope.details ? [msg.scope.details] : []), '', msg.text].join('\n')
            : msg.text
          return (
            <div key={turn.key} className="ai-v3-message user asp-msg-user">
              {renderAttachments?.(msg.id)}
              <div className="ai-v3-message-bubble asp-bubble">
                {msg.scope && (
                  <section className="ai-v3-message-quote asp-bubble-quote" aria-label={tV3Panel(lang, 'agentQuoteBody')}>
                    <div className="ai-v3-message-quote-label asp-bubble-quote-label">
                      <PanelIcon name="quote" size={13} />
                      <span>{msg.scope.label}</span>
                    </div>
                    {msg.scope.details && (
                      <div className="ai-v3-message-quote-text asp-bubble-quote-text" dir="auto" tabIndex={0}>
                        {msg.scope.details}
                      </div>
                    )}
                  </section>
                )}
                {msg.text.trim() && <div className="ai-v3-user-text" dir="auto">{msg.text}</div>}
              </div>
              {(msg.text.trim() || msg.undelivered) && (
                <div className="ai-v3-message-meta asp-actions user-hover-meta">
                  {msg.undelivered && <span className="ai-v3-message-undelivered asp-undelivered">{tV3Panel(lang, 'agentUndelivered')}</span>}
                  {msg.text.trim() && (
                    <ActionButton
                      icon="copy"
                      label={tV3Panel(lang, 'agentCopy')}
                      doneLabel={tV3Panel(lang, 'agentCopied')}
                      done={copiedKey === turn.key}
                      onClick={() => handleCopy(copyText, turn.key)}
                    />
                  )}
                </div>
              )}
            </div>
          )
        }

        const isLatestTurn = turn.isLatestAssistant && !endsWithUser
        const activeTask = isLatestTurn ? task : undefined
        const turnSubagents = (turn.runId ? subagentsByRun.get(turn.runId) : undefined) ??
          activeTask?.subagents ?? emptySubagents
        const activeUsage = (turn.runId ? usageByRun.get(turn.runId) : undefined) ?? aggregateUsage(activeTask?.usage)
        const hasStatus = Boolean(
          activeTask &&
            activeTask.status !== 'idle' &&
            activeTask.status !== 'completed' &&
            !(activeTask.status === 'saved' && activeTask.savedRevision),
        )
        const hasTools = turn.blocks.some((b) => b.kind === 'work-group')
        const totalTools = turn.blocks.reduce(
          (sum, b) => sum + (b.kind === 'work-group' ? b.tools.length : 0),
          0,
        )
        const hasRunningTool = turn.blocks.some(
          (b) =>
            b.kind === 'work-group' &&
            b.tools.some((t) => {
              const phase = resolveToolPhase(t)
              return phase === 'running' || phase === 'preparing'
            }),
        )
        const hasStreamingText = turn.blocks.some(
          (b) => b.kind === 'text' && b.streaming && b.text.trim().length > 0,
        )
        const hasActiveSubagent = turnSubagents.some(
          (sub) => sub.status === 'running' || sub.status === 'stopping',
        )
        const taskRunning = Boolean(
          activeTask && (activeTask.status === 'running' || activeTask.status === 'stopping'),
        )
        const showColdStartStep = Boolean(
          taskRunning && !hasTools && !turn.plainText.trim(),
        )
        const showInterStepWait = Boolean(
          taskRunning &&
            !showColdStartStep &&
            !hasRunningTool &&
            !hasStreamingText &&
            !hasActiveSubagent,
        )
        const showStatus = hasStatus && !(activeTask?.status === 'running' && (showColdStartStep || showInterStepWait))
        const coldStartLabel = activeTask?.currentStep?.trim() || tV3Panel(lang, 'agentConnecting')
        const interStepLabel = activeTask?.currentStep?.trim() || tV3Panel(lang, 'agentNextStep')
        const hasText = Boolean(turn.plainText.trim())
        const todoChecklist = latestTodoChecklist(turn.blocks)

        const todoRunState = !activeTask || activeTask.status === 'idle' || activeTask.status === 'unknown'
          ? 'unknown'
          : activeTask.status === 'running' || activeTask.status === 'stopping'
            ? 'active'
            : 'finished'
        const hasActions =
          hasText || Boolean(turn.undelivered) || Boolean(activeUsage && activeUsage.modelRequests > 0)

        return (
          <article
            key={turn.key}
            className={`ai-v3-message ${turn.isSystem ? 'system' : 'assistant'} asp-msg-agent`}
            aria-label={turn.isSystem ? tV3Panel(lang, 'agentSystem') : tV3Panel(lang, 'agentReply')}
          >
            {!turn.isSystem && <div className="asp-author"><AgentMark />Agent</div>}
            {showColdStartStep && <RunningWaitLine label={coldStartLabel} />}

            {turn.blocks.map((block) =>
              block.kind === 'work-group' ? (
                <React.Fragment key={block.key}>
                  <ProcessGroup
                    groupKey={block.key}
                    tools={block.tools}
                    expandedToolId={expandedToolId}
                    onToggleTool={toggleToolDetails}
                    onCopy={handleCopy}
                    onOpenFile={onOpenFile}
                    lang={lang}
                  />
                  {todoChecklist?.blockKey === block.key && (
                    <AiV3TodoChecklist items={todoChecklist.items} runState={todoRunState} />
                  )}
                </React.Fragment>
              ) : block.text.trim() ? (
                <div key={block.key} className="ai-v3-message-bubble asp-reply" dir="auto">
                  {block.followedByWork && (
                    <div className="asp-prior-phase-label">{tV3Panel(lang, 'agentPrevious')}</div>
                  )}
                  <MessageMarkdown text={block.text} {...(navs ? { navs } : {})} />
                  {block.streaming && <span className="ai-v3-message-streaming-dot asp-caret" aria-hidden="true" />}
                </div>
              ) : null,
            )}

            {subagentGroup(turn.runId ?? turn.key, turnSubagents)}

            {showInterStepWait && (
              <RunningWaitLine key={`wait-${totalTools}-${turn.blocks.length}`} label={interStepLabel} />
            )}

            {activeTask && <TurnOutcome lang={lang} task={activeTask} onUndo={onUndo} documentKind={documentKind} />}

            {turn.autoApplied && (
              <div className="ai-v3-message-applied asp-outcome-card asp-outcome-head">
                <span className="asp-outcome-title">{tV3Panel(lang, 'agentApplied', { count: turn.autoApplied.opCount })}</span>
                {onUndo && (
                  <button type="button" className="ai-v3-btn-undo asp-text-btn" onClick={onUndo}>
                    <PanelIcon name="undo" size={14} />
                    <span>{tV3Panel(lang, 'agentUndo')}</span>
                  </button>
                )}
              </div>
            )}

            {(showStatus || hasActions) && (
              <div className="ai-v3-message-meta asp-turn-foot">
                {showStatus && activeTask && <TurnStatus lang={lang} status={activeTask.status} />}
                {hasActions && (
                  <div className="asp-actions">
                    {hasText && (
                      <ActionButton
                        icon="copy"
                        label={tV3Panel(lang, 'agentCopy')}
                        doneLabel={tV3Panel(lang, 'agentCopied')}
                        done={copiedKey === turn.key}
                        onClick={() => handleCopy(turn.plainText, turn.key)}
                      />
                    )}
                    {activeUsage && activeUsage.modelRequests > 0 && <TurnUsagePopover usage={activeUsage} />}
                    {turn.undelivered && <span className="ai-v3-message-undelivered asp-undelivered">{tV3Panel(lang, 'agentUndelivered')}</span>}
                  </div>
                )}
              </div>
            )}
          </article>
        )
      })}

      {showSyntheticLatestTurn && task && (
        <article className="ai-v3-message assistant asp-msg-agent" aria-label={tV3Panel(lang, 'agentReply')}>
          <div className="asp-author"><AgentMark />Agent</div>
          {task.status === 'running' || task.status === 'stopping' ? (
            <RunningWaitLine label={task.currentStep?.trim() || tV3Panel(lang, 'agentConnecting')} />
          ) : (
            task.currentStep && (documentKind !== 'slides' || task.currentStep !== task.missingDataNotice) && (
              <div className="ai-turn-thinking-line asp-thinking">{task.currentStep}</div>
            )
          )}
          {subagentGroup(task.subagents[0]?.runId ?? 'latest', task.subagents)}
          <TurnOutcome lang={lang} task={task} onUndo={onUndo} documentKind={documentKind} />
          {task.status !== 'running' && (
            <div className="ai-v3-message-meta asp-turn-foot">
              <TurnStatus lang={lang} status={task.status} />
            </div>
          )}
        </article>
      )}
      {conversationExtra}
      {showLatest && (
        <div className="asp-jump">
          <button type="button" onClick={() => {
            const node = viewport.current
            if (node) node.scrollTop = node.scrollHeight
          }}>
            <ArrowDown size={14} aria-hidden="true" />{tV3Panel(lang, 'agentLatest')}
          </button>
        </div>
      )}
    </div>
  )
}
