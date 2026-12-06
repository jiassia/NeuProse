import React, { useState, useRef, useLayoutEffect, useMemo, useEffect } from 'react'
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
import { useTokenPacemaker } from '../motion/useMotion'
import { ActivityRing, PanelIcon, type PanelIconName } from './panel-icons'
import { AiV3ProcessGroup } from './AiV3ProcessGroup'
import { AiV3SubagentGroup } from './AiV3SubagentGroup'
import { resolveToolPhase } from './AiV3ToolCallRow'
import { formatSavedRevision, groupConversationTurns } from './turn-grouping'
import { AiV3TodoChecklist } from './AiV3TodoChecklist'
import { tV3Panel } from './i18n/strings-panel'
import { latestTodoChecklist } from './todo-checklist'

interface PromptSuggestion {
  readonly icon: PanelIconName
  readonly label: string
  readonly prompt: string
}

const MODULE_SUGGESTIONS: Record<string, readonly PromptSuggestion[]> = {
  docs: [
    { icon: 'pencil', label: '润色并统一排版', prompt: '请先阅读当前文档结构，提出排版与润色建议并执行优化。' },
    { icon: 'list', label: '提炼要点摘要', prompt: '请通读当前文档，提炼一份结构清晰的核心要点摘要。' },
    { icon: 'search', label: '校对错别字和语病', prompt: '请全文校对错别字、标点规范与语病，并给出修改方案。' },
  ],
  slides: [
    { icon: 'sparkles', label: '规划大纲和风格', prompt: '请根据我的主题规划幻灯片大纲、配色风格与每页布局要点。' },
    { icon: 'pencil', label: '优化当前页版式', prompt: '请检查当前页幻灯片的排版对齐、留白与信息层级，并进行美化重构。' },
    { icon: 'list', label: '精简文字为要点卡片', prompt: '请将当前页冗长段落提炼为要点，并用清晰的视觉卡片与图标排版呈现。' },
  ],
  sheets: [
    { icon: 'chart', label: '分析数据趋势', prompt: '请读取当前工作表数据，分析核心指标、异常值与主要趋势。' },
    { icon: 'plus', label: '补充汇总公式', prompt: '请检查当前表格结构，在合适位置补充求和、均值与占比统计公式。' },
    { icon: 'pencil', label: '规范表头与数字格式', prompt: '请规范当前工作表的数字格式、列宽、表头样式与对齐方式。' },
  ],
  markdown: [
    { icon: 'list', label: '整理文档结构', prompt: '请将当前 Markdown 内容整理为结构清晰、层次分明的出版级文档。' },
    { icon: 'pencil', label: '扩写并润色正文', prompt: '请在保留原意的基础上，润色文字表达并补充必要的过渡与例证。' },
    { icon: 'check', label: '提炼要点和待办', prompt: '请总结当前文档核心结论，并在开头生成要点概览与行动清单。' },
  ],
  latex: [
    { icon: 'pencil', label: '润色并统一排版', prompt: '请检查当前 LaTeX 文件，润色正文并统一章节排版，保留导言区和引用。' },
    { icon: 'plus', label: '检查公式写法', prompt: '请检查当前 LaTeX 文件的公式，指出语法和排版问题，并给出修改建议。' },
    { icon: 'search', label: '排查编译错误', prompt: '请查看当前项目最新的编译诊断，说明出错位置、原因和修复建议。' },
  ],
  pdf: [
    { icon: 'doc', label: '总结全文结论', prompt: '请通读当前 PDF 文档，总结核心结论、主要论据与关键数据。' },
    { icon: 'chart', label: '提取关键数据表', prompt: '请识别并整理文档中的关键数据与对比指标，用结构化表格呈现。' },
    { icon: 'list', label: '按章节梳理重点', prompt: '请按章节梳理文档结构，标注需要重点复核的关键段落。' },
  ],
  workspace: [
    { icon: 'sparkles', label: '跨文档总结核心观点', prompt: '请检索我的星标知识库资料，跨文档总结核心观点并列出每条结论的来源文档。' },
    { icon: 'search', label: '对比多份资料异同', prompt: '请对比知识库中相关资料的关键观点、数据差异与补充信息，整理为对比要点。' },
    { icon: 'list', label: '提炼行动清单与待办', prompt: '请综合分析知识库内容，提炼下一步关键行动清单与待确认事项。' },
  ],
}

const FOLDER_SUGGESTIONS: readonly PromptSuggestion[] = [
  { icon: 'search', label: '梳理文件夹里的资料', prompt: '请查看当前文件夹的目录结构，按主题梳理现有资料，并说明每份资料的用途。' },
  { icon: 'sparkles', label: '结合资料起草报告', prompt: '请结合当前文件夹中的相关资料起草一份分析报告，保存为新文件，并为关键结论标注来源文件。' },
  { icon: 'list', label: '生成汇报提纲', prompt: '请根据当前文件夹中的资料生成一份汇报提纲，写成新的 Markdown 文件。' },
]

const LATEX_SUGGESTIONS_EN: readonly PromptSuggestion[] = [
  { icon: 'pencil', label: 'Polish and format', prompt: 'Polish the prose and make section formatting consistent in the current LaTeX file. Preserve the preamble and citations.' },
  { icon: 'plus', label: 'Review equations', prompt: 'Review equations in the current LaTeX file for syntax and layout problems, and suggest fixes.' },
  { icon: 'search', label: 'Investigate build errors', prompt: 'Read the latest build diagnostics for this project. Explain the location and cause of each error and recommend fixes.' },
]

type StatusTone = 'neutral' | 'running' | 'warning' | 'success' | 'error'
const TURN_STATUS_META: Record<TaskStatus, { readonly label: string; readonly tone: StatusTone }> = {
  idle: { label: '就绪', tone: 'neutral' },
  running: { label: '执行中', tone: 'running' },
  stopping: { label: '正在停止', tone: 'warning' },
  stopped: { label: '已停止', tone: 'neutral' },
  completed: { label: '已完成', tone: 'success' },
  partial: { label: '部分完成', tone: 'warning' },
  ready: { label: '待保存', tone: 'success' },
  saved: { label: '已保存', tone: 'success' },
  blocked: { label: '受阻', tone: 'error' },
  failed: { label: '未完成', tone: 'error' },
  interrupted: { label: '已中断', tone: 'error' },
  unknown: { label: '核对中', tone: 'warning' },
}

const TONE_ICON: Record<StatusTone, PanelIconName | null> = {
  neutral: 'stop-circle',
  running: null,
  warning: 'exclaim-circle',
  success: 'check-circle',
  error: 'exclaim-circle',
}

function AssistantStreamingMarkdown({
  text,
  streaming,
  navs,
}: {
  readonly text: string
  readonly streaming?: boolean | undefined
  readonly navs?: readonly MarkdownNav[] | undefined
}) {
  const displayText = useTokenPacemaker(text, Boolean(streaming))
  return <Markdown text={streaming ? displayText : text} {...(navs ? { navs } : {})} />
}

export interface AiV3MessageListProps {
  readonly runUsage?: readonly AgentUsageProjection[] | undefined
  readonly renderAttachments?: (runId: string) => React.ReactNode
  readonly documentId?: string | undefined
  readonly documentKind?: DocumentKind | 'workspace' | undefined
  readonly conversationId?: string | undefined
  readonly lang?: Lang | undefined
  /** Set when the conversation belongs to a folder workspace; switches the empty state to folder wording. */
  readonly folderTitle?: string | undefined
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
  readonly onPromptSuggestion?: ((text: string) => void) | undefined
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
  task,
  onUndo,
  documentKind,
}: {
  readonly task: TaskCardState
  readonly onUndo?: (() => void) | undefined
  readonly documentKind: DocumentKind | 'workspace'
}) {
  const notices: { tone: 'warning' | 'danger' | 'info'; text: string }[] = []
  if (task.status === 'stopping')
    notices.push({ tone: 'warning', text: task.stoppingNotice || '正在安全停止，核实最后一次变更…' })
  if ((task.status === 'partial' || task.status === 'failed' ||
    (documentKind === 'slides' && ['blocked', 'interrupted', 'unknown'].includes(task.status))) && task.missingDataNotice)
    notices.push({ tone: task.status === 'failed' ? 'danger' : 'warning', text: task.missingDataNotice })
  if ((task.visualReviewFailed || task.visualReviewed === false) && task.visualReviewNotice)
    notices.push({ tone: task.visualReviewFailed ? 'warning' : 'info', text: task.visualReviewNotice })
  if (task.stillDirty) notices.push({ tone: 'warning', text: '保存后文档又有修改，尚未保存' })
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
              <span className="asp-outcome-title">{impacts.length ? `已修改 ${impacts.length} 处` : '已修改文档'}</span>
              {onUndo && (
                <button type="button" className="ai-v3-btn-undo asp-text-btn" onClick={onUndo}>
                  <PanelIcon name="undo" size={14} />
                  <span>撤销</span>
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
                已保存（版本 {formatSavedRevision(task.savedRevision!)}
                {task.savedTime ? ` · ${task.savedTime}` : ''}）
              </span>
            </div>
          )}
          {quality && quality.checked.length > 0 && (
            <div className="ai-turn-chip success asp-outcome-line">
              <PanelIcon name="check" size={14} />
              <span>已核查：{quality.checked.join('、')}</span>
            </div>
          )}
          {quality && quality.notRun.length > 0 && (
            <div className="ai-turn-chip muted asp-outcome-line is-muted">
              <PanelIcon name="exclaim-circle" size={14} />
              <span>未检查：{quality.notRun.join('、')}</span>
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
      <span className="asp-shimmer">{label}</span>
      {elapsedSec > 0 && <span className="ai-turn-elapsed asp-elapsed">{elapsedSec}s</span>}
    </div>
  )
}

function TurnStatus({ status }: { readonly status: TaskStatus }) {
  const meta = TURN_STATUS_META[status]
  const icon = TONE_ICON[meta.tone]
  return (
    <span className={`ai-turn-status-pill asp-status-pill tone-${meta.tone}`}>
      {status === 'running' || status === 'stopping' ? (
        <span className="ai-v3-pulse-dot asp-pulse" aria-hidden="true" />
      ) : icon ? (
        <PanelIcon name={icon} size={13} />
      ) : null}
      <span>{meta.label}</span>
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
  allSubagents = [],
  navs,
  onUndo,
  onStopTask: _onStopTask,
  onStopSubtask,
  onOpenTranscript,
  onOpenFile,
  onPromptSuggestion,
  folderTitle,
}: AiV3MessageListProps): React.JSX.Element {
  const [expandedToolId, setExpandedToolId] = useState<string | null>(null)
  const [copiedKey, setCopiedKey] = useState<string | null>(null)
  const viewport = useRef<HTMLDivElement>(null)
  const scroll = useRef<ScrollState | undefined>(undefined)
  const scope = JSON.stringify([documentId, conversationId])

  const turns = useMemo(() => groupConversationTurns(messages), [messages])
  const attachmentOwners = useMemo(() => {
    const owners = new Map<string, string>()
    for (const msg of messages) {
      if (msg.role === 'user' && msg.runId && !owners.has(msg.runId)) owners.set(msg.runId, msg.id)
    }
    return owners
  }, [messages])

  const recordPosition = () => {
    const node = viewport.current
    if (!node) return
    const max = Math.max(0, node.scrollHeight - node.clientHeight)
    const top = Math.max(0, Math.min(node.scrollTop, max))
    scroll.current = {
      scope,
      top,
      height: node.scrollHeight,
      viewportHeight: node.clientHeight,
      nearBottom: max - top <= bottomDistance,
      firstId: messages[0]?.id,
      lastUserId: [...messages].reverse().find((message) => message.role === 'user')?.id,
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
      node.scrollTop = Math.max(0, Math.min(target, max))
    }
    recordPosition()
  })

  const toggleToolDetails = (toolKey: string) => {
    setExpandedToolId((prev) => (prev === toolKey ? null : toolKey))
  }

  const handleCopy = (text: string, key?: string) => {
    navigator.clipboard?.writeText(text).catch(() => {})
    if (key) {
      setCopiedKey(key)
      window.setTimeout(() => {
        setCopiedKey((current) => (current === key ? null : current))
      }, 1500)
    }
  }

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

  const isChinese = lang === 'zh' || lang === 'zh-TW'
  const inFolder = documentKind === 'workspace' && !!folderTitle
  const suggestions = inFolder
    ? FOLDER_SUGGESTIONS
    : documentKind === 'latex' && !isChinese
      ? LATEX_SUGGESTIONS_EN
      : (MODULE_SUGGESTIONS[documentKind] ?? MODULE_SUGGESTIONS.workspace!)

  const subagentGroup = (groupId: string, subs: readonly SubagentTask[]) =>
    subs.length > 0 ? (
      <AiV3SubagentGroup
        groupId={groupId}
        subagents={subs}
        lang={lang}
        expandedToolId={expandedToolId}
        onToggleTool={toggleToolDetails}
        onCopy={(text) => handleCopy(text)}
        onStopSubtask={onStopSubtask}
        onOpenTranscript={onOpenTranscript}
        onOpenFile={onOpenFile}
      />
    ) : null

  return (
    <div className="ai-v3-messages asp-feed" ref={viewport} onScroll={recordPosition}>
      {turns.length === 0 && !showSyntheticLatestTurn ? (
        <div className="ai-v3-empty-hero asp-empty">
          <div className="asp-empty-mark" aria-hidden="true">
            <PanelIcon name="sparkles" size={22} />
          </div>
          <h2 className="ai-v3-empty-title asp-empty-title">想让我做什么？</h2>
          <p className="ai-v3-empty-subtitle asp-empty-subtitle">
            {inFolder
              ? tV3Panel(lang, 'folderEmptySubtitle', { name: folderTitle })
              : documentKind === 'workspace'
              ? '我可以检索并综合分析你的星标知识库资料，跨文档提炼结论、回答问题并附上来源。'
              : '我可以阅读、撰写、排版和检查当前文档。每一步都会显示在这里，修改可以随时撤销。'}
          </p>
          {onPromptSuggestion && (
            <div className="ai-v3-empty-suggestions asp-suggestions" role="list" aria-label="建议">
              {suggestions.map(({ icon, label, prompt }) => (
                <button
                  key={label}
                  type="button"
                  role="listitem"
                  className="ai-v3-suggestion asp-suggestion"
                  onClick={() => onPromptSuggestion(prompt)}
                >
                  <span className="asp-suggestion-icon" aria-hidden="true">
                    <PanelIcon name={icon} size={16} />
                  </span>
                  <span className="asp-suggestion-label">{label}</span>
                  <PanelIcon name="chevron-right" size={12} className="asp-suggestion-chevron" />
                </button>
              ))}
            </div>
          )}
        </div>
      ) : (
        <>
          {turns.map((turn) => {
            if (turn.role === 'user' && turn.userMessage) {
              const msg = turn.userMessage
              const copyText = msg.scope
                ? [`引用 · ${msg.scope.label}`, ...(msg.scope.details ? [msg.scope.details] : []), '', msg.text].join('\n')
                : msg.text
              return (
                <div key={turn.key} className="ai-v3-message user asp-msg-user">
                  {msg.runId && attachmentOwners.get(msg.runId) === msg.id && renderAttachments?.(msg.runId)}
                  <div className="ai-v3-message-bubble asp-bubble">
                    {msg.scope && (
                      <section className="ai-v3-message-quote asp-bubble-quote" aria-label="引用内容">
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
                      {msg.undelivered && <span className="ai-v3-message-undelivered asp-undelivered">未送达</span>}
                      {msg.text.trim() && (
                        <ActionButton
                          icon="copy"
                          label="拷贝"
                          doneLabel="已拷贝"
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
            const turnSubagents = (() => {
              if (turn.runId && allSubagents.length > 0) {
                const matched = allSubagents.filter((sub) => sub.runId === turn.runId)
                if (matched.length > 0) return matched
              }
              if (isLatestTurn && activeTask?.subagents?.length) return activeTask.subagents
              return []
            })()
            const turnUsage = turn.runId ? runUsage?.filter(item => item.runId === turn.runId) : undefined
            const activeUsage = aggregateUsage(turnUsage?.length ? turnUsage : activeTask?.usage)
            const showStatus = Boolean(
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
            const coldStartLabel = activeTask?.currentStep?.trim() || '正在连接模型并分析需求…'
            const interStepLabel = activeTask?.currentStep?.trim() || '正在思考并准备下一步操作…'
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
                aria-label={turn.isSystem ? '系统消息' : 'Neuprose 回复'}
              >
                {showColdStartStep && <RunningWaitLine label={coldStartLabel} />}

                {turn.blocks.map((block) =>
                  block.kind === 'work-group' ? (
                    <React.Fragment key={block.key}>
                      <AiV3ProcessGroup
                        groupKey={block.key}
                        tools={block.tools}
                        expandedToolId={expandedToolId}
                        onToggleTool={toggleToolDetails}
                        onCopy={(text) => handleCopy(text)}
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
                        <div className="asp-prior-phase-label">前一阶段回复 · 后续仍有操作</div>
                      )}
                      <AssistantStreamingMarkdown text={block.text} streaming={block.streaming} {...(navs ? { navs } : {})} />
                      {block.streaming && <span className="ai-v3-message-streaming-dot asp-caret" aria-hidden="true" />}
                    </div>
                  ) : null,
                )}

                {subagentGroup(turn.runId ?? turn.key, turnSubagents)}

                {showInterStepWait && (
                  <RunningWaitLine key={`wait-${totalTools}-${turn.blocks.length}`} label={interStepLabel} />
                )}

                {activeTask && <TurnOutcome task={activeTask} onUndo={onUndo} documentKind={documentKind} />}

                {turn.autoApplied && (
                  <div className="ai-v3-message-applied asp-outcome-card asp-outcome-head">
                    <span className="asp-outcome-title">已应用 {turn.autoApplied.opCount} 项修改</span>
                    {onUndo && (
                      <button type="button" className="ai-v3-btn-undo asp-text-btn" onClick={onUndo}>
                        <PanelIcon name="undo" size={14} />
                        <span>撤销</span>
                      </button>
                    )}
                  </div>
                )}

                {(showStatus || hasActions) && (
                  <div className="ai-v3-message-meta asp-turn-foot">
                    {showStatus && activeTask && <TurnStatus status={activeTask.status} />}
                    {hasActions && (
                      <div className="asp-actions">
                        {hasText && (
                          <ActionButton
                            icon="copy"
                            label="拷贝"
                            doneLabel="已拷贝"
                            done={copiedKey === turn.key}
                            onClick={() => handleCopy(turn.plainText, turn.key)}
                          />
                        )}
                        {activeUsage && activeUsage.modelRequests > 0 && <TurnUsagePopover usage={activeUsage} />}
                        {turn.undelivered && <span className="ai-v3-message-undelivered asp-undelivered">未送达</span>}
                      </div>
                    )}
                  </div>
                )}
              </article>
            )
          })}

          {showSyntheticLatestTurn && task && (
            <article className="ai-v3-message assistant asp-msg-agent" aria-label="Neuprose 回复">
              {task.status === 'running' || task.status === 'stopping' ? (
                <RunningWaitLine label={task.currentStep?.trim() || '正在连接模型并分析需求…'} />
              ) : (
                task.currentStep && (documentKind !== 'slides' || task.currentStep !== task.missingDataNotice) && (
                  <div className="ai-turn-thinking-line asp-thinking">{task.currentStep}</div>
                )
              )}
              {subagentGroup(task.subagents[0]?.runId ?? 'latest', task.subagents)}
              <TurnOutcome task={task} onUndo={onUndo} documentKind={documentKind} />
              <div className="ai-v3-message-meta asp-turn-foot">
                <TurnStatus status={task.status} />
              </div>
            </article>
          )}
        </>
      )}
      {conversationExtra}
    </div>
  )
}
