import React, { useEffect, useState } from 'react'
import type { Lang } from '@neuprose/i18n'
import { ActivityRing, PanelIcon } from './panel-icons'
import { AiV3ToolCallRow, childToolItemToActivity } from './AiV3ToolCallRow'
import { tV3Panel } from './i18n/strings-panel'
import {
  computeSubagentElapsedMs,
  formatSubagentDuration,
  formatSubagentTokens,
} from './subagent-format'
import { subagentBucket, subagentDisplayName } from './subagent-group'
import type { SubagentTask } from './types'

export {
  computeSubagentElapsedMs,
  formatSubagentDuration,
  formatSubagentTokens,
  subagentTokenTotal,
} from './subagent-format'

export function SubagentStatusIndicator({
  status,
  lastTurnCompleted,
}: {
  readonly status: SubagentTask['status']
  readonly lastTurnCompleted?: boolean | undefined
}): React.JSX.Element {
  const bucket = subagentBucket({ id: '', name: '', goal: '', status, lastTurnCompleted })
  if (bucket === 'running')
    return (
      <span
        className={`ai-v3-subagent-status-slot asp-status is-running${status === 'stopping' ? ' is-stopping' : ''}`}
        aria-hidden="true"
      >
        <ActivityRing size={14} />
      </span>
    )
  return (
    <span className={`ai-v3-subagent-status-slot asp-status is-${bucket}`} aria-hidden="true">
      {bucket === 'completed' ? (
        <PanelIcon name="check-circle" size={15} />
      ) : bucket === 'failed' ? (
        <PanelIcon name="exclaim-circle" size={15} />
      ) : bucket === 'stopped' ? (
        <PanelIcon name="stop-circle" size={15} />
      ) : (
        <span className="asp-dot" />
      )}
    </span>
  )
}

const STEP_PREVIEW_LIMIT = 5

export interface AiV3SubagentCardProps {
  readonly subagent: SubagentTask
  readonly lang?: Lang | undefined
  readonly expandedToolId: string | null
  readonly onToggleTool: (toolKey: string) => void
  readonly onCopy?: ((text: string) => void) | undefined
  readonly onStopSubtask?: ((subagent: SubagentTask) => Promise<void> | void) | undefined
  readonly onOpenTranscript?: ((subagent: SubagentTask) => void) | undefined
  readonly onOpenFile?: ((filePath: string) => void) | undefined

  readonly expanded?: boolean | undefined
  readonly onToggleExpanded?: (() => void) | undefined
}

export function AiV3SubagentCard({
  subagent,
  lang = 'zh',
  expandedToolId,
  onToggleTool,
  onCopy,
  onStopSubtask,
  onOpenTranscript,
  onOpenFile,
  expanded,
  onToggleExpanded,
}: AiV3SubagentCardProps): React.JSX.Element {
  const [localOpen, setLocalOpen] = useState(false)
  const open = expanded ?? localOpen
  const toggle = onToggleExpanded ?? (() => setLocalOpen((v) => !v))
  const [showAllSteps, setShowAllSteps] = useState(false)
  const bucket = subagentBucket(subagent)
  const isActive = subagent.status === 'running' || subagent.status === 'stopping'
  const [nowMs, setNowMs] = useState(() => Date.now())

  useEffect(() => {
    if (!isActive || !subagent.startedAt) return
    setNowMs(Date.now())
    const timer = window.setInterval(() => setNowMs(Date.now()), 1000)
    return () => window.clearInterval(timer)
  }, [isActive, subagent.startedAt])

  const name = subagentDisplayName(subagent)
  const tokensText = formatSubagentTokens(subagent.tokenUsage) ?? subagent.budgetUsed
  const elapsedMs = computeSubagentElapsedMs(subagent, nowMs)
  const durationText = elapsedMs !== undefined ? formatSubagentDuration(elapsedMs) : undefined
  const steps = subagent.toolCalls ?? []
  const latestStep = [...steps].reverse().find((s) => s.phase === 'running' || s.phase === 'preparing')
  const firstLine = (text?: string) => text?.split('\n').find((l) => l.trim())?.trim()
  const stateLine =
    subagent.status === 'stopping' || subagent.stopPending
      ? tV3Panel(lang, 'subagentStopping')
      : bucket === 'running'
        ? `正在运行${latestStep ? ` · ${childToolItemToActivity(latestStep).label ?? latestStep.toolName}` : subagent.progressText ? ` · ${subagent.progressText}` : ''}`
        : bucket === 'completed'
          ? `已完成${firstLine(subagent.finalSummary) ? ` · ${firstLine(subagent.finalSummary)}` : ''}`
          : bucket === 'failed'
            ? `失败${firstLine(subagent.stopError || subagent.error) ? ` · ${firstLine(subagent.stopError || subagent.error)}` : ''}`
            : bucket === 'stopped'
              ? tV3Panel(lang, 'subagentStopped')
              : '准备中'
  const canStop =
    Boolean(onStopSubtask) && subagent.status === 'running' && Boolean(subagent.cancellable) && !subagent.stopPending
  const stopping = subagent.status === 'stopping' || Boolean(subagent.stopPending)
  const visibleSteps = showAllSteps ? steps : steps.slice(-STEP_PREVIEW_LIMIT)
  const detailId = `subagent-${subagent.id}-detail`
  const result = bucket === 'failed' ? subagent.stopError || subagent.error : subagent.finalSummary

  return (
    <div
      className={`ai-v3-subagent-card asp-agent-row status-${subagent.status}${open ? ' is-open' : ''}`}
      data-testid={`subagent-card-${subagent.id}`}
      data-subagent-status={subagent.status}
      role="listitem"
    >
      <button
        type="button"
        className="asp-agent-line"
        aria-expanded={open}
        aria-controls={detailId}
        onClick={toggle}
      >
        <SubagentStatusIndicator status={subagent.status} lastTurnCompleted={subagent.lastTurnCompleted} />
        <span className="asp-agent-text">
          <span className="asp-agent-name-line">
            <span className="ai-v3-subagent-card-name asp-agent-name" title={name}>
              {name}
            </span>
            {subagent.role && subagent.role !== name && (
              <span className="asp-agent-role">{subagent.role}</span>
            )}
            {bucket === 'failed' && (
              <span className="ai-v3-tool-error-capsule">
                <span className="ai-v3-tool-error-dot" aria-hidden="true" />
                <span>{tV3Panel(lang, 'toolErrorBadge')}</span>
              </span>
            )}
            {bucket === 'stopped' && (
              <span className="ai-v3-subagent-state-pill asp-pill">{tV3Panel(lang, 'subagentStopped')}</span>
            )}
          </span>
          <span className="ai-v3-subagent-card-activity asp-agent-state" title={stateLine}>
            {stateLine}
          </span>
        </span>
        <span className="asp-metrics">
          {tokensText && <span className="ai-v3-metric-tokens">{tokensText}</span>}
          {durationText && <span className="ai-v3-metric-duration">{durationText}</span>}
        </span>
        <span className={`asp-chevron${open ? ' is-open' : ''}`} aria-hidden="true">
          <PanelIcon name="chevron-right" size={12} />
        </span>
      </button>

      {open && (
        <div className="asp-agent-detail" id={detailId}>
          {subagent.goal && <p className="asp-agent-goal">{subagent.goal}</p>}
          {steps.length > 0 && (
            <div className="ai-v3-subagent-tools-list asp-agent-steps">
              {steps.length > STEP_PREVIEW_LIMIT && !showAllSteps && (
                <button type="button" className="asp-text-btn" onClick={() => setShowAllSteps(true)}>
                  显示全部 {steps.length} 步
                </button>
              )}
              {visibleSteps.map((tool, idx) => (
                <AiV3ToolCallRow
                  key={`sub-${subagent.id}-${tool.toolCallId}-${idx}`}
                  rowKey={`sub-${subagent.id}-${tool.toolCallId}-${idx}`}
                  tool={childToolItemToActivity(tool)}
                  expandedToolId={expandedToolId}
                  onToggleTool={onToggleTool}
                  onCopy={onCopy}
                  onOpenFile={onOpenFile}
                  lang={lang}
                  depth={1}
                />
              ))}
            </div>
          )}
          {result && !isActive && (
            <div className={`ai-v3-subagent-card-summary asp-agent-result${bucket === 'failed' ? ' is-error' : ''}`}>
              {result}
            </div>
          )}
          <div className="asp-agent-actions">
            {onOpenTranscript && subagent.childSessionId && (
              <button
                type="button"
                className="ai-v3-subagent-action-btn asp-text-btn"
                onClick={() => onOpenTranscript(subagent)}
              >
                {tV3Panel(lang, 'subagentViewTranscript')}
              </button>
            )}
            {onCopy && result && !isActive && (
              <button type="button" className="asp-text-btn" onClick={() => onCopy(result)}>
                拷贝结果
              </button>
            )}
            {(canStop || stopping) && (
              <button
                type="button"
                className="ai-v3-subagent-stop-btn asp-text-btn is-destructive"
                disabled={!canStop}
                onClick={() => onStopSubtask?.(subagent)}
                aria-label={`${tV3Panel(lang, 'subagentStop')} ${name}`}
              >
                {stopping ? tV3Panel(lang, 'subagentStopping') : tV3Panel(lang, 'subagentStop')}
              </button>
            )}
          </div>
        </div>
      )}
    </div>
  )
}
