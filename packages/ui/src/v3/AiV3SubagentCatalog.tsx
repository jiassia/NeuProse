import React, { useEffect, useMemo, useRef, useState } from 'react'
import { X } from 'lucide-react'
import type { Lang } from '@neuprose/i18n'
import type { AgentSubtaskTranscript } from '../../../../packages/agent-runtime/src/ui-contracts'
import {
  SubagentStatusIndicator,
  computeSubagentElapsedMs,
  formatSubagentDuration,
  formatSubagentTokens,
} from './AiV3SubagentCard'
import { AiV3ToolCallRow } from './AiV3ToolCallRow'
import { tV3Panel } from './i18n/strings-panel'
import type { AiToolActivity, SubagentTask } from './types'

export interface AiV3SubagentCatalogProps {
  readonly subagents: readonly SubagentTask[]
  readonly lang: Lang
  readonly selectedChild: SubagentTask | null
  readonly onSelectChild: (subagent: SubagentTask | null) => void
  readonly onStopSubtask?: ((subagent: SubagentTask) => Promise<void> | void) | undefined
  readonly onLoadTranscript?:
    | ((subagent: SubagentTask) => Promise<AgentSubtaskTranscript>)
    | undefined
  readonly onOpenFile?: ((filePath: string) => void) | undefined
  readonly renderDrawer?: boolean | undefined
}

export interface AiV3SubagentTranscriptDrawerProps {
  readonly selectedChild: SubagentTask | null
  readonly lang: Lang
  readonly onClose: () => void
  readonly onLoadTranscript?:
    | ((subagent: SubagentTask) => Promise<AgentSubtaskTranscript>)
    | undefined
  readonly onOpenFile?: ((filePath: string) => void) | undefined
}

function buildTreeOrder(
  subagents: readonly SubagentTask[],
): Array<{ sub: SubagentTask; depth: number }> {
  const byId = new Map(subagents.map((s) => [s.id, s]))
  const childrenMap = new Map<string, SubagentTask[]>()
  const roots: SubagentTask[] = []
  for (const sub of subagents) {
    if (sub.parentTaskId && byId.has(sub.parentTaskId) && sub.parentTaskId !== sub.id) {
      const list = childrenMap.get(sub.parentTaskId) ?? []
      list.push(sub)
      childrenMap.set(sub.parentTaskId, list)
    } else {
      roots.push(sub)
    }
  }
  const ordered: Array<{ sub: SubagentTask; depth: number }> = []
  const visited = new Set<string>()
  const walk = (node: SubagentTask, depth: number) => {
    if (visited.has(node.id)) return
    visited.add(node.id)
    ordered.push({ sub: node, depth })
    for (const child of childrenMap.get(node.id) ?? []) walk(child, depth + 1)
  }
  for (const root of roots) walk(root, 0)
  return ordered
}

export function AiV3SubagentTranscriptDrawer({
  selectedChild,
  lang,
  onClose,
  onLoadTranscript,
  onOpenFile,
}: AiV3SubagentTranscriptDrawerProps): React.JSX.Element | null {
  const [transcript, setTranscript] = useState<AgentSubtaskTranscript | null>(null)
  const [transcriptLoading, setTranscriptLoading] = useState(false)
  const [transcriptError, setTranscriptError] = useState<string | null>(null)
  const [expandedToolId, setExpandedToolId] = useState<string | null>(null)

  useEffect(() => {
    if (!selectedChild || !onLoadTranscript) {
      setTranscript(null)
      setTranscriptError(null)
      setTranscriptLoading(false)
      return
    }
    let cancelled = false
    setTranscriptLoading(true)
    setTranscriptError(null)
    void onLoadTranscript(selectedChild)
      .then((res) => {
        if (!cancelled) {
          setTranscript(res)
          setTranscriptLoading(false)
        }
      })
      .catch((error) => {
        if (!cancelled) {
          setTranscriptError(
            error instanceof Error ? error.message : tV3Panel(lang, 'subagentLoadFailed'),
          )
          setTranscriptLoading(false)
        }
      })
    return () => {
      cancelled = true
    }
  }, [selectedChild?.id, selectedChild?.status, onLoadTranscript, lang])

  useEffect(() => {
    if (!selectedChild) return
    const previousFocus = document.activeElement instanceof HTMLElement ? document.activeElement : null
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.preventDefault()
        onClose()
      }
    }
    document.addEventListener('keydown', onKeyDown)
    return () => {
      document.removeEventListener('keydown', onKeyDown)
      previousFocus?.focus()
    }
  }, [selectedChild, onClose])

  if (!selectedChild) return null

  return (
    <div
      className="ai-v3-subagent-transcript-backdrop"
      role="dialog"
      aria-modal="true"
      aria-label={tV3Panel(lang, 'subagentTranscriptTitle')}
      data-testid="agent-subagent-transcript-drawer"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose()
      }}
    >
      <div className="ai-v3-subagent-transcript-sheet">
        <div className="ai-v3-subagent-transcript-head">
          <div className="ai-v3-subagent-transcript-title-row">
            <SubagentStatusIndicator
              status={selectedChild.status}
              lastTurnCompleted={selectedChild.lastTurnCompleted}
            />
            <span className="ai-v3-subagent-transcript-name">
              {selectedChild.name || selectedChild.childSessionId || selectedChild.id}
            </span>
            {selectedChild.role && (
              <span className="ai-v3-subagent-role-badge">{selectedChild.role}</span>
            )}
          </div>
          <button
            type="button"
            className="ai-v3-icon-btn ai-v3-header-icon-only ai-v3-subagent-transcript-close"
            onClick={onClose}
            aria-label="关闭"
          >
            <X size={14} strokeWidth={1.75} aria-hidden />
          </button>
        </div>
        <div className="ai-v3-subagent-transcript-body">
          {transcriptLoading && (
            <div className="ai-v3-subagent-transcript-empty" data-state="loading">
              {tV3Panel(lang, 'subagentLoading')}
            </div>
          )}
          {!transcriptLoading && transcriptError && (
            <div className="ai-v3-subagent-transcript-error">{transcriptError}</div>
          )}
          {!transcriptLoading &&
            !transcriptError &&
            (!transcript || transcript.messages.length === 0) && (
              <div className="ai-v3-subagent-transcript-empty">
                {selectedChild.finalSummary || tV3Panel(lang, 'subagentNoMessages')}
              </div>
            )}
          {!transcriptLoading &&
            !transcriptError &&
            transcript &&
            transcript.messages.length > 0 && (
              <div className="ai-v3-subagent-transcript-messages">
                {transcript.messages.map((msg) => {
                  const msgTools: AiToolActivity[] = (msg.toolCalls ?? []).map((call) => ({
                    id: call.toolCallId,
                    name: call.toolName,
                    summary: '已调用',
                    phase: 'done',
                    arguments: call.arguments,
                  }))
                  if (msg.role === 'tool') {
                    const toolRow: AiToolActivity = {
                      id: msg.toolCallId ?? msg.messageId,
                      name: msg.toolName ?? 'tool',
                      summary: msg.isError ? tV3Panel(lang, 'toolErrorBadge') : '已完成',
                      phase: msg.isError ? 'failed' : 'done',
                      isError: msg.isError,
                      arguments: msg.toolArguments,
                      output: msg.text,
                    }
                    return (
                      <AiV3ToolCallRow
                        key={msg.messageId}
                        rowKey={`tr-${msg.messageId}`}
                        tool={toolRow}
                        expandedToolId={expandedToolId}
                        onToggleTool={(k) =>
                          setExpandedToolId((cur) => (cur === k ? null : k))
                        }
                        onOpenFile={onOpenFile}
                        lang={lang}
                      />
                    )
                  }
                  return (
                    <div
                      key={msg.messageId}
                      className={`ai-v3-subagent-transcript-msg role-${msg.role}`}
                    >
                      <div className="ai-v3-subagent-transcript-role">{msg.role}</div>
                      {msg.text.trim() && (
                        <div className="ai-v3-subagent-transcript-text">{msg.text}</div>
                      )}
                      {msgTools.map((t, idx) => (
                        <AiV3ToolCallRow
                          key={`${msg.messageId}-${idx}`}
                          rowKey={`tr-${msg.messageId}-${idx}`}
                          tool={t}
                          expandedToolId={expandedToolId}
                          onToggleTool={(k) =>
                            setExpandedToolId((cur) => (cur === k ? null : k))
                          }
                          onOpenFile={onOpenFile}
                          lang={lang}
                        />
                      ))}
                    </div>
                  )
                })}
              </div>
            )}
        </div>
      </div>
    </div>
  )
}

export function AiV3SubagentCatalog({
  subagents,
  lang,
  selectedChild,
  onSelectChild,
  onStopSubtask,
  onLoadTranscript,
  onOpenFile,
  renderDrawer = true,
}: AiV3SubagentCatalogProps): React.JSX.Element | null {
  const [open, setOpen] = useState(false)
  const [nowMs, setNowMs] = useState(() => Date.now())
  const rootRef = useRef<HTMLDivElement>(null)
  const triggerRef = useRef<HTMLButtonElement>(null)

  const runningCount = useMemo(
    () => subagents.filter((s) => s.status === 'running' || s.status === 'stopping').length,
    [subagents],
  )
  const treeItems = useMemo(() => buildTreeOrder(subagents), [subagents])

  useEffect(() => {
    if (!open || runningCount === 0) return
    setNowMs(Date.now())
    const timer = window.setInterval(() => setNowMs(Date.now()), 1000)
    return () => window.clearInterval(timer)
  }, [open, runningCount])

  useEffect(() => {
    if (!open) return
    const onPointerDown = (event: PointerEvent) => {
      if (!rootRef.current?.contains(event.target as Node)) setOpen(false)
    }
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.preventDefault()
        setOpen(false)
        triggerRef.current?.focus()
      }
    }
    document.addEventListener('pointerdown', onPointerDown)
    document.addEventListener('keydown', onKeyDown)
    return () => {
      document.removeEventListener('pointerdown', onPointerDown)
      document.removeEventListener('keydown', onKeyDown)
    }
  }, [open])

  if (subagents.length === 0 && (!renderDrawer || !selectedChild)) return null

  const triggerLabel =
    runningCount > 0
      ? tV3Panel(lang, 'subagentCatalogRunning')
          .replace('{count}', String(subagents.length))
          .replace('{running}', String(runningCount))
      : tV3Panel(lang, 'subagentCatalogCount').replace('{count}', String(subagents.length))

  return (
    <>
      {subagents.length > 0 && (
        <div className="ai-v3-subagent-catalog" ref={rootRef}>
          <button
            ref={triggerRef}
            type="button"
            className={`ai-v3-icon-btn ai-v3-subagent-catalog-trigger${runningCount > 0 ? ' is-running' : ''}`}
            aria-haspopup="dialog"
            aria-expanded={open}
            data-testid="agent-subagent-catalog-trigger"
            onClick={() => setOpen((v) => !v)}
          >
            {runningCount > 0 && (
              <SubagentStatusIndicator status="running" />
            )}
            <span>{triggerLabel}</span>
          </button>

          {open && (
            <div
              className="ai-v3-subagent-catalog-popover"
              role="dialog"
              aria-label={tV3Panel(lang, 'subagentCatalogTitle')}
              data-testid="agent-subagent-catalog-popover"
            >
              <div className="ai-v3-subagent-catalog-header">
                <span>{tV3Panel(lang, 'subagentCatalogTitle')}</span>
                <span className="ai-v3-subagent-catalog-summary">{triggerLabel}</span>
              </div>
              <div className="ai-v3-subagent-catalog-rows" role="tree">
                {treeItems.map(({ sub, depth }) => {
                  const displayName = sub.name || sub.childSessionId || sub.id
                  const tokens = formatSubagentTokens(sub.tokenUsage) ?? sub.budgetUsed
                  const elapsed = computeSubagentElapsedMs(sub, nowMs)
                  const duration = elapsed !== undefined ? formatSubagentDuration(elapsed) : undefined
                  const canStop =
                    Boolean(onStopSubtask) &&
                    sub.status === 'running' &&
                    Boolean(sub.cancellable) &&
                    !sub.stopPending
                  return (
                    <div
                      key={sub.id}
                      className="ai-v3-subagent-catalog-row"
                      role="treeitem"
                      style={{ paddingLeft: `${10 + depth * 14}px` }}
                    >
                      <button
                        type="button"
                        className="ai-v3-subagent-catalog-row-btn"
                        onClick={() => {
                          setOpen(false)
                          onSelectChild(sub)
                        }}
                      >
                        <SubagentStatusIndicator
                          status={sub.status}
                          lastTurnCompleted={sub.lastTurnCompleted}
                        />
                        <span className="ai-v3-subagent-catalog-row-text">
                          <span className="ai-v3-subagent-catalog-row-title">{displayName}</span>
                          {sub.role && (
                            <span className="ai-v3-subagent-catalog-row-meta">{sub.role}</span>
                          )}
                        </span>
                        <span className="ai-v3-subagent-card-metrics">
                          {tokens && <span className="ai-v3-metric-tokens">{tokens}</span>}
                          {duration && <span className="ai-v3-metric-duration">{duration}</span>}
                        </span>
                      </button>
                      {canStop && (
                        <button
                          type="button"
                          className="ai-v3-msg-action-btn ai-v3-subagent-stop-btn"
                          onClick={(e) => {
                            e.stopPropagation()
                            void onStopSubtask?.(sub)
                          }}
                        >
                          {tV3Panel(lang, 'subagentStop')}
                        </button>
                      )}
                    </div>
                  )
                })}
              </div>
            </div>
          )}
        </div>
      )}

      {renderDrawer && (
        <AiV3SubagentTranscriptDrawer
          selectedChild={selectedChild}
          lang={lang}
          onClose={() => onSelectChild(null)}
          onLoadTranscript={onLoadTranscript}
          onOpenFile={onOpenFile}
        />
      )}
    </>
  )
}
