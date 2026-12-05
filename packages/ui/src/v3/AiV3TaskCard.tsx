import React from 'react'
import { V2Icon } from '../v2-sprite'
import type { DocumentKind, TaskCardState, TaskStatus } from './types'
import { formatSavedRevision } from './turn-grouping'
import { aggregateUsage, usageFields } from './usage-projection'
import { agentModelLabels } from '../agent-model-labels'

export interface AiV3TaskCardProps {

  readonly task: TaskCardState

  readonly documentKind?: DocumentKind | 'workspace' | undefined

  readonly onStopTask?: (() => void) | undefined

  readonly onUndoLastAction?: (() => void) | undefined
}

const STATUS_CONFIG: Record<
  TaskStatus,
  { readonly label: string; readonly className: string; readonly showPulse?: boolean }
> = {
  idle: { label: '空闲', className: 'idle' },
  running: { label: '执行中', className: 'running', showPulse: true },
  stopping: { label: '正在停止', className: 'stopping', showPulse: true },
  stopped: { label: '已停止写入', className: 'stopped' },
  completed: { label: '任务结束', className: 'completed' },
  partial: { label: '部分完成 (已留草稿)', className: 'partial' },
  ready: { label: '已通过约定检查 (未保存)', className: 'ready' },
  saved: { label: '已保存', className: 'saved' },
  blocked: { label: '已阻塞', className: 'blocked' },
  failed: { label: '执行失败', className: 'failed' },
  interrupted: { label: '执行中断', className: 'interrupted' },
  unknown: { label: '状态未知 (查账中)', className: 'unknown' },
}

export function AiV3TaskCard({
  task,
  documentKind,
  onStopTask,
  onUndoLastAction,
}: AiV3TaskCardProps): React.JSX.Element {
  const statusMeta = STATUS_CONFIG[task.status] ?? STATUS_CONFIG.idle
  const usage = aggregateUsage(task.usage)
  const modelLabels = agentModelLabels()
  const subagentCount = task.subagents?.length ?? 0
  const runningSubagentCount =
    task.subagents?.filter((sub) => sub.status === 'running' || sub.status === 'stopping').length ?? 0

  return (
    <div className="ai-v3-task-card">

      <div className="ai-v3-task-header">
        <div style={{ flex: 1, minWidth: 0 }}>
          <h4 className="ai-v3-task-goal">{task.goal}</h4>
          {task.currentStep && <div className="ai-v3-task-step">{task.currentStep}</div>}
        </div>
        <div className={`ai-v3-status-badge ${statusMeta.className}`}>
          {statusMeta.showPulse && <span className="ai-v3-pulse-dot" />}
          <span>{statusMeta.label}</span>
        </div>
      </div>


      {task.status === 'stopping' && (
        <div className="ai-v3-notice-banner warning">
          <V2Icon name="warning" size={14} />
          <span>{task.stoppingNotice || '正在停止，正在核实最后一次修改并确认撤权屏障...'}</span>
        </div>
      )}


      {task.status === 'partial' && task.missingDataNotice && (
        <div className="ai-v3-notice-banner warning">
          <V2Icon name="warning" size={14} />
          <span>{task.missingDataNotice}</span>
        </div>
      )}


      {(task.visualReviewFailed || task.visualReviewed === false) && task.visualReviewNotice && (
        <div className={`ai-v3-notice-banner ${task.visualReviewFailed ? 'warning' : 'info'}`}>
          <V2Icon name={task.visualReviewFailed ? 'warning' : 'info'} size={14} />
          <span>{task.visualReviewNotice}</span>
        </div>
      )}


      {documentKind !== 'slides' && task.quality && (
        <div className="ai-v3-quality-section">
          {task.quality.checked.length > 0 && (
            <div className="ai-v3-quality-checked">
              <V2Icon name="check" size={14} />
              <span>已核查: {task.quality.checked.join(' · ')}</span>
            </div>
          )}
          {task.quality.notRun.length > 0 && (
            <div className="ai-v3-quality-pending">
              <V2Icon name="info" size={14} />
              <span>未执行检查: {task.quality.notRun.join(' · ')}</span>
            </div>
          )}
        </div>
      )}


      {task.completedItems && task.completedItems.length > 0 && (
        <div className="ai-v3-task-completed-line">
          <span>已完成: </span>
          {task.completedItems.join(' · ')}
        </div>
      )}


      {task.status === 'saved' && task.savedRevision && (
        <div className="ai-v3-task-saved-line">
          <V2Icon name="check" size={14} />
          文件已安全保存 (版本: {formatSavedRevision(task.savedRevision)}
          {task.savedTime ? ` · ${task.savedTime}` : ''})
        </div>
      )}


      {task.stillDirty && (
        <div className="ai-v3-notice-banner warning" style={{ marginTop: '4px' }}>
          <V2Icon name="warning" size={14} />
            <span>保存后有新修改 (有后续编辑未保存)</span>
        </div>
      )}

      <details className="ai-v3-usage-details">
        <summary>
          {task.subagents.length > 0 ? '累计用量' : '本次用量'} ·{' '}
          {usage
            ? `${usage.modelRequests} 次请求${
                usage.reported.totalTokens !== undefined
                  ? ` · ${usage.reported.totalTokens.toLocaleString()} tokens`
                  : ''
              }`
            : '未报告'}
        </summary>
        {usage && (
          <>
            {usage.modelRequests > 0 && <div className="asp-usage-models">
              <span>{modelLabels.usage}</span>
              {usage.models.map(model => <div key={JSON.stringify([model.connection, model.id, model.vision])}>
                <bdi>{[model.connection, model.id].filter(Boolean).join(' · ')}</bdi>
                {' · '}{model.requests}{model.vision === undefined ? '' : ` · ${model.vision ? modelLabels.vision : modelLabels.text}`}
              </div>)}
              {usage.unknownModelRequests > 0 && <div>{modelLabels.unknown} · {usage.unknownModelRequests}</div>}
            </div>}
            <div style={{ opacity: 0.78 }}>
              说明：每轮工具调用会触发一次完整模型请求（含系统指令、工具定义与上下文），以下为各次真实请求累加统计。
            </div>
            <div>
              已报告 {usage.reportedRequests} 次 · 未报告 {usage.unknownRequests} 次 · 待报告{' '}
              {usage.pendingRequests} 次
            </div>
            {usageFields.map(([field, label]) => (
              <div key={field}>
                {label}：
                {usage.reported[field] === undefined ? (
                  '未报告'
                ) : (
                  <>
                    {usage.reported[field]} token ·{' '}
                    {usage.fieldReportedRequests[field] === undefined
                      ? '覆盖次数未报告'
                      : `${usage.fieldReportedRequests[field]}/${usage.modelRequests} 次已报告`}
                  </>
                )}
              </div>
            ))}
          </>
        )}
      </details>


      {subagentCount > 0 && (
        <div className="ai-v3-subagent-section">
          <div className="ai-v3-subagent-count-line">
            <span>主代理已委派 {subagentCount} 个子任务</span>
            {runningSubagentCount > 0 && (
              <span className="ai-v3-subagent-count-running">· {runningSubagentCount} 运行中</span>
            )}
          </div>
        </div>
      )}


      {task.impacts && task.impacts.length > 0 && (
        <div className="ai-v3-impact-card">
          <div className="ai-v3-impact-header">
            <span>文档变更影响 ({task.impacts.length})</span>
            {onUndoLastAction && (
              <button
                type="button"
                className="ai-v3-btn-undo"
                onClick={onUndoLastAction}
                title="撤销上一次提交的变更"
              >
                撤销
              </button>
            )}
          </div>
          <ul className="ai-v3-impact-list">
            {task.impacts.map((imp, idx) => (
              <li key={idx}>
                <strong>{imp.target}:</strong> {imp.summary}
              </li>
            ))}
          </ul>
        </div>
      )}
    </div>
  )
}
