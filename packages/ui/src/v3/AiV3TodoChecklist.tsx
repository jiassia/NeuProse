import React from 'react'
import { PanelIcon } from './panel-icons'
import type { TodoChecklistItem, TodoStatus } from './todo-checklist'

export type TodoChecklistRunState = 'active' | 'finished' | 'unknown'

const STATUS_LABEL: Record<TodoStatus, string> = {
  pending: '待开始',
  in_progress: '进行中',
  completed: '已完成',
  unknown: '状态未知',
}

export function AiV3TodoChecklist({
  items,
  runState = 'unknown',
}: {
  readonly items: readonly TodoChecklistItem[]
  readonly runState?: TodoChecklistRunState
}): React.JSX.Element {
  const completed = items.filter((item) => item.status === 'completed').length
  return (
    <section className="asp-todo" aria-label="任务清单">
      <div className="asp-todo-head">
        <span className="asp-todo-title">任务清单</span>
        <span className="asp-todo-count">{items.length ? `${completed}/${items.length} 已完成` : '0 项'}</span>
      </div>
      {items.length ? (
        <ul className="asp-todo-list" {...(items.length > 6 ? { tabIndex: 0 } : {})}>
          {items.map((item, index) => {

            const displayStatus = item.status === 'in_progress' || item.status === 'pending'
              ? runState === 'finished' ? 'unfinished' : runState === 'unknown' ? 'unknown' : item.status
              : item.status
            const label = displayStatus === 'unfinished'
              ? '未标记完成'
              : displayStatus === 'unknown' && item.status !== 'unknown'
                ? '状态待确认'
                : STATUS_LABEL[displayStatus]
            return <li className={`asp-todo-item status-${displayStatus}`} key={index}>
              <span className="asp-todo-mark" aria-hidden="true">
                {displayStatus === 'completed' ? <PanelIcon name="check" size={12} /> : displayStatus === 'unknown' ? '?' : null}
              </span>
              <span className="asp-todo-content">{item.content}</span>
              <span className="asp-todo-state">{label}</span>
            </li>
          })}
        </ul>
      ) : (
        <div className="asp-todo-empty">暂无任务</div>
      )}
    </section>
  )
}
