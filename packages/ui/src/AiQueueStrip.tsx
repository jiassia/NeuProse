import React, { useEffect, useRef, useState } from 'react'
import { IconBroom, IconChevronDown, IconPause, IconPencil, IconPlay, IconTrash } from './icons'
import type { AiQueueStripLabels } from './strings-ai-queue'

const DRAG_HOLD_MS = 220

const DRAG_SLOP_PX = 4

export function moveWithin<T>(items: readonly T[], from: number, to: number): T[] {
  if (from < 0 || from >= items.length) return [...items]
  const target = Math.max(0, Math.min(items.length - 1, to))
  if (target === from) return [...items]
  const next = [...items]
  next.splice(target, 0, ...next.splice(from, 1))
  return next
}

export function AiQueueStrip({
  items,
  labels,
  paused = false,
  onTogglePause,
  onUpdate,
  onMove,
  onRemove,
  onClear,
}: {
  readonly items: ReadonlyArray<{ readonly id: string; readonly text: string }>
  readonly labels: AiQueueStripLabels

  readonly paused?: boolean
  readonly onTogglePause?: () => void
  readonly onUpdate: (id: string, text: string) => void

  readonly onMove?: (id: string, toIndex: number) => void
  readonly onRemove: (id: string) => void
  readonly onClear: () => void
}): React.JSX.Element | null {
  const [open, setOpen] = useState(false)
  const [editingId, setEditingId] = useState<string | null>(null)
  const [draft, setDraft] = useState('')
  const editRef = useRef<HTMLInputElement | null>(null)
  const listRef = useRef<HTMLUListElement | null>(null)
  const [drag, setDrag] = useState<{ id: string; overIndex: number } | null>(null)

  const dragRef = useRef<{ id: string; overIndex: number } | null>(null)
  const endPointerRef = useRef<(() => void) | null>(null)

  useEffect(() => {
    if (editingId) editRef.current?.focus()
  }, [editingId])

  useEffect(() => () => endPointerRef.current?.(), [])

  if (items.length === 0) return null

  const setDragBoth = (next: { id: string; overIndex: number } | null) => {
    dragRef.current = next
    setDrag(next)
  }

  const indexAt = (clientY: number) => {
    const rows = Array.from(listRef.current?.querySelectorAll('li.ai-queue-item') ?? [])
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i]!.getBoundingClientRect()
      if (clientY < r.top + r.height / 2) return i
    }
    return rows.length - 1
  }

  const beginPress = (id: string, clientY: number) => {
    if (!onMove) return
    const timer = window.setTimeout(
      () => setDragBoth({ id, overIndex: indexAt(clientY) }),
      DRAG_HOLD_MS,
    )
    const move = (e: PointerEvent) => {
      if (dragRef.current) setDragBoth({ id, overIndex: indexAt(e.clientY) })

      else if (Math.abs(e.clientY - clientY) > DRAG_SLOP_PX) end()
    }
    const end = () => {
      const held = dragRef.current
      window.clearTimeout(timer)
      window.removeEventListener('pointermove', move)
      window.removeEventListener('pointerup', end)
      window.removeEventListener('pointercancel', end)
      endPointerRef.current = null
      if (held) {
        setDragBoth(null)
        onMove(held.id, held.overIndex)
      }
    }
    endPointerRef.current = end
    window.addEventListener('pointermove', move)
    window.addEventListener('pointerup', end)
    window.addEventListener('pointercancel', end)
  }

  const commitEdit = () => {
    if (!editingId) return
    const text = draft.trim()
    if (text) onUpdate(editingId, text)
    setEditingId(null)
  }

  const from = drag ? items.findIndex((i) => i.id === drag.id) : -1
  const shown = drag && from >= 0 ? moveWithin(items, from, drag.overIndex) : items

  const onRowKeyDown = (e: React.KeyboardEvent<HTMLLIElement>, id: string, index: number) => {
    if (!e.altKey) return
    if (e.key === 'ArrowUp' || e.key === 'ArrowDown') {
      e.preventDefault()
      onMove?.(id, index + (e.key === 'ArrowUp' ? -1 : 1))
    }
  }

  return (
    <div className="ai-queue-strip" data-paused={paused ? 'true' : undefined}>
      <div className="ai-queue-head">
        <button
          type="button"
          className="ai-queue-toggle"
          onClick={() => setOpen((v) => !v)}
          aria-expanded={open}
        >
          <IconChevronDown size={12} />
          {labels.queuedCount(items.length)}
        </button>
        {paused && <span className="ai-queue-hint">{labels.pausedHint}</span>}
        {onTogglePause && (
          <button
            type="button"
            className="ai-queue-pause"
            onClick={onTogglePause}
            aria-pressed={paused}
            data-tip={paused ? labels.resumeTitle : labels.pauseTitle}
            aria-label={paused ? labels.resumeTitle : labels.pauseTitle}
          >
            {paused ? <IconPlay size={13} /> : <IconPause size={13} />}
          </button>
        )}
        <button
          type="button"
          className="ai-queue-clear"
          onClick={onClear}
          data-tip={labels.clearTitle}
          aria-label={labels.clearTitle}
        >
          <IconBroom size={13} />
        </button>
      </div>
      {open && (
        <ul className={`ai-queue-items${drag ? ' ai-queue-dragging' : ''}`} ref={listRef}>
          {shown.map((item) => {
            const index = shown.indexOf(item)
            return (
              <li
                key={item.id}
                className="ai-queue-item"
                tabIndex={0}
                data-tip={onMove ? labels.moveTitle : undefined}
                data-dragging={drag?.id === item.id ? 'true' : undefined}
                onKeyDown={(e) => onRowKeyDown(e, item.id, index)}
                onPointerDown={(e) => {

                  if ((e.target as HTMLElement).closest('button')) return
                  beginPress(item.id, e.clientY)
                }}
              >
                {editingId === item.id ? (
                  <input
                    ref={editRef}
                    className="ai-queue-edit"
                    value={draft}
                    dir="auto"
                    onChange={(e) => setDraft(e.target.value)}
                    onBlur={commitEdit}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter' && !e.nativeEvent.isComposing) {
                        e.preventDefault()
                        commitEdit()
                      } else if (e.key === 'Escape') {
                        e.preventDefault()
                        setEditingId(null)
                      }
                    }}
                  />
                ) : (
                  <span className="ai-queue-text" dir="auto">
                    {item.text}
                  </span>
                )}
                {editingId === item.id ? null : (
                  <>
                    <button
                      type="button"
                      className="ai-queue-action"
                      onClick={() => {
                        setDraft(item.text)
                        setEditingId(item.id)
                      }}
                      data-tip={labels.editTitle}
                      aria-label={labels.editTitle}
                    >
                      <IconPencil size={13} />
                    </button>
                    <button
                      type="button"
                      className="ai-queue-action"
                      onClick={() => onRemove(item.id)}
                      data-tip={labels.removeTitle}
                      aria-label={labels.removeTitle}
                    >
                      <IconTrash size={13} />
                    </button>
                  </>
                )}
              </li>
            )
          })}
        </ul>
      )}
    </div>
  )
}
