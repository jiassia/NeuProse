import React, { useEffect, useId, useLayoutEffect, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import { clampAnchorMenuPosition, VIEWPORT_SAFE_MARGIN } from '../menu'
import { useDismissablePopover } from '../popover-dismiss'
import { PanelIcon } from './panel-icons'
import { aggregateUsage, usageFields } from './usage-projection'
import { agentModelLabels } from '../agent-model-labels'

type UsageSummary = NonNullable<ReturnType<typeof aggregateUsage>>
type Usage = Omit<UsageSummary, 'models' | 'unknownModelRequests'> & Partial<Pick<UsageSummary, 'models' | 'unknownModelRequests'>>

interface PopoverPosition {
  left: number
  top: number
  maxHeight: number
  transformOrigin: string
}

export function TurnUsagePopover({ usage }: { readonly usage: Usage }): React.JSX.Element {
  const [open, setOpen] = useState(false)
  const modelLabels = agentModelLabels()
  const [position, setPosition] = useState<PopoverPosition | null>(null)
  const triggerRef = useRef<HTMLButtonElement>(null)
  const popoverRef = useRef<HTMLDivElement>(null)
  const focusedRef = useRef(false)
  const popoverId = useId()

  useDismissablePopover(open, () => setOpen(false), {
    inside: () => [triggerRef.current, popoverRef.current],
  })

  useLayoutEffect(() => {
    if (!open) return
    const trigger = triggerRef.current
    const popover = popoverRef.current
    if (!trigger || !popover) return
    const feed = trigger.closest<HTMLElement>('.asp-feed')
    const panel = trigger.closest<HTMLElement>('.asp-panel')

    const updatePosition = () => {
      if (!trigger.isConnected || trigger.closest('[hidden]')) {
        setOpen(false)
        return
      }
      const anchor = trigger.getBoundingClientRect()
      const feedRect = feed?.getBoundingClientRect()
      if (feedRect && feedRect.width > 0 && feedRect.height > 0 &&
        (anchor.bottom <= feedRect.top || anchor.top >= feedRect.bottom ||
          anchor.right <= feedRect.left || anchor.left >= feedRect.right)) {
        setOpen(false)
        return
      }

      const viewport = {
        width: window.innerWidth || 1024,
        height: window.innerHeight || 768,
      }
      const gap = 6
      const spaceAbove = Math.max(0, anchor.top - gap - VIEWPORT_SAFE_MARGIN)
      const spaceBelow = Math.max(0, viewport.height - VIEWPORT_SAFE_MARGIN - anchor.bottom - gap)
      const naturalHeight = Math.max(
        popover.scrollHeight + popover.offsetHeight - popover.clientHeight,
        popover.offsetHeight,
        1,
      )
      const preferAbove = naturalHeight > spaceBelow && spaceAbove > spaceBelow
      const availableHeight = preferAbove ? spaceAbove : spaceBelow

      const maxHeight = availableHeight >= 48
        ? availableHeight
        : Math.max(0, viewport.height - VIEWPORT_SAFE_MARGIN * 2)
      const box = clampAnchorMenuPosition(
        anchor,
        { width: popover.offsetWidth || 258, height: Math.min(naturalHeight, maxHeight) },
        viewport,
        { align: 'end', gap },
      )
      const next = { left: box.left, top: box.top, maxHeight, transformOrigin: box.transformOrigin }
      setPosition((previous) => previous &&
        previous.left === next.left && previous.top === next.top &&
        previous.maxHeight === next.maxHeight && previous.transformOrigin === next.transformOrigin
        ? previous
        : next)
    }
    const onScroll = (event: Event) => {

      if (event.target instanceof Node && popover.contains(event.target)) return
      updatePosition()
    }

    updatePosition()
    window.addEventListener('resize', updatePosition)
    window.addEventListener('scroll', onScroll, true)
    const observer = typeof ResizeObserver === 'undefined' ? null : new ResizeObserver(updatePosition)
    observer?.observe(trigger)
    observer?.observe(popover)
    if (feed) observer?.observe(feed)
    if (panel) observer?.observe(panel)
    return () => {
      window.removeEventListener('resize', updatePosition)
      window.removeEventListener('scroll', onScroll, true)
      observer?.disconnect()
    }
  }, [open])

  useLayoutEffect(() => {
    if (!open) {
      focusedRef.current = false
      return
    }
    if (position && !focusedRef.current) {
      popoverRef.current?.focus({ preventScroll: true })
      focusedRef.current = true
    }
  }, [open, position])

  useEffect(() => {
    if (!open) return
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key !== 'Escape') return
      event.stopPropagation()
      setOpen(false)
      triggerRef.current?.focus({ preventScroll: true })
    }
    const onFocusIn = (event: FocusEvent) => {
      const target = event.target
      if (target instanceof Node && !triggerRef.current?.contains(target) && !popoverRef.current?.contains(target)) {
        setOpen(false)
      }
    }
    document.addEventListener('keydown', onKeyDown)
    document.addEventListener('focusin', onFocusIn)
    return () => {
      document.removeEventListener('keydown', onKeyDown)
      document.removeEventListener('focusin', onFocusIn)
    }
  }, [open])

  return (
    <div className="ai-usage-popover-wrap asp-popover-anchor">
      <button
        ref={triggerRef}
        type="button"
        className={`ai-v3-msg-action-btn asp-action${open ? ' is-active' : ''}`}
        aria-label="查看本次用量明细"
        aria-haspopup="dialog"
        aria-expanded={open}
        aria-controls={open ? popoverId : undefined}
        title="用量"
        onClick={() => setOpen((value) => !value)}
      >
        <PanelIcon name="chart" size={15} />
      </button>
      {open && createPortal(
        <div
          ref={popoverRef}
          id={popoverId}
          className="ai-usage-popover asp-popover"
          role="dialog"
          aria-label="本次用量明细"
          tabIndex={0}
          style={position ? {
            left: position.left,
            top: position.top,
            maxHeight: position.maxHeight,
            transformOrigin: position.transformOrigin,
          } : { visibility: 'hidden' }}
        >
          <div className="asp-popover-head">
            <span>本次用量</span>
            <span className="asp-popover-meta">{usage.modelRequests} 次请求</span>
          </div>
          {usage.modelRequests > 0 && (usage.models !== undefined || usage.unknownModelRequests !== undefined) && <div className="asp-usage-models" data-testid="agent-usage-models">
            <span>{modelLabels.usage}</span>
            {usage.models?.map(model => <div key={JSON.stringify([model.connection, model.id, model.vision])}>
              <bdi>{[model.connection, model.id].filter(Boolean).join(' · ')}</bdi>
              {' · '}{model.requests}{model.vision === undefined ? '' : ` · ${model.vision ? modelLabels.vision : modelLabels.text}`}
            </div>)}
            {(usage.unknownModelRequests ?? 0) > 0 && <div>{modelLabels.unknown} · {usage.unknownModelRequests}</div>}
          </div>}
          {usageFields.map(([field, label]) => {
            const val = usage.reported[field]
            return (
              <div key={field} className="asp-popover-row">
                <span>{label}</span>
                <strong>{val === undefined ? '未报告' : val.toLocaleString()}</strong>
              </div>
            )
          })}
        </div>,
        document.body,
      )}
    </div>
  )
}
