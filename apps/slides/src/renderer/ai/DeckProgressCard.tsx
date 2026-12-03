import React, { useEffect, useRef, useState } from 'react'
import { V2Icon } from '@neuprose/ui'
import {
  deriveDeckProgressView,
  type DeckProgressSnapshot,
  type SubagentProgressSummary,
} from './deck-progress-view'
import { DeckStageStepper } from './DeckStageStepper'
import { OutlinePreviewCard, StyleDirectionCards } from './StyleDirectionCards'
import type { TFunc } from '../i18n/locale'

export interface DeckProgressCardProps {
  snapshot: DeckProgressSnapshot
  currentSlideIndex?: number
  onJumpToSlide?: (slideIndex: number) => void
  onSelectStyleDirection?: (directionId: string) => void
  t: TFunc
}

function subagentRoleToken(role?: string): string {
  switch (role) {
    case 'reading':
    case 'data':
    case 'writing':
    case 'visual':
    case 'review':
    case 'search':
    case 'master':
      return role
    default:
      return 'visual'
  }
}

function SubagentSummaryStrip({
  subagents,
  onJumpToSlide,
  t,
}: {
  subagents: readonly SubagentProgressSummary[]
  onJumpToSlide?: ((slideIndex: number) => void) | undefined
  t: TFunc
}): React.JSX.Element | null {
  if (subagents.length === 0) return null
  return (
    <div className="slides-subagents-section">
      <div className="slides-progress-subhead">
        <V2Icon name="agents" size={13} />
        <span>{t('aiSubagentsTitle')}</span>
      </div>
      <div className="slides-subagents-list">
        {subagents.map((sub) => {
          const roleClass = `role-${subagentRoleToken(sub.role)}`
          const isRunning = sub.status === 'running' || sub.status === 'stopping'
          return (
            <button
              key={sub.id}
              type="button"
              className={`slides-subagent-pill ${roleClass} status-${sub.status}`}
              onClick={() => {
                if (typeof sub.pageIndex === 'number') onJumpToSlide?.(sub.pageIndex)
              }}
              disabled={typeof sub.pageIndex !== 'number'}
            >

              <span className="slides-subagent-indicator" aria-hidden="true">
                {sub.status === 'completed' ? (
                  <V2Icon name="check" size={12} />
                ) : (
                  <span className={`slides-subagent-dot ${isRunning ? 'is-running' : ''}`} />
                )}
              </span>
              <span className="slides-subagent-name">{sub.name}</span>
              {sub.progressText && (
                <span className="slides-subagent-meta">{sub.progressText}</span>
              )}
            </button>
          )
        })}
      </div>
    </div>
  )
}

export function DeckProgressCard({
  snapshot,
  currentSlideIndex,
  onJumpToSlide,
  onSelectStyleDirection,
  t,
}: DeckProgressCardProps): React.JSX.Element {
  const view = deriveDeckProgressView(snapshot, t)
  const [selectedStageKey, setSelectedStageKey] = useState<string | null>(null)
  const needsAttention =
    view.head.tone === 'running' ||
    view.steps.some((s) => s.stepStatus === 'waiting-user') ||
    Boolean(view.styleDirections && view.styleDirections.length > 0)

  const [collapsed, setCollapsed] = useState(!needsAttention)
  const userToggledRef = useRef(false)

  useEffect(() => {
    if (!userToggledRef.current && needsAttention) {
      setCollapsed(false)
    }
  }, [needsAttention])

  const progressPct =
    view.completionRatio !== undefined ? Math.round(view.completionRatio * 100) : undefined
  const isRunning = view.head.tone === 'running'

  return (
    <section
      className={`slides-deck-progress-card tone-${view.head.tone}${collapsed ? ' is-collapsed' : ''}`}
      data-testid="slides-deck-progress-card"
      aria-label={view.head.text}
    >
      <div className="slides-progress-header">
        <button
          type="button"
          className="slides-progress-toggle"
          onClick={() => {
            userToggledRef.current = true
            setCollapsed((v) => !v)
          }}
          aria-expanded={!collapsed}
        >
          <span className={`slides-progress-status-icon tone-${view.head.tone}`} aria-hidden="true">
            {isRunning ? (
              <span className="slides-progress-spinner" />
            ) : view.head.tone === 'error' ? (
              <V2Icon name="error" size={14} />
            ) : (
              <V2Icon name="success" size={14} />
            )}
          </span>
          <span className="slides-progress-head-text">{view.head.text}</span>
          {progressPct !== undefined && (
            <span className="slides-progress-pct as-tabular">{progressPct}%</span>
          )}
          {view.routeLabel && (
            <span className="slides-route-pill" title={view.routeReason}>
              {view.routeLabel}
            </span>
          )}
          <span className="slides-progress-chevron" aria-hidden="true">
            <V2Icon name={collapsed ? 'chevron-right' : 'chevron-down'} size={13} />
          </span>
        </button>
        {progressPct !== undefined && (
          <div className="slides-progress-track" aria-hidden="true">
            <div
              className={`slides-progress-fill${isRunning ? ' is-running' : ''}`}
              style={{ width: `${Math.max(isRunning ? 8 : 0, progressPct)}%` }}
            />
          </div>
        )}
      </div>

      {!collapsed && (
        <div className="slides-progress-body">
          <DeckStageStepper
            steps={view.steps}
            activeStageKey={view.currentStage}
            selectedStageKey={selectedStageKey}
            onSelectStage={(key) => setSelectedStageKey(key)}
            t={t}
          />

          {view.styleDirections && view.styleDirections.length > 0 && (
            <StyleDirectionCards
              directions={view.styleDirections}
              onSelectDirection={onSelectStyleDirection}
              t={t}
            />
          )}

          {view.outline && (
            <OutlinePreviewCard
              outline={view.outline}
              onJumpToSlide={onJumpToSlide}
              t={t}
            />
          )}

          {view.pageChips && view.pageChips.length > 0 && (
            <div className="slides-page-chips-section">
              <div className="slides-progress-subhead">
                <V2Icon name="slide" size={13} />
                <span>{t('aiPageChipsTitle')}</span>
              </div>
              <div className="slides-page-chips-grid">
                {view.pageChips.map((chip) => {
                  const isCurrent = currentSlideIndex === chip.pageIndex
                  return (
                    <button
                      key={chip.pageIndex}
                      type="button"
                      className={`slides-page-chip status-${chip.status}${isCurrent ? ' is-current' : ''}`}
                      onClick={() => onJumpToSlide?.(chip.pageIndex)}
                      title={chip.error || chip.title}
                    >
                      {chip.subagentRole && (
                        <span
                          className={`slides-page-chip-role role-${subagentRoleToken(chip.subagentRole)}`}
                          aria-hidden="true"
                        />
                      )}
                      <span className="slides-page-chip-num as-tabular">
                        {chip.pageIndex + 1}
                      </span>
                      <span className="slides-page-chip-status" aria-hidden="true">
                        {chip.status === 'done' ? (
                          <V2Icon name="check" size={11} />
                        ) : chip.status === 'error' ? (
                          <V2Icon name="warning" size={11} />
                        ) : chip.status === 'running' ? (
                          <span className="slides-chip-dot-running" />
                        ) : (
                          <span className="slides-chip-dot-pending" />
                        )}
                      </span>
                    </button>
                  )
                })}
              </div>
            </div>
          )}

          {view.subagents && view.subagents.length > 0 && (
            <SubagentSummaryStrip
              subagents={view.subagents}
              onJumpToSlide={onJumpToSlide}
              t={t}
            />
          )}
        </div>
      )}
    </section>
  )
}
