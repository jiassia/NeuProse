import React from 'react'
import { V2Icon } from '@neuprose/ui'
import type { DeckProgressStepView, StepStatus } from './deck-progress-view'
import type { TFunc } from '../i18n/locale'

export interface DeckStageStepperProps {
  steps: readonly DeckProgressStepView[]
  activeStageKey?: string | undefined
  selectedStageKey?: string | null | undefined
  onSelectStage?: (key: string) => void
  t: TFunc
}

function StepStatusIcon({ status }: { status: StepStatus }): React.JSX.Element {
  if (status === 'done') {
    return (
      <span className="slides-stepper-icon is-done" aria-hidden="true">
        <V2Icon name="check" size={12} />
      </span>
    )
  }
  if (status === 'error') {
    return (
      <span className="slides-stepper-icon is-error" aria-hidden="true">
        <V2Icon name="error" size={12} />
      </span>
    )
  }
  if (status === 'waiting-user') {
    return (
      <span className="slides-stepper-icon is-waiting" aria-hidden="true">
        <V2Icon name="clock" size={12} />
      </span>
    )
  }
  if (status === 'stopped') {
    return (
      <span className="slides-stepper-icon is-stopped" aria-hidden="true">
        <V2Icon name="stop" size={12} />
      </span>
    )
  }
  if (status === 'running') {
    return <span className="slides-stepper-pulse" aria-hidden="true" />
  }
  return <span className="slides-stepper-dot-pending" aria-hidden="true" />
}

export function DeckStageStepper({
  steps,
  activeStageKey,
  selectedStageKey,
  onSelectStage,
  t,
}: DeckStageStepperProps): React.JSX.Element | null {
  if (steps.length === 0) return null

  const activeStep =
    steps.find((s) => s.key === selectedStageKey) ??
    steps.find((s) => s.key === activeStageKey) ??
    steps.find((s) => s.stepStatus === 'running' || s.stepStatus === 'waiting-user') ??
    steps.find((s) => s.stepStatus === 'error') ??
    steps[steps.length - 1]

  return (
    <div className="slides-stepper-wrap" role="list" aria-label={t('aiProgressTitle')}>
      <div className="slides-stepper-rail">
        {steps.map((step) => {
          const isSelected = activeStep?.key === step.key
          return (
            <button
              key={step.key}
              type="button"
              role="listitem"
              className={`slides-stepper-node status-${step.stepStatus}${isSelected ? ' is-selected' : ''}`}
              aria-current={step.stepStatus === 'running' ? 'step' : undefined}
              onClick={() => onSelectStage?.(step.key)}
              title={step.summary || step.label}
            >
              <StepStatusIcon status={step.stepStatus} />
              <span className="slides-stepper-label">{step.label}</span>
            </button>
          )
        })}
      </div>
      {activeStep && (activeStep.summary || activeStep.detail) && (
        <div className={`slides-stepper-detail status-${activeStep.stepStatus}`}>
          <span className="slides-stepper-detail-text">
            {activeStep.detail || activeStep.summary}
          </span>
        </div>
      )}
    </div>
  )
}
