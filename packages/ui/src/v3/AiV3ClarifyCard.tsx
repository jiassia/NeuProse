import React, { useEffect, useRef, useState } from 'react'
import type {
  AgentInteractionProjection,
  AgentInteractionQuestion,
} from '../../../../packages/agent-runtime/src/ui-contracts'

export interface AiV3ClarifyCardProps {
  readonly interaction: AgentInteractionProjection
  readonly onAnswer: (
    interactionId: string,
    answer: string,
    decision?: 'allow' | 'allow-task' | 'deny' | 'cancel',
  ) => void
}

const DECIDE_FOR_ME_VALUE = '__AI_DECIDE_FOR_ME__'
const DECIDE_FOR_ME_LABEL = '由你决定'

function normalizeQuestions(interaction: AgentInteractionProjection): AgentInteractionQuestion[] {
  if (interaction.questions && interaction.questions.length > 0) {
    return [...interaction.questions]
  }
  return [
    {
      id: 'q_1',
      label: interaction.prompt,
      multi: false,
      options: (interaction.options ?? []).map((label) => ({ label })),
    },
  ]
}

export function AiV3ClarifyCard({
  interaction,
  onAnswer,
}: AiV3ClarifyCardProps): React.JSX.Element {
  const isExpired = new Date(interaction.expiresAt).getTime() <= Date.now()
  const questions = normalizeQuestions(interaction)
  const hasStructuredQuestions = Boolean(interaction.questions && interaction.questions.length > 0)

  const [qIdx, setQIdx] = useState(0)
  const [furthest, setFurthest] = useState(0)
  const [slideDir, setSlideDir] = useState<'next' | 'prev'>('next')
  const [picked, setPicked] = useState<Record<string, Set<string>>>({})
  const [other, setOther] = useState<Record<string, string>>({})

  const pickedRef = useRef(picked)
  pickedRef.current = picked
  const otherRef = useRef(other)
  otherRef.current = other
  const advanceTimerRef = useRef<number | null>(null)

  const cancelAdvance = () => {
    if (advanceTimerRef.current !== null) {
      window.clearTimeout(advanceTimerRef.current)
      advanceTimerRef.current = null
    }
  }

  useEffect(() => cancelAdvance, [])

  const goTo = (index: number) => {
    cancelAdvance()
    const clamped = Math.max(0, Math.min(index, questions.length - 1))
    setSlideDir(clamped >= qIdx ? 'next' : 'prev')
    setQIdx(clamped)
    setFurthest((prev) => Math.max(prev, clamped))
  }

  const submitAll = () => {
    cancelAdvance()
    if (!hasStructuredQuestions && questions.length === 1) {
      const q = questions[0]!
      const chosen = [...(pickedRef.current[q.id] ?? [])].map((val) =>
        val === DECIDE_FOR_ME_VALUE ? DECIDE_FOR_ME_LABEL : val,
      )
      const custom = (otherRef.current[q.id] ?? '').trim()
      if (custom) chosen.push(custom)
      const text = chosen.join('、') || DECIDE_FOR_ME_LABEL
      onAnswer(interaction.interactionId, text)
      return
    }

    const answers = questions.map((q) => {
      const chosen = [...(pickedRef.current[q.id] ?? [])]
      const custom = (otherRef.current[q.id] ?? '').trim()
      const hasDecide = chosen.includes(DECIDE_FOR_ME_VALUE)
      const selected = hasDecide ? [] : chosen
      const customText = hasDecide
        ? '由 AI 自行决定最优方案'
        : custom
          ? custom
          : selected.length === 0
            ? '由 AI 自行决定最优方案'
            : undefined
      return {
        id: q.id,
        selected,
        ...(customText ? { custom: customText } : {}),
      }
    })
    onAnswer(interaction.interactionId, JSON.stringify({ __clarifyAnswers: answers }))
  }

  const scheduleAdvance = (from: number) => {
    cancelAdvance()
    const isLastQuestion = from >= questions.length - 1
    advanceTimerRef.current = window.setTimeout(() => {
      advanceTimerRef.current = null
      if (isLastQuestion) submitAll()
      else goTo(from + 1)
    }, 240)
  }

  const toggleOption = (qid: string, value: string, multi?: boolean, exclusive?: boolean) => {
    setPicked((prev) => {
      const current = new Set(prev[qid] ?? [])
      if (multi) {
        if (exclusive) {
          current.clear()
          current.add(value)
        } else {
          current.delete(DECIDE_FOR_ME_VALUE)
          if (current.has(value)) current.delete(value)
          else current.add(value)
        }
      } else {
        current.clear()
        current.add(value)
      }
      return { ...prev, [qid]: current }
    })
  }

  if (interaction.kind === 'approval') {
    return (
      <div
        className={`ai-clarify-card ai-clarify-approval${isExpired ? ' expired' : ''}`}
        data-testid={`interaction-${interaction.interactionId}`}
      >
        <div className="ai-clarify-head">
          <span className="ai-clarify-head-label">请求确认操作权限</span>
          {isExpired && <span className="ai-v3-interaction-expired">[已过期]</span>}
        </div>
        <div className="ai-clarify-approval-prompt">{interaction.prompt}</div>
        {!isExpired && (
          <div className="ai-clarify-actions">
            <span className="ai-clarify-actions-btns">
              <button
                type="button"
                className="ai-clarify-skip"
                data-testid="approval-cancel"
                onClick={() => onAnswer(interaction.interactionId, 'cancel', 'cancel')}
              >
                取消
              </button>
              <button
                type="button"
                className="ai-clarify-skip"
                data-testid="approval-deny"
                onClick={() => onAnswer(interaction.interactionId, 'deny', 'deny')}
              >
                拒绝
              </button>
              {interaction.allowTask && (
                <button
                  type="button"
                  className="ai-clarify-allow-task"
                  data-testid="approval-allow-task"
                  title="本任务内允许同类命令（按命令前缀记忆，仅限当前任务）"
                  onClick={() => onAnswer(interaction.interactionId, 'allow-task', 'allow-task')}
                >
                  本任务允许同类
                </button>
              )}
              <button
                type="button"
                className="ai-clarify-submit"
                data-testid="approval-allow"
                onClick={() => onAnswer(interaction.interactionId, 'allow', 'allow')}
              >
                批准
              </button>
            </span>
          </div>
        )}
      </div>
    )
  }

  const q = questions[Math.min(qIdx, questions.length - 1)]!
  const isLast = qIdx >= questions.length - 1
  const selSet = picked[q.id] ?? new Set<string>()
  const selCount = selSet.size
  const customValue = other[q.id] ?? ''
  const hasAnswer = selCount > 0 || customValue.trim().length > 0

  const renderOption = (value: string, label: string, description?: string, isDecide = false) => {
    const active = selSet.has(value)
    return (
      <button
        key={value}
        type="button"
        className={`ai-clarify-opt${q.multi ? ' multi' : ''}${active ? ' ai-clarify-opt-on' : ''}`}
        role={q.multi ? 'checkbox' : 'radio'}
        aria-checked={active}
        disabled={isExpired}
        onClick={() => {
          toggleOption(q.id, value, q.multi, isDecide)
          if (questions.length === 1 && !q.multi) {
            cancelAdvance()
            if (!hasStructuredQuestions) {
              onAnswer(interaction.interactionId, value)
            } else {
              onAnswer(
                interaction.interactionId,
                JSON.stringify({
                  __clarifyAnswers: [
                    {
                      id: q.id,
                      selected: isDecide ? [] : [value],
                      ...(isDecide ? { custom: '由 AI 自行决定最优方案' } : {}),
                    },
                  ],
                }),
              )
            }
            return
          }
          if (isDecide) {
            setOther((prev) => ({ ...prev, [q.id]: '' }))
            scheduleAdvance(qIdx)
          } else if (q.multi) {
            cancelAdvance()
          } else {
            scheduleAdvance(qIdx)
          }
        }}
      >
        <span className="ai-clarify-opt-box" aria-hidden="true" />
        <span className="ai-clarify-opt-text">
          <span className="ai-clarify-opt-label">{label}</span>
          {description && <span className="ai-clarify-opt-desc">{description}</span>}
        </span>
        {!q.multi && <span className="ai-clarify-opt-arrow" aria-hidden="true" />}
      </button>
    )
  }

  return (
    <div
      className={`ai-clarify-card${isExpired ? ' expired' : ''}`}
      data-testid={`interaction-${interaction.interactionId}`}
    >
      <div className="ai-clarify-head">
        <span className="ai-clarify-head-label">{q.header || '需求确认'}</span>
        {questions.length > 1 && (
          <>
            <span className="ai-clarify-head-progress" aria-live="polite">
              {`${qIdx + 1} / ${questions.length}`}
            </span>
            <span className="ai-clarify-head-arrows">
              <button
                type="button"
                className="ai-clarify-head-arrow"
                disabled={qIdx === 0 || isExpired}
                onClick={() => goTo(qIdx - 1)}
                aria-label="上一题"
              >
                ‹
              </button>
              <button
                type="button"
                className="ai-clarify-head-arrow"
                disabled={qIdx >= furthest || !hasAnswer || isExpired}
                onClick={() => goTo(qIdx + 1)}
                aria-label="下一题"
              >
                ›
              </button>
            </span>
          </>
        )}
        {isExpired && <span className="ai-v3-interaction-expired">[已过期]</span>}
      </div>

      <div key={q.id} className={`ai-clarify-q slide-${slideDir}`}>
        <div className="ai-clarify-question-head">
          <div className="ai-clarify-label">{q.label}</div>
          {q.multi && <span className="ai-clarify-multi-badge">可多选</span>}
        </div>
        {q.description && <div className="ai-clarify-desc">{q.description}</div>}

        {q.options.length > 0 && (
          <div className="ai-clarify-opts">
            {q.options.map((opt) => renderOption(opt.label, opt.label, opt.description, false))}
            {renderOption(DECIDE_FOR_ME_VALUE, DECIDE_FOR_ME_LABEL, '由助手根据内容自动选择最佳方案', true)}
          </div>
        )}

        <input
          type="text"
          maxLength={32000}
          disabled={isExpired}
          className="ai-clarify-other"
          placeholder={q.options.length > 0 ? '其他要求或补充说明（回车提交）...' : '输入你的回答（回车提交）...'}
          value={customValue}
          onChange={(event) => {
            cancelAdvance()
            const val = event.target.value
            setOther((prev) => ({ ...prev, [q.id]: val }))
            if (val.trim()) {
              setPicked((prev) => {
                const cur = new Set(prev[q.id] ?? [])
                cur.delete(DECIDE_FOR_ME_VALUE)
                return { ...prev, [q.id]: cur }
              })
            }
          }}
          onKeyDown={(event) => {
            if (event.nativeEvent.isComposing || event.keyCode === 229) return
            if (event.key === 'Enter' && customValue.trim()) {
              event.preventDefault()
              if (isLast) submitAll()
              else goTo(qIdx + 1)
            }
          }}
        />
      </div>

      {!isExpired && (
        <div className={`ai-clarify-actions${q.multi ? ' multi' : ''}`}>
          {q.multi && selCount > 0 && (
            <span className="ai-clarify-count">已选 {selCount} 项</span>
          )}
          <span className="ai-clarify-actions-btns">
            <button
              type="button"
              className="ai-clarify-skip"
              onClick={() => onAnswer(interaction.interactionId, 'cancel', 'cancel')}
            >
              跳过
            </button>
            {isLast ? (
              <button
                type="button"
                className="ai-clarify-submit"
                onClick={submitAll}
                disabled={!hasAnswer}
              >
                提交回答
              </button>
            ) : (
              <button
                type="button"
                className="ai-clarify-next"
                onClick={() => goTo(qIdx + 1)}
                disabled={!hasAnswer}
              >
                <span>下一题</span>
                <span aria-hidden="true">→</span>
              </button>
            )}
          </span>
        </div>
      )}
    </div>
  )
}
