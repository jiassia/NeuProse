import { LANGS } from '@neuprose/i18n'
import { describe, expect, it } from 'vitest'
import { addTokenUsage, formatTokenCount } from '../src/AiUsageChip'
import { AI_USAGE_LABELS } from '../src/strings-ai-usage'
import { aggregateUsage } from '../src/v3/usage-projection'
import type { AgentUsageProjection } from '../../agent-runtime/src/ui-contracts'

describe('formatTokenCount', () => {
  it('keeps small counts verbatim', () => {
    expect(formatTokenCount(0)).toBe('0')
    expect(formatTokenCount(999)).toBe('999')
  })

  it('abbreviates thousands and millions', () => {
    expect(formatTokenCount(1000)).toBe('1k')
    expect(formatTokenCount(1234)).toBe('1.2k')
    expect(formatTokenCount(1234567)).toBe('1.2M')
    expect(formatTokenCount(2_000_000)).toBe('2M')
  })
})

describe('addTokenUsage', () => {
  it('sums both sides across turns', () => {
    expect(
      addTokenUsage(addTokenUsage(undefined, { inputTokens: 100, outputTokens: 10 }), {
        inputTokens: 250,
        outputTokens: 35,
      }),
    ).toEqual({ inputTokens: 350, outputTokens: 45 })
  })

  it('keeps sides the provider never reported absent instead of zeroing them', () => {
    expect(addTokenUsage(undefined, { inputTokens: 5 })).toEqual({ inputTokens: 5 })
    expect(addTokenUsage({ inputTokens: 5 }, { outputTokens: 7 })).toEqual({
      inputTokens: 5,
      outputTokens: 7,
    })
  })

  it('does not mutate the accumulator', () => {
    const prev = { inputTokens: 1, outputTokens: 1 }
    addTokenUsage(prev, { inputTokens: 2, outputTokens: 2 })
    expect(prev).toEqual({ inputTokens: 1, outputTokens: 1 })
  })
})

describe('AI_USAGE_LABELS', () => {
  it('covers every ui language', () => {
    expect(Object.keys(AI_USAGE_LABELS).sort()).toEqual([...LANGS].sort())
    for (const [lang, labels] of Object.entries(AI_USAGE_LABELS)) {
      expect(labels.runTitle.length, lang).toBeGreaterThan(0)
      expect(labels.sessionTitle.length, lang).toBeGreaterThan(0)
    }
  })
})

it('shows per-model request counts without double-counting a shared budget or filling unknown usage with zero', () => {
  const base: AgentUsageProjection = { runId: 'writer', budgetGroupId: 'shared', source: 'sdk', modelRequests: 3,
    reportedRequests: 0, unknownRequests: 3, pendingRequests: 0, reported: {}, fieldReportedRequests: {},
    models: [{ id: 'writer', connection: 'custom', requests: 2 }, { id: 'planner', connection: 'custom', requests: 1 }] }
  const result = aggregateUsage([base, { ...base, runId: 'workflow' }, { ...base, runId: 'legacy', budgetGroupId: 'old', modelRequests: 1, models: [] }])
  expect(result).toMatchObject({ modelRequests: 4, unknownModelRequests: 1, models: base.models, reported: {} })
  expect(result?.reported.totalTokens).toBeUndefined()
})
