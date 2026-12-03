import type { AgentTokenUsage } from '../../../../packages/agent-runtime/src/ui-contracts'
import type { SubagentTask } from './types'

export function subagentTokenTotal(usage?: AgentTokenUsage): number {
  if (!usage) return 0
  if (typeof usage.totalTokens === 'number' && usage.totalTokens > 0) return usage.totalTokens
  return (
    (usage.inputTokens ?? 0) +
    (usage.outputTokens ?? 0) +
    (usage.cacheReadTokens ?? 0) +
    (usage.cacheWriteTokens ?? 0)
  )
}

export function formatTokenCount(total: number): string | undefined {
  if (total <= 0) return undefined
  if (total >= 1_000_000) return `${(total / 1_000_000).toFixed(1)}M tok`
  if (total >= 1_000) return `${(total / 1_000).toFixed(1)}K tok`
  return `${total} tok`
}

export function formatSubagentTokens(usage?: AgentTokenUsage): string | undefined {
  return formatTokenCount(subagentTokenTotal(usage))
}

export function formatSubagentDuration(ms: number): string {
  const sec = Math.max(0, Math.floor(ms / 1000))
  if (sec < 60) return `${sec}s`
  const min = Math.floor(sec / 60)
  const remSec = sec % 60
  if (min < 60) return `${min}m ${remSec}s`
  const hr = Math.floor(min / 60)
  const remMin = min % 60
  return `${hr}h ${remMin}m`
}

export function computeSubagentElapsedMs(sub: SubagentTask, nowMs: number): number | undefined {
  const startMs = sub.startedAt ? Date.parse(sub.startedAt) : NaN
  if (!Number.isFinite(startMs)) return undefined
  const endMs =
    sub.status === 'running' || sub.status === 'stopping'
      ? nowMs
      : sub.endedAt
        ? Date.parse(sub.endedAt)
        : nowMs
  if (!Number.isFinite(endMs)) return undefined
  return Math.max(0, endMs - startMs)
}
