import type { Lang } from '@neuprose/i18n'
import { tV3Panel } from './i18n/strings-panel'
import type { SubagentTask } from './types'
import { subagentTokenTotal } from './subagent-format'
import { formatToolDisplay } from './tool-summary'

export type SubagentBucket = 'running' | 'starting' | 'completed' | 'failed' | 'stopped'

export interface SubagentGroupSummary {
  readonly total: number
  readonly counts: Readonly<Record<SubagentBucket, number>>

  readonly state: 'running' | 'completed' | 'failed' | 'stopped'
  readonly totalTokens: number

  readonly spanMs?: number | undefined

  readonly latest?: { readonly name: string; readonly label: string } | undefined
}

export function subagentBucket(sub: SubagentTask): SubagentBucket {
  switch (sub.status) {
    case 'running':
    case 'stopping':
      return 'running'
    case 'completed':
      return 'completed'
    case 'failed':
    case 'interrupted':
      return 'failed'
    case 'stopped':
      return 'stopped'
    default:
      return sub.lastTurnCompleted ? 'completed' : 'starting'
  }
}

export function subagentDisplayName(sub: SubagentTask): string {
  return sub.name || sub.role || sub.childSessionId || sub.id
}

const BUCKET_ORDER: Record<SubagentBucket, number> = {
  failed: 0,
  running: 1,
  starting: 2,
  completed: 3,
  stopped: 4,
}

export function sortSubagentsForDisplay(subs: readonly SubagentTask[]): SubagentTask[] {
  return [...subs].sort((a, b) => {
    const d = BUCKET_ORDER[subagentBucket(a)] - BUCKET_ORDER[subagentBucket(b)]
    if (d !== 0) return d
    return (Date.parse(a.startedAt ?? '') || 0) - (Date.parse(b.startedAt ?? '') || 0)
  })
}

export function childToolLabel(name: string, display: ReturnType<typeof formatToolDisplay>, lang: Lang): string {
  if (lang === 'zh') return display.label
  const category = name === 'read_file' ? 'read' : display.category
  return tV3Panel(lang, `subagentTool_${category}`)
}

export function summarizeSubagentGroup(
  subs: readonly SubagentTask[],
  nowMs: number,
  lang: Lang = 'zh',
): SubagentGroupSummary {
  const counts: Record<SubagentBucket, number> = {
    running: 0,
    starting: 0,
    completed: 0,
    failed: 0,
    stopped: 0,
  }
  let totalTokens = 0
  let start = Infinity
  let end = -Infinity
  let latest: SubagentGroupSummary['latest']
  let latestAt = -Infinity
  for (const sub of subs) {
    const bucket = subagentBucket(sub)
    counts[bucket]++
    totalTokens += subagentTokenTotal(sub.tokenUsage)
    const s = Date.parse(sub.startedAt ?? '')
    if (Number.isFinite(s)) start = Math.min(start, s)
    const e = bucket === 'running' || bucket === 'starting' ? nowMs : Date.parse(sub.endedAt ?? '')
    if (Number.isFinite(e)) end = Math.max(end, e)
    if (bucket === 'running') {
      const call = sub.toolCalls?.findLast(step => step.phase === 'running' || step.phase === 'preparing')
      const at = Math.max(Date.parse(call?.startedAt ?? '') || 0, Date.parse(sub.activeTurnStartedAt ?? '') || s || 0)
      const label = call ? childToolLabel(call.toolName, formatToolDisplay({
        name: call.toolName, running: true, arguments: call.argsSummary, argumentsStreaming: call.phase === 'preparing',
      }), lang) : sub.progressText
      if (label && at >= latestAt) {
        latestAt = at
        latest = { name: subagentDisplayName(sub), label }
      }
    }
  }
  const state: SubagentGroupSummary['state'] =
    counts.running + counts.starting > 0
      ? 'running'
      : counts.failed > 0
        ? 'failed'
        : counts.completed > 0
          ? 'completed'
          : 'stopped'
  return {
    total: subs.length,
    counts,
    state,
    totalTokens,
    ...(Number.isFinite(start) && Number.isFinite(end) && end >= start ? { spanMs: end - start } : {}),
    ...(latest ? { latest } : {}),
  }
}
