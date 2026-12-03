export interface SleepCandidate {
  id: string

  lastActiveAt: number
}

export interface SleepPolicy {

  maxLiveTabs: number

  idleMs: number
}

export const DEFAULT_IDLE_MS = 10 * 60_000
export const SLEEP_SWEEP_INTERVAL_MS = 60_000

export const MEMORY_BUDGET_SHARE = 0.3

export function defaultMaxLiveTabs(totalMemoryBytes: number): number {
  const gb = totalMemoryBytes / 2 ** 30
  if (gb <= 8) return 4
  if (gb <= 16) return 8
  return 12
}

export function pickTabsToSleep(
  candidates: readonly SleepCandidate[],
  liveCount: number,
  policy: SleepPolicy,
  now: number,
  overBudget = false,
): string[] {
  const byAge = [...candidates].sort((a, b) => a.lastActiveAt - b.lastActiveAt)
  if (overBudget) return byAge.slice(0, 1).map((c) => c.id)
  const excess = liveCount - policy.maxLiveTabs
  if (excess <= 0) return []
  return byAge
    .filter((c) => now - c.lastActiveAt >= policy.idleMs)
    .slice(0, excess)
    .map((c) => c.id)
}
