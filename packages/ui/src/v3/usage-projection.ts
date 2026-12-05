import type {
  AgentTokenUsage,
  AgentUsageModel,
  AgentUsageProjection,
} from '../../../../packages/agent-runtime/src/ui-contracts'

export const usageFields: readonly [keyof AgentTokenUsage, string][] = [
  ['inputTokens', '未缓存输入'],
  ['outputTokens', '输出'],
  ['totalTokens', '总 token'],
  ['cacheReadTokens', '缓存读取'],
  ['cacheWriteTokens', '缓存写入'],
  ['reasoningTokens', '推理，已含于输出'],
]

export function aggregateUsage(reports?: readonly AgentUsageProjection[]) {
  if (!reports?.length) return undefined
  const groups = new Map(reports.map((report) => [report.budgetGroupId, report]))
  const models = new Map<string, AgentUsageModel>()
  const summary = {
    modelRequests: 0,
    reportedRequests: 0,
    unknownRequests: 0,
    pendingRequests: 0,
    reported: {} as AgentTokenUsage,
    fieldReportedRequests: {} as Partial<Record<keyof AgentTokenUsage, number>>,
  }
  for (const group of groups.values()) {
    summary.modelRequests += group.modelRequests
    summary.reportedRequests += group.reportedRequests
    summary.unknownRequests += group.unknownRequests
    summary.pendingRequests += group.pendingRequests
    for (const model of group.models ?? []) {
      const key = JSON.stringify([model.connection, model.id, model.vision])
      const previous = models.get(key)
      models.set(key, { ...model, requests: model.requests + (previous?.requests ?? 0) })
    }
    for (const [field] of usageFields) {
      const value = group.reported[field]
      if (value !== undefined) summary.reported[field] = (summary.reported[field] ?? 0) + value
      const coverage = group.fieldReportedRequests[field]
      if (coverage !== undefined)
        summary.fieldReportedRequests[field] =
          (summary.fieldReportedRequests[field] ?? 0) + coverage
    }
  }
  return {
    ...summary,
    models: [...models.values()],
    unknownModelRequests: Math.max(0, summary.modelRequests - [...models.values()].reduce((total, model) => total + model.requests, 0)),
  }
}
