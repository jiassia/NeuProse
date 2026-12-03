import type { AgentMessageProjection } from '../../../../packages/agent-runtime/src/ui-contracts'
import type { RuntimeEvent } from '../../../../packages/agent-runtime/src/types'

export function correlateHistoryMessageRuns(
  messages: readonly AgentMessageProjection[],
  events: readonly RuntimeEvent[],
): AgentMessageProjection[] {
  const counts = new Map<string, number>()
  for (const message of messages)
    counts.set(message.messageId, (counts.get(message.messageId) ?? 0) + 1)

  const evidence = new Map<string, { roles: Set<string>; runs: Set<string> }>()
  const remember = (id: unknown, role: 'assistant' | 'tool', runId: string) => {
    if (typeof id !== 'string' || !id || !runId) return
    const entry = evidence.get(id) ?? { roles: new Set<string>(), runs: new Set<string>() }
    entry.roles.add(role)
    entry.runs.add(runId)
    evidence.set(id, entry)
  }

  for (const event of events) {
    if (event.kind !== 'message' || !event.payload || typeof event.payload !== 'object') continue
    const payload = event.payload as {
      kind?: unknown
      outcome?: unknown
      committedMessageId?: unknown
      event?: { type?: unknown; data?: { message?: { id?: unknown } } }
    }
    if (payload.kind === 'stream-settled' && payload.outcome === 'assistant/message')
      remember(payload.committedMessageId, 'assistant', event.runId)
    if (payload.event?.type === 'assistant/message')
      remember(payload.event.data?.message?.id, 'assistant', event.runId)
    if (payload.event?.type === 'tool/result')
      remember(payload.event.data?.message?.id, 'tool', event.runId)
  }

  return messages.map((message) => {
    if (message.role !== 'assistant' && message.role !== 'tool') return message
    const entry = evidence.get(message.messageId)
    if (!entry) return message
    const runId = entry.runs.size === 1 ? [...entry.runs][0] : undefined
    const unambiguous = counts.get(message.messageId) === 1 && entry.roles.size === 1 &&
      entry.roles.has(message.role) && runId && (!message.runId || message.runId === runId)
    if (unambiguous) return { ...message, runId }

    if (message.runId) {
      const { runId: _runId, ...rest } = message
      return rest
    }
    return message
  })
}
