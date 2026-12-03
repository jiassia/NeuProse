import type {
  AgentMessageProjection,
  AgentToolArgumentProjection,
} from '../../../../packages/agent-runtime/src/ui-contracts'
import type { AiToolActivity, AiV3Message } from './types'
import { formatToolDisplay } from './tool-summary'

export function projectMessages(
  messages: readonly AgentMessageProjection[],
  conversationId: string,
  argumentStreams: readonly AgentToolArgumentProjection[] = [],
): AiV3Message[] {
  const result: AiV3Message[] = []
  const calls = new Map<
    string,
    { runId: string | undefined; messageId: string; tools: AiToolActivity[]; index: number }[]
  >()
  const callCounts = new Map<string, number>()
  const resultCounts = new Map<string, number>()
  const messageCounts = new Map<string, number>()
  for (const message of messages) {
    messageCounts.set(message.messageId, (messageCounts.get(message.messageId) ?? 0) + 1)
    for (const call of message.toolCalls ?? [])
      callCounts.set(call.toolCallId, (callCounts.get(call.toolCallId) ?? 0) + 1)
    if (message.role === 'tool' && message.completed && message.toolCallId)
      resultCounts.set(message.toolCallId, (resultCounts.get(message.toolCallId) ?? 0) + 1)
  }
  for (const message of messages) {
    const base = {
      id: message.messageId,
      conversationId,
      createdAt: '',
      ...(message.runId ? { runId: message.runId } : {}),
      streaming: !message.completed,
    }
    if (message.role === 'tool') {
      const call = message.toolCallId
        ? calls
            .get(message.toolCallId)
            ?.slice()
            .reverse()
            .find((entry) => !entry.runId || !message.runId || entry.runId === message.runId)
        : undefined
      const prev = call ? call.tools[call.index] : undefined
      const toolName = message.toolName ?? prev?.name ?? 'tool'
      const rawArgs = message.toolArguments ?? prev?.arguments
      const running = !message.completed
      const display = formatToolDisplay({
        name: toolName,
        running,
        isError: message.isError,
        arguments: rawArgs,
      })
      const phase = message.isError ? ('failed' as const) : running ? ('running' as const) : ('done' as const)
      const activity: AiToolActivity = {
        ...(prev ?? {}),
        ...(message.toolCallId ? { id: message.toolCallId } : {}),
        name: toolName,
        label: display.label,
        summary: display.summary,
        phase,
        running,
        isError: message.isError,
        output: message.text,
        ...(call && message.completed && message.runId && call.runId === message.runId &&
          message.toolCallId && callCounts.get(message.toolCallId) === 1 &&
          resultCounts.get(message.toolCallId) === 1 && messageCounts.get(call.messageId) === 1 &&
          messageCounts.get(message.messageId) === 1
          ? { resultRunId: message.runId }
          : {}),
        ...(rawArgs !== undefined ? { arguments: rawArgs } : {}),
      }
      if (call) call.tools[call.index] = activity
      else result.push({ ...base, role: 'assistant', text: '', tools: [activity] })
      continue
    }
    const tools: AiToolActivity[] = (message.toolCalls ?? []).map((call) => ({
      id: call.toolCallId,
      name: call.toolName,
      summary: message.completed ? '已请求' : '执行中',
      ...(message.completed ? {} : { running: true }),
      arguments: call.arguments,
    }))
    for (const [index, call] of (message.toolCalls ?? []).entries()) {
      const entries = calls.get(call.toolCallId) ?? []
      entries.push({ runId: message.runId, messageId: message.messageId, tools, index })
      calls.set(call.toolCallId, entries)
    }
    if (message.role === 'assistant' && !message.text.trim() && !tools.length && message.completed)
      continue
    result.push({
      ...base,
      role: message.role,
      text: message.text,
      ...(message.role === 'user' && message.scopeQuote
        ? {
            scope: {
              label: message.scopeQuote.label,
              ...(message.scopeQuote.excerpt !== undefined
                ? { details: message.scopeQuote.excerpt }
                : {}),
            },
          }
        : {}),
      ...(tools.length ? { tools } : {}),
    })
  }
  for (const stream of argumentStreams) {
    if (
      messages.some(
        (message) =>
          (!message.runId || message.runId === stream.runId) &&
          (message.toolCallId === stream.toolCallId ||
            message.toolCalls?.some((call) => call.toolCallId === stream.toolCallId)),
      )
    )
      continue
    const toolName = stream.toolName ?? 'tool'
    const display = formatToolDisplay({
      name: toolName,
      running: true,
      arguments: stream.argumentsText,
      argumentsStreaming: stream.status === 'streaming',
    })
    const activity: AiToolActivity = {
      id: stream.toolCallId,
      name: toolName,
      label: display.label,
      summary: display.summary,
      phase: stream.status === 'streaming' ? 'preparing' : 'running',
      running: true,
      arguments: stream.argumentsText,
      argumentsStreaming: stream.status === 'streaming',
      argumentsTruncated: stream.truncated,
    }
    const textMessage = result.find((message) => message.id === stream.streamMessageId)
    if (textMessage) {
      const index = result.indexOf(textMessage)
      result[index] = { ...textMessage, tools: [...(textMessage.tools ?? []), activity] }
    } else {
      result.push({
        id: `${stream.streamMessageId}:tool:${stream.toolCallId}`,
        conversationId,
        createdAt: '',
        role: 'assistant',
        text: '',
        tools: [activity],
      })
    }
  }
  return result
}
