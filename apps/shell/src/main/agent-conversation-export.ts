import type { AgentMessageProjection } from '../../../../packages/agent-runtime/src/ui-contracts'

function withoutToolDetails(message: AgentMessageProjection): AgentMessageProjection {
  const { toolName: _name, toolCallId: _call, toolArguments: _arguments, toolCalls: _calls, isError: _error, ...rest } = message
  return rest
}
function codeBlock(value: string): string {
  const longest = (value.match(/`+/g) ?? []).reduce((length, part) => Math.max(length, part.length), 0)
  const fence = '`'.repeat(Math.max(3, longest + 1))
  return `${fence}json\n${value}\n${fence}`
}

export function formatAgentConversationExport(
  options: { documentId: string; conversationId: string; format: 'markdown' | 'json'; includeToolDetails: boolean },
  source: readonly AgentMessageProjection[],
): string {
  const messages = options.includeToolDetails ? source : source.filter(message => message.role !== 'tool').map(withoutToolDetails)
  if (options.format === 'json') return JSON.stringify({ documentId: options.documentId, conversationId: options.conversationId, messages }, null, 2)
  return messages.map(message => {
    const parts = [`### ${message.role}${message.toolName ? ` ${message.toolName}` : ''}`, message.text]
    if (options.includeToolDetails) {
      if (message.toolCallId) parts.push(`调用 ID：${message.toolCallId}`)
      if (message.toolArguments !== undefined) parts.push(`参数：\n\n${codeBlock(message.toolArguments)}`)
      if (message.isError === true) parts.push('执行结果：错误')
      for (const call of message.toolCalls ?? []) parts.push(`工具调用：${call.toolName}\n\n调用 ID：${call.toolCallId}\n\n参数：\n\n${codeBlock(call.arguments)}`)
    }
    return parts.filter(Boolean).join('\n\n')
  }).join('\n\n')
}
