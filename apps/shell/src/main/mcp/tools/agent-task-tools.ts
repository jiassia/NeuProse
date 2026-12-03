import { z } from 'zod'
import {
  parseAgentControlRequest,
  publicAgentTaskError,
  type AgentTaskControl,
} from '@neuprose/cli/control-protocol'
import type { McpToolDefinition } from '../mcp-server'

export function createAgentTaskTools(control?: AgentTaskControl): McpToolDefinition[] {
  if (!control) return []
  const document = z
    .string()
    .min(1)
    .max(32_768)
    .describe(
      'Path of an already open document. The host resolves its identity and live authority.',
    )
  const conversation = z
    .string()
    .min(1)
    .max(256)
    .optional()
    .describe('Conversation belonging to this document; omit for its selected conversation.')
  const invoke = (action: string) => async (args: Record<string, unknown>) => {
    const request = parseAgentControlRequest({
      cmd: 'agent',
      action,
      path: args.document,
      entryChannel: 'mcp',
      ...(args.conversation !== undefined ? { conversationId: args.conversation } : {}),
      ...(action === 'start' ? { requestId: args.request_id, prompt: args.prompt } : {}),
      ...(action === 'status' || action === 'stop' ? { runId: args.run_id } : {}),
      ...(action === 'history' && args.cursor !== undefined ? { cursor: args.cursor } : {}),
      ...(action === 'history' ? { limit: args.limit ?? 100 } : {}),
    })
    if (!request) throw new Error('INVALID_ARGUMENT: invalid document Agent task parameters')
    try {
      return await control.execute(request)
    } catch (error) {
      const exposed = publicAgentTaskError(error)
      throw Object.assign(new Error(exposed.message), {
        code: exposed.code,
        sideEffect: exposed.sideEffect,
      })
    }
  }
  return [
    {
      name: 'agent_start',
      description:
        'Start a user-requested document Agent task through the app RuntimeRouter and live editor. Reuse the same request_id and prompt after uncertain delivery. A run admission receipt does not mean document completion or file saved.',
      inputSchema: {
        document,
        conversation,
        request_id: z.string().min(1).max(256),
        prompt: z
          .string()
          .min(1)
          .max(48_000)
          .describe('Literal task text, including any slash prefix.'),
      },
      handler: invoke('start'),
    },
    {
      name: 'agent_status',
      description:
        'Inspect the real task state and receipts of a document Agent run. Partial, unknown, ready and saved are distinct states.',
      inputSchema: { document, conversation, run_id: z.string().min(1).max(256) },
      handler: invoke('status'),
    },
    {
      name: 'agent_stop',
      description:
        'Cancel this document Agent run and fence its document authority. Fencing or unknown is not a confirmed stopped state.',
      inputSchema: { document, conversation, run_id: z.string().min(1).max(256) },
      handler: invoke('stop'),
    },
    {
      name: 'agent_history',
      description:
        'Read a bounded page of authoritative conversation history without replaying tool side effects.',
      inputSchema: {
        document,
        conversation,
        cursor: z.string().min(1).max(2_048).optional(),
        limit: z.number().int().min(1).max(200).optional(),
      },
      handler: invoke('history'),
    },
    {
      name: 'agent_conversations',
      description: 'List the independent Agent conversations belonging to one open document.',
      inputSchema: { document },
      handler: invoke('conversations'),
    },
  ]
}
