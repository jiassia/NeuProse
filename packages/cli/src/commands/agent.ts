import { flagString, type ParsedArgs } from '../args'
import { controlEndpoint, controlRequest } from '../control'
import {
  CONTROL_MAX_REQUEST_BYTES,
  parseAgentControlRequest,
  type AgentControlRequest,
} from '../control-protocol'
import { resolveInput } from '../fs'
import type { CommandContext, CommandDef } from '../registry'
import { CliError, EXIT } from '../result'

export const agentCommand: CommandDef = {
  name: 'agent',
  summary:
    'Start, inspect or stop a document Agent task through the running app and its live editor.',
  usage:
    'agent <start|status|stop|history|conversations> <file> [--prompt text --request-id key] [--run-id id] [--conversation id] [--cursor cursor] [--limit n]',
  options: [
    {
      name: 'prompt',
      value: 'text',
      description: 'start: literal user instruction; slash prefixes remain ordinary text',
    },
    {
      name: 'request-id',
      value: 'key',
      description: 'start: stable request key; reuse it when checking an uncertain submission',
    },
    { name: 'run-id', value: 'id', description: 'status/stop: run id returned by start' },
    {
      name: 'conversation',
      value: 'id',
      description: 'conversation belonging to this document; omit to use its selected conversation',
    },
    {
      name: 'cursor',
      value: 'cursor',
      description: 'history: cursor returned by the previous history page',
    },
    { name: 'limit', value: 'n', description: 'history: page size, 1 to 200, default 100' },
  ],
  async run(args, ctx) {
    const request = agentRequest(args, ctx)
    const endpoint = controlEndpoint(ctx.env)
    if (!endpoint)
      throw new CliError(EXIT.app, 'Neuprose is not running', undefined, {
        reason: 'app_unavailable',
        suggestion: 'open the document in Neuprose and retry with the same request id',
      })

    if (
      Buffer.byteLength(JSON.stringify({ token: endpoint.token, request }), 'utf8') >
      CONTROL_MAX_REQUEST_BYTES
    ) {
      throw new CliError(
        EXIT.usage,
        'Agent request exceeds the control channel byte limit',
        undefined,
        { reason: 'resource_limit' },
      )
    }
    const result = await controlRequest(endpoint, request)
    return {
      summary:
        typeof result.status === 'string'
          ? `Agent ${request.action}: ${result.status}`
          : `Agent ${request.action} acknowledged`,
      detail: result,
    }
  },
}

export function agentRequest(args: ParsedArgs, ctx: CommandContext): AgentControlRequest {
  for (const name of ['prompt', 'request-id', 'run-id', 'conversation', 'cursor', 'limit']) {
    if (args.flags[name] !== undefined && typeof args.flags[name] !== 'string') {
      throw new CliError(EXIT.usage, `--${name} needs a value`, undefined, {
        reason: 'invalid_argument',
      })
    }
  }
  const action = args.positionals[0]
  if (!action || !['start', 'status', 'stop', 'history', 'conversations'].includes(action)) {
    throw new CliError(
      EXIT.usage,
      'agent requires start, status, stop, history or conversations',
      undefined,
      { reason: 'missing_argument' },
    )
  }
  if (args.positionals.length > 2)
    throw new CliError(EXIT.usage, 'unexpected arguments after the document path', undefined, {
      reason: 'invalid_argument',
    })
  const base = {
    cmd: 'agent',
    action,
    path: resolveInput(args.positionals[1], ctx),
    entryChannel: ctx.entryChannel ?? 'cli',
    ...(flagString(args, 'conversation')
      ? { conversationId: flagString(args, 'conversation') }
      : {}),
  }
  let raw: Record<string, unknown> = base
  if (action === 'start')
    raw = { ...base, prompt: flagString(args, 'prompt'), requestId: flagString(args, 'request-id') }
  if (action === 'status' || action === 'stop') raw = { ...base, runId: flagString(args, 'run-id') }
  if (action === 'history')
    raw = {
      ...base,
      ...(args.flags.cursor !== undefined ? { cursor: flagString(args, 'cursor') } : {}),
      limit: args.flags.limit === undefined ? 100 : Number(flagString(args, 'limit')),
    }
  const applicable = new Set([
    'json',
    'help',
    'version',
    'conversation',
    ...(action === 'start' ? ['prompt', 'request-id'] : []),
    ...(action === 'status' || action === 'stop' ? ['run-id'] : []),
    ...(action === 'history' ? ['cursor', 'limit'] : []),
  ])
  if (Object.keys(args.flags).some((key) => !applicable.has(key))) {
    throw new CliError(EXIT.usage, `an option does not apply to agent ${action}`, undefined, {
      reason: 'invalid_argument',
    })
  }
  const parsed = parseAgentControlRequest(raw)
  if (!parsed)
    throw new CliError(
      EXIT.usage,
      `invalid agent ${action} parameters; start needs --prompt and --request-id, status/stop need --run-id, and history limit is 1 to 200`,
      undefined,
      { reason: 'invalid_argument' },
    )
  return parsed
}
