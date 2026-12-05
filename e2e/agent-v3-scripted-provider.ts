import { createServer, type ServerResponse } from 'node:http'
import { randomUUID } from 'node:crypto'

export interface AgentScriptedNativePlan {
  marker: string
  goal: string
  tools: readonly { name: string; input: Record<string, unknown> }[]
  observeRequest?: (messages: readonly { role: string; content?: unknown }[], tools: readonly string[]) => void
  beforeTool?: (index: number, priorResults: readonly unknown[]) => Promise<void>
  completionText: string
  completionVerification?: { finalToolText: string; earlierToolError: string }
}

export function createAgentScriptedProvider(
  options: {
    nativeMarker?: string
    nativeCompletionText?: string
    nativePlans?: readonly AgentScriptedNativePlan[]
  } = {},
) {
  const held = new Map<
    string,
    { response: ServerResponse; emit(delta: unknown, finish?: string | null): void }
  >()
  const observations: { goal: string; tool?: string; stage: string }[] = []
  const server = createServer(async (request, response) => {
    if (request.method === 'GET' && request.url === '/v1/models') {
      response.writeHead(200, { 'Content-Type': 'application/json' })
      response.end(JSON.stringify({ data: [{ id: 'scripted-model', object: 'model' }] }))
      return
    }
    if (request.method !== 'POST' || request.url !== '/v1/chat/completions') {
      response.writeHead(404)
      response.end()
      return
    }
    let bytes = 0,
      text = ''
    for await (const chunk of request) {
      bytes += chunk.length
      if (bytes > 4 * 1024 * 1024) {
        response.writeHead(413)
        response.end()
        return
      }
      text += String(chunk)
    }
    try {
      const body = JSON.parse(text) as {
        messages: { role: string; content?: unknown }[]
        tools?: { function?: { name: string } }[]
      }

      const nativeRequested = body.messages.some(
        (message) =>
          message.role === 'user' &&
          JSON.stringify(message.content ?? '').includes('V3_DELAY_NATIVE_WRITE'),
      )
      const latestRequest = body.messages.findLastIndex(message => message.role === 'user' &&
        options.nativePlans?.some(plan => JSON.stringify(message.content ?? '').includes(plan.marker)))
      const nativePlan = latestRequest < 0 ? undefined : options.nativePlans?.find(plan =>
        JSON.stringify(body.messages[latestRequest].content ?? '').includes(plan.marker))
      const goal = nativePlan?.goal ?? (nativeRequested ? 'delayed-write' : 'stream-source')
      const tools = body.messages.slice(latestRequest + 1).filter((message) => message.role === 'tool')
      const id = `scripted-${randomUUID()}`
      response.writeHead(200, { 'Content-Type': 'text/event-stream', 'Cache-Control': 'no-cache' })
      const emit = (delta: unknown, finish: string | null = null) => {
        if (response.destroyed || response.writableEnded) return
        response.write(
          `data: ${JSON.stringify({ id, object: 'chat.completion.chunk', created: 1, model: 'scripted-model', choices: [{ index: 0, delta, finish_reason: finish }] })}\n\n`,
        )
      }
      const finish = () => {
        emit({}, 'stop')
        if (!response.destroyed && !response.writableEnded) response.end('data: [DONE]\n\n')
      }
      const tool = (name: string, args: unknown) => {
        if (!body.tools?.some((item) => item.function?.name === name))
          throw new Error(`Expected live tool is absent: ${name}`)
        observations.push({ goal, tool: name, stage: 'requested' })
        emit({ role: 'assistant' })
        emit({
          tool_calls: [
            {
              index: 0,
              id: `call-${randomUUID()}`,
              type: 'function',
              function: { name, arguments: JSON.stringify(args) },
            },
          ],
        })
        emit({}, 'tool_calls')
        response.end('data: [DONE]\n\n')
      }
      if (nativePlan) {
        nativePlan.observeRequest?.(body.messages, body.tools?.flatMap(item => item.function ? [item.function.name] : []) ?? [])
        const next = nativePlan.tools[tools.length]
        if (next) {
          await nativePlan.beforeTool?.(tools.length, tools.map(message => message.content))
          tool(next.name, next.input)
        }
        else {
          if (nativePlan.completionVerification) {
            const expected = nativePlan.completionVerification
            if (
              !JSON.stringify(tools.at(-1)?.content ?? '').includes(expected.finalToolText) ||
              !tools
                .slice(0, -1)
                .some((result) =>
                  JSON.stringify(result.content ?? '').includes(expected.earlierToolError),
                )
            )
              throw new Error('The post-conflict read did not confirm the expected user state')
            observations.push({
              goal,
              stage: 'post-conflict-read-confirmed-user-state-no-new-write',
            })
          }
          emit({ role: 'assistant', content: nativePlan.completionText })
          finish()
        }
      } else if (goal === 'delayed-write') {
        if (!tools.length) tool('get_document_context', {})
        else if (tools.length === 1) tool('read_blocks', { startBlockIndex: 0, endBlockIndex: 0 })
        else if (tools.length === 2)
          tool('replace_blocks', {
            startBlockIndex: 0,
            endBlockIndex: 0,
            html: `<p>${options.nativeMarker ?? 'LATE_NATIVE_WRITE_MUST_NOT_COMMIT'}</p>`,
          })
        else {
          emit({
            role: 'assistant',
            content: options.nativeCompletionText ?? 'Late tool request was rejected.',
          })
          finish()
        }
      } else {
        observations.push({ goal, stage: 'stream-opened' })
        emit({ role: 'assistant' })
        emit({ content: 'SOURCE_ALPHA' })
        held.set(goal, { response, emit })
      }
    } catch (error) {
      observations.push({
        goal: 'fixture',
        stage: error instanceof Error ? error.message : 'Invalid local model request',
      })
      response.end()
    }
  })
  return {
    observations,
    async start() {
      await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve))
      return (server.address() as { port: number }).port
    },
    releaseStream() {
      const stream = held.get('stream-source')
      if (!stream) throw new Error('The local stream has not started')
      stream.emit({ content: ' SOURCE_OMEGA' })
      stream.emit({}, 'stop')
      if (!stream.response.destroyed && !stream.response.writableEnded)
        stream.response.end('data: [DONE]\n\n')
      held.delete('stream-source')
    },
    async close() {
      for (const stream of held.values()) stream.response.destroy()
      held.clear()
      server.closeAllConnections()
      await new Promise<void>((resolve) => server.close(() => resolve()))
    },
  }
}
