import { randomBytes, randomUUID } from 'node:crypto'
import { deliveryHint, QUICK_WORD_PROMPT } from './agent-authoring'
import { createServer } from 'node:http'
import { isFetchBadPort } from '@neuprose/agent-runtime'
import { streamCodexAppServer } from '@neuprose/ai-provider/codex-app-server'
import type { AiProviderConfig } from '@neuprose/ai-provider'
import type { AgentImage, AgentMessage, AgentToolCall, AgentToolDef } from '@neuprose/agent-core'

const MAX_BYTES = 16 * 1024 * 1024
const MAX_PROFILES = 64

function object(value: unknown): Record<string, unknown> {
  return value && typeof value === 'object' && !Array.isArray(value)
    ? (value as Record<string, unknown>)
    : {}
}
function string(value: unknown): string {
  return typeof value === 'string' ? value : ''
}
function list(value: unknown): unknown[] {
  return Array.isArray(value) ? value : []
}
function text(content: unknown): string {
  return typeof content === 'string'
    ? content
    : list(content)
        .flatMap((part) => {
          const row = object(part)
          return row.type === 'text' ? [string(row.text)] : []
        })
        .join('\n')
}
function images(content: unknown): AgentImage[] {
  return list(content).flatMap((part) => {
    const row = object(part)
    if (row.type !== 'image_url') return []
    const match = /^data:(image\/(?:png|jpeg|gif|webp));base64,([A-Za-z0-9+/=]+)$/.exec(
      string(object(row.image_url).url),
    )
    if (!match) throw new Error('Codex document images must be supplied as local image data.')
    const data = Buffer.from(match[2]!, 'base64')
    if (!data.length || data.length > 12 * 1024 * 1024 || data.toString('base64') !== match[2]) throw new Error('Invalid local image data.')
    return [{ mime: match[1]!, base64: match[2]! }]
  })
}

export function parseCodexDshRequest(body: unknown) {
  const config = object(body)
  const messages: AgentMessage[] = []
  const system: string[] = []
  const callNames = new Map<string, string>()
  for (const message of list(config.messages).map(object)) {
    const content = text(message.content)
    switch (message.role) {
      case 'developer':
      case 'system':
        system.push(content)
        break
      case 'user':
        messages.push({ role: 'user', text: content, images: images(message.content) })
        break
      case 'assistant': {
        const toolCalls = list(message.tool_calls).map((value): AgentToolCall => {
          const call = object(value),
            fn = object(call.function)
          const id = string(call.id),
            name = string(fn.name)
          if (!id || !name) throw new Error('Invalid document tool call.')
          callNames.set(id, name)
          return { id, name, input: object(JSON.parse(string(fn.arguments) || '{}')) }
        })
        messages.push({ role: 'assistant', text: content, toolCalls })
        break
      }
      case 'tool': {
        const id = string(message.tool_call_id),
          name = callNames.get(id)
        if (!name) throw new Error('Unmatched document tool result.')
        const toolImages = images(message.content)
        const result = { id, name, output: content, ...(toolImages.length ? { images: toolImages } : {}) }
        const previous = messages.at(-1)
        if (previous?.role === 'tool') previous.results.push(result)
        else messages.push({ role: 'tool', results: [result] })
        break
      }
      default:
        throw new Error('Unexpected document message role.')
    }
  }
  const tools = list(config.tools).map((value): AgentToolDef => {
    const fn = object(object(value).function)
    const name = string(fn.name)
    if (!name) throw new Error('Invalid document tool declaration.')
    return { name, description: string(fn.description), inputSchema: object(fn.parameters) }
  })
  return { system: system.join('\n\n'), messages, tools }
}

export function omitReviewedWordImages(messages: AgentMessage[]): AgentMessage[] {
  const requested = new Map<string, number>()
  const viewed = new Map<number, string>()
  const reviewed = new Set<string>()
  for (const message of messages) {
    if (message.role === 'assistant') {
      for (const call of message.toolCalls ?? []) {
        if (call.name === 'docs_format_view_page' && typeof call.input.page === 'number')
          requested.set(call.id, call.input.page)
      }
    } else if (message.role === 'tool') {
      for (const result of message.results) {
        const page = requested.get(result.id)
        if (result.name === 'docs_format_view_page' && page !== undefined && result.images?.length)
          viewed.set(page, result.id)
        if (result.name !== 'docs_format_observe' || result.isError) continue
        try {
          const receipt = object(JSON.parse(result.output))
          const imageId = typeof receipt.page === 'number' ? viewed.get(receipt.page) : undefined
          if (typeof receipt.evidenceId === 'string' && typeof receipt.finding === 'string' &&
              Array.isArray(receipt.observedPages) && receipt.observedPages.includes(receipt.page) && imageId)
            reviewed.add(imageId)
        } catch { /* An unrecognized tool reply cannot establish an observation. */ }
      }
    }
  }
  return messages.map(message => message.role !== 'tool' ? message : {
    ...message,
    results: message.results.map(result =>
      result.name === 'docs_format_view_page' && reviewed.has(result.id)
        ? { ...result, images: undefined }
        : result),
  })
}

// Do not offer an identical, already answered context query in the next
// decision. A new user message, mutation or error immediately restores it.
export function nextEditorTools(messages: AgentMessage[], tools: AgentToolDef[]): AgentToolDef[] {
  const last = messages.at(-1)
  if (last?.role !== 'tool' || last.results.length !== 1) return tools
  const result = last.results[0]!
  if (result.isError || !['office_get_context', 'get_document_context', 'get_workbook_context'].includes(result.name))
    return tools
  try {
    const receipt = JSON.parse(result.output)
    if (!receipt?.revision || receipt.mutated || receipt.error) return tools
  } catch { return tools }
  const remaining = tools.filter(t => t.name !== result.name)
  return remaining.length ? remaining : tools
}

// DSH appends runtime reminders as user messages. Never carry an earlier
// request's tool requirement across a model response, tool result or follow-up.
const docsDelivery = deliveryHint('docs')
function startsWordDraft(messages: AgentMessage[], tools: AgentToolDef[]): boolean {
  if (!tools.some(t => t.name === 'insert_content') || !tools.some(t => t.name === 'office_get_context')) return false
  for (let i = messages.length - 1; i >= 0; i--) {
    const message = messages[i]!
    if (message.role !== 'user') break
    if (message.text.includes(docsDelivery)) return true
    if (!/^(?:<system-reminder>|Current runtime context\.|Time sampled while preparing turn )/.test(message.text)) break
  }
  return false
}

/** Private DSH transport. The API key is a process-local capability, never a Codex credential. */
export function createCodexDshTransport(run = streamCodexAppServer) {
  type Profile = { key: string; model: AiProviderConfig; maxTokens: number }
  const profiles = new Map<string, Profile>()
  const authorizations = new Map<string, Profile>()
  const active = new Set<AbortController>()
  const server = createServer(async (request, response) => {
    const auth = request.headers.authorization ?? ''
    const profile = authorizations.get(auth)
    const error = (status: number, message: string) => {
      if (response.destroyed) return
      if (response.headersSent) {
        response.destroy()
        return
      }
      response.writeHead(status, { 'Content-Type': 'application/json' })
      response.end(JSON.stringify({ error: { message } }))
    }
    if (request.socket.remoteAddress !== '127.0.0.1' || !profile) return error(403, 'Forbidden')
    if (request.method !== 'POST' || request.url !== '/v1/chat/completions')
      return error(404, 'Not found')
    if (!request.headers['content-type']?.startsWith('application/json'))
      return error(415, 'Expected JSON')
    if (active.size >= 16) return error(429, 'Too many active Codex requests')
    const controller = new AbortController()
    const cancel = () => controller.abort()
    response.once('close', cancel)
    active.add(controller)
    try {
      const chunks: Uint8Array[] = []
      let size = 0
      for await (const chunk of request) {
        size += chunk.length
        if (size > MAX_BYTES) return error(413, 'Codex request exceeds the byte limit')
        chunks.push(chunk)
      }
      let sessionId: string | undefined
      let facts: string | undefined
      let parsed: ReturnType<typeof parseCodexDshRequest>
      try {
        const body = object(JSON.parse(Buffer.concat(chunks).toString('utf8')))
        if (body.model !== profile.model.model || body.stream !== true)
          return error(400, 'Unexpected Codex model or stream mode')
        const turn = object(body.neuproseTurn)
        if (/^[a-f0-9-]{36}$/i.test(string(turn.id))) {
          sessionId = 'dsh-run:' + turn.id
          facts = string(turn.facts)
        }
        parsed = parseCodexDshRequest(body)
      } catch {
        return error(400, 'Invalid Codex document request')
      }
      const calls: AgentToolCall[] = []
      let answer = ''
      const reviewsWordPages =
        parsed.system.includes('This run is a Word formatting task.') &&
        parsed.system.includes('docs_format_observe')
      const messages = reviewsWordPages ? omitReviewedWordImages(parsed.messages) : parsed.messages
      const drafting = startsWordDraft(messages, parsed.tools)
      const turnTools = reviewsWordPages ? parsed.tools : nextEditorTools(messages, parsed.tools)
      await run(profile.model, parsed.system, messages, parsed.tools, profile.maxTokens, {
        ...(turnTools !== parsed.tools ? { allowedTools: turnTools } : {}),
        signal: controller.signal,
        ...(sessionId && !reviewsWordPages ? { sessionId, editorTurn: true } : {}),
        ...(facts ? { editorFacts: facts } : {}),
        ...(drafting ? { requireTool: true } : {}),
        ...(reviewsWordPages || drafting || parsed.system.includes(QUICK_WORD_PROMPT) ? { reasoningEffort: 'low' } : {}),
        onDelta: (part) => {
          answer += part
        },
        onToolCall: (call) => calls.push(call),
      })
      if (controller.signal.aborted) return
      if (calls.some((call) => call.inputError || call.truncated))
        return error(502, 'Codex returned an invalid tool invocation.')
      response.writeHead(200, { 'Content-Type': 'text/event-stream', 'Cache-Control': 'no-cache' })
      const id = `chatcmpl-${randomUUID()}`
      const event = (delta: unknown, finish_reason: string | null) => {
        response.write(
          `data: ${JSON.stringify({ id, object: 'chat.completion.chunk', created: Math.floor(Date.now() / 1000), model: profile.model.model, choices: [{ index: 0, delta, finish_reason }] })}\n\n`,
        )
      }
      event({ role: 'assistant', ...(answer ? { content: answer } : {}) }, null)
      for (const [index, call] of calls.entries())
        event(
          {
            tool_calls: [
              {
                index,
                id: call.id,
                type: 'function',
                function: { name: call.name, arguments: JSON.stringify(call.input) },
              },
            ],
          },
          null,
        )
      event({}, calls.length ? 'tool_calls' : 'stop')
      response.end('data: [DONE]\n\n')
    } catch (cause) {
      const message = cause instanceof Error ? cause.message : ''
      if (!controller.signal.aborted)
        error(
          502,
          /sign(?:ed)?[ -]?in|login|authenticat/i.test(message)
            ? 'Codex CLI sign-in required. Run codex login and retry.'
            : 'Codex CLI could not complete the request. Check the configured executable, model, and sign-in.',
        )
    } finally {
      active.delete(controller)
      response.off('close', cancel)
    }
  })
  server.requestTimeout = 30_000
  let listening: Promise<string> | undefined
  let closed = false
  return {
    async configure(model: AiProviderConfig, maxTokens: number) {
      if (closed) throw new Error('Codex document transport is closed')
      listening ??= new Promise<string>((resolve, reject) => {
        const bind = (attempt: number) => {
          if (closed) return reject(new Error('Codex document transport is closed'))
          server.once('error', reject)
          server.listen(0, '127.0.0.1', () => {
            server.off('error', reject)
            const address = server.address()
            if (closed || !address || typeof address === 'string') {
              server.close()
              return reject(new Error('Codex document transport failed to bind'))
            }
            // Windows allows dynamic ranges that include ports rejected by Fetch.
            // Select a usable port before giving this endpoint to any DSH worker.
            if (isFetchBadPort(address.port)) {
              server.close(() => {
                if (attempt < 16) bind(attempt + 1)
                else reject(new Error('No usable Codex document transport port'))
              })
              return
            }
            server.unref()
            resolve(`http://127.0.0.1:${address.port}/v1`)
          })
        }
        bind(1)
      }).catch(error => { listening = undefined; throw error })
      const baseURL = await listening
      const id = JSON.stringify([model.cliPath, model.model, maxTokens])
      let profile = profiles.get(id)
      if (!profile) {
        profile = { key: randomBytes(32).toString('hex'), model, maxTokens }
        profiles.set(id, profile)
        authorizations.set(`Bearer ${profile.key}`, profile)
        if (profiles.size > MAX_PROFILES) {
          const oldest = profiles.keys().next().value!
          const previous = profiles.get(oldest)!
          profiles.delete(oldest)
          authorizations.delete(`Bearer ${previous.key}`)
        }
      }
      return { baseURL, apiKey: profile.key }
    },
    close() {
      closed = true
      for (const controller of active) controller.abort()
      server.close()
      server.closeAllConnections()
      profiles.clear()
      authorizations.clear()
    },
  }
}
