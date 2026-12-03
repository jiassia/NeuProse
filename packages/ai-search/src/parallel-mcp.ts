import { Client } from '@modelcontextprotocol/sdk/client/index.js'
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js'
import type { Transport } from '@modelcontextprotocol/sdk/shared/transport.js'

export async function parallelMcpSearch(query: string, taskSignal?: AbortSignal): Promise<unknown> {
  taskSignal?.throwIfAborted()
  const controller = new AbortController()

  const timer = setTimeout(() => controller.abort(), 15000)
  const signal = AbortSignal.any([controller.signal, ...(taskSignal ? [taskSignal] : [])])
  const client = new Client({ name: 'neuprose', version: '0.1.0' })
  const transport = new StreamableHTTPClientTransport(new URL('https://search.parallel.ai/mcp'), {
    fetch: (input, init) => {
      const requestSignal = AbortSignal.any(init?.signal ? [signal, init.signal] : [signal])
      requestSignal.throwIfAborted()
      return fetch(input, {
        ...init,
        signal: requestSignal,
      })
    },
  })
  const options = { signal, timeout: 15000 }
  try {

    await client.connect(transport as Transport, options)
    const result = await client.callTool(
      { name: 'web_search', arguments: { objective: query, search_queries: [query] } },
      undefined,
      options,
    )
    if (result.isError) return null
    if (result.structuredContent) return result.structuredContent

    if (Array.isArray(result.content)) {
      for (const block of result.content) {
        if (block.type !== 'text' || typeof block.text !== 'string') continue
        try {
          return JSON.parse(block.text) as unknown
        } catch {

        }
      }
    }
    return null
  } finally {
    try {
      if (transport.sessionId && !signal.aborted) await transport.terminateSession()
    } catch {

    } finally {
      controller.abort()
      clearTimeout(timer)
      await client.close().catch(() => {})
    }
  }
}
