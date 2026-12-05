import { createServer } from 'node:http'
import type { AddressInfo } from 'node:net'
import { randomUUID } from 'node:crypto'
import { expect, it } from 'vitest'
import { createProviderCompatibilityBridge, providerUsage, PROVIDER_NONCE_HEADER, PROVIDER_USAGE_HEADER } from '../../../tools/runtime/provider-compat.mjs'

it('distinguishes absent, zero and partial counters across provider response shapes', () => {
  expect(providerUsage('openai-completions', { choices: [] })).toBeUndefined()
  expect(providerUsage('openai-completions', { usage: { prompt_tokens: 0, completion_tokens: 0, total_tokens: 0 } }))
    .toEqual({ inputTokens: 0, outputTokens: 0, totalTokens: 0 })
  expect(providerUsage('openai-responses', { response: { usage: { input_tokens: 20, input_tokens_details: { cached_tokens: 7 } } } }))
    .toEqual({ inputTokens: 13, cacheReadTokens: 7 })
  expect(providerUsage('anthropic-messages', { message: { usage: { input_tokens: 7, cache_read_input_tokens: 0 } } }))
    .toEqual({ inputTokens: 7, cacheReadTokens: 0 })
  expect(providerUsage('google-generative-ai', { usageMetadata: { candidatesTokenCount: 6, thoughtsTokenCount: 2, totalTokenCount: 16 } }))
    .toEqual({ outputTokens: 8, reasoningTokens: 2, totalTokens: 16 })
})

it('correlates complete provider samples even when concurrent streams split usage JSON across chunks', async () => {
  const privateHeaders: [unknown, unknown][] = []
  const server = createServer(async (request, response) => {
    privateHeaders.push([request.headers[PROVIDER_NONCE_HEADER], request.headers[PROVIDER_USAGE_HEADER]])
    let body = ''
    for await (const chunk of request) body += String(chunk)
    const { messages } = JSON.parse(body)
    const payload = messages[0].content === 'zero' ? '{"usage":{"prompt_tokens":0}}' : '{"choices":[]}'
    response.writeHead(200, { 'content-type': 'text/event-stream' })
    response.write('data: ' + payload.slice(0, 20))
    setImmediate(() => response.end(payload.slice(20) + '\r\n\r\ndata: [DONE]\r\n\r\n'))
  })
  await new Promise<void>(resolve => server.listen(0, '127.0.0.1', resolve))
  const bridge = await createProviderCompatibilityBridge({ baseURL: `http://127.0.0.1:${(server.address() as AddressInfo).port}/v1`,
    apiKey: 'fixture', model: 'local-test', protocol: 'openai-completions' })
  const [a, b] = [randomUUID(), randomUUID()]
  const read = async (id: string, value: string) => {
    const response = await fetch(bridge.baseURL + '/chat/completions', { method: 'POST', headers: {
      'content-type': 'application/json', [PROVIDER_NONCE_HEADER]: bridge.nonce, [PROVIDER_USAGE_HEADER]: id,
    }, body: JSON.stringify({ model: 'local-test', messages: [{ role: 'user', content: value }] }) })
    expect(response.ok).toBe(true)
    return response.text()
  }
  try {
    await Promise.all([read(a, 'zero'), read(b, 'absent')])
    expect(privateHeaders).toEqual([[undefined, undefined], [undefined, undefined]])
    expect(bridge.usageFor(a, false)).toEqual({ inputTokens: 0 })
    expect(bridge.usageFor(b, true)).toBeUndefined()
    expect(bridge.usageFor(a, true)).toEqual({ inputTokens: 0 })
    expect(bridge.usageFor(a, true)).toBeUndefined()
  } finally {
    await bridge.close()
    await new Promise<void>(resolve => server.close(() => resolve()))
  }
})
