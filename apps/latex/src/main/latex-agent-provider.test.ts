import { afterEach, describe, expect, it, vi } from 'vitest'

vi.mock('electron', () => ({ app: { getPath: () => 'unused' } }))
vi.mock('../../../../packages/electron-utils/src/ai-settings-main', () => ({
  loadElectronAiSettings: () => ({
    provider: 'custom',
    providers: {
      custom: {
        model: 'gpt-6-luna',
        apiKey: 'test-key',
        baseUrl: 'https://example.test/v1',
        profile: {
          api: 'openai-compatible',
          bodyExtras: { messages: [{ role: 'user', content: 'override' }], tools: ['shell'] },
        },
      },
    },
  }),
}))

import { askLatexModel } from './latex-agent'

afterEach(() => vi.unstubAllGlobals())

describe('LaTeX OpenAI-compatible provider path', () => {
  it('sends a bounded source request to gpt-6-luna and returns its reviewed proposal', async () => {
    const replacement = '\\documentclass{ctexart}\n\\begin{document}标题\\end{document}'
    const fetchMock = vi.fn().mockResolvedValue(
      new Response(
        JSON.stringify({
          choices: [{ message: { content: JSON.stringify({ reply: '请审阅。', edit: { replacement } }) } }],
        }),
        { status: 200, headers: { 'content-type': 'application/json' } },
      ),
    )
    vi.stubGlobal('fetch', fetchMock)
    const request = {
      requestId: 'request-1',
      messages: [{ role: 'user' as const, text: '写一个论文封面' }],
      source: { scope: 'document' as const, text: '' },
    }
    expect(await askLatexModel(request, new AbortController().signal)).toEqual({
      ok: true, content: '请审阅。', edit: { replacement },
    })
    expect(fetchMock).toHaveBeenCalledOnce()
    const [url, init] = fetchMock.mock.calls[0]!
    expect(url).toBe('https://example.test/v1/chat/completions')
    const body = JSON.parse((init as RequestInit).body as string)
    expect(body.model).toBe('gpt-6-luna')
    expect(body.temperature).toBeUndefined()
    expect(body.tools).toBeUndefined()
    expect(body.messages).toHaveLength(2)
    expect(JSON.parse(body.messages[1].content)).toEqual({
      conversation: request.messages,
      source: request.source,
    })
  })
})
