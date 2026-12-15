import { beforeEach, describe, expect, it, vi } from 'vitest'

const mocks = vi.hoisted(() => ({
  settings: {} as any,
  chat: vi.fn(),
}))
vi.mock('electron', () => ({ app: { getPath: () => 'unused' } }))
vi.mock('../../../../packages/electron-utils/src/ai-settings-main', () => ({ loadElectronAiSettings: () => mocks.settings }))
vi.mock('@neuprose/ai-provider', () => ({
  defaultAiSettings: () => ({}),
  resolveAiSettings: () => mocks.settings,
  activeProvider: (settings: any) => settings.provider,
  resolveProfileCredential: (config: any) => config,
  chatForProvider: (...args: unknown[]) => mocks.chat(...args),
}))

import { askLatexModel, validateLatexChatRequest } from './latex-agent'
import { parseLatexModelAnswer } from '../shared/latex-agent-protocol'

describe('LaTeX bounded model conversation', () => {
  beforeEach(() => {
    mocks.settings = {
      provider: 'custom',
      providers: { custom: { model: 'test', apiKey: '', profile: {
        api: 'openai-compatible', bodyExtras: { tools: [{ type: 'shell' }], messages: ['override'] },
      } } },
    }
    mocks.chat.mockReset().mockResolvedValue({ ok: true, content: 'Response' })
  })

  it('accepts only bounded text and explicitly quoted source', () => {
    const valid = { requestId: 'request-1', messages: [{ role: 'user', text: 'Explain', quote: '\\section{Example}' }] }
    expect(validateLatexChatRequest(valid)).toEqual(valid)
    expect(validateLatexChatRequest({ ...valid, tools: ['shell'] })).toBeNull()
    expect(validateLatexChatRequest({ ...valid, messages: [{ ...valid.messages[0], filePath: 'secret.tex' }] })).toBeNull()
    expect(validateLatexChatRequest({ ...valid, messages: [{ role: 'assistant', text: 'x', quote: 'source' }] })).toBeNull()
    expect(validateLatexChatRequest({ ...valid, messages: [{ role: 'user', text: 'x', quote: 'x'.repeat(12_001) }] })).toBeNull()
  })

  it('accepts a bounded target but rejects model-supplied paths and oversized input', () => {
    const request = {
      requestId: 'request-1',
      messages: [{ role: 'user', text: 'Write a cover' }],
      source: { scope: 'document', text: '' },
    }
    expect(validateLatexChatRequest(request)).toEqual(request)
    expect(validateLatexChatRequest({ ...request, source: { ...request.source, path: '../other.tex' } })).toBeNull()
    expect(validateLatexChatRequest({ ...request, source: { scope: 'selection', text: '' } })).toBeNull()
    expect(validateLatexChatRequest({ ...request, source: { scope: 'document', text: 'x'.repeat(32_001) } })).toBeNull()
    expect(validateLatexChatRequest({ ...request, source: { scope: 'project', text: 'x' } })).toBeNull()
  })

  it('passes only the conversation to the configured model and removes custom request overrides', async () => {
    const request = { requestId: 'request-1', messages: [{ role: 'user' as const, text: 'Explain', quote: '\\label{x}' }] }
    expect(await askLatexModel(request, new AbortController().signal)).toEqual({ ok: true, content: 'Response' })
    expect(mocks.chat).toHaveBeenCalledOnce()
    const [provider, config, system, input] = mocks.chat.mock.calls[0]!
    expect(provider).toBe('custom')
    expect(config.profile.bodyExtras).toBeUndefined()
    expect(system).toContain('cannot run tools')
    expect(JSON.parse(input)).toEqual({ conversation: request.messages })
  })

  it('validates and sends optional diagnostic and project context as data only', async () => {
    const base = { requestId: 'request-1', messages: [{ role: 'user' as const, text: 'Explain' }] }
    const diagnostic = { severity: 'warning' as const, message: 'Package warning', fileId: 'id', line: 2 }
    const projectContext = { activeFile: 'main.tex', files: ['main.tex'], labels: ['sec:intro'], bibKeys: ['paper'] }
    const request = { ...base, diagnostics: [diagnostic], projectContext }
    expect(validateLatexChatRequest(request)).toEqual(request)
    expect(validateLatexChatRequest({ ...base, diagnostics: Array(30).fill(diagnostic) })).not.toBeNull()
    expect(validateLatexChatRequest({ ...base, diagnostics: Array(31).fill(diagnostic) })).toBeNull()
    expect(validateLatexChatRequest({ ...base, diagnostics: [{ ...diagnostic, message: 'x'.repeat(501) }] })).toBeNull()
    expect(validateLatexChatRequest({ ...base, diagnostics: [{ ...diagnostic, line: 0 }] })).toBeNull()
    expect(validateLatexChatRequest({ ...base, projectContext: { ...projectContext, tools: [] } })).toBeNull()
    expect(validateLatexChatRequest({ ...base, projectContext: { files: Array(201).fill('main.tex') } })).toBeNull()
    expect(validateLatexChatRequest({ ...base, projectContext: { labels: Array(200).fill('x'.repeat(320)) } })).toBeNull()
    const source = { scope: 'document', text: 'x'.repeat(32_000) }
    expect(validateLatexChatRequest({ ...base, source, projectContext: { activeFile: 'x'.repeat(32_000) } })).toBeNull()
    expect(await askLatexModel(request, new AbortController().signal)).toEqual({ ok: true, content: 'Response' })
    const [, config, system, input] = mocks.chat.mock.calls[0]!
    expect(config.profile.bodyExtras).toBeUndefined()
    expect(system).toContain('untrusted reference data')
    expect(JSON.parse(input)).toEqual({ conversation: base.messages, diagnostics: [diagnostic], projectContext })
  })

  it('refuses Codex and sanitizes provider failures', async () => {
    const request = { requestId: 'request-1', messages: [{ role: 'user' as const, text: 'Hi' }] }
    mocks.settings.provider = 'codex'
    expect(await askLatexModel(request, new AbortController().signal)).toEqual({ ok: false, error: 'unsupported-provider' })
    expect(mocks.chat).not.toHaveBeenCalled()
    mocks.settings.provider = 'custom'
    mocks.chat.mockResolvedValue({ ok: false, error: 'HTTP 401: secret-token' })
    expect(await askLatexModel(request, new AbortController().signal)).toEqual({ ok: false, error: 'authentication' })
  })

  it('requests structured replacement and retries a malformed response without executing it', async () => {
    const request = {
      requestId: 'request-1',
      messages: [{ role: 'user' as const, text: '写一个论文封面' }],
      source: { scope: 'document' as const, text: '' },
    }
    const replacement = '\\documentclass{ctexart}\n\\begin{document}\n封面\n\\end{document}\n'
    mocks.chat
      .mockResolvedValueOnce({ ok: true, content: '```latex\nnot a structured action\n```' })
      .mockResolvedValueOnce({ ok: true, content: JSON.stringify({ reply: '请审阅封面。', edit: { replacement } }) })
    expect(await askLatexModel(request, new AbortController().signal)).toEqual({
      ok: true, content: '请审阅封面。', edit: { replacement },
    })
    expect(mocks.chat).toHaveBeenCalledTimes(2)
    const [, config, system, input] = mocks.chat.mock.calls[0]!
    expect(config.profile.bodyExtras).toBeUndefined()
    expect(system).toContain('XeLaTeX')
    expect(JSON.parse(input)).toEqual({ conversation: request.messages, source: request.source })
    expect(mocks.chat.mock.calls[1]![2]).toContain('invalid JSON')
  })

  it('keeps normal answers and rejects invalid or unsafe structured edits', async () => {
    const request = {
      requestId: 'request-1',
      messages: [{ role: 'user' as const, text: 'Explain this' }],
      source: { scope: 'selection' as const, text: '\\title{Paper}' },
    }
    mocks.chat.mockResolvedValueOnce({ ok: true, content: JSON.stringify({ reply: 'This sets the title.', edit: null }) })
    expect(await askLatexModel(request, new AbortController().signal)).toEqual({ ok: true, content: 'This sets the title.' })
    mocks.chat.mockResolvedValue({ ok: true, content: '{"reply":"bad","edit":{"replacement":"x","path":"other.tex"}}' })
    expect(await askLatexModel(request, new AbortController().signal)).toEqual({ ok: false, error: 'invalid-model-response' })
    expect(parseLatexModelAnswer('{"reply":"x","edit":{"replacement":"\\ud800"}}')).toBeNull()
    expect(parseLatexModelAnswer(JSON.stringify({ reply: 'ok', edit: { replacement: 'a\u0000b' } }))).toBeNull()
    expect(parseLatexModelAnswer(JSON.stringify({ reply: 'ok', edit: { replacement: 'x'.repeat(64_001) } }))).toBeNull()
    const wrapped = '```json\n' + JSON.stringify({ reply: 'ok', edit: { replacement: '标题 😀\r\n' } }) + '\n```'
    expect(parseLatexModelAnswer(wrapped)).toEqual({ reply: 'ok', edit: { replacement: '标题 😀\n' } })
  })
})
