import { EventEmitter } from 'node:events'
import { existsSync, mkdtempSync, readFileSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, describe, expect, it, vi } from 'vitest'
import type { IpcMain } from 'electron'
import type { ResolvedScope, RuntimeToolContext } from '@neuprose/agent-runtime'
import { ZHIHU_CHANNELS as channels } from '../../../packages/electron-utils/src/zhihu-knowledge-wire'
import { createZhihuKnowledgeService } from '../src/main/zhihu-knowledge-service'
import { installZhihuKnowledgeIpc } from '../src/main/zhihu-knowledge-ipc'
import { zhihuKnowledgeTools } from '../src/main/zhihu-knowledge-tools'

const SECRET = 'fixture-zhihu-access-secret'
const DRAFT = 'fixture-invalid-draft-secret'
const STAMP = Date.UTC(2026, 11, 6, 6, 10, 0)
const QUESTION = 'https://www.zhihu.com/question/9007199254741229'
const ANSWER = QUESTION + '/answer/9007199254741779?utm_medium=official&utm_source=origin'
const QUOTA = [
  { APIID: 'zhihu_search', APIName: '站内搜索', TotalQuota: 10, TotalUsed: 10, RemainingQuota: 0 },
  { APIID: 'question_discovery', TotalQuota: 20 },
]
const storage = (available = true) => ({
  isEncryptionAvailable: () => available,
  encryptString: (value: string) => Buffer.from(`test-envelope:${Buffer.from(value).toString('hex')}`),
  decryptString: (bytes: Buffer) => Buffer.from(bytes.toString().replace(/^test-envelope:/, ''), 'hex').toString(),
})
const queue: (() => void)[] = []
afterEach(() => { for (const cleanup of queue.splice(0).reverse()) cleanup() })
const envelope = (Data: unknown) => Response.json({ Code: 0, Data })
function setup(handler: (url: URL, request: RequestInit) => Response | Promise<Response>, secure = storage()) {
  const directory = mkdtempSync(join(tmpdir(), 'neu-zhihu-contract-'))
  const fetchMock = vi.fn(async (input: string | URL | Request, init?: RequestInit) => handler(new URL(String(input)), init ?? {}))
  const options = { userData: directory, secureStorage: secure, fetcher: fetchMock as typeof fetch, now: () => STAMP }
  const service = createZhihuKnowledgeService(options)
  const file = join(directory, 'zhihu-service', 'settings.v1.json')
  queue.push(() => { service.close(); rmSync(directory, { recursive: true, force: true }) })
  return { service, fetchMock, file, options }
}
function deferred<T>() {
  let resolve!: (value: T) => void
  const ready = new Promise<T>(settle => { resolve = settle })
  return { ready, resolve }
}

describe('official Zhihu transport and product state', () => {
  it('stays off until configured and sends only the documented search and quota request parameters', async () => {
    const { service, fetchMock, file, options } = setup(url => url.pathname.endsWith('/quota')
      ? envelope(QUOTA) : envelope({ HasMore: false, SearchHashId: 'official-ref', Items: [{
        ContentID: '9007199254741229', ContentType: 'Answer', Title: '回答的标题', QuestionTitle: '题目',
        Url: ANSWER, AuthorName: '作者', ContentText: '<em>摘要</em>和<b>摘录</b><script>alert(1)</script>',
        CommentCount: 6, CommentInfoList: [{ Content: '精选评论' }], NewMetric: { sample: 3, Token: SECRET },
        SecretValue: SECRET, Other: `echo ${SECRET}`,
      }] }))
    expect(await service.query('editor', 'search', 'RAG')).toEqual({ ok: false, error: { code: 'notConfigured' } })
    expect(fetchMock).not.toHaveBeenCalled()
    expect(service.save(SECRET, true)).toMatchObject({ ok: true, value: { enabled: true, configured: true, storage: 'system' } })
    expect(readFileSync(file, 'utf8')).not.toContain(SECRET)
    expect(createZhihuKnowledgeService(options).status()).toMatchObject({ configured: true, enabled: true })
    expect(await service.test('settings', undefined)).toMatchObject({ ok: true, value: { items: [
      { id: 'zhihu_search', total: 10, used: 10, remaining: 0 }, { id: 'question_discovery', total: 20 },
    ] } })
    expect(service.status()).toMatchObject({ connection: 'connected', capabilities: { quota: 'available', search: 'unverified' } })
    const result = await service.query('editor', 'search', '可读 中文 & + / emoji 😀')
    expect(result).toMatchObject({ ok: true, value: { complete: true, fields: { SearchHashId: 'official-ref' }, items: [{
      id: '9007199254741229', kind: 'answer', title: '回答的标题', questionTitle: '题目', questionUrl: QUESTION,
      url: ANSWER, coverage: 'summary', excerpt: '摘要和摘录', author: '作者',
      selectedComments: [{ excerpt: '精选评论' }], fields: { CommentCount: 6, NewMetric: { sample: 3 }, Other: 'echo [redacted]' },
    }] } })
    expect(JSON.stringify(result)).not.toContain(SECRET)
    const [url, init] = fetchMock.mock.calls[1]!
    expect(String(url)).toMatch(/^https:\/\/developer\.zhihu\.com\/api\/v1\/content\/zhihu_search\?/)
    expect(Object.fromEntries((url as URL).searchParams)).toEqual({ Query: '可读 中文 & + / emoji 😀', Count: '5' })
    expect(init).toMatchObject({ method: 'GET', redirect: 'manual', credentials: 'omit',
      headers: { Authorization: `Bearer ${SECRET}`, 'X-Request-Timestamp': String(STAMP / 1000) } })
    expect(String(url)).not.toContain(SECRET)
    expect(await service.query('editor', 'search', '可读 中文 & + / emoji 😀')).toEqual(result)
    expect(fetchMock).toHaveBeenCalledTimes(2)
    await service.query('another-editor', 'search', '可读 中文 & + / emoji 😀')
    expect(fetchMock).toHaveBeenCalledTimes(3)
  })

  it('validates the canonical question and uses only official increasing offsets even on an empty page', async () => {
    const { service, fetchMock } = setup(url => envelope({
      Items: url.searchParams.get('Offset') === '0' ? [] : [{ ContentToken: '82', ContentType: 'answer', Summary: '片段', Url: 'javascript:alert(9)' }],
      Paging: url.searchParams.get('Offset') === '0' ? { IsEnd: false, NextOffset: 37 } : { IsEnd: false, NextOffset: 37 },
    }))
    service.save(SECRET, true)
    for (const invalid of ['https://zhihu.com.evil.test/question/82', 'https://www.zhihu.com/answer/82',
      'https://www.zhihu.com@evil.test/question/82', QUESTION + '/answer/77', 'file:///question/2']) {
      await expect(service.query('editor', 'answers', invalid)).resolves.toMatchObject({ ok: false, error: { code: 'invalidInput' } })
    }
    await expect(service.query('editor', 'answers', QUESTION, '-1')).resolves.toMatchObject({ ok: false })
    expect(fetchMock).not.toHaveBeenCalled()
    const first = await service.query('editor', 'answers', QUESTION + '?utm_source=selection')
    expect(first).toMatchObject({ ok: true, value: { items: [], nextCursor: '37', complete: false } })
    const next = await service.query('editor', 'answers', QUESTION, '37')
    expect(next).toMatchObject({ ok: true, value: { items: [{ questionUrl: QUESTION, id: '82', excerpt: '片段', coverage: 'summary' }], complete: false } })
    expect(next.ok && next.value.nextCursor).toBeUndefined()
    expect(next.ok && next.value.items[0]?.url).toBeUndefined()
    expect(fetchMock.mock.calls.map(([value]) => Object.fromEntries((value as URL).searchParams))).toEqual([
      { QuestionUrl: QUESTION, Offset: '0', Limit: '20' }, { QuestionUrl: QUESTION, Offset: '37', Limit: '20' },
    ])
  })

  it('runs only the explicit public modes of recommendation, web search and hot list', async () => {
    const { service, fetchMock } = setup(url => envelope({ Items: [{
      Url: url.pathname.endsWith('/global_search') ? 'https://example.org/reference' : QUESTION, Title: 'Result', Summary: 'Fragment',
    }] }))
    service.save(SECRET, true)
    await expect(service.query('editor', 'questions', ' ')).resolves.toMatchObject({ ok: false })
    await expect(service.query('editor', 'questions', '主题')).resolves.toMatchObject({ ok: true, value: { items: [{ kind: 'question' }] } })
    await expect(service.query('editor', 'webSearch', 'public web')).resolves.toMatchObject({ ok: true, value: { items: [{ url: 'https://example.org/reference' }] } })
    await expect(service.query('editor', 'hotList')).resolves.toMatchObject({ ok: true, value: { fetchedAt: new Date(STAMP).toISOString() } })
    expect(fetchMock.mock.calls.map(([value]) => [(value as URL).pathname, Object.fromEntries((value as URL).searchParams)])).toEqual([
      ['/api/v1/user/question_recommendations', { Query: '主题', Count: '5' }],
      ['/api/v1/content/global_search', { Query: 'public web', Count: '5' }],
      ['/api/v1/content/hot_list', { Limit: '10' }],
    ])
    expect(service.status().capabilities).toMatchObject({ myWorks: 'unverified', myComments: 'unverified', myContent: 'notImplemented', zhida: 'notImplemented' })
  })


  it('binds historical comments to an explicit owned-list selection and official pagination', async () => {
    const { service, fetchMock } = setup(url => {
      if (url.pathname.endsWith('/contents')) return envelope({
        Items: [{ ContentType: 'answer', Title: '本人旧回答', Url: ANSWER }, { ContentType: 'question', Url: QUESTION },
          { ContentType: 'article', Url: 'https://not-zhihu.test/p/23' }],
        Paging: { IsEnd: false, NextOffset: 50 },
      })
      if (url.searchParams.get('Offset') === '31') return envelope({
        Items: [{ Comment: { ID: '43', Content: '模拟的第二页评论' } }],
        Paging: { IsEnd: true },
      })
      return new Response('{"Code":0,"Data":{"Items":[{"Comment":{"ID":900719925474123456,"Content":"真实历史评论","AuthorToken":"private-user"},"Children":[{"ID":"42","Content":"实返子评论","RootID":900719925474123456}]}],"Paging":{"IsEnd":false,"NextOffset":31}}}')
    })
    service.save(SECRET, true)
    await expect(service.ownComments('editor', ANSWER)).resolves.toMatchObject({ ok: false, error: { code: 'forbidden' } })
    await expect(service.ownWorks('editor', '50')).resolves.toMatchObject({ ok: false, error: { code: 'forbidden' } })
    expect(fetchMock).not.toHaveBeenCalled()
    const selected = await service.ownWorks('editor')
    expect(selected).toMatchObject({ ok: true, value: { items: [{ title: '本人旧回答', url: ANSWER }], nextCursor: '50', complete: false } })
    const selection = selected.ok && selected.value.items[0]?.selectionId
    expect(selection).toMatch(/^[0-9a-f-]{36}$/)
    expect(selected.ok && selected.value.items).toHaveLength(1)
    await expect(service.ownComments('second-editor', selection)).resolves.toMatchObject({ ok: false, error: { code: 'forbidden' } })
    await expect(service.ownComments('editor', selection, '31')).resolves.toMatchObject({ ok: false, error: { code: 'forbidden' } })
    const feedback = await service.ownComments('editor', selection)
    expect(feedback).toMatchObject({ ok: true, value: { complete: false, nextCursor: '31', items: [
      { id: '900719925474123456', title: '本人旧回答', url: ANSWER, kind: 'own-comment', coverage: 'own-comments', excerpt: '真实历史评论' },
      { id: '42', kind: 'own-comment', fields: { relation: 'returned-reply', rootId: '900719925474123456' } },
    ] } })
    expect(JSON.stringify(feedback)).not.toContain('private-user')
    const next = await service.ownComments('editor', selection, '31')
    expect(next).toMatchObject({ ok: true, value: { complete: true, items: [{ id: '43', excerpt: '模拟的第二页评论' }] } })
    expect(next.ok && next.value.nextCursor).toBeUndefined()
    await expect(service.ownWorks('editor', '50')).resolves.toMatchObject({ ok: true })
    expect(fetchMock.mock.calls.map(([url, init]) => [(url as URL).pathname, Object.fromEntries((url as URL).searchParams),
      new Headers(init?.headers).get('X-OAuth-Token')])).toEqual([
      ['/api/v1/user/contents', { ContentType: 'all', Offset: '0', Limit: '20' }, null],
      ['/api/v1/user/content_comments', { ContentUrl: ANSWER, Offset: '0', Limit: '20', Order: 'score' }, null],
      ['/api/v1/user/content_comments', { ContentUrl: ANSWER, Offset: '31', Limit: '20', Order: 'score' }, null],
      ['/api/v1/user/contents', { ContentType: 'all', Offset: '50', Limit: '20' }, null],
    ])
    expect(service.revokeOwn('editor')).toBe(true)
    await expect(service.ownComments('editor', selection)).resolves.toMatchObject({ ok: false, error: { code: 'forbidden' } })
  })

  it('reports missing creator permission and rejects results that arrive after revocation or a new credential', async () => {
    const incoming = deferred<Response>()
    const started = deferred<AbortSignal>()
    const { service } = setup((url, init) => {
      if (url.pathname.endsWith('/contents')) return envelope({ Items: [{ ContentType: 'answer', Url: ANSWER }], Paging: { IsEnd: true } })
      if (new Headers(init.headers).get('Authorization') === `Bearer ${DRAFT}`) return Response.json({ Code: 20001, Message: DRAFT })
      started.resolve(init.signal!)
      return incoming.ready
    })
    service.save(SECRET, true)
    const owned = await service.ownWorks('editor')
    const key = owned.ok && owned.value.items[0]?.selectionId
    const pending = service.ownComments('editor', key, undefined, 'private-comments')
    const signal = await started.ready
    expect(service.revokeOwn('editor')).toBe(true)
    expect(signal.aborted).toBe(true)
    incoming.resolve(envelope({ Items: [{ Comment: { Content: 'late disclosure' } }], Paging: { IsEnd: true } }))
    await expect(pending).resolves.toMatchObject({ ok: false, error: { code: 'cancelled' } })
    service.save(DRAFT, true)
    await expect(service.ownComments('editor', key)).resolves.toMatchObject({ ok: false, error: { code: 'forbidden' } })
    const newOwned = await service.ownWorks('editor')
    const newKey = newOwned.ok && newOwned.value.items[0]?.selectionId
    await expect(service.ownComments('editor', newKey)).resolves.toEqual({ ok: false, error: { code: 'permission' } })
    expect(service.status().capabilities).toMatchObject({ myWorks: 'available', myComments: 'permission' })
  })

  it('does not let a failed draft or raw error overwrite or expose saved credentials', async () => {
    const { service, fetchMock } = setup((url, request) => new Headers(request.headers).get('Authorization') === `Bearer ${DRAFT}`
      ? Response.json({ Code: 20001, Message: DRAFT }) : url.pathname.endsWith('/quota') ? envelope(QUOTA) : envelope({ Items: [] }))
    service.save(SECRET, true)
    const result = await service.test('settings', DRAFT)
    expect(result).toEqual({ ok: false, error: { code: 'auth' } })
    expect(service.status()).toMatchObject({ connection: 'unverified', configured: true, enabled: true })
    expect(await service.query('editor', 'search', SECRET)).toMatchObject({ ok: false, error: { code: 'invalidInput' } })
    expect(await service.query('editor', 'search', '主题')).toMatchObject({ ok: true })
    expect(new Headers(fetchMock.mock.calls[1]?.[1]?.headers).get('Authorization')).toBe(`Bearer ${SECRET}`)
  })

  it('isolates cancellation by sender and revokes requests and cache on disable, change or deletion', async () => {
    const late = deferred<Response>()
    const started = deferred<AbortSignal>()
    const { service, file, options } = setup((url, init) => {
      if (url.searchParams.get('Query') === 'Slow') { started.resolve(init.signal!); return late.ready }
      return envelope({ Items: [] })
    })
    service.save(SECRET, true)
    const pending = service.query('editor-1', 'search', 'Slow', undefined, 'controlled-request')
    const signal = await started.ready
    expect(service.cancel('editor-2', 'controlled-request')).toBe(false)
    expect(signal.aborted).toBe(false)
    expect(service.setEnabled(false)).toMatchObject({ ok: true, value: { enabled: false } })
    expect(signal.aborted).toBe(true)
    late.resolve(envelope({ Items: [{ Title: 'stale result' }] }))
    await expect(pending).resolves.toEqual({ ok: false, error: { code: 'cancelled' } })
    expect(createZhihuKnowledgeService(options).status().enabled).toBe(false)
    expect(await service.query('editor-1', 'search', 'still-off')).toMatchObject({ ok: false, error: { code: 'disabled' } })
    expect(service.setEnabled(true)).toMatchObject({ ok: true })
    expect(service.remove()).toMatchObject({ ok: true, value: { configured: false, enabled: false } })
    expect(existsSync(file)).toBe(false)
    expect(createZhihuKnowledgeService(options).status().configured).toBe(false)
  })

  it('uses a session-only credential when system encryption is unavailable', async () => {
    const { service, file, options } = setup(() => envelope({ Items: [] }), { ...storage(), getSelectedStorageBackend: () => 'basic_text' })
    expect(service.save(SECRET, true)).toMatchObject({ ok: true, value: { storage: 'session' } })
    expect(existsSync(file)).toBe(false)
    expect(createZhihuKnowledgeService(options).status()).toMatchObject({ configured: false, enabled: false })
    expect(await service.query('editor', 'search', 'valid')).toMatchObject({ ok: true })
  })

  it('bounds responses and does not hide redirects, limits or HTTP and logical errors behind success', async () => {
    const fixtures = [
      new Response('', { status: 302, headers: { Location: 'https://redirect.invalid' } }),
      new Response('', { status: 429, headers: { 'Retry-After': '17' } }),
      Response.json({ Code: 30001, Message: SECRET }),
      Response.json({ Code: 30002, Message: SECRET }),
      new Response('', { status: 403 }),
      new Response('{}', { headers: { 'Content-Length': String(5 * 1024 * 1024) } }),
      Response.json({ Code: 0, Data: {} }),
    ]
    const { service, fetchMock } = setup(() => fixtures.shift()!)
    service.save(SECRET, true)
    for (const [i, expected] of [
      { code: 'unavailable' }, { code: 'rateLimited', retryAfterSeconds: 17 }, { code: 'rateLimited' },
      { code: 'quotaExceeded' }, { code: 'permission' }, { code: 'invalidResponse' }, { code: 'invalidResponse' },
    ].entries()) {
      await expect(service.query('editor', 'search', `request ${i}`)).resolves.toEqual({ ok: false, error: expected })
    }
    expect(fetchMock).toHaveBeenCalledTimes(7)
  })
})

describe('read-only Zhihu access boundaries', () => {
  it('exposes separate IPC rights and refuses child frames and unsafe browser links', async () => {
    const { service, fetchMock } = setup(() => envelope({ Items: [] }))
    const handlers = new Map<string, (event: unknown, ...args: unknown[]) => unknown>()
    const ipc = { handle: (channel: string, action: (event: unknown, ...args: unknown[]) => unknown) => handlers.set(channel, action),
      removeHandler: (channel: string) => handlers.delete(channel) } as unknown as IpcMain
    const wc = (id: number) => Object.assign(new EventEmitter(), { id, mainFrame: {}, isDestroyed: () => false })
    const editor = wc(3), settings = wc(4), unknown = wc(5), external = vi.fn(async () => undefined)
    const close = installZhihuKnowledgeIpc({ ipcMain: ipc, service, canLookup: sender => sender.id === editor.id,
      canManage: sender => sender.id === settings.id, openSettings: () => {}, openExternal: external })
    const event = (sender: ReturnType<typeof wc>, frame = sender.mainFrame) => ({ sender, senderFrame: frame })
    expect(handlers.get(channels.save)!(event(editor), SECRET, true)).toMatchObject({ ok: false })
    expect(handlers.get(channels.save)!(event(settings), SECRET, true)).toMatchObject({ ok: true })
    expect(handlers.get(channels.search)!(event(unknown), 'query')).toMatchObject({ ok: false })
    expect(handlers.get(channels.search)!(event(editor, {}), 'query')).toMatchObject({ ok: false })
    await expect(handlers.get(channels.openExternal)!(event(editor), 'https://127.0.0.1/index')).resolves.toBe(false)
    await expect(handlers.get(channels.openExternal)!(event(editor), 'https://www.zhihu.com/question/82')).resolves.toBe(true)
    await expect(handlers.get(channels.search)!(event(editor), 'query')).resolves.toMatchObject({ ok: true })
    expect(fetchMock).toHaveBeenCalledTimes(1)
    expect(external).toHaveBeenCalledTimes(1)
    close()
    expect(handlers.size).toBe(0)
  })

  it('requires the current root run and separate human consent before an Agent query', async () => {
    const { service, fetchMock } = setup(() => envelope({ Items: [] }))
    const scope = { accountScope: 'local', documentId: 'doc', workspaceId: 'workspace', conversationId: 'chat' }
    const target = { ...scope, documentKind: 'markdown', segmentId: 'segment' } as ResolvedScope
    const isActive = (id: string) => id === 'run' || id === 'next-run'
    expect(zhihuKnowledgeTools(service, target, isActive, 'en')).toEqual([])
    service.save(SECRET, true)
    const available = zhihuKnowledgeTools(service, target, isActive, 'en')
    expect(available.every(tool => tool.effect === 'read')).toBe(true)
    const tool = available.find(item => item.name === 'zhihu_knowledge_search')!
    const askUser = vi.fn().mockResolvedValueOnce({ answer: 'deny' }).mockResolvedValue({ answer: 'allow' })
    const context = { ...target, scope, runId: 'run', actor: 'root-coordinator', signal: new AbortController().signal, askUser } as RuntimeToolContext
    await expect(tool.execute({ query: 'topic' }, { ...context, actor: 'subagent' })).resolves.toMatchObject({ ok: false })
    await expect(tool.execute({ query: 'topic' }, { ...context, runId: 'retired' })).resolves.toMatchObject({ ok: false })
    await expect(tool.execute({ query: 'topic' }, { ...context, scope: { ...scope, workspaceId: 'different' } })).resolves.toMatchObject({ ok: false })
    expect(askUser).not.toHaveBeenCalled()
    await expect(tool.execute({ query: 'topic' }, context)).resolves.toMatchObject({ ok: false })
    expect(fetchMock).not.toHaveBeenCalled()
    await expect(tool.execute({ query: 'topic' }, context)).resolves.toMatchObject({ ok: true })
    expect(askUser).toHaveBeenLastCalledWith({ kind: 'approval', prompt: expect.stringContaining('topic') })
    expect(fetchMock).toHaveBeenCalledTimes(1)
    await expect(tool.execute({ query: 'next topic' }, { ...context, runId: 'next-run' })).resolves.toMatchObject({ ok: true })
    expect(fetchMock).toHaveBeenCalledTimes(2)
  })
})
