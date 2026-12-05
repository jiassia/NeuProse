import { expect, it } from 'vitest'
import { sourceBasketTool } from '../src/main/project-source-basket'
import type { RuntimeToolContext } from '../../../packages/agent-runtime/src/types'

it('deduplicates real search results, distinguishes snippets from local excerpts and preserves both target chapters', async () => {
  let output = ''
  const hits = ['https://source.example/news?utm_source=one', 'https://source.example/news'].map(url =>
    ({ url, title: 'Actual article', snippet: 'Public search result summary' }))
  const tool = sourceBasketTool({ search: (_, id) => id === 'allowed' ? { results: hits, retrievedAt: '2026-12-01' } : undefined,
    locate: (_, path) => ({ path: String(path), actual: 'root/' + path }), sourceText: async () => ({ text: '本期数据为259。', version: 'disk:current', source: 'disk' }),
    saveFile: async (_, content) => { output = content; return {} } })
  const ctx = { scope: {}, signal: new AbortController().signal } as RuntimeToolContext
  const args = { output: '成果/资料.md', language: 'zh', items: [{ receiptId: 'allowed', index: 0, chapter: '方法' },
    { receiptId: 'allowed', index: 1, chapter: '讨论' }, { path: '数据.md', version: 'disk:current', quote: '本期数据为259。', chapter: '数据' }] }
  const result = await tool.execute(args, ctx) as { entries: unknown[] }
  expect(result.entries).toHaveLength(2)
  expect(output).toContain('方法 / 讨论')
  expect(output).toContain('搜索摘要 · [Actual article](<https://source.example/news?utm_source=one>)')
  expect(output).toContain('发布日期 — 未提供')
  expect(output).toContain('已核对原文 · [数据.md](<../%E6%95%B0%E6%8D%AE.md>)')
  await expect(tool.execute({ ...args, items: [{ receiptId: 'unrelated', index: 0, chapter: '方法' }] }, ctx)).rejects.toThrow('unavailable')
  await expect(tool.execute({ ...args, items: [{ path: '数据.md', version: 'disk:current', quote: '虚构原文', chapter: '数据' }] }, ctx)).rejects.toThrow('absent')
})
