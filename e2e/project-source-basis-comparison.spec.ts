import { expect, test } from '@playwright/test'
import { createHash } from 'node:crypto'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import type { HomeApi } from '../apps/shell/src/shared/home-api'
import type { TabsApi } from '../apps/shell/src/shared/tabs-api'
import { invoke, snapshot } from './agent-v3-helpers'
import { createAgentScriptedProvider } from './agent-v3-scripted-provider'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

const version = (text: string) => 'disk:' + createHash('sha256').update(text).digest('hex')

test('separately versioned nominal and real growth qualifications both open their exact excerpts', async () => {
  const info = test.info()
  test.setTimeout(120_000)
  const root = info.outputPath('统计材料'), profile = info.outputPath('profile')
  await Promise.all([mkdir(root, { recursive: true }), mkdir(profile, { recursive: true })])
  const path = '正文.md', output = '口径差异.md'
  const quote = '两份资料报告不同口径的增长率。'
  const sources = [
    { path: '名义增长.txt', quote: '2025年名义增长9%，按现价计算。', relation: 'qualification' },
    { path: '实际增长.txt', quote: '2025年实际增长5%，按可比价格计算。', relation: 'qualification' },
  ].map(item => ({ ...item, version: version(item.quote), paragraph: 1 }))
  await Promise.all([writeFile(join(root, path), quote), ...sources.map(item => writeFile(join(root, item.path), item.quote))])
  const provider = createAgentScriptedProvider({ nativePlans: [{ marker: 'COMPARE_PRICE_BASIS', goal: 'compare-price-basis',
    completionText: 'PRICE_BASIS_REPORT', tools: [
      { name: 'folder_save_evidence_list', input: { output, claims: [{ path, version: version(quote), paragraph: 1, quote, evidence: sources }] } },
    ],
  }] })
  const port = await provider.start()
  await writeFile(join(profile, 'ai-settings.json'), JSON.stringify({ provider: 'custom', providers: { custom: {
    model: 'scripted-model', apiKey: 'local-fixture', baseUrl: 'http://127.0.0.1:' + port + '/v1',
  } } }))
  const session = await launchShell({ userDataDir: profile, lang: 'zh', onboardingSeen: true, videoDir: 'source-basis' })
  try {
    const { app, page: home } = session
    await app.evaluate(({ dialog }, directory) => { dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [directory] }) }, root)
    await home.getByTestId('open-project-folder').click()
    await expect(home.locator('.folder-panel .tree-row.active .tree-name')).toHaveText('统计材料')
    const origin = snapshot(await invoke(home, { type: 'bootstrap' }))
    expect((await invoke(home, { type: 'run.start', conversationId: origin.selectedConversationId!, requestId: 'compare-price-basis',
      prompt: 'COMPARE_PRICE_BASIS 列出两种口径差异，保留原始表述和来源。' })).ok).toBe(true)
    const saved = () => readFile(join(root, output), 'utf8').catch(() => '')
    await expect.poll(saved, { timeout: 45_000 }).toContain(sources[1].quote)
    const report = await saved()
    for (const source of sources) {
      const line = report.split('\n').find(row => row.includes(source.quote))
      expect(line).toContain('口径限定')
      expect(line).toContain(source.version)
      expect(line).not.toContain('反例')
    }
    await home.evaluate(file => (window as unknown as { aiOffice: HomeApi }).aiOffice.openPath(file), join(root, output))
    const viewer = await waitForPageWithUrl(app, '://markdown/')
    const activate = (file: string) => home.evaluate(async name => {
      const tabs = (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs
      const tab = (await tabs.list()).find(item => item.filePath?.endsWith(name))
      if (!tab) throw new Error('Missing tab ' + name)
      await tabs.activate(tab.id)
    }, file)
    const selected = (source: typeof viewer) => source.evaluate(() => (window as any).__neuproseControl?.({ cmd: 'selection' })?.result?.text)
    for (const row of sources) {
      await activate(output)
      const link = viewer.locator('.tiptap a').filter({ hasText: row.path })
      await expect(link).toHaveAttribute('href', /^projectcite:/)
      await link.click({ modifiers: ['Control'] })
      await expect.poll(() => Promise.all(app.windows().filter(page => page !== viewer && page.url().includes('://markdown/'))
        .map(selected))).toContain(row.quote)
    }
    expect(await readFile(join(root, path), 'utf8')).toBe(quote)
  } finally {
    await closeAndSaveVideo(session, 'source-basis')
    await provider.close()
  }
})
