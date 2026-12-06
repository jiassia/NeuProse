import { expect, test, type Page } from '@playwright/test'
import { createHash } from 'node:crypto'
import { mkdir, readFile, rename, unlink, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { Document, ExternalHyperlink, Packer, Paragraph, TextRun } from 'docx'
import { projectCitationHref, projectCitationScheme } from '../packages/agent-runtime/src/ui-contracts'
import { createAgentScriptedProvider } from './agent-v3-scripted-provider'
import { invoke, snapshot } from './agent-v3-helpers'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'
import type { TabsApi } from '../apps/shell/src/shared/tabs-api'

test('authored Markdown and Word citations open versioned sources and reject changed text', async ({}, info) => {
  test.setTimeout(150_000)
  const root = info.outputPath('材料夹'), profile = info.outputPath('profile')
  await Promise.all([mkdir(root, { recursive: true }), mkdir(profile, { recursive: true })])
  const version = (s: Buffer | string) => 'disk:' + createHash('sha256').update(s).digest('hex')
  const quote = '核验涉及17个样本', unsupported = '扩大到99个样本', otherClaim = '另一批样本也适用'
  const plain = '材料原件\r\n' + quote + '。\r\n'
  const md = ['# 工作稿', '', quote + '。', unsupported + '。', otherClaim + '。', ''].join('\r\n')
  const word = await Packer.toBuffer(new Document({ sections: [{ children: [new Paragraph(quote), new Paragraph({
    children: [new ExternalHyperlink({ link: projectCitationHref('依据.txt', version(plain), 'quote: ' + quote),
      children: [new TextRun({ text: '查阅文本依据', style: 'Hyperlink' })] })],
  })] }] }))
  for (const [name, data] of [['稿件.md', md], ['底稿.docx', word]] as const)
    await writeFile(join(root, name), data)
  const output = '论点清单.md'
  const provider = createAgentScriptedProvider({ nativePlans: [{ marker: 'AUTHORED_LINKS', goal: 'save-evidence',
    tools: [{ name: 'folder_save_evidence_list', input: { output, claims: [{ path: '稿件.md', version: version(md), paragraph: 3, quote,
      evidence: [{ path: '底稿.docx', version: version(word), paragraph: 1, quote, relation: 'support' },
        { path: '依据.txt', version: version(plain), paragraph: 2, quote, relation: 'qualification' }] },
      { path: '稿件.md', version: version(md), paragraph: 4, quote: unsupported, evidence: [] },
      { path: '稿件.md', version: version(md), paragraph: 5, quote: otherClaim,
        evidence: [{ path: '依据.txt', version: version(plain), paragraph: 2, quote, relation: 'counterexample' }] }] } }], completionText: 'SAVED_EVIDENCE' }] })
  const port = await provider.start()
  await writeFile(join(profile, 'ai-settings.json'), JSON.stringify({ provider: 'custom', providers: { custom: {
    model: 'scripted-model', apiKey: 'local-fixture', baseUrl: 'http://127.0.0.1:' + port + '/v1' } } }))
  const opened = await launchShell({ userDataDir: profile, onboardingSeen: true, lang: 'zh', videoDir: 'authored-citations' })
  const tab = async (title: string, action: 'close' | 'activate') => opened.page.evaluate(async ({ title, action }) => {
    const api = (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs
    const match = (await api.list()).find(item => item.filePath?.endsWith(title))
    if (!match) throw new Error('Missing tab ' + title)
    await api[action](match.id)
  }, { title, action })
  const selection = (page: Page) => page.evaluate(() => (window as any).__neuproseControl?.({ cmd: 'selection' })?.result?.text)
  try {
    await opened.app.evaluate(({ dialog }, path) => { dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [path] }) }, root)
    await opened.page.getByTestId('open-project-folder').click()
    await expect(opened.page.locator('.folder-panel .tree-row.active .tree-name')).toHaveText('材料夹')
    const indexedNames = (query: string) => opened.page.evaluate(async q => {
      const api = (window as unknown as { aiOffice: { searchFiles(args: { q: string; limit: number }): Promise<{ hits: { name: string }[] }> } }).aiOffice
      return (await api.searchFiles({ q, limit: 30 })).hits.map(hit => hit.name)
    }, query)
    await writeFile(join(root, '依据.txt'), plain)
    await expect.poll(() => indexedNames('材料原件')).toContain('依据.txt')
    const id = snapshot(await invoke(opened.page, { type: 'bootstrap' })).selectedConversationId!
    expect((await invoke(opened.page, { type: 'run.start', conversationId: id, requestId: 'save-citations', prompt: 'AUTHORED_LINKS 生成论点清单' })).ok).toBe(true)
    await expect.poll(() => readFile(join(root, output), 'utf8').catch(() => ''), { timeout: 45000 }).toContain('口径限定')
    const rows = (await readFile(join(root, output), 'utf8')).split('\n')
    expect(rows.find(line => line.includes(unsupported))).toMatch(/缺少数字依据.*99/)
    expect(rows.find(line => line.includes(otherClaim))).toContain('反例')
    const receipt = opened.page.locator('.ai-v3-project-files').filter({ hasText: output })
    await receipt.locator('summary').click()
    await receipt.getByRole('button', { name: output }).click()
    const report = await waitForPageWithUrl(opened.app, '://markdown/')
    const wordLink = report.locator('.tiptap a').filter({ hasText: '底稿.docx' }).first()
    await expect(wordLink).toHaveAttribute('href', /^projectcite:/)
    await wordLink.click({ modifiers: ['Control'] })
    const docs = await waitForPageWithUrl(opened.app, '://docs/')
    await expect.poll(() => selection(docs)).toBe(quote)
    await docs.getByText('查阅文本依据', { exact: true }).first().click({ modifiers: ['Control'] })
    const findTarget = async () => {
      for (const page of opened.app.windows().filter(p => p !== report && p.url().includes('://markdown/')))
        if (await selection(page).catch(() => '') === quote) return page
    }
    await expect.poll(async () => !!await findTarget(), { timeout: 15000 }).toBe(true)
    await tab('依据.txt', 'close')
    await tab(output, 'activate')
    await report.locator('.tiptap a').filter({ hasText: '稿件.md' }).first().click({ modifiers: ['Control'] })
    await expect.poll(async () => Promise.all(opened.app.windows().filter(p => p !== report && p.url().includes('://markdown/')).map(async p => ({
      text: await selection(p), area: await p.locator('.source-textarea').count(),
    }))), { timeout: 15000 }).toContainEqual({ text: quote, area: 1 })
    const target = (await findTarget())!
    await expect(target.locator('.source-textarea')).toBeVisible()
    await target.keyboard.press('ControlOrMeta+e')
    await expect(target.locator('.tiptap')).toBeVisible()
    await expect.poll(() => selection(target)).toBe(quote)
    await target.keyboard.press('ControlOrMeta+e')
    await expect(target.locator('.source-textarea')).toBeVisible()
    await expect.poll(() => selection(target)).toBe(quote)
    await tab(output, 'activate')
    await writeFile(join(root, '依据.txt'), '材料已经改变。')
    await expect.poll(() => indexedNames('材料已经改变')).toContain('依据.txt')
    const evidenceLink = report.locator('.tiptap a').filter({ hasText: '依据.txt' }).first()
    const originalLink = await evidenceLink.getAttribute('href')
    await evidenceLink.click({ modifiers: ['Control'] })
    await expect(report.getByText(/来源版本已变化/)).toBeVisible()
    await rename(join(root, '依据.txt'), join(root, '更新材料.txt'))
    await expect.poll(() => indexedNames('材料已经改变')).toEqual(['更新材料.txt'])
    await unlink(join(root, '更新材料.txt'))
    await expect.poll(() => indexedNames('材料已经改变')).toEqual([])
    await expect(evidenceLink).toHaveAttribute('href', originalLink!)
    const workspace = snapshot(await invoke(opened.page, { type: 'bootstrap' }))
    const missing = await invoke(opened.page, {
      type: 'workspace.openSource', projectWorkspaceId: workspace.projectWorkspaceId!,
      conversationId: workspace.selectedConversationId!,
      sourceKey: decodeURIComponent(originalLink!.slice(projectCitationScheme.length)),
    })
    expect(missing.ok).toBe(false)
    expect((await opened.page.evaluate(() => (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.list()))
      .some(item => item.filePath?.endsWith('依据.txt'))).toBe(false)
    expect(await readFile(join(root, '底稿.docx'))).toEqual(word)
    expect(await readFile(join(root, '稿件.md'), 'utf8')).toBe(md)
  } finally { await closeAndSaveVideo(opened, 'authored-citations'); await provider.close() }
})
