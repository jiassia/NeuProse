import { expect, test } from '@playwright/test'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { PDFDocument } from 'pdf-lib'
import { closeAndSaveVideo, launchShell } from './helpers'
import { createAgentScriptedProvider } from './agent-v3-scripted-provider'
import { invoke, snapshot } from './agent-v3-helpers'

test('workspace agent finds a newly added unstarred PDF by its contents and shows only returned source excerpts', async ({}, info) => {
  test.setTimeout(100_000)
  const folder = info.outputPath('目录'), profile = info.outputPath('profile')
  await mkdir(join(folder, '新材料'), { recursive: true })
  await mkdir(profile, { recursive: true })
  const shown: string[] = []
  let version = ''
  const model = createAgentScriptedProvider({ nativePlans: [{
    marker: 'FIND_NEW_UNSTARRED_SOURCE', goal: 'search', tools: [
      { name: 'folder_search', input: { query: 'evidence', mode: 'both' } },
      { name: 'folder_create_source_basket', get input() {
      return { output: '资料篮.md', language: 'zh', items: [{ path: '新材料/材料.pdf', page: 1, version,
        quote: 'Fresh evidence from the second study', chapter: '讨论' }] }
    } }], beforeTool: async (i, results) => {
      if (i === 1) {
        const result = typeof results[0] === 'string' ? JSON.parse(results[0]) : results[0]
        version = result.sources.find((source: { path: string }) => source.path === '新材料/材料.pdf').version
      }
    },
    observeRequest(messages) {
      for (const message of messages) if (message.role === 'tool') shown.push(JSON.stringify(message.content))
    }, completionText: 'FOUND_SOURCE_FINISHED',
  }] })
  const port = await model.start()
  await writeFile(join(profile, 'ai-settings.json'), JSON.stringify({ provider: 'custom', providers: { custom: {
    model: 'scripted-model', apiKey: 'local-fixture', baseUrl: 'http://127.0.0.1:' + port + '/v1',
  } } }))
  const launched = await launchShell({ userDataDir: profile, lang: 'zh', onboardingSeen: true, videoDir: 'source-search' })
  try {
    await launched.app.evaluate(({ dialog }, root) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [root] })
    }, folder)
    await launched.page.getByTestId('open-project-folder').click()
    await expect(launched.page.locator('.folder-panel .tree-row.active .tree-name')).toHaveText('目录')
    const pdf = await PDFDocument.create()
    pdf.addPage().drawText('Fresh evidence from the second study')
    await writeFile(join(folder, '新材料', '材料.pdf'), await pdf.save())
    await writeFile(join(folder, 'evidence.md'), 'name match only')
    await writeFile(join(folder, '坏文件.pdf'), 'damaged bytes')
    const get = async () => snapshot(await invoke(launched.page, { type: 'bootstrap' }))
    const conversationId = (await get()).selectedConversationId!
    expect((await invoke(launched.page, { type: 'run.start', conversationId, requestId: 'find-evidence',
      prompt: 'FIND_NEW_UNSTARRED_SOURCE 搜索未收藏的新材料，将 PDF 第一页摘录作为讨论材料保存到资料篮。' })).ok).toBe(true)
    await expect.poll(async () => (await get()).messages.map(message => message.text), { timeout: 45000 }).toContain('FOUND_SOURCE_FINISHED')
    const seen = shown.join(' ')
    for (const value of ['Fresh evidence from the second study', '新材料/材料.pdf', '坏文件.pdf', 'evidence.md', 'mismatch', 'disk:'])
      expect(seen).toContain(value)
    const history = (await get()).tasks.flatMap(task => task.projectFiles ?? [])
    expect([...new Set(history.map(file => file.name))].sort()).toEqual(['新材料/材料.pdf', '资料篮.md'].sort())
    expect(version).toMatch(/^disk:[0-9a-f]{64}$/)
    const basket = await readFile(join(folder, '资料篮.md'), 'utf8')
    for (const value of [version, '#page=1', '已核对原文', '> Fresh evidence from the second study', '讨论']) expect(basket).toContain(value)
  } finally {
    await closeAndSaveVideo(launched, 'searched')
    await model.close()
  }
})
