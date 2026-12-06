import { expect, test } from '@playwright/test'
import { createHash } from 'node:crypto'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { closeAndSaveVideo, launchShell } from './helpers'
import { invoke, snapshot } from './agent-v3-helpers'
import { createAgentScriptedProvider } from './agent-v3-scripted-provider'

test('review four folder manuscripts individually, preserving decisions and a stale pending proposal after restart', async ({}, info) => {
  test.setTimeout(200_000)
  const profile = info.outputPath('profile'), folder = info.outputPath('稿件')
  await mkdir(profile, { recursive: true })
  await mkdir(folder, { recursive: true })
  const text = '\ufeff# 记录\r\n\r\n初稿。\r\n\r\n末段 $1\r\n'
  const version = 'disk:' + createHash('sha256').update(text).digest('hex')
  const files = ['甲.md', '乙.md', '丙.md', '丁.md']
  await Promise.all(files.map(name => writeFile(join(folder, name), text)))
  const model = createAgentScriptedProvider({ nativePlans: [{
    marker: 'REVIEW_MANUSCRIPTS', goal: 'review manuscripts',
    tools: files.flatMap(path => [
      { name: 'folder_read', input: { path } },
      { name: 'folder_propose_text_edit', input: { path, version, before: '初稿。', after: '候选。', reason: '澄清用语' } },
    ]),
    completionText: 'REVIEW_READY',
  }] })
  const port = await model.start()
  await writeFile(join(profile, 'ai-settings.json'), JSON.stringify({ provider: 'custom', providers: { custom: {
    model: 'scripted-model', apiKey: 'local-fixture', baseUrl: 'http://127.0.0.1:' + port + '/v1',
  } } }))
  await writeFile(join(profile, 'app-settings.json'), JSON.stringify({ onboardingSeen: true, restoreLastSession: false }))
  const start = () => launchShell({ userDataDir: profile, lang: 'zh', videoDir: 'project-reviews' })
  let launched = await start()
  const reviewList = () => launched.page.locator('.home-agent-companion .ai-v3-workspace-reviews')
  async function menu() {
    const trigger = launched.page.locator('.home-agent-companion .ai-v3-conversation-trigger')
    const toggle = launched.page.getByTestId('home-agent-toggle')
    await expect(toggle).toBeVisible()
    if (await toggle.getAttribute('aria-expanded') !== 'true') await toggle.click()
    await trigger.click()
    await reviewList().locator(':scope > summary').click()
    return reviewList()
  }
  try {
    await launched.app.evaluate(({ dialog }, dir) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [dir] })
    }, folder)
    await launched.page.getByTestId('open-project-folder').click()
    await expect(launched.page.locator('.folder-panel .tree-row.active .tree-name')).toHaveText('稿件')
    const view = snapshot(await invoke(launched.page, { type: 'bootstrap' })), thread = view.selectedConversationId!
    const result = await invoke(launched.page, { type: 'run.start', conversationId: thread, requestId: 'review-drafts',
      prompt: 'REVIEW_MANUSCRIPTS 请分别提出修改并提交逐项审阅。' })
    expect(result.ok, JSON.stringify(result)).toBe(true)
    const current = async () => snapshot(await invoke(launched.page, { type: 'bootstrap' })).workspaces?.find(item => item.projectWorkspaceId === view.projectWorkspaceId)?.reviewItems ?? []
    await expect.poll(async () => (await current()).map(item => item.status), { timeout: 60000 }).toEqual(Array(4).fill('pending'))
    const list = await menu()
    // Offline review stays available without advertising a live co-editing session.
    await expect(launched.page.getByRole('button', {
      name: /实时共享|实时协作|开始协作|live shar(?:e|ing)|start co-editing/i, disabled: false,
    })).toHaveCount(0)
    const openItem = async (path: string) => {
      const item = list.locator('.ai-v3-workspace-review-item').filter({ has: launched.page.locator('summary', { hasText: path }) })
      await item.locator('summary').click()
      return item
    }
    await (await openItem('甲.md')).getByRole('button', { name: '接受', exact: true }).click()
    await (await openItem('乙.md')).getByRole('button', { name: '拒绝', exact: true }).click()
    const edited = await openItem('丙.md')
    await edited.getByRole('textbox', { name: '候选修改' }).fill('人工选定 $&。')
    await edited.getByRole('button', { name: '接受', exact: true }).click()
    await writeFile(join(folder, '丁.md'), '外部改动。')
    await (await openItem('丁.md')).getByRole('button', { name: '接受', exact: true }).click()
    await expect.poll(async () => (await current()).map(item => item.status)).toEqual(['accepted', 'rejected', 'accepted', 'pending'])
    await closeAndSaveVideo(launched, 'review-decided')
    launched = await start()
    await menu()
    const stored = await current()
    expect(stored.map(item => [item.path, item.status])).toEqual([
      ['甲.md', 'accepted'], ['乙.md', 'rejected'], ['丙.md', 'accepted'], ['丁.md', 'pending'],
    ])
    expect(stored[2]?.replacement).toBe('人工选定 $&。')
    expect(await Promise.all(files.map(path => readFile(join(folder, path), 'utf8')))).toEqual([
      text.replace('初稿。', '候选。'), text, text.replace('初稿。', () => '人工选定 $&。'), '外部改动。',
    ])
    await launched.page.screenshot({ path: info.outputPath('审阅重开.png') })
    const revised = text.replace('末段', '人工补写的末段')
    await writeFile(join(folder, '甲.md'), revised.replace('初稿。', '候选。'))
    const saved = reviewList().locator('.ai-v3-workspace-review-item').filter({ has: launched.page.locator('summary', { hasText: '甲.md' }) })
    await saved.locator('summary').click()
    await saved.getByRole('button', { name: '恢复原稿' }).click()
    await expect.poll(async () => (await current())[0]?.status).toBe('restored')
    expect(await readFile(join(folder, '甲.md'), 'utf8')).toBe(revised)
    expect(await readFile(join(folder, '丙.md'), 'utf8')).toContain('人工选定 $&。')

  } finally { await closeAndSaveVideo(launched, 'review-reopened'); await model.close() }
})
