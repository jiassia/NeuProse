import { expect, test } from '@playwright/test'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { createAgentScriptedProvider } from './agent-v3-scripted-provider'
import { invoke, snapshot } from './agent-v3-helpers'
import { closeAndSaveVideo, launchShell, type LaunchedApp } from './helpers'

test('a character rename previews linked paragraphs, preserves exceptions and leaves both manuscripts intact', async ({}, info) => {
  test.setTimeout(120_000)
  const directory = info.outputPath('小说'), profile = info.outputPath('profile')
  await Promise.all([mkdir(directory, { recursive: true }), mkdir(profile, { recursive: true })])
  const manuscript = '第一章\n林舒：记者\n林舒：学生\n'
  const flashback = '回忆里的林舒仍然是学生。\n'
  const exception = '章节.md | 林舒：学生'
  await writeFile(join(directory, '章节.md'), manuscript)
  await writeFile(join(directory, '闪回.md'), flashback)
  const provider = createAgentScriptedProvider({ nativePlans: [{
    marker: 'LINK_CHARACTER', goal: 'locate', completionText: 'CHARACTER_LOCATED',
    tools: [{ name: 'folder_check_facts', input: { path: '章节.md', label: '林舒' } }],
  }] })
  const port = await provider.start()
  let session: LaunchedApp | undefined
  try {
    await writeFile(join(profile, 'ai-settings.json'), JSON.stringify({ provider: 'custom', providers: {
      custom: { model: 'scripted-model', apiKey: 'local-fixture', baseUrl: 'http://127.0.0.1:' + port + '/v1' },
    } }))
    session = await launchShell({ userDataDir: profile, lang: 'zh', onboardingSeen: true, videoDir: 'character-rename' })
    await session.app.evaluate(({ dialog }, path) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [path] })
    }, directory)
    const page = session.page
    await page.getByTestId('open-project-folder').click()
    await expect(page.locator('.folder-panel .tree-row.active .tree-name')).toHaveText('小说')
    const view = () => invoke(page, { type: 'bootstrap' }).then(snapshot)
    const opened = await view(), id = opened.projectWorkspaceId!
    expect((await invoke(page, { type: 'workspace.fact', projectWorkspaceId: id, label: '林舒', previous: '',
      value: '记者', exceptions: exception, storyKind: 'character' })).ok).toBe(true)
    expect((await invoke(page, { type: 'run.start', conversationId: opened.selectedConversationId!,
      prompt: 'LINK_CHARACTER 核对章节里的角色记录。', requestId: 'link-character' })).ok).toBe(true)
    const facts = async () => (await view()).workspaces?.find(w => w.projectWorkspaceId === id)?.facts
    await expect.poll(async () => (await facts())?.[0]?.passages?.[0]?.paragraphs, { timeout: 30_000 }).toContain(2)
    await page.locator('.home-agent-companion .ai-v3-conversation-trigger').click()
    const cards = page.locator('.ai-v3-workspace-facts').filter({ hasText: '事实与术语' })
    await cards.locator('summary').click()
    await cards.getByRole('combobox', { name: '事实与术语' }).selectOption('林舒')
    await cards.getByLabel('名称或术语').fill('林澄')
    const preview = cards.getByTestId('character-rename-preview')
    await expect(preview).toContainText('林舒 → 林澄')
    await expect(preview).toContainText('章节.md · ¶ 2')
    await expect(preview).not.toContainText('闪回.md')
    expect((await facts())?.[0]?.label).toBe('林舒')
    await cards.getByRole('button', { name: '确认并保存' }).click()
    await expect.poll(async () => (await facts())?.[0]).toMatchObject({ label: '林澄', storyKind: 'character', exceptions: exception })
    expect(await readFile(join(directory, '章节.md'), 'utf8')).toBe(manuscript)
    expect(await readFile(join(directory, '闪回.md'), 'utf8')).toBe(flashback)
  } finally {
    try { if (session) await closeAndSaveVideo(session, 'character-rename') }
    finally { await provider.close() }
  }
})
