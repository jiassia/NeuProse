import { expect, test } from '@playwright/test'
import { createHash } from 'node:crypto'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { basename, join } from 'node:path'
import type { HomeApi } from '../apps/shell/src/shared/home-api'
import type { TabsApi } from '../apps/shell/src/shared/tabs-api'
import { invoke, snapshot } from './agent-v3-helpers'
import { createAgentScriptedProvider } from './agent-v3-scripted-provider'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

test('a delayed workspace edit stays with its original file while typing in another workspace', async () => {
  const info = test.info()
  test.setTimeout(150_000)
  const original = info.outputPath('原目录'), alternative = info.outputPath('另一目录'), profile = info.outputPath('profile')
  const path = '稿件.md', authorText = '作者最新改动。', newText = '我在另一目录继续输入。', replacement = '待审候选。'
  const before = '原稿措辞。', version = 'disk:' + createHash('sha256').update(before).digest('hex')
  await Promise.all([original, alternative, profile].map(directory => mkdir(directory, { recursive: true })))
  await Promise.all([writeFile(join(original, path), before), writeFile(join(alternative, path), '另一份稿件。')])
  let release!: () => void, waiting = false, returnedProposal = false
  const held = new Promise<void>(resolve => { release = resolve })
  const provider = createAgentScriptedProvider({ nativePlans: [{ marker: 'REVIEW_LATE_EDIT', goal: 'late-review',
    completionText: 'LATE_PROPOSAL_READY', tools: [
      { name: 'folder_read', input: { path } },
      { name: 'folder_propose_text_edit', input: { path, version, before, after: replacement, reason: '等待作者审核' } },
    ], async beforeTool(index) { if (index === 1) { waiting = true; await held } },
    observeRequest(messages) {
      if (messages.some(message => message.role === 'tool' && /"status"\s*:\s*"pending"/.test(String(message.content)) &&
        String(message.content).includes(version))) returnedProposal = true
    },
  }] })
  const port = await provider.start()
  await writeFile(join(profile, 'ai-settings.json'), JSON.stringify({ provider: 'custom', providers: { custom: {
    model: 'scripted-model', apiKey: 'local-fixture', baseUrl: 'http://127.0.0.1:' + port + '/v1',
  } } }))
  const session = await launchShell({ userDataDir: profile, lang: 'zh', onboardingSeen: true, videoDir: 'workspace-late-edit' })
  try {
    const { app, page: home } = session
    const state = async () => snapshot(await invoke(home, { type: 'bootstrap' }))
    const selectRoot = async (directory: string) => {
      await home.evaluate(() => (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.activate('home'))
      await app.evaluate(({ dialog }, root) => { dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [root] }) }, directory)
      await home.getByTestId('open-project-folder').click()
      await expect(home.locator('.folder-panel .tree-row.active .tree-name')).toHaveText(basename(directory))
      return state()
    }
    const origin = await selectRoot(original)
    expect((await invoke(home, { type: 'run.start', conversationId: origin.selectedConversationId!, requestId: 'late-local-edit',
      prompt: 'REVIEW_LATE_EDIT 对稿件原句提出待审修改。' })).ok).toBe(true)
    await expect.poll(() => waiting, { timeout: 45_000 }).toBe(true)
    const next = await selectRoot(alternative)
    expect(next.projectWorkspaceId).not.toBe(origin.projectWorkspaceId)
    expect(next.selectedConversationId).not.toBe(origin.selectedConversationId)
    await home.evaluate(file => (window as unknown as { aiOffice: HomeApi }).aiOffice.openPath(file), join(alternative, path))
    const writer = await waitForPageWithUrl(app, '://markdown/')
    const editor = writer.locator('.tiptap')
    await editor.click()
    await writer.keyboard.press('ControlOrMeta+End')
    await writer.keyboard.insertText(newText)
    await expect(editor).toContainText(newText)

    release()
    const reviews = async () => (await state()).workspaces?.find(item => item.projectWorkspaceId === origin.projectWorkspaceId)?.reviewItems ?? []
    await expect.poll(() => returnedProposal, { timeout: 45_000 }).toBe(true)
    await expect(editor).toContainText('另一份稿件。' + newText)
    await expect(editor).not.toContainText(replacement)
    await writer.keyboard.press('ControlOrMeta+s')
    await expect.poll(() => readFile(join(alternative, path), 'utf8')).toContain(newText)
    expect(await readFile(join(original, path), 'utf8')).toBe(before)

    await writeFile(join(original, path), authorText)
    await selectRoot(original)
    await expect.poll(reviews).toMatchObject([{ path, status: 'pending', proposal: replacement }])
    const companion = home.locator('.home-agent-companion')
    await companion.locator('.ai-v3-conversation-trigger').click()
    const list = companion.locator('.ai-v3-workspace-reviews')
    await list.locator(':scope > summary').click()
    await list.locator('.ai-v3-workspace-review-item summary').click()
    await expect(list.getByRole('textbox', { name: '候选修改' })).toHaveValue(replacement)
    const [item] = await reviews()
    const decision = await invoke(home, { type: 'workspace.review', projectWorkspaceId: origin.projectWorkspaceId!,
      conversationId: origin.selectedConversationId!, id: item.id, revision: item.revision, action: 'accept' })
    expect(decision).toMatchObject({ ok: false, error: { message: expect.stringContaining('当前文件和审阅候选均已保留') } })
    expect(await reviews()).toMatchObject([{ status: 'pending', proposal: replacement }])
    expect(await readFile(join(original, path), 'utf8')).toBe(authorText)
    expect(await readFile(join(alternative, path), 'utf8')).not.toContain(replacement)
  } finally {
    release()
    await closeAndSaveVideo(session, 'workspace-late-edit')
    await provider.close()
  }
})
