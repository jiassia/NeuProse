import { expect, test } from '@playwright/test'
import { mkdir, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo } from './helpers'
import { invoke, snapshot } from './agent-v3-helpers'
import { createAgentScriptedProvider } from './agent-v3-scripted-provider'

test('a new source question uses only checked files and retains that limit across restart', async ({}, info) => {
  test.setTimeout(150_000)
  const folder = info.outputPath('资料'), profile = info.outputPath('profile')
  await mkdir(folder, { recursive: true })
  await mkdir(profile, { recursive: true })
  const include = join(folder, '允许.md'), exclude = join(folder, '排除.md')
  await writeFile(include, 'RETAINED_CHOSEN_CONTENT')
  await writeFile(exclude, 'REMOVED_PRIVATE_CONTENT')
  let previousModelReadExcluded = false
  const requests: { messages: string; tools: string[] }[] = []
  const model = createAgentScriptedProvider({ nativePlans: [{
    marker: 'EARLIER_UNLIMITED_CHAT', goal: 'old', tools: [{ name: 'folder_read', input: { path: '排除.md' } }],
    completionText: 'EARLIER_COMPLETE',
    observeRequest(messages) {
      if (messages.some(message => message.role === 'tool' && JSON.stringify(message.content).includes('REMOVED_PRIVATE_CONTENT'))) previousModelReadExcluded = true
    },
  }, {
    marker: 'LIMITED_SOURCE_QUESTION', goal: 'selected',
    tools: [{ name: 'folder_read_selected', input: { path: '允许.md' } }], completionText: 'SELECTED_COMPLETE',
    observeRequest(messages, tools) { requests.push({ messages: JSON.stringify(messages), tools: [...tools] }) },
  }] })
  const port = await model.start()
  await writeFile(join(profile, 'ai-settings.json'), JSON.stringify({ provider: 'custom', providers: { custom: {
    model: 'scripted-model', apiKey: 'local-fixture', baseUrl: 'http://127.0.0.1:' + port + '/v1',
  } } }))
  const open = () => launchShell({ userDataDir: profile, lang: 'zh', onboardingSeen: true, videoDir: 'source-choice' })
  let launched = await open()
  try {
    await launched.app.evaluate(({ dialog }, root) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [root] })
    }, folder)
    await launched.page.getByTestId('open-project-folder').click()
    await expect(launched.page.locator('.folder-panel .tree-row.active .tree-name')).toHaveText('资料')
    const bootstrap = async () => snapshot(await invoke(launched.page, { type: 'bootstrap' }))
    const previous = (await bootstrap()).selectedConversationId!
    expect((await invoke(launched.page, { type: 'run.start', conversationId: previous, requestId: 'earlier',
      prompt: 'EARLIER_UNLIMITED_CHAT' })).ok).toBe(true)
    await expect.poll(async () => (await bootstrap()).messages.map(m => m.text), { timeout: 40000 }).toContain('EARLIER_COMPLETE')

    await launched.page.locator('.home-agent-companion .ai-v3-conversation-trigger').click()
    const selection = launched.page.getByTestId('source-question-setup')
    await selection.locator('summary').click()
    await launched.app.evaluate(({ dialog }, paths) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: paths })
    }, [include, exclude])
    await selection.getByRole('button', { name: '选择资料文件' }).click()
    await selection.getByRole('checkbox', { name: '排除.md' }).uncheck()
    await selection.getByRole('button', { name: '用勾选资料新建只读会话' }).click()
    const allowed = launched.page.getByTestId('selected-source-list')
    await allowed.locator('summary').click()
    await expect(allowed.locator('li')).toHaveText(['允许.md'])
    const current = (await bootstrap()).selectedConversationId!
    expect(current).not.toBe(previous)
    expect((await invoke(launched.page, { type: 'run.start', conversationId: current, requestId: 'limited',
      prompt: 'LIMITED_SOURCE_QUESTION' })).ok).toBe(true)
    await expect.poll(async () => (await bootstrap()).messages.map(m => m.text), { timeout: 40000 }).toContain('SELECTED_COMPLETE')
    expect(previousModelReadExcluded).toBe(true)
    const toolRequests = requests.filter(request => request.tools.length > 0)
    expect(toolRequests.length).toBeGreaterThanOrEqual(2)
    expect(toolRequests.at(-1)?.messages).toContain('RETAINED_CHOSEN_CONTENT')
    expect(requests.every(request => !request.messages.includes('REMOVED_PRIVATE_CONTENT'))).toBe(true)
    for (const request of toolRequests) {
      expect(request.tools).toContain('folder_read_selected')
      for (const tool of ['folder_read', 'folder_search', 'files_list', 'exec_command', 'run_python', 'folder_propose_text_edit', 'spawn_agent'])
        expect(request.tools).not.toContain(tool)
    }
    const state = await bootstrap()
    expect(state.tasks.flatMap(task => task.projectFiles?.map(file => file.name) ?? [])).toContain('允许.md')
    await launched.page.screenshot({ path: info.outputPath('限定材料问答.png') })
    await closeAndSaveVideo(launched, 'selected-saved')
    launched = await open()
    const restored = await bootstrap()
    expect(restored.selectedConversationId).toBe(current)
    expect(restored.conversations.find(item => item.conversationId === current)?.sourceSelection?.paths).toEqual(['允许.md'])
    expect(restored.messages.map(message => message.text)).toContain('SELECTED_COMPLETE')
  } finally {
    await closeAndSaveVideo(launched, 'selected-cold-open')
    await model.close()
  }
})
