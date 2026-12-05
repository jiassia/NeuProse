import { expect, test } from '@playwright/test'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { closeAndSaveVideo, launchShell } from './helpers'
import { invoke, snapshot } from './agent-v3-helpers'
import { createAgentScriptedProvider } from './agent-v3-scripted-provider'

test('a saved chapter workflow resumes in another conversation after a cold restart', async ({}, info) => {
  test.setTimeout(150_000)
  const root = info.outputPath('分章稿'), profile = info.outputPath('profile'), plan = '季度写作.workflow.json'
  await mkdir(root, { recursive: true })
  await mkdir(profile, { recursive: true })
  const steps = [1, 2, 3].map(n => ({ title: '第' + n + '章', instruction: '整理本章材料', inputs: n === 3 ? ['补表.txt'] : [], output: n + '.md' }))
  let stamps: string[] = [], observed = '', styleSent = false
  function capture(results: readonly unknown[]) {
    observed = results.map(r => typeof r === 'string' ? r : JSON.stringify(r)).join('\n')
    stamps = Array.from(observed.matchAll(/"stamp"\s*:\s*"([\da-f]{64})"/g), match => match[1]!)
  }
  const save = (step: number) => ({ name: 'folder_save_workflow_step', get input() {
    return { plan, step, stamp: stamps[step - 1], text: '# 第' + step + '章\n\n本期核对稿。' }
  } })
  const model = createAgentScriptedProvider({ nativePlans: [{
    marker: 'WORKFLOW_BEGIN', goal: 'chapter-plan', tools: [
      { name: 'folder_create_workflow', input: { plan, steps } }, { name: 'folder_workflow_status', input: { plan } }, save(1), save(2),
    ], observeRequest(messages) {
      if (messages.some(message => message.role === 'user' && JSON.stringify(message.content).includes('保留原稿里的统计口径，直接说明差异。'))) styleSent = true
    }, beforeTool: async (i, results) => { if (i === 2) capture(results) }, completionText: 'SAVED_TWO_CHAPTERS',
  }, {
    marker: 'WORKFLOW_CONTINUE', goal: 'resume-chapter', tools: [{ name: 'folder_workflow_status', input: { plan } }, save(3)],
    beforeTool: async (i, results) => { if (i === 1) capture(results) }, completionText: 'ALL_CHAPTERS_SAVED',
  }] })
  const port = await model.start()
  await writeFile(join(profile, 'ai-settings.json'), JSON.stringify({ provider: 'custom', providers: {
    custom: { model: 'scripted-model', apiKey: 'local-fixture', baseUrl: 'http://127.0.0.1:' + port + '/v1' },
  } }))
  const start = () => launchShell({ userDataDir: profile, lang: 'zh', onboardingSeen: true, videoDir: 'chapter-plans' })
  let app = await start()
  try {
    await app.app.evaluate(({ dialog }, directory) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [directory] })
    }, root)
    await app.page.getByTestId('open-project-folder').click()
    await expect(app.page.locator('.folder-panel .tree-row.active .tree-name')).toHaveText('分章稿')
    const conversationMenu = () => app.page.locator('.home-agent-companion .ai-v3-conversation-trigger')
    await conversationMenu().click()
    const style = app.page.locator('details').filter({ has: app.page.locator('summary', { hasText: /^写作文风/ }) })
    await style.locator('summary').click()
    await style.getByLabel('文风名称').fill('季度报告')
    await style.getByLabel('写作规则').fill('保留原稿里的统计口径，直接说明差异。')
    await style.getByRole('button', { name: '确认并保存' }).click()
    await expect(style.locator('summary')).toContainText('季度报告')
    await app.page.keyboard.press('Escape')
    const submit = async (prompt: string) => {
      const composer = app.page.locator('.home-agent-companion .ai-v3-textarea')
      await composer.fill(prompt)
      await composer.press('Enter')
    }
    await submit('WORKFLOW_BEGIN 保存季度写作流程，先完成有材料的章节。')
    await expect.poll(() => readFile(join(root, '2.md'), 'utf8').catch(() => ''), { timeout: 50000 }).toContain('本期核对稿')
    expect(observed).toContain('waiting-for-input')
    expect(styleSent).toBe(true)
    const first = await readFile(join(root, '1.md'))
    await closeAndSaveVideo(app, 'workflow-before-restart')
    await writeFile(join(root, '补表.txt'), '本期已完成核对')
    app = await start()
    const toggle = app.page.getByTestId('home-agent-toggle')
    if (await toggle.getAttribute('aria-expanded') !== 'true') await toggle.click()
    await conversationMenu().click()
    await expect(app.page.locator('summary', { hasText: /^写作文风/ })).toContainText('季度报告')
    await app.page.getByTestId('agent-conversation-new-in-menu').click()
    await submit('WORKFLOW_CONTINUE 继续季度写作，仅补足第三章。')
    await expect.poll(() => readFile(join(root, '3.md'), 'utf8').catch(() => ''), { timeout: 50000 }).toContain('本期核对稿')
    expect(observed.match(/"completed"/g)).toHaveLength(2)
    expect(await readFile(join(root, '1.md'))).toEqual(first)
    await expect.poll(async () => snapshot(await invoke(app.page, { type: 'bootstrap' })).messages.map(m => m.text).join(' ')).toContain('ALL_CHAPTERS_SAVED')
  } finally { await closeAndSaveVideo(app, 'workflow-complete'); await model.close() }
})
