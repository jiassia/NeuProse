import { expect, test } from '@playwright/test'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { closeAndSaveVideo, launchShell } from './helpers'
import { createAgentScriptedProvider } from './agent-v3-scripted-provider'

test('the writing menu starts a text interview and saves corrected verbatim answers as an editable manuscript', async ({}, info) => {
  const folder = info.outputPath('访谈'), profile = info.outputPath('profile')
  await mkdir(folder, { recursive: true })
  await mkdir(profile, { recursive: true })
  let turn = ''
  const answer = '更正，首期共259城。负责人姓名先跳过，结束访谈。'
  const model = createAgentScriptedProvider({ nativePlans: [
    { marker: '结束访谈', goal: 'finish-interview', tools: [
      { name: 'folder_interview_answers', input: {} },
      { name: 'folder_create_interview_notes', get input() { return { output: '笔记.md', language: 'zh', title: '试点访谈',
        answers: [{ turn, topic: '试点范围', quote: '首期共259城。' }], unconfirmed: ['负责人姓名'] } } },
    ], beforeTool: async (i, results) => {
      if (i !== 1) return
      const raw = typeof results[0] === 'string' ? results[0] : JSON.stringify(results[0])
      const data = JSON.parse(raw)
      turn = data.answers.find((item: { text: string }) => item.text === answer)?.id ?? ''
    }, completionText: '访谈笔记已保存。' },
    { marker: '用文字采访我', goal: 'begin-interview', tools: [], completionText: '首期试点覆盖了多少座城市？' },
  ] })
  const port = await model.start()
  await writeFile(join(profile, 'ai-settings.json'), JSON.stringify({ provider: 'custom', providers: {
    custom: { model: 'scripted-model', apiKey: 'local-fixture', baseUrl: 'http://127.0.0.1:' + port + '/v1' },
  } }))
  const app = await launchShell({ userDataDir: profile, lang: 'zh', onboardingSeen: true, videoDir: 'project-interview' })
  try {
    await app.app.evaluate(({ dialog }, root) => { dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [root] }) }, folder)
    await app.page.getByTestId('open-project-folder').click()
    const panel = app.page.locator('.home-agent-companion')
    await panel.locator('.ai-v3-conversation-trigger').click()
    await panel.locator('summary').filter({ hasText: /^写作任务$/ }).click()
    await panel.getByRole('button', { name: /^用文字采访我/ }).click()
    const composer = panel.locator('.ai-v3-textarea')
    await expect(composer).toHaveValue(/^用文字采访我/)
    await composer.press('Enter')
    await expect(panel.getByText('首期试点覆盖了多少座城市？', { exact: true })).toBeVisible()
    await composer.fill(answer)
    await composer.press('Enter')
    const path = join(folder, '笔记.md')
    await expect.poll(() => readFile(path, 'utf8').catch(() => ''), { timeout: 45000 }).toContain('> 首期共259城。')
    const text = await readFile(path, 'utf8')
    expect(text).toContain(turn)
    expect(text).toContain('## 待确认\n\n- 负责人姓名')
    expect(text).not.toContain('用文字采访我')
  } finally { await closeAndSaveVideo(app, 'interview-notes'); await model.close() }
})
