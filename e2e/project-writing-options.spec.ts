import { expect, test } from '@playwright/test'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { createAgentScriptedProvider } from './agent-v3-scripted-provider'
import { closeAndSaveVideo, launchShell } from './helpers'

test('compares three outlines using a verified passage and keeps all alternatives after selecting one', async ({}, info) => {
  test.setTimeout(180_000)
  const root = info.outputPath('选题'), profile = info.outputPath('profile'), path = '材料.md', quote = '首期覆盖259城。'
  await mkdir(root, { recursive: true }); await mkdir(profile, { recursive: true })
  await writeFile(join(root, path), quote)
  let version = '', selection = ''
  const options = [
    { question: '覆盖范围如何衡量？', audience: '项目组', sections: ['样本构成', '覆盖范围'], missing: ['原始分母'] },
    { question: '下一期应去哪里？', audience: '决策者', sections: ['城市分布', '扩展条件'], missing: ['分区数据'] },
    { question: '当地读者经历了什么？', audience: '普通读者', sections: ['人物经历', '采访计划'], missing: ['采访记录'] },
  ]
  const model = createAgentScriptedProvider({ nativePlans: [{
    marker: '比较三种写作提纲', goal: 'outline-options', tools: [
      { name: 'folder_read', input: { path } },
      { name: 'folder_save_outline_options', get input() { return { output: '三个角度.md', language: 'zh',
        options: options.map((o, i) => ({ ...o, sources: i < 2 ? [{ path, version, quote }] : [] })) } } },
    ], beforeTool: async (i, r) => { if (i === 1) version = JSON.parse(String(r[0])).version }, completionText: '已保存三个角度。',
  }, {
    marker: '请选择第二个角度', goal: 'select-outline', tools: [{ name: 'folder_read', input: { path: '三个角度.md' } },
      { name: 'folder_create_text', get input() { return { path: '采用的提纲.md', text: selection } } }],
    beforeTool: async (i, r) => { if (i === 1) selection = JSON.parse(String(r[0])).text.split('## 2. ')[1].split('\n## 3. ')[0] },
    completionText: '已另存所选提纲。',
  }] })
  const port = await model.start()
  await writeFile(join(profile, 'ai-settings.json'), JSON.stringify({ provider: 'custom', providers: {
    custom: { model: 'scripted-model', apiKey: 'local-fixture', baseUrl: 'http://127.0.0.1:' + port + '/v1' },
  } }))
  let app = await launchShell({ userDataDir: profile, lang: 'zh', onboardingSeen: true, videoDir: 'writing-options' })
  try {
    await app.app.evaluate(({ dialog }, root) => { dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [root] }) }, root)
    await app.page.getByTestId('open-project-folder').click()
    const panel = () => app.page.locator('.home-agent-companion')
    await panel().locator('.ai-v3-conversation-trigger').click()
    const facts = panel().locator('details').filter({ has: app.page.locator('summary', { hasText: /^事实与术语/ }) })
    await facts.locator('summary').click()
    await facts.getByLabel('卡片类型').selectOption('event')
    await facts.locator('[name=label]').fill('抵达旧港')
    await facts.locator('[name=value]').fill('第二章回忆旧港')
    await facts.getByLabel('事件顺序').fill('1')
    await facts.locator('[name=exceptions]').fill('第二章.md | 闪回')
    await facts.getByRole('button', { name: '确认并保存' }).click()
    await expect(facts.locator('option', { hasText: '1 · 抵达旧港' })).toHaveCount(1)
    await panel().locator('summary').filter({ hasText: /^写作任务$/ }).click()
    await panel().getByRole('button', { name: /^比较三种写作提纲/ }).click()
    await panel().locator('.ai-v3-textarea').press('Enter')
    await expect(panel().getByText('已保存三个角度。', { exact: true })).toBeVisible({ timeout: 45000 })
    const compare = await readFile(join(root, '三个角度.md'), 'utf8')
    for (const o of options) for (const term of [o.question, ...o.sections, ...o.missing]) expect(compare).toContain(term)
    expect(compare).toContain(version); expect(compare).toContain('尚无已核对的材料')
    await closeAndSaveVideo(app, 'three-options')
    app = await launchShell({ userDataDir: profile, lang: 'zh', onboardingSeen: true, videoDir: 'writing-choice' })
    const toggle = app.page.getByTestId('home-agent-toggle')
    if (await toggle.getAttribute('aria-expanded') !== 'true') await toggle.click()
    await panel().locator('.ai-v3-conversation-trigger').click()
    const stored = panel().locator('details').filter({ has: app.page.locator('summary', { hasText: /^事实与术语/ }) })
    await stored.locator('summary').click()
    await stored.locator('select').first().selectOption('抵达旧港')
    await expect(stored.getByLabel('事件顺序')).toHaveValue('1')
    await expect(stored.locator('[name=exceptions]')).toHaveValue('第二章.md | 闪回')
    await app.page.getByTestId('agent-conversation-new-in-menu').click()
    await panel().locator('.ai-v3-textarea').fill('请选择第二个角度并另存提纲。')
    await panel().locator('.ai-v3-textarea').press('Enter')
    await expect.poll(() => readFile(join(root, '采用的提纲.md'), 'utf8').catch(() => ''), { timeout: 45000 }).toContain('扩展条件')
    expect(selection).not.toContain(options[0].question)
    expect(await readFile(join(root, '三个角度.md'), 'utf8')).toBe(compare)
  } finally { await closeAndSaveVideo(app, 'selected-outline'); await model.close() }
})
