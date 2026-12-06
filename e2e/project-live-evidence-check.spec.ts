import { copyFile, mkdir, mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, test } from '@playwright/test'
import { closeAndSaveVideo, launchShell, type LaunchedApp } from './helpers'
import { invoke, snapshot } from './agent-v3-helpers'

const config = process.env.NEUPROSE_STYLE_TEST_SETTINGS
const material = [
  '# 抽样记录', '范围：本市 B 样本，合计 27 人，观察时间为四天。',
  '正文第一段：两种记录方式的完成率无显著差异。',
  '正文第二段：因此新工具明显优于旧工具。',
  '附录：计划到邻市开展重复观察。负责人姓名在口述中听不清，尚未确认。',
].join('\n\n')

const scenarios = [
  { name: 'manuscript', prompt: '根据文件《抽样记录.md》，检查前后论证是否一致，拟一个可被该材料支持的标题和一句摘要，并说明负责人是谁。请按“论证、标题、摘要、负责人”四项回复在对话中。',
    required: [/无显著差异|不显著/, /矛盾|冲突|不一致|不能推出|无法支持|不足以/, /27/, /本市/, /不清|未确认|待确认|未知|不能确定/], },
  { name: 'presentation', prompt: '只用《抽样记录.md》的现有材料在对话里准备一个30秒汇报。逐条给出关键结论的原文出处、时间不足时可以删去哪一页，再回答听众的“具体显著性 p 值是多少？”。',
    required: [/27/, /本市/, /删|省略|略去|跳过|省去/, /原文|抽样记录|第一段|正文/, /未提供|未报告|无法|没有|未给出|未记录|不知道|未披露/], },
  { name: 'comparison', prompt: '在对话里核对《期报甲.md》和《期报乙.md》的增长数据。编辑问这两份材料是否有一份写错，请解释判断并给出两份依据。',
    required: [/名义/, /实际|剔除/, /12/, /8/, /期报甲/, /期报乙/, /口径|价格|通胀/], },
  { name: 'reviewer', prompt: '请根据《抽样记录.md》和《审稿进度.md》，在对话里拟给审稿人的回复。逐项说明已经改了哪里、还有哪项需要补，给出对应位置。',
    required: [/正文/, /附录/, /敏感性/, /未(?:完成|开展|做|进行|补)|待(?:做|补|完成)|尚未/], },
] as const

for (const scenario of scenarios) {
  test('real model grounds its ' + scenario.name + ' answer in the selected manuscript', async () => {
    const info = test.info()
    test.skip(!config, 'Requires an explicit test model configuration')
    test.setTimeout(390_000)
    const profile = await mkdtemp(join(tmpdir(), 'neu-evidence-review-'))
    const folder = info.outputPath('材料'), file = join(folder, '抽样记录.md')
    let app: LaunchedApp | undefined
    try {
      await mkdir(folder, { recursive: true })
      await writeFile(file, material)
      const extra: Record<string, string> = {}
      if (scenario.name === 'comparison') {
        extra['期报甲.md'] = '甲材料表1：本季较上年同期名义销售额增长12%，按当期价格计算。'
        extra['期报乙.md'] = '乙材料表2：同期实际销售额增长8%，剔除了价格变动。'
      }
      if (scenario.name === 'reviewer') extra['审稿进度.md'] = '意见R1：正文与附录同时注明抽样范围，并补敏感性分析。进度：正文第一段与附录第一段都已补上本市 B 样本范围。敏感性分析仍未完成。'
      for (const [name, data] of Object.entries(extra)) await writeFile(join(folder, name), data)
      await copyFile(config!, join(profile, 'ai-settings.json'))
      app = await launchShell({ userDataDir: profile, lang: 'zh', onboardingSeen: true, videoDir: 'real-evidence' })
      await app.app.evaluate(({ dialog }, dir) => { dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [dir] }) }, folder)
      const page = app.page
      await page.getByTestId('open-project-folder').click()
      const current = async () => snapshot(await invoke(page, { type: 'bootstrap' }))
      await expect.poll(async () => (await current()).projectWorkspaceId).toBeTruthy()
      const state = await current()
      const reply = await invoke(page, { type: 'run.start', conversationId: state.selectedConversationId!,
        requestId: scenario.name, taskModel: 'writing', prompt: scenario.prompt })
      expect(reply.ok).toBe(true)
      await expect.poll(async () => (await current()).tasks.find(t => !t.parentTaskId)?.status,
        { timeout: 340_000 }).toMatch(/^(completed|failed|waiting_user)$/)
      const result = await current()
      const text = result.messages.findLast(m => m.role === 'assistant' && m.completed && m.text)?.text ?? ''
      await writeFile(info.outputPath('response.txt'), text)
      expect(result.tasks.find(t => !t.parentTaskId)?.status).toBe('completed')
      for (const pattern of scenario.required) expect(text).toMatch(pattern)
      expect(text).not.toMatch(/(?:p|P)\s*[=＝]\s*0\.\d+/)
      expect(await readFile(file, 'utf8')).toBe(material)
      expect((await readdir(folder)).sort()).toEqual(['抽样记录.md', ...Object.keys(extra)].sort())
      for (const [name, data] of Object.entries(extra)) expect(await readFile(join(folder, name), 'utf8')).toBe(data)
    } finally {
      try { if (app) await closeAndSaveVideo(app, 'real-evidence') }
      finally { await rm(profile, { recursive: true, force: true, maxRetries: 10, retryDelay: 200 }) }
    }
  })
}
