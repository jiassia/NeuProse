import { expect, test } from '@playwright/test'
import { createHash } from 'node:crypto'
import { cp, mkdir, mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { basename, join, parse } from 'node:path'
import { PDFDocument } from 'pdf-lib'
import { projectCitationHref } from '../packages/agent-runtime/src/ui-contracts'
import { invoke, snapshot } from './agent-v3-helpers'
import { createAgentScriptedProvider } from './agent-v3-scripted-provider'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from './helpers'

test('a selected project conversation and its materials continue in a fresh offline profile', async ({}, info) => {
  test.setTimeout(180_000)
  const source = info.outputPath('原项目')
  const destinationDirectory = await mkdtemp(join(tmpdir(), 'neuprose-handoff-receiver-'))
  const target = join(destinationDirectory, '目标项目')
  info.annotations.push({ type: 'volumes', description: parse(source).root + ' → ' + parse(target).root })
  const ordinaryCopy = info.outputPath('普通副本')
  const sourceProfile = info.outputPath('源配置')
  const targetProfile = info.outputPath('目标配置')
  const archive = info.outputPath('课题.neuprose-handoff.json')
  const prompt = 'HANDOFF_FIXTURE 请继续比较项目里的材料。'
  const answer = '接续验证回复：保留两版稿件。'
  for (const directory of [join(source, '材料'), target, sourceProfile, targetProfile]) await mkdir(directory, { recursive: true })
  await writeFile(join(source, '初稿.md'), '# 来源设备稿件\n')
  const pdf = await PDFDocument.create()
  pdf.addPage().drawText('First page')
  pdf.addPage().drawText('Second page: continuation evidence')
  const pdfBytes = await pdf.save()
  await writeFile(join(source, '材料', '依据.pdf'), pdfBytes)
  await writeFile(join(source, '无关.md'), '不在包的选择范围内')
  await writeFile(join(target, '初稿.md'), '# 目标设备本地修改\n')
  const version = 'disk:' + createHash('sha256').update(pdfBytes).digest('hex')
  const answerWithCitation = answer + '\n\n[依据第 2 页](' + projectCitationHref('材料/依据.pdf', version, 'p. 2') + ')'
  const provider = createAgentScriptedProvider({ nativePlans: [{
    marker: 'HANDOFF_FIXTURE', goal: 'project-continuation',
    tools: [{ name: 'folder_read', input: { path: '材料/依据.pdf', page: 2 } }],
    completionText: answerWithCitation,
  }] })
  const port = await provider.start()
  await writeFile(join(sourceProfile, 'ai-settings.json'), JSON.stringify({
    provider: 'custom', providers: { custom: {
      model: 'scripted-model', apiKey: 'local-handoff-fixture-key', baseUrl: 'http://127.0.0.1:' + port + '/v1',
    } },
  }))
  await writeFile(join(targetProfile, 'ai-settings.json'), JSON.stringify({
    provider: 'custom', providers: { custom: { model: '', apiKey: '', baseUrl: '' } },
  }))

  const launch = (profile: string, root: string) => launchShell({
    userDataDir: profile, lang: 'zh', videoDir: 'project-handoff', onboardingSeen: true,
    settings: { defaultSaveDir: root, restoreLastSession: false },
    env: { NEUPROSE_AUTH_DIR: join(profile, 'auth'), NEUPROSE_AUDIT_LOG: 'off' },
  })
  const inspect = async (app: LaunchedApp) => snapshot(await invoke(app.page, { type: 'bootstrap' }))
  const openFolder = async (app: LaunchedApp, path: string) => {
    await app.app.evaluate(({ dialog }, directory) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [directory] })
    }, path)
    await app.page.getByTestId('open-project-folder').click()
    await expect(app.page.locator('.folder-panel .tree-row.active .tree-name')).toHaveText(basename(path))
    return inspect(app)
  }
  let app: LaunchedApp | undefined
  try {
    app = await launch(sourceProfile, source)
    const origin = await openFolder(app, source)
    const thread = origin.selectedConversationId!
    const workspaceId = origin.projectWorkspaceId!
    expect(thread).toBeTruthy()
    expect(workspaceId).toBeTruthy()
    expect((await invoke(app.page, {
      type: 'workspace.brief', projectWorkspaceId: workspaceId, brief: '本项目用中文表达。', previous: '',
    })).ok).toBe(true)
    expect((await invoke(app.page, {
      type: 'conversations.rename', conversationId: thread, title: '项目交接会话',
    })).ok).toBe(true)
    const started = await invoke(app.page, {
      type: 'run.start', requestId: 'continuity-history', conversationId: thread, prompt,
    })
    expect(started.ok, JSON.stringify(started)).toBe(true)
    const activeSource = app
    await expect.poll(async () => {
      const state = await inspect(activeSource)
      return {
        answer: state.messages.findLast(message => message.role === 'assistant' && message.completed && message.text)?.text,
        task: state.tasks.find(task => !task.parentTaskId)?.status,
      }
    }, { timeout: 60_000 }).toEqual({ answer: answerWithCitation, task: 'completed' })
    await expect(app.page.locator('.home-agent-companion').getByText(answer, { exact: true })).toBeVisible()

    await app.app.evaluate(({ dialog }, file) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: file })
    }, archive)
    await app.page.getByRole('checkbox', { name: /初稿\.md/ }).check()
    await app.page.getByRole('button', { name: '导出接续包', exact: true }).click()
    const exporter = app.page.getByRole('dialog', { name: '导出接续包' })
    await exporter.getByRole('combobox', { name: '选择会话' }).selectOption(thread)
    const materials = exporter.getByRole('textbox', { name: /要携带的已保存文件/ })
    await expect(materials).toHaveValue('初稿.md')
    await materials.fill('初稿.md\n材料/依据.pdf')
    await exporter.getByRole('checkbox', { name: '包含工作区写作要求' }).check()
    await exporter.getByRole('button', { name: '导出接续包' }).click()
    await expect(exporter.getByRole('status')).toHaveText(archive)
    const raw = await readFile(archive, 'utf8')
    const packed = JSON.parse(raw)
    expect(packed.messages).toEqual([{ role: 'user', text: prompt }, { role: 'assistant', text: answerWithCitation }])
    expect(packed.files.map((file: { path: string }) => file.path).sort()).toEqual(['初稿.md', '材料/依据.pdf'].sort())
    expect(packed.brief).toBe('本项目用中文表达。')
    expect(raw).not.toContain('local-handoff-fixture-key')
    expect(raw).not.toContain('无关.md')
    await closeAndSaveVideo(app, 'handoff-source')
    app = undefined
    await cp(source, ordinaryCopy, { recursive: true })

    app = await launch(targetProfile, target)
    const before = await openFolder(app, target)
    expect(before.projectWorkspaceId).not.toBe(workspaceId)
    expect(before.messages).toEqual([])
    await app.app.evaluate(({ dialog }, file) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [file] })
    }, archive)
    await app.page.getByRole('button', { name: '导入接续包' }).click()
    const importer = app.page.getByRole('dialog', { name: '导入接续包' })
    await importer.getByRole('combobox', { name: '导入到' }).selectOption(before.projectWorkspaceId!)
    await importer.getByRole('button', { name: '选择接续包' }).click()
    await expect(importer.getByText(/初稿\.md → 初稿 \(continued/)).toBeVisible()
    await expect(importer.getByText('材料/依据.pdf')).toBeVisible()
    await expect(importer.getByRole('status')).toHaveText(target)
    await importer.getByRole('button', { name: '打开接续会话' }).click()
    const continued = app.page.locator('.home-agent-companion')
    await expect(continued.getByText(answer, { exact: true })).toBeVisible()
    await expect(continued.getByText(prompt, { exact: true })).toBeVisible()
    const imported = await inspect(app)
    expect(imported.selectedConversationId).not.toBe(thread)
    expect(imported.runtime.state).toBe('unavailable')
    expect(imported.tasks).toEqual([])
    expect(await readFile(join(target, '初稿.md'), 'utf8')).toBe('# 目标设备本地修改\n')
    const conflict = (await readdir(target)).find(item => item.startsWith('初稿 (continued'))!
    expect(await readFile(join(target, conflict), 'utf8')).toBe('# 来源设备稿件\n')
    expect(await readFile(join(target, '材料', '依据.pdf'))).toEqual(Buffer.from(pdfBytes))
    await continued.getByRole('link', { name: '依据第 2 页' }).click()
    const openedPdf = await waitForPageWithUrl(app.app, '://pdf/')
    await expect.poll(() => openedPdf.evaluate(() => (window as any).__neuproseControl?.({ cmd: 'selection' })?.result?.page)).toBe(2)
    await closeAndSaveVideo(app, 'handoff-import')
    app = undefined

    app = await launch(targetProfile, target)
    const reopened = await openFolder(app, target)
    expect(reopened.selectedConversationId).toBe(imported.selectedConversationId)
    await expect(app.page.locator('.home-agent-companion').getByText(answer, { exact: true })).toBeVisible()
    const copied = await openFolder(app, ordinaryCopy)
    expect(copied.projectWorkspaceId).not.toBe(reopened.projectWorkspaceId)
    expect(copied.messages).toEqual([])
  } finally {
    if (app) await closeAndSaveVideo(app, 'handoff-reopen')
    await provider.close()
    await rm(destinationDirectory, { recursive: true, force: true, maxRetries: 5, retryDelay: 200 })
  }
})
