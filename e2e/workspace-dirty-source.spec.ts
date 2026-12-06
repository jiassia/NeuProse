import { expect, test } from '@playwright/test'
import { Document, Packer, Paragraph } from 'docx'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { basename, join } from 'node:path'
import { blankXlsxBuffer } from '../packages/xlsx-gateway/src/gateway/csv-import-xlsx'
import type { HomeApi } from '../apps/shell/src/shared/home-api'
import type { TabsApi } from '../apps/shell/src/shared/tabs-api'
import { createAgentScriptedProvider } from './agent-v3-scripted-provider'
import { invoke, snapshot } from './agent-v3-helpers'
import { selectFirstSheetCell, closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

test('folder reads the three unsaved editors and carries only the chosen project brief into a new conversation', async ({}, info) => {
  test.setTimeout(200000)
  const folder = info.outputPath('Alpha'), other = info.outputPath('Beta'), profile = info.outputPath('profile')
  await Promise.all([folder, other, profile].map(dir => mkdir(dir, { recursive: true })))
  const files = ['draft.docx', 'summary.md', 'data.xlsx']
  const originals = [await Packer.toBuffer(new Document({ sections: [{ children: [new Paragraph('original')] }] })),
    Buffer.from('original'), await blankXlsxBuffer('Sheet1')]
  for (const [i, file] of files.entries()) await writeFile(join(folder, file), originals[i]!)
  const requests: string[][] = [[], [], []]
  const markers = ['READ_ALL_DRAFTS', 'NEW_THREAD_ALPHA', 'OTHER_PROJECT_BETA']
  const model = createAgentScriptedProvider({ nativePlans: markers.map((marker, i) => ({
    marker, goal: marker,
    tools: i === 0 ? files.map(path => ({ name: 'folder_read', input: { path } })) : [],
    completionText: 'FINISHED_' + marker,
    observeRequest(messages) { requests[i]!.push(JSON.stringify(messages)) },
  })) })
  const port = await model.start()
  await writeFile(join(profile, 'ai-settings.json'), JSON.stringify({ provider: 'custom', providers: { custom: {
    model: 'scripted-model', apiKey: 'local-fixture', baseUrl: 'http://127.0.0.1:' + port + '/v1',
  } } }))
  const app = await launchShell({ userDataDir: profile, onboardingSeen: true, lang: 'en', videoDir: 'workspace-dirty' })
  const state = async () => snapshot(await invoke(app.page, { type: 'bootstrap' }))
  const setRoot = async (dir: string, brief: string) => {
    await app.app.evaluate(({ dialog }, path) => { dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [path] }) }, dir)
    await app.page.getByTestId('open-project-folder').click()
    await expect(app.page.locator('.folder-panel .tree-row.active .tree-name')).toHaveText(basename(dir))
    const current = await state()
    expect((await invoke(app.page, { type: 'workspace.brief', projectWorkspaceId: current.projectWorkspaceId!, previous: '', brief })).ok).toBe(true)
    return current
  }
  const run = async (i: number, conversationId: string) => {
    const reply = await invoke(app.page, { type: 'run.start', conversationId, requestId: 'audit-' + i, prompt: markers[i]! })
    expect(reply.ok).toBe(true)
    await expect.poll(async () => (await state()).messages.map(m => m.text), { timeout: 60000 }).toContain('FINISHED_' + markers[i])
  }
  try {
    const alpha = await setRoot(folder, 'ALPHA_BRIEF_LOCAL_ONLY')
    for (const [i, kind] of ['docs', 'markdown', 'sheets'].entries()) {
      await app.page.evaluate(path => (window.aiOffice as unknown as HomeApi).openPath(path), join(folder, files[i]!))
      const page = await waitForPageWithUrl(app.app, '://' + kind + '/')
      if (kind === 'sheets') {
        await selectFirstSheetCell(page)
        await page.keyboard.type('PENDING_SHEET_948')
        await page.keyboard.press('Enter')
      } else {
        const editor = kind === 'markdown'
          ? page.locator('.doc-editor:visible, .source-textarea:visible').first()
          : page.locator('.doc-live .doc-page.ProseMirror[contenteditable="true"]:visible').first()
        await editor.click()
        await page.keyboard.insertText(kind === 'docs' ? 'PENDING_WORD_931' : 'PENDING_MD_962')
      }
    }
    await app.page.evaluate(() => (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.activate('home'))
    await run(0, alpha.selectedConversationId!)
    const seen = requests[0]!.join('\n')
    for (const marker of ['PENDING_WORD_931', 'PENDING_MD_962', 'PENDING_SHEET_948', 'editor:', 'ALPHA_BRIEF_LOCAL_ONLY']) expect(seen).toContain(marker)
    for (const [i, name] of files.entries()) expect(await readFile(join(folder, name))).toEqual(originals[i])
    expect((await invoke(app.page, { type: 'conversations.create', creationKey: 'alpha-second-audit', title: 'Follow-up', projectWorkspaceId: alpha.projectWorkspaceId! })).ok).toBe(true)
    const next = await state()
    expect(next.selectedConversationId).not.toBe(alpha.selectedConversationId)
    await run(1, next.selectedConversationId!)
    expect(requests[1]!.join('\n')).toContain('ALPHA_BRIEF_LOCAL_ONLY')
    expect(requests[1]!.join('\n')).not.toMatch(/PENDING_WORD_931|READ_ALL_DRAFTS/)
    const beta = await setRoot(other, 'BETA_BRIEF_LOCAL_ONLY')
    await run(2, beta.selectedConversationId!)
    expect(requests[2]!.join('\n')).toContain('BETA_BRIEF_LOCAL_ONLY')
    expect(requests[2]!.join('\n')).not.toMatch(/ALPHA_BRIEF_LOCAL_ONLY|PENDING_WORD_931/)
  } finally {
    await closeAndSaveVideo(app, 'workspace-dirty')
    await model.close()
  }
})
