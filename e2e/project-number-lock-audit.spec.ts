import { expect, test } from '@playwright/test'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { Document, Packer, Paragraph } from 'docx'
import { invoke, snapshot } from './agent-v3-helpers'
import { createAgentScriptedProvider } from './agent-v3-scripted-provider'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

test('Word rejects an actual tool edit that changes locked numbers in an unsaved draft', async () => {
  const info = test.info()
  const profile = info.outputPath('profile'), path = info.outputPath('draft.docx')
  await mkdir(profile, { recursive: true })
  const bytes = await Packer.toBuffer(new Document({ sections: [{ children: [new Paragraph('The sample contains 42 records.')] }] }))
  await writeFile(path, bytes)
  let results: unknown[] = []
  const provider = createAgentScriptedProvider({ nativePlans: [{ marker: 'AUDIT_NUMBERS', goal: 'lock-numbers',
    completionText: 'NUMBER_LOCK_CHECKED', tools: [
      { name: 'get_document_context', input: {} },
      { name: 'read_blocks', input: { startBlockIndex: 0, endBlockIndex: 0 } },
      { name: 'replace_blocks', input: { startBlockIndex: 0, endBlockIndex: 0, html: '<p>In total, the sample contains 99 records.</p>' } },
    ], observeRequest(messages) {
      const tools = messages.filter(message => message.role === 'tool').map(message => message.content)
      if (tools.length > results.length) results = tools
    },
  }] })
  const port = await provider.start()
  await writeFile(join(profile, 'ai-settings.json'), JSON.stringify({ provider: 'custom', providers: { custom: {
    model: 'scripted-model', apiKey: 'local-fixture', baseUrl: 'http://127.0.0.1:' + port + '/v1',
  } } }))
  const session = await launchShell({ userDataDir: profile, openFile: path, lang: 'en', onboardingSeen: true, videoDir: 'numeric-lock' })
  try {
    const editor = await waitForPageWithUrl(session.app, '://docs/')
    const body = editor.locator('.editor-scroll .ProseMirror')
    await body.click()
    await editor.keyboard.press('ControlOrMeta+End')
    await editor.keyboard.insertText(' Unsaved addendum 3%.')
    await expect(body).toContainText('42 records. Unsaved addendum 3%.')
    const state = async () => snapshot(await invoke(editor, { type: 'bootstrap' }))
    const task = await invoke(editor, { type: 'run.start', requestId: 'lock-numbers', conversationId: (await state()).selectedConversationId!,
      prompt: 'AUDIT_NUMBERS Polish the prose, preserve all original numbers.' })
    expect(task.ok).toBe(true)
    await expect.poll(async () => (await state()).messages.map(message => message.text), { timeout: 40_000 }).toContain('NUMBER_LOCK_CHECKED')
    expect(JSON.stringify(results.slice(0, 2))).toContain('Unsaved addendum 3%')
    expect(String(results[2])).toMatch(/preserve numbers|numeric quantities|written quantity/i)
    await expect(body).toContainText('42 records. Unsaved addendum 3%.')
    await expect(body).not.toContainText('99 records')
    expect(await readFile(path)).toEqual(bytes)
    await info.attach('native-number-protection', { body: JSON.stringify(results.at(-1)), contentType: 'application/json' })
  } finally {
    await closeAndSaveVideo(session, 'numeric-lock')
    await provider.close()
  }
})
