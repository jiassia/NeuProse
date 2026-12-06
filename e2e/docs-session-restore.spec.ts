import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { Document, Packer, Paragraph } from 'docx'
import { ProjectStore } from '@neuprose/project-store'
import { expect, test } from '@playwright/test'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'
import { invoke, snapshot } from './agent-v3-helpers'

test('Word restores the document and its named conversation after restarting the current release', async () => {
  const info = test.info()
  test.setTimeout(120_000)
  const folder = info.outputPath('drafts'), profile = info.outputPath('profile')
  await mkdir(folder, { recursive: true })
  const docx = join(folder, '会话恢复.docx')
  const paragraph = '重启后复核本段和会话的归属。'
  const bytes = await Packer.toBuffer(new Document({ sections: [{ children: [new Paragraph(paragraph)] }] }))
  await writeFile(docx, bytes)
  // Seed the older on-disk chat format and let the running application associate it with the document.
  const { projectId, chatId } = new ProjectStore(profile).resolveChatForFile(docx)
  const chatDir = join(profile, 'projects', projectId, 'chats')
  await mkdir(chatDir, { recursive: true })
  const chat = join(chatDir, chatId + '.jsonl')
  const messages = [
    { role: 'user', text: '上一次 Word 会话的请求。' },
    { role: 'assistant', text: '上一次 Word 会话的回复。' },
  ]
  const history = messages.map(message => JSON.stringify(message)).join('\r\n') + '\r\n'
  await writeFile(chat, history)
  const options = { userDataDir: profile, videoDir: 'word-session-restore', lang: 'zh' }
  let session = await launchShell({ ...options, onboardingSeen: true, openFile: docx,
    settings: { restoreLastSession: true } })
  try {
    const editor = await waitForPageWithUrl(session.app, '://docs/')
    await expect(editor.locator('.ProseMirror')).toContainText(paragraph)
    const initial = snapshot(await invoke(editor, { type: 'bootstrap' }))
    const id = initial.selectedConversationId!
    expect(id).toBeTruthy()
    const resourceId = initial.legacyHistories?.[0]?.resourceId
    expect(resourceId).toBeTruthy()
    const title = '单机 Word 恢复验证'
    expect((await invoke(editor, { type: 'conversations.rename', conversationId: id, title })).ok).toBe(true)
    await closeAndSaveVideo(session, 'word-session-before-close')
    const settings = JSON.parse(await readFile(join(profile, 'app-settings.json'), 'utf8'))
    expect(settings.lastSessionDocuments).toContain(docx)
    session = await launchShell(options)
    const restored = await waitForPageWithUrl(session.app, '://docs/')
    await expect(restored.locator('.ProseMirror')).toContainText(paragraph)
    const current = snapshot(await invoke(restored, { type: 'bootstrap' }))
    expect(current.selectedConversationId).toBe(id)
    expect(current.conversations.find(c => c.conversationId === id)?.title).toBe(title)
    expect(current.legacyHistories?.map(item => item.resourceId)).toEqual([resourceId])
    const reply = await invoke(restored, { type: 'legacy.read', conversationId: id, resourceId: resourceId! })
    expect(reply.ok && reply.legacyPage?.readOnly).toBe(true)
    expect(reply.ok && reply.legacyPage?.records).toEqual(messages)
    expect(await readFile(chat, 'utf8')).toBe(history)
    expect(await readFile(docx)).toEqual(bytes)
  } finally {
    if (session.app.process().exitCode === null) await closeAndSaveVideo(session, 'word-session-after-restart')
  }
})
