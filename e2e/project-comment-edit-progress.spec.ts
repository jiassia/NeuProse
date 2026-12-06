import { expect, test } from '@playwright/test'
import { createHash } from 'node:crypto'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { CommentRangeEnd, CommentRangeStart, CommentReference, Document, Packer, Paragraph, TextRun } from 'docx'
import { invoke, snapshot } from './agent-v3-helpers'
import { createAgentScriptedProvider } from './agent-v3-scripted-provider'
import { closeAndSaveVideo, launchShell } from './helpers'

const hash = (bytes: string | Buffer) => 'disk:' + createHash('sha256').update(bytes).digest('hex')

test('one Word comment tracks an accepted edit, a pending analysis and a stale passage after reordering', async () => {
  const info = test.info()
  test.setTimeout(150_000)
  const root = info.outputPath('稿件'), profile = info.outputPath('profile')
  await Promise.all([mkdir(root, { recursive: true }), mkdir(profile, { recursive: true })])
  const note = '澄清样本口径，并补做敏感性分析。'
  const review = await Packer.toBuffer(new Document({
    comments: { children: [{ id: 1, author: 'Reviewer A', children: [new Paragraph(note)] }] },
    sections: [{ children: [new Paragraph({ children: [new CommentRangeStart(1), new TextRun('方法。'),
      new CommentRangeEnd(1), new TextRun({ children: [new CommentReference(1)] })] })] }],
  }))
  const text = '# 初稿\n\n方法待澄清。\n\n附录没有敏感性分析。\n'
  const path = '报告.md', origin = { path: '审稿.docx', version: hash(review), commentId: '1' }
  await Promise.all([writeFile(join(root, origin.path), review), writeFile(join(root, path), text)])
  const reports: Record<string, any>[] = []
  const progress = (marker: string, goal: string) => ({ marker, goal, completionText: 'TRACKED_' + marker, tools: [
    { name: 'folder_review_comment_status', input: origin }, { name: 'folder_list', input: {} },
  ], async beforeTool(index: number, values: readonly unknown[]) {
    if (index === 1) reports.push(JSON.parse(String(values[0])))
  } })
  const provider = createAgentScriptedProvider({ nativePlans: [{ marker: 'DRAFT_REVIEW_EDITS', goal: 'propose-linked-edits',
    completionText: 'TWO_CHANGES_PROPOSED', tools: [
      { name: 'folder_propose_text_edit', input: { path, version: hash(text), origin, before: '方法待澄清。',
        after: '样本限定为2025年已完成随访的对象。', reason: '澄清样本口径' } },
      { name: 'folder_propose_text_edit', input: { path, version: hash(text), origin, before: '附录没有敏感性分析。',
        after: '敏感性分析待补做。', reason: '标记尚未开展的分析' } },
    ] }, progress('TRACK_BEFORE_REORDER', 'check-applied-edit'), progress('TRACK_AFTER_REORDER', 'check-stale-edit')] })
  const port = await provider.start()
  await writeFile(join(profile, 'ai-settings.json'), JSON.stringify({ provider: 'custom', providers: { custom: {
    model: 'scripted-model', apiKey: 'local-fixture', baseUrl: 'http://127.0.0.1:' + port + '/v1',
  } } }))
  const session = await launchShell({ userDataDir: profile, lang: 'zh', onboardingSeen: true, videoDir: 'comment-edit-progress' })
  try {
    const { app, page: home } = session
    await app.evaluate(({ dialog }, directory) => { dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [directory] }) }, root)
    await home.getByTestId('open-project-folder').click()
    await expect(home.locator('.folder-panel .tree-row.active .tree-name')).toHaveText('稿件')
    const state = async () => snapshot(await invoke(home, { type: 'bootstrap' }))
    const initial = await state()
    const run = async (prompt: string, complete: string) => {
      expect((await invoke(home, { type: 'run.start', conversationId: initial.selectedConversationId!, requestId: complete, prompt })).ok).toBe(true)
      await expect.poll(async () => (await state()).messages.map(message => message.text), { timeout: 50_000 }).toContain(complete)
    }
    await run('DRAFT_REVIEW_EDITS 为这一条 Word 批注建两处独立修改候选。', 'TWO_CHANGES_PROPOSED')
    const reviews = async () => (await state()).workspaces?.find(item => item.projectWorkspaceId === initial.projectWorkspaceId)?.reviewItems ?? []
    expect(await reviews()).toMatchObject([{ origin: { commentId: '1', text: note } }, { origin: { commentId: '1', text: note } }])
    const companion = home.locator('.home-agent-companion')
    await companion.locator('.ai-v3-conversation-trigger').click()
    const list = companion.locator('.ai-v3-workspace-reviews')
    await list.locator(':scope > summary').click()
    const first = list.locator('.ai-v3-workspace-review-item').first()
    await first.locator('summary').click()
    await first.getByRole('button', { name: '接受', exact: true }).click()
    await expect.poll(async () => (await reviews()).map(item => item.status)).toEqual(['accepted', 'pending'])
    await home.keyboard.press('Escape')
    await run('TRACK_BEFORE_REORDER 读取实际处理记录。', 'TRACKED_TRACK_BEFORE_REORDER')
    expect(reports[0]).toMatchObject({ origin: { text: note }, edits: [
      { status: 'accepted', verification: 'current-version', applied: '样本限定为2025年已完成随访的对象。' },
      { status: 'pending' },
    ] })
    expect(reports[0]?.edits[1]).not.toHaveProperty('applied')
    const accepted = await readFile(join(root, path), 'utf8')
    expect(accepted).toContain('附录没有敏感性分析。')
    const paragraphs = accepted.trimEnd().split('\n\n')
    await writeFile(join(root, path), [paragraphs[0], paragraphs[2], paragraphs[1], ''].join('\n\n'))
    await run('TRACK_AFTER_REORDER 正文重排后检查答复原依据。', 'TRACKED_TRACK_AFTER_REORDER')
    expect(reports[1]).toMatchObject({ edits: [{ status: 'accepted', verification: 'needs-review' }, { status: 'pending' }] })
    expect(await readFile(join(root, origin.path))).toEqual(review)
    await info.attach('comment-dispositions', { body: JSON.stringify(reports, null, 2), contentType: 'application/json' })
  } finally {
    await closeAndSaveVideo(session, 'comment-edit-progress')
    await provider.close()
  }
})
