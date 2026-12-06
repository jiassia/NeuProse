import { expect, test } from '@playwright/test'
import { mkdir, unlink, writeFile } from 'node:fs/promises'
import { basename, join } from 'node:path'
import type { HomeApi } from '../apps/shell/src/shared/home-api'
import { ConversationIndex, INITIAL_DOCUMENT_CONVERSATION } from '../packages/project-store/src/conversation-index'
import { invoke, snapshot } from './agent-v3-helpers'
import { closeAndSaveVideo, launchShell } from './helpers'

test('nested workspaces leave a historical conversation pending until the user chooses its workspace', async () => {
  const info = test.info()
  const profile = info.outputPath('profile'), parent = info.outputPath('父目录')
  const outer = join(parent, '报告'), inner = join(outer, '材料')
  await Promise.all([mkdir(profile, { recursive: true }), mkdir(inner, { recursive: true })])
  const manuscript = join(inner, '旧稿.md')
  await writeFile(manuscript, '旧稿版本')
  await writeFile(join(parent, '相邻材料.md'), '未授权的相邻材料')
  const index = new ConversationIndex(join(profile, 'agent-control'))
  const workspace = index.createWorkspace({ accountScope: 'local', directory: outer })
  const nested = index.createWorkspace({ accountScope: 'local', directory: inner })
  const doc = index.openDocument({ accountScope: 'local', kind: 'markdown', location: manuscript, title: '旧稿', creationKey: 'original-doc' })
  const history = index.createConversation({ accountScope: 'local', documentId: doc.documentId, title: '旧会话待关联', creationKey: 'original-thread' })
  const missingPath = join(inner, '已删除旧稿.md')
  await writeFile(missingPath, '旧稿已保留的引用')
  const missingDocument = index.openDocument({ accountScope: 'local', kind: 'markdown', location: missingPath, title: '已删除旧稿', creationKey: 'missing-doc' })
  const defaultTitle = index.createConversation({ accountScope: 'local', documentId: missingDocument.documentId, title: '新会话', creationKey: INITIAL_DOCUMENT_CONVERSATION })
  index.linkLegacyHistory(defaultTitle, { resourceId: 'existing-old-history', sourceHash: '7'.repeat(64) })
  await unlink(missingPath)
  const session = await launchShell({ userDataDir: profile, lang: 'zh', onboardingSeen: true, videoDir: 'pending-history' })
  try {
    const { app, page: home } = session
    const open = async (directory: string) => {
      await app.evaluate(({ dialog }, root) => { dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [root] }) }, directory)
      await home.getByTestId('open-project-folder').click()
      await expect(home.locator('.folder-panel .tree-row.active .tree-name').filter({ hasText: basename(directory) }).first()).toBeVisible()
    }
    const state = async () => snapshot(await invoke(home, { type: 'bootstrap' }))
    await open(outer)
    const first = await state()
    expect(first.projectWorkspaceId).toBe(workspace.projectWorkspaceId)
    expect(first.conversations).not.toContainEqual(expect.objectContaining({ conversationId: history.conversationId }))
    expect(first.workspaces?.find(folder => folder.projectWorkspaceId === workspace.projectWorkspaceId)?.pendingConversations)
      .toEqual(expect.arrayContaining([
        { conversationId: history.conversationId, title: history.title, paths: [join('材料', '旧稿.md')] },
        { conversationId: defaultTitle.conversationId, title: defaultTitle.title, paths: [join('材料', '已删除旧稿.md')] },
      ]))
    await open(inner)
    const second = await state()
    expect(second.projectWorkspaceId).toBe(nested.projectWorkspaceId)
    expect(second.conversations).not.toContainEqual(expect.objectContaining({ conversationId: history.conversationId }))
    const companion = home.locator('.home-agent-companion')
    await companion.locator('.ai-v3-conversation-trigger').click()
    const pending = companion.getByText('待关联会话 (2)', { exact: true })
    await pending.click()
    await expect(companion.getByText(history.title, { exact: true })).toBeVisible()
    await expect(companion.getByText('旧稿.md', { exact: true })).toBeVisible()
    await expect(companion.getByText('已删除旧稿.md', { exact: true })).toBeVisible()
    await companion.locator('li').filter({ hasText: history.title }).getByRole('button', { name: '关联到此工作区', exact: true }).click()
    await expect.poll(async () => (await state()).selectedConversationId).toBe(history.conversationId)
    expect(index.conversationProjectWorkspaceId(history)).toBe(nested.projectWorkspaceId)
    expect(index.getConversation(history)).toMatchObject({ conversationId: history.conversationId, title: history.title })
    expect(index.pendingFolderHistories('local', workspace.projectWorkspaceId).map(item => item.conversationId)).toEqual([defaultTitle.conversationId])
    const outside = await home.evaluate(folder => {
      const api = (window as unknown as { aiOffice: HomeApi }).aiOffice
      return Promise.all([api.listFolder(folder), api.folderRoots()])
    }, parent)
    expect(outside[0].files).toHaveLength(0)
    expect(outside[1].map(item => item.path)).not.toContain(parent)
  } finally { await closeAndSaveVideo(session, 'pending-history') }
})
