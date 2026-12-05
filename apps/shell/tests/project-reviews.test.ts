import { createHash } from 'node:crypto'
import { mkdtempSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { beforeEach, expect, it, vi } from 'vitest'
import { ConversationIndex } from '../../../packages/project-store/src/conversation-index'
import type { ConversationScope, RuntimeToolContext } from '../../../packages/agent-runtime/src/types'
import { parseAgentUiCommand } from '../../../packages/agent-runtime/src/ui-contracts'
import { projectReviews } from '../src/main/project-reviews'
import { Document, Packer, Paragraph, SimpleField } from 'docx'
import JSZip from 'jszip'

const digest = (text: string) => 'disk:' + createHash('sha256').update(text).digest('hex')
const original = '\ufeff# 标题\r\n\r\n初稿。\r\n$1\r\n'
let directory: string, workspace: string, index: ConversationIndex, scope: ConversationScope
let isOpen = false
function setup() {
  index = new ConversationIndex(join(directory, 'state'))
  return projectReviews(index, join(directory, 'snapshots'), () => isOpen)
}
beforeEach(() => {
  isOpen = false
  directory = mkdtempSync(join(tmpdir(), 'np-reviews-'))
  workspace = join(directory, 'folder')
  mkdirSync(workspace)
  setup()
  const folder = index.createWorkspace({ accountScope: 'local', directory: workspace })
  scope = { accountScope: 'local', projectWorkspaceId: folder.projectWorkspaceId, projectLocationVersion: folder.locationVersion!,
    documentId: 'document', workspaceId: 'editor', conversationId: 'thread' }
})
const items = () => index.getWorkspace('local', scope.projectWorkspaceId!).reviewItems ?? []
it('keeps a dismissed Word argument review, and can adopt and restore an independent paragraph without rewriting a native field', async () => {
  const path = '论证.docx', file = join(workspace, path)
  const before = '两组没有显著差异。', conflict = '工具显著更优。'
  const bytes = await Packer.toBuffer(new Document({ sections: [{ children: [
    new Paragraph(before), new Paragraph(conflict), new Paragraph({ children: [new SimpleField('DOCPROPERTY KeepField', '原有字段')] }),
  ] }] }))
  writeFileSync(file, bytes)
  let api = setup()
  const ctx = { scope, runId: 'word-logic' } as RuntimeToolContext
  const args = { path, version: 'disk:' + createHash('sha256').update(bytes).digest('hex'), before: conflict,
    conflictingPassage: before, after: '尚需比较证据。', reason: '哪些数据支持优势？可补比较证据或减弱措辞。' }
  await api.tool.execute(args, ctx)
  const item = items()[0]!
  await api.decide(scope, { id: item.id, revision: item.revision, action: 'reject' })
  api = setup()
  expect(await api.tool.execute(args, { ...ctx, runId: 'reread' })).toMatchObject({ status: 'rejected' })
  expect(readFileSync(file)).toEqual(bytes)
  await api.tool.execute({ ...args, before, after: '目前两组无显著差异。', conflictingPassage: undefined }, ctx)
  const pending = items()[1]!
  await api.decide(scope, { id: pending.id, revision: pending.revision, action: 'accept' })
  const xml = await (await JSZip.loadAsync(readFileSync(file))).file('word/document.xml')!.async('string')
  expect(xml).toContain('目前两组无显著差异。')
  expect(xml).toContain('DOCPROPERTY KeepField')
  await api.decide(scope, { id: pending.id, revision: items()[1]!.revision, action: 'restore' })
  expect(readFileSync(file)).toEqual(bytes)
})
it('restores only the accepted passage after manual edits in other paragraphs and a restart', async () => {
  const review = setup(), pending = await propose(review, '恢复.md')
  await review.decide(scope, { id: pending.id, revision: pending.revision, action: 'accept' })
  const accepted = items()[0]!, path = join(workspace, '恢复.md')
  const text = readFileSync(path, 'utf8').replace('标题', '改过的标题') + '追加的说明\r\n'
  writeFileSync(path, text)
  await setup().decide(scope, { id: accepted.id, revision: accepted.revision, action: 'restore' })
  expect(readFileSync(path, 'utf8')).toBe(text.replace('候选。', '初稿。'))
  expect(items()[0]?.status).toBe('restored')
})
async function propose(reviews: ReturnType<typeof setup>, name: string) {
  writeFileSync(join(workspace, name), original)
  const ctx = { scope, runId: 'three-files', actor: 'root-coordinator' } as RuntimeToolContext
  const input = { path: name, version: digest(original), before: '初稿。', after: '候选。', reason: '澄清用语' }
  const result = await reviews.tool.execute(input, ctx) as { id: string }
  expect(await reviews.tool.execute(input, ctx)).toMatchObject({ id: result.id, status: 'pending' })
  return items().find(item => item.id === result.id)!
}
it('keeps untouched bytes and persists individual acceptance, rejection, edited acceptance, and pending items across restarts', async () => {
  let review = setup()
  const [a, b, c, d] = await Promise.all(['甲.md', '乙.tex', '丙.txt', '丁.md'].map(name => propose(review, name)))
  await review.decide(scope, { id: a!.id, revision: a!.revision, action: 'accept' })
  await review.decide(scope, { id: b!.id, revision: b!.revision, action: 'reject' })
  review = setup()
  expect(items().map(item => item.status)).toEqual(['accepted', 'rejected', 'pending', 'pending'])
  await review.decide(scope, { id: c!.id, revision: c!.revision, action: 'accept', replacement: '人工修改 $&。' })
  setup()
  expect(readFileSync(join(workspace, '甲.md'), 'utf8')).toBe(original.replace('初稿。', '候选。'))
  expect(readFileSync(join(workspace, '乙.tex'), 'utf8')).toBe(original)
  expect(readFileSync(join(workspace, '丙.txt'), 'utf8')).toBe(original.replace('初稿。', () => '人工修改 $&。'))
  expect(items().find(item => item.id === d!.id)?.status).toBe('pending')
  expect(items().find(item => item.id === c!.id)?.replacement).toBe('人工修改 $&。')
})
it('refuses open documents, changed disk versions, and decisions from another conversation', async () => {
  const review = setup(), item = await propose(review, '稿.md')
  const command = { id: item.id, revision: item.revision, action: 'accept' as const }
  await expect(review.decide({ ...scope, conversationId: 'unrelated' }, command)).rejects.toThrow()
  isOpen = true
  await expect(review.decide(scope, command)).rejects.toThrow('保存并关闭')
  isOpen = false
  writeFileSync(join(workspace, '稿.md'), '外部更改')
  await expect(review.decide(scope, command)).rejects.toThrow('版本已变化')
  expect(items()[0]?.status).toBe('pending')
  expect(readFileSync(join(workspace, '稿.md'), 'utf8')).toBe('外部更改')
})
it('retains a dismissed argument conflict when another run offers different wording for the same two passages', async () => {
  const review = setup(), path = '分析.md', before = '工具显著更优。', conflictingPassage = '两组无显著差异。'
  const text = [conflictingPassage, before].join('\n\n')
  writeFileSync(join(workspace, path), text)
  const ctx = { scope, runId: 'first-reading' } as RuntimeToolContext
  const input = { path, version: digest(text), before, after: '本次未检出优势。', conflictingPassage,
    reason: '普通读者会问：何以断定更优？可收窄措辞，或补充独立的比较证据。' }
  await review.tool.execute(input, ctx)
  const item = items()[0]!
  await review.decide(scope, { action: 'reject', id: item.id, revision: item.revision })
  const reopened = setup()
  expect(await reopened.tool.execute({ ...input, after: '尚需验证优势。' }, { ...ctx, runId: 'reread' })).toMatchObject({ id: item.id, status: 'rejected' })
  expect(items()).toHaveLength(1)
  expect(readFileSync(join(workspace, path), 'utf8')).toBe(text)
  await expect(reopened.tool.execute({ ...input, conflictingPassage: '虚构的前提' }, ctx)).rejects.toThrow('second passage')
})
it('recovers a committed write with a pending receipt without replaying the replacement', async () => {
  let review = setup()
  const item = await propose(review, 'checkpoint.md'), save = index.putWorkspaceReview.bind(index)
  vi.spyOn(index, 'putWorkspaceReview').mockImplementation((...args) => {
    if (args[2].status === 'accepted') throw new Error('interrupted before receipt')
    return save(...args)
  })
  await expect(review.decide(scope, { id: item.id, revision: item.revision, action: 'accept' })).rejects.toThrow('before receipt')
  review = setup()
  const interrupted = items()[0]!
  expect(interrupted.status).toBe('applying')
  await review.decide(scope, { id: item.id, revision: interrupted.revision, action: 'accept' })
  expect(items()[0]).toMatchObject({ status: 'accepted', snapshotId: interrupted.snapshotId })
  expect(readFileSync(join(workspace, 'checkpoint.md'), 'utf8')).toBe(original.replace('初稿。', '候选。'))
})
it('parses a user edit to an empty replacement and rejects it for reject and open actions', () => {
  const command = { type: 'workspace.review', projectWorkspaceId: 'workspace', conversationId: 'thread', id: 'item', revision: 'rev', action: 'accept', replacement: '' }
  expect(parseAgentUiCommand(command)).toMatchObject(command)
  expect(() => parseAgentUiCommand({ ...command, action: 'reject' })).toThrow()
  expect(() => parseAgentUiCommand({ ...command, action: 'open' })).toThrow()
})
it('restores only a selected file and preserves later human changes on conflict', async () => {
  let review = setup()
  const first = await propose(review, 'a.md'), second = await propose(review, 'b.md')
  for (const item of [first, second]) await review.decide(scope, { id: item.id, revision: item.revision, action: 'accept' })
  review = setup()
  const [acceptedA, acceptedB] = items()
  await review.decide(scope, { id: acceptedA!.id, revision: acceptedA!.revision, action: 'restore' })
  expect(readFileSync(join(workspace, 'a.md'), 'utf8')).toBe(original)
  expect(items()[0]?.status).toBe('restored')
  expect(readFileSync(join(workspace, 'b.md'), 'utf8')).toContain('候选。')
  writeFileSync(join(workspace, 'b.md'), '用户后续修改')
  await expect(review.decide(scope, { id: acceptedB!.id, revision: acceptedB!.revision, action: 'restore' })).rejects.toThrow('版本已变化')
  expect(items()[1]?.status).toBe('accepted')
  expect(readFileSync(join(workspace, 'b.md'), 'utf8')).toBe('用户后续修改')
})
it('advances disjoint suggestions on the same base and keeps overlapping ones for fresh review', async () => {
  const review = setup(), file = 'one.md', text = 'first, second, third'
  writeFileSync(join(workspace, file), text)
  const ctx = { scope, runId: 'one-file' } as RuntimeToolContext
  for (const [before, after] of [['first', '第一'], ['second', '第二'], ['first, second', 'both']]) {
    await review.tool.execute({ path: file, version: digest(text), before, after, reason: 'test' }, ctx)
  }
  let [first, second, overlap] = items()
  await review.decide(scope, { id: first!.id, revision: first!.revision, action: 'accept' })
  ;[, second, overlap] = items()
  await review.decide(scope, { id: second!.id, revision: second!.revision, action: 'accept' })
  await expect(review.decide(scope, { id: overlap!.id, revision: overlap!.revision, action: 'accept' })).rejects.toThrow('版本已变化')
  expect(readFileSync(join(workspace, file), 'utf8')).toBe('第一, 第二, third')
  expect(items().map(row => row.status)).toEqual(['accepted', 'accepted', 'pending'])
})
