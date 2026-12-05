import { createHash } from 'node:crypto'
import { mkdtempSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { createAccessPolicy } from '../src/main/agent-access-policy'
import { createFileBroker } from '../src/main/agent-file-broker'
import { projectFolderTools } from '../src/main/project-folder-tools'
import { ConversationIndex } from '../../../packages/project-store/src/conversation-index'
import { projectReviews } from '../src/main/project-reviews'
import type { ResolvedScope, RuntimeToolContext } from '../../../packages/agent-runtime/src/types'

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const sha = (bytes: Buffer) => 'disk:' + createHash('sha256').update(bytes).digest('hex')
async function docx(reviewer: 'draft' | 'A' | 'B') {
  const blank = readFileSync(new URL('../build/shell-new/blank.docx', import.meta.url))
  const zip = await JSZip.loadAsync(blank)
  const p = (text: string, id?: string) => '<w:p>' + (id ? '<w:commentRangeStart w:id="' + id + '"/>' : '') +
    '<w:r><w:t>' + text + '</w:t></w:r>' + (id ? '<w:commentRangeEnd w:id="' + id + '"/><w:r><w:commentReference w:id="' + id + '"/></w:r>' : '') + '</w:p>'
  const ids = reviewer === 'A' ? ['1', '2', '3'] : ['10', '11', '12']
  const paras = reviewer === 'draft' ? [p('共同段落。'), p('调整后的末段。'), p('追加材料。')] :
    [p('共同段落。', ids[0]), p('原先的末段。', reviewer === 'A' ? ids[2] : undefined), p('追加材料。', reviewer === 'B' ? ids[2] : undefined)]
  zip.file('word/document.xml', '<w:document xmlns:w="' + W + '"><w:body>' + paras.join('') + '<w:sectPr/></w:body></w:document>')
  if (reviewer !== 'draft') {
    const note = (id: string, para: string, author: string, text: string) =>
      '<w:comment w:id="' + id + '" w:author="' + author + '" w:date="2026-01-01T00:00:00Z"><w:p w14:paraId="' + para + '"><w:r><w:t>' + text + '</w:t></w:r></w:p></w:comment>'
    zip.file('word/comments.xml', '<w:comments xmlns:w="' + W + '" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">' +
      note(ids[0]!, '000000A1', '甲', '核对样本口径') + note(ids[1]!, '000000A2', '乙', '已查过原始资料') +
      note(ids[2]!, '000000A3', reviewer, reviewer === 'A' ? '请核对旧结论' : '补上来源') + '</w:comments>')
    zip.file('word/commentsExtended.xml', '<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">' +
      '<w15:commentEx w15:paraId="000000A1" w15:done="' + (reviewer === 'A' ? '1' : '0') + '"/>' +
      '<w15:commentEx w15:paraId="000000A2" w15:paraIdParent="000000A1"/></w15:commentsEx>')
    const rels = await zip.file('word/_rels/document.xml.rels')!.async('string')
    zip.file('word/_rels/document.xml.rels', rels.replace('</Relationships>', '<Relationship Id="rComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/></Relationships>'))
    const types = await zip.file('[Content_Types].xml')!.async('string')
    zip.file('[Content_Types].xml', types.replace('</Types>', '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>'))
  }
  return zip.generateAsync({ type: 'nodebuffer' })
}
it('merges two real Word review copies with renumbered comments, replies, conflicting statuses and a lost anchor', async () => {
  const root = mkdtempSync(join(tmpdir(), 'np-word-reviews-')), stage = join(root, '.task'), exportDir = join(root, '成果')
  mkdirSync(stage); mkdirSync(exportDir)
  const names = ['稿件.docx', '同事甲.docx', '同事乙.docx']
  const content = await Promise.all([docx('draft'), docx('A'), docx('B')])
  content.forEach((bytes, i) => writeFileSync(join(root, names[i]!), bytes))
  const selected = names.map((path, i) => ({ path, version: sha(content[i]!) }))
  const scope = { accountScope: 'local', documentId: 'd', workspaceId: 'w', conversationId: 'c', documentKind: 'workspace', segmentId: 's' } as ResolvedScope
  const broker = createFileBroker({ snapshotRoot: join(root, '.snapshots'), projectDirectory: () => root, workspaceFor: () => stage,
    policyFor: () => createAccessPolicy({ workspace: () => stage, authorizedRoots: () => [root] }), isAborted: () => false })
  const tool = projectFolderTools({ directory: () => root, liveSource: async () => undefined, stagePath: broker.workspaceTarget,
    commit: broker.tools(scope).find(t => t.name === 'files_commit')!.execute }).find(t => t.name === 'folder_merge_word_reviews')!
  const args = { manuscript: selected[0], copies: selected.slice(1), output: '成果/意见清单.md', language: 'zh' }
  const run = (input: Record<string, unknown>) => tool.execute(input, { scope, signal: new AbortController().signal } as RuntimeToolContext)
  expect(await run(args)).toMatchObject({ comments: 4, duplicates: 2, unplaced: 1, sources: selected })
  const report = readFileSync(join(exportDir, '意见清单.md'), 'utf8')
  expect(report.match(/核对样本口径/g)).toHaveLength(1)
  expect(report.match(/已查过原始资料/g)).toHaveLength(1)
  expect(report).toContain('回复 · 乙')
  expect(report).toMatch(/`C-[0-9a-f]{12}`/)
  expect(report).toContain('## 已定位 (2)')
  expect(report.split('## 待定位 (1)')[1]).toContain('请核对旧结论')
  expect(report).toContain('(已处理)')
  expect(report).toContain('(待处理)')
  expect(await Promise.all(names.map(async name => sha(readFileSync(join(root, name)))))).toEqual(selected.map(f => f.version))
  await expect(run(args)).rejects.toThrow(/exists/i)
  const index = new ConversationIndex(join(root, '.index'))
  const workspace = index.createWorkspace({ accountScope: 'local', directory: root })
  const linkedScope = { ...scope, projectWorkspaceId: workspace.projectWorkspaceId, projectLocationVersion: workspace.locationVersion! }
  const reviews = projectReviews(index, join(root, '.snapshots'), () => false)
  const ctx = { scope: linkedScope, runId: 'act-on-comment', signal: new AbortController().signal } as RuntimeToolContext
  const origin = { ...selected[1], commentId: '1' }
  const draft = Buffer.from('初稿结论。'), manuscript = '答复.md'
  writeFileSync(join(root, manuscript), draft)
  await reviews.tool.execute({ path: manuscript, version: sha(draft), before: '初稿结论。', after: '样本口径已复核。', reason: '答复甲', origin }, ctx)
  writeFileSync(join(root, '附录.md'), draft)
  await reviews.tool.execute({ path: '附录.md', version: sha(draft), before: '初稿结论。', after: '附录增加界定。', reason: '补充同一条意见', origin }, ctx)
  const [item, extra] = index.getWorkspace('local', workspace.projectWorkspaceId).reviewItems!
  await reviews.decide(linkedScope, { action: 'accept', id: item!.id, revision: item!.revision })
  await reviews.decide(linkedScope, { action: 'reject', id: extra!.id, revision: extra!.revision })
  expect(await reviews.progress.execute(origin, ctx)).toMatchObject({ origin: { author: '甲', text: '核对样本口径' },
    edits: [{ path: manuscript, status: 'accepted', verification: 'current-version' }, { path: '附录.md', status: 'rejected' }] })
  expect(readFileSync(join(root, '附录.md'))).toEqual(draft)
  writeFileSync(join(root, manuscript), '人工补充。')
  expect(await reviews.progress.execute(origin, ctx)).toMatchObject({ edits: [{ verification: 'needs-review' }, { status: 'rejected' }] })
  writeFileSync(join(root, names[1]!), content[0]!)
  await expect(run({ ...args, output: '新的清单.md' })).rejects.toThrow('version changed')
})
