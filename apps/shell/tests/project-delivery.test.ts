import { createHash } from 'node:crypto'
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { PDFDocument } from 'pdf-lib'
import { buildMacroFixture } from '../../sheets/tests/fixture-builder'
import { applyCellEditsToXlsx, readBasicWorkbook } from '@neuprose/xlsx-gateway/gateway/xlsx-gateway'
import JSZip from 'jszip'
import { afterEach, expect, it } from 'vitest'
import type { ResolvedScope, RuntimeToolContext } from '../../../packages/agent-runtime/src/types'
import { createAccessPolicy } from '../src/main/agent-access-policy'
import { createFileBroker } from '../src/main/agent-file-broker'
import { prepareProjectDelivery } from '../src/main/project-delivery'
import { homeDelivery } from '../src/main/home-delivery'
import { projectFolderTools } from '../src/main/project-folder-tools'

const directories: string[] = []
afterEach(() => { for (const directory of directories.splice(0)) rmSync(directory, { recursive: true, force: true }) })
function workspace() {
  const dir = mkdtempSync(join(tmpdir(), 'neu-delivery-'))
  directories.push(dir)
  const root = join(dir, 'project'), stage = join(dir, 'task')
  for (const path of [root, stage, join(root, '材料'), join(root, '交付')]) mkdirSync(path)
  const scope = { accountScope: 'local', documentId: 'd', workspaceId: 'w', conversationId: 'c', documentKind: 'docs', segmentId: 's' } as ResolvedScope
  const broker = createFileBroker({ snapshotRoot: join(dir, 'history'), projectDirectory: () => root, workspaceFor: () => stage,
    policyFor: () => createAccessPolicy({ workspace: () => stage, authorizedRoots: () => [root] }), isAborted: () => false })
  const tool = projectFolderTools({ directory: () => root, liveSource: async () => undefined, stagePath: broker.workspaceTarget,
    commit: broker.tools(scope).find(tool => tool.name === 'files_commit')!.execute }).find(tool => tool.name === 'folder_create_delivery')!
  const run = (input: Record<string, unknown>, signal = new AbortController().signal) =>
    tool.execute(input, { scope, signal } as RuntimeToolContext) as Promise<Record<string, any>>
  return { root, run }
}
const sha = (bytes: Buffer | Uint8Array) => 'disk:' + createHash('sha256').update(bytes).digest('hex')

it('creates a selected-only ZIP using the real file broker and reopens every archived byte', async () => {
  const { root, run } = workspace()
  const pdf = await PDFDocument.create()
  pdf.addPage()
  pdf.addPage()
  const source = await pdf.save()
  writeFileSync(join(root, '材料', '依据.pdf'), source)
  writeFileSync(join(root, '草稿.txt'), 'unselected draft')
  const chosen = ['正文.docx', '材料/结果.xlsx', '材料/汇报.pptx', '说明.md']
  const original = [readFileSync('build/shell-new/blank.docx'), readFileSync('build/shell-new/blank.xlsx'),
    readFileSync('build/shell-new/blank.pptx'), Buffer.from('\uFEFF# 说明\r\n')]
  chosen.forEach((name, index) => writeFileSync(join(root, name), original[index]!))
  const references = [{ path: '材料/依据.pdf', page: 2, version: sha(source) }]
  const preview = await run({ mode: 'preview', files: chosen.map(path => ({ path })), references })
  expect(preview).toMatchObject({ status: 'ready', manifest: { references: [{ path: '材料/依据.pdf', pages: 2, page: 2 }] } })
  const files = chosen.map((path, idx) => ({ path, version: preview.manifest.files[idx].version }))
  const request = { mode: 'create', output: '交付/成稿.zip', files, references }
  const output = join(root, '交付', '成稿.zip')
  expect(existsSync(output)).toBe(false)
  expect(await run(request)).toMatchObject({ status: 'saved', savedPath: output })
  const shipped = readFileSync(output)
  const zip = await JSZip.loadAsync(shipped, { checkCRC32: true })
  expect(Object.keys(zip.files).sort()).toEqual([...chosen, 'MANIFEST.json'].sort())
  for (const [index, name] of chosen.entries()) expect(await zip.file(name)!.async('nodebuffer')).toEqual(original[index])
  const manifest = JSON.parse(await zip.file('MANIFEST.json')!.async('string'))
  expect(manifest.files.map((file: { version: string }) => file.version)).toEqual(original.map(sha))
  expect(manifest.files[0].pendingWordThreads).toBe(0)
  await expect(run(request)).rejects.toThrow(/exists/i)
  expect(readFileSync(output)).toEqual(shipped)
})

it('reports a changed file, invalid original page, missing file and broken format without publishing', async () => {
  const { root, run } = workspace()
  const before = Buffer.from('first')
  writeFileSync(join(root, '稿.md'), before)
  const pdf = await PDFDocument.create()
  pdf.addPage()
  const source = await pdf.save()
  writeFileSync(join(root, '材料.pdf'), source)
  writeFileSync(join(root, '稿.md'), 'edited')
  writeFileSync(join(root, '坏.docx'), 'invalid')
  const files = [{ path: '稿.md', version: sha(before) }, { path: '不存在.md', version: sha(before) },
    { path: '坏.docx', version: sha(Buffer.from('invalid')) }]
  const result = await run({ mode: 'create', output: '成稿.zip', files, references: [{ path: '材料.pdf', version: sha(source), page: 2 }] })
  expect(result.issues.map((issue: { check: string }) => issue.check)).toEqual(['changed-version', 'unavailable', 'cannot-reopen', 'invalid-reference-page'])
  expect(existsSync(join(root, '成稿.zip'))).toBe(false)
  await expect(run({ mode: 'create', output: '成稿.zip', files: [{ path: '稿.md' }] })).rejects.toThrow('version')
  await expect(run({ mode: 'preview', files: [{ path: '../outside.md' }] })).rejects.toThrow('path')
  await expect(run({ mode: 'preview', files: [{ path: '稿.md' }] }, AbortSignal.abort())).rejects.toThrow('cancelled')
})

it('reads saved Word thread status, distinguishing resolved threads from pending replies', async () => {
  const { root, run } = workspace()
  const zip = await JSZip.loadAsync(readFileSync('build/shell-new/blank.docx'))
  zip.file('word/comments.xml', '<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">' +
    ['AABB0001', 'AABB0002', 'AABB0003'].map((id, i) => '<w:comment w:id="' + i + '" w:author="Editor"><w:p w14:paraId="' + id + '"><w:r><w:t>Review</w:t></w:r></w:p></w:comment>').join('') + '</w:comments>')
  zip.file('word/commentsExtended.xml', '<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:commentEx w15:paraId="AABB0001" w15:done="1"/><w15:commentEx w15:paraId="AABB0003" w15:paraIdParent="AABB0002"/></w15:commentsEx>')
  const bytes = await zip.generateAsync({ type: 'nodebuffer' })
  writeFileSync(join(root, '意见.docx'), bytes)
  const files = [{ path: '意见.docx', version: sha(bytes) }]
  const result = await run({ mode: 'create', output: 'final.zip', files, requireResolvedWordComments: true })
  expect(result).toMatchObject({ status: 'needs-review', manifest: { files: [{ pendingWordThreads: 1 }] }, issues: [{ check: 'unresolved-word-comments' }] })
  expect(existsSync(join(root, 'final.zip'))).toBe(false)
})

it('pins the local Home preview and preserves an existing package across retries', async () => {
  const { root } = workspace()
  const isRoot = (path: string) => path === root
  const signal = new AbortController().signal
  writeFileSync(join(root, '最终稿.md'), 'version one')
  const preview = await homeDelivery({ mode: 'preview', root, files: [{ path: '最终稿.md' }] }, isRoot, signal)
  const files = preview.files.map(({ path, version }) => ({ path, version }))
  const create = { root, mode: 'create' as const, output: '交付/最终稿.zip', files, rootVersion: preview.rootVersion }
  await expect(homeDelivery({ ...create, rootVersion: 'old' }, isRoot, signal)).rejects.toThrow('workspace changed')
  await expect(homeDelivery({ ...create, output: '../outside.zip' }, isRoot, signal)).rejects.toThrow('within the workspace')
  const result = await homeDelivery(create, isRoot, signal)
  expect(result.savedPath).toBe(join(root, '交付', '最终稿.zip'))
  const initial = readFileSync(result.savedPath!)
  await expect(homeDelivery(create, isRoot, signal)).rejects.toThrow(/EEXIST|exists/)
  expect(readFileSync(result.savedPath!)).toEqual(initial)
  writeFileSync(join(root, '最终稿.md'), 'version two')
  expect(await homeDelivery({ ...create, output: 'later.zip' }, isRoot, signal)).toMatchObject({ status: 'needs-review' })
  expect(existsSync(join(root, 'later.zip'))).toBe(false)
})

it('withholds a workbook whose second listed sheet has no data and rejects conflicting archive paths', async () => {
  const { root, run } = workspace()
  const zip = await JSZip.loadAsync(readFileSync('build/shell-new/blank.xlsx'))
  const workbook = await zip.file('xl/workbook.xml')!.async('string')
  zip.file('xl/workbook.xml', workbook.replace('</sheets>', '<sheet name="Missing" sheetId="42" r:id="rMissing"/></sheets>'))
  writeFileSync(join(root, 'partial.xlsx'), await zip.generateAsync({ type: 'nodebuffer' }))
  const preview = await run({ mode: 'preview', files: [{ path: 'partial.xlsx' }] })
  expect(preview).toMatchObject({ status: 'needs-review', issues: [{ path: 'partial.xlsx', check: 'cannot-reopen' }] })
  const select = (paths: string[]) => prepareProjectDelivery({ mode: 'preview', files: paths.map(path => ({ path })) },
    async path => ({ path, bytes: Buffer.from('ok') }), new AbortController().signal)
  await expect(select(['A.md', 'a.MD/figure.md'])).rejects.toThrow('Conflicting file and directory')
  await expect(select(['a.md/figure.md', 'A.MD'])).rejects.toThrow('Duplicate or reserved')
  await expect(select(['MANIFEST.json/file.md'])).rejects.toThrow('file and directory')
})

it('ships an edited macro-enabled workbook byte-for-byte, including its VBA and package relationships', async () => {
  const { root, run } = workspace()
  const original = await buildMacroFixture()
  const edited = await applyCellEditsToXlsx(original, [{ sheetName: 'Sheet1', row: 0, column: 0,
    writeValue: true, cell: { value: 'Final' } }])
  writeFileSync(join(root, 'final.xlsm'), edited.buffer)
  const originalZip = await JSZip.loadAsync(original)
  const receipt = await run({ mode: 'create', output: 'result.zip', files: [{ path: 'final.xlsm', version: sha(edited.buffer) }] })
  expect(receipt.manifest.files).toMatchObject([{ format: 'xlsm', sheets: ['Sheet1'], vbaProject: true }])
  const delivery = await JSZip.loadAsync(readFileSync(receipt.savedPath))
  const bytes = await delivery.file('final.xlsm')!.async('nodebuffer')
  const workbook = await readBasicWorkbook(bytes)
  expect(workbook.snapshot.sheets[0]?.cells.A1?.value).toBe('Final')
  const reopened = await JSZip.loadAsync(bytes)
  for (const path of ['xl/vbaProject.bin', 'xl/_rels/workbook.xml.rels', '[Content_Types].xml'])
    expect(await reopened.file(path)!.async('nodebuffer')).toEqual(await originalZip.file(path)!.async('nodebuffer'))
})
