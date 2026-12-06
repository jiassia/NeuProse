import { mkdtempSync, readFileSync, writeFileSync, copyFileSync, constants } from 'node:fs'
import { tmpdir } from 'node:os'
import { basename, join, resolve } from 'node:path'
import { expect, it } from 'vitest'
import { getSlideNotes, moveSlide, openPptx, savePptx, setSlideNotes } from '@neuprose/pptx-engine'
import { setSlideSourceExcerpts } from '@neuprose/pipelines/slides'
import { createHash } from 'node:crypto'
import { projectFolderTools } from '../src/main/project-folder-tools'
import type { RuntimeToolContext } from '../../../packages/agent-runtime/src/types'

it('creates independent audience versions from the exact saved manuscript-derived deck and detects stale source versions', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'neu-edition-'))
  const original = readFileSync(resolve(import.meta.dirname, '../../../docs/agent-ppt-implementation/samples/real-native-word-to-ppt-da35d547.pptx'))
  const sourcePath = join(dir, '汇报.pptx')
  writeFileSync(sourcePath, original)
  const tools = projectFolderTools({ directory: () => dir, liveSource: async () => undefined,
    stagePath: (_, name) => join(dir, name), commit: async input => {
      copyFileSync(String(input.source), String(input.destination), constants.COPYFILE_EXCL)
      return { savedPath: input.destination }
    } })
  const context = { scope: {}, signal: new AbortController().signal } as RuntimeToolContext
  const call = async (name: string, input: Record<string, unknown>) => tools.find(t => t.name === name)!.execute(input, context) as Promise<any>
  const inspect = (path: string) => call('folder_presentation_outline', { path })
  const from = await inspect('汇报.pptx')
  const testDeck = await openPptx(original), firstPage = testDeck.deck.slides[0]!
  const quote = '样本限制为本市。审核路径 C:/Users/PrivateAuthor/稿件，测试标记 synthetic-private-8791。'
  const diskVersion = 'disk:' + createHash('sha256').update(quote).digest('hex')
  firstPage.bodySuffix = setSlideSourceExcerpts(firstPage.bodySuffix, [{ document: '私有稿件.md', excerpt: quote,
    version: createHash('sha256').update(diskVersion).digest('hex') }])
  firstPage.structureDirty = true
  moveSlide(testDeck, 0, 1)
  writeFileSync(join(dir, '带凭据.pptx'), await savePptx(testDeck))
  writeFileSync(join(dir, '原材料.md'), quote)
  const input = { path: '带凭据.pptx', materials: [{ document: '私有稿件.md', path: '原材料.md' }] }
  const report = await call('folder_check_slide_sources', input)
  expect(report.pages[1].claims[0].status).toBe('current')
  writeFileSync(join(dir, '原材料.md'), '限制已改动。')
  expect((await call('folder_check_slide_sources', input)).pages[1].claims[0].status).toBe('needs-review')
  await call('folder_export_slide_sources', { path: input.path, version: report.version, output: '公开来源.md',
    publicSources: [{ document: '私有稿件.md', doi: '10.1234/example' }] })
  const manifest = readFileSync(join(dir, '公开来源.md'), 'utf8')
  expect(manifest).toContain('| 2 |')
  expect(manifest).toContain('<https://doi.org/10.1234/example>')
  expect(manifest).not.toMatch(/私有稿件|原材料|样本限制|PrivateAuthor|synthetic-private-8791/)
  expect(from.selected).toHaveLength(2)
  const short = { path: '汇报.pptx', version: from.version, selectedPages: [2], audience: '管理组', targetMinutes: 5, output: '五分钟.pptx' }
  const variant = await call('folder_create_presentation_variant', short)
  expect(basename(variant.savedPath)).toBe(short.output)
  const result = await inspect(short.output)
  expect(result).toMatchObject({ sourcePageCount: 1, derivedFrom: { sourcePath: short.path, sourceVersion: from.version,
    audience: short.audience, targetMinutes: 5, selectedPages: [2], sourcePageCount: 2 } })
  await call('folder_create_presentation_variant', { ...short, selectedPages: [1, 2], audience: '研究组', targetMinutes: 20, output: '完整稿.pptx' })
  expect((await inspect('完整稿.pptx')).derivedFrom.selectedPages).toEqual([1, 2])
  const old = await openPptx(original), out = await openPptx(readFileSync(variant.savedPath))
  const page = out.deck.slides[0]!, retained = old.deck.slides[1]!
  expect(page.originalXml).toBe(retained.originalXml)
  expect(getSlideNotes(out.archive, page.path)).toBe(getSlideNotes(old.archive, retained.path))
  expect(out.archive.has(old.deck.slides[0]!.path)).toBe(false)
  expect(page.elements.some(el => el.type === 'chart')).toBe(true)
  expect(readFileSync(sourcePath)).toEqual(original)
  expect(setSlideNotes(out, 0, '作者手工调整，仅限五分钟版本')).toBe(true)
  const editedVariant = Buffer.from(await savePptx(out))
  writeFileSync(variant.savedPath, editedVariant)
  await expect(call('folder_create_presentation_variant', short)).rejects.toThrow('Draft retained')
  writeFileSync(sourcePath, readFileSync(variant.savedPath))
  const [status] = (await call('folder_check_sources', { sources: [{ path: '汇报.pptx', version: from.version }] })).sources
  expect(status.status).toBe('needs-review')
  await expect(call('folder_create_presentation_variant', { ...short, output: '冲突.pptx' })).rejects.toThrow('version changed')
  expect(readFileSync(variant.savedPath)).toEqual(editedVariant)
  const reopened = await openPptx(readFileSync(variant.savedPath))
  expect(getSlideNotes(reopened.archive, reopened.deck.slides[0]!.path)).toContain('作者手工调整')
  const full = await openPptx(readFileSync(join(dir, '完整稿.pptx')))
  expect(full.deck.slides.map(slide => getSlideNotes(full.archive, slide.path)).join('')).not.toContain('作者手工调整')
})
