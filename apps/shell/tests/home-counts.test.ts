import { afterEach, describe, expect, it } from 'vitest'
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { createI18n, LANGS, type Lang } from '@neuprose/i18n'
import { normalizeRecentQuery, pageRecentPaths } from '../src/main/recent-files'
import { fileCountLabel, visiblePageCount } from '../src/renderer/src/counts'
import { strings } from '../src/renderer/src/strings'

const tempDirs: string[] = []

afterEach(() => {
  for (const dir of tempDirs.splice(0)) rmSync(dir, { recursive: true, force: true })
})

describe('home visible counts', () => {
  it('uses the filtered total for the sidebar count', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'shell-counts-'))
    tempDirs.push(dir)
    const docPath = join(dir, 'notes.docx')
    const slidePath = join(dir, 'deck.pptx')
    writeFileSync(docPath, 'doc')
    writeFileSync(slidePath, 'slide')

    const page = await pageRecentPaths(
      [docPath, slidePath],
      { ext: 'docx', offset: 0, limit: 50 },
      new Set(),
    )

    expect(page.totalAll).toBe(2)
    expect(page.total).toBe(1)
    expect(page.entries.map((entry) => entry.path)).toEqual([docPath])
    expect(visiblePageCount(page)).toBe(1)
  })

  it('stats only the returned page, not the whole list (missing files outside the page stay unstat-ted)', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'shell-counts-'))
    tempDirs.push(dir)

    const real = join(dir, 'real.docx')
    writeFileSync(real, 'x')
    const paths = [real, ...Array.from({ length: 300 }, (_, i) => join(dir, `gone-${i}.docx`))]
    const page = await pageRecentPaths(paths, { offset: 0, limit: 1 }, new Set())

    expect(page.total).toBe(301)
    expect(page.totalAll).toBe(301)
    expect(page.entries).toHaveLength(1)
    expect(page.entries[0]!.path).toBe(real)
    expect(page.entries[0]!.missing).toBeFalsy()

    const tail = await pageRecentPaths(paths, { offset: 300, limit: 1 }, new Set())
    expect(tail.entries[0]!.missing).toBe(true)
  })

  it('counts .xlsm under the sheets (xlsx) filter', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'shell-counts-'))
    tempDirs.push(dir)
    const bookPath = join(dir, 'book.xlsx')
    const macroPath = join(dir, 'macro.xlsm')
    const docPath = join(dir, 'notes.docx')
    writeFileSync(bookPath, 'sheet')
    writeFileSync(macroPath, 'sheet')
    writeFileSync(docPath, 'doc')

    const page = await pageRecentPaths(
      [bookPath, macroPath, docPath],
      { ext: 'xlsx', offset: 0, limit: 50 },
      new Set(),
    )

    expect(page.total).toBe(2)
    expect(page.entries.map((entry) => entry.path)).toEqual([bookPath, macroPath])
  })

  it('counts legacy .xls under the sheets (xlsx) filter', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'shell-counts-'))
    tempDirs.push(dir)
    const bookPath = join(dir, 'book.xlsx')
    const legacyPath = join(dir, 'legacy.xls')
    const docPath = join(dir, 'notes.docx')
    writeFileSync(bookPath, 'sheet')
    writeFileSync(legacyPath, 'sheet')
    writeFileSync(docPath, 'doc')

    const page = await pageRecentPaths(
      [bookPath, legacyPath, docPath],
      { ext: 'xlsx', offset: 0, limit: 50 },
      new Set(),
    )

    expect(page.total).toBe(2)
    expect(page.entries.map((entry) => entry.path)).toEqual([bookPath, legacyPath])
  })

  it('keeps unavailable paths listed at their position, flagged missing (r158)', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'shell-counts-'))
    tempDirs.push(dir)
    const existingPath = join(dir, 'existing.xlsx')
    const missingPath = join(dir, 'missing.xlsx')
    writeFileSync(existingPath, 'sheet')

    const page = await pageRecentPaths([missingPath, existingPath], {}, new Set())

    expect(page.total).toBe(2)
    expect(page.totalAll).toBe(2)
    expect(page.entries.map((entry) => [entry.path, entry.missing === true])).toEqual([
      [missingPath, true],
      [existingPath, false],
    ])
    expect(page.entries[0].mtimeMs).toBe(0)
    expect(page.entries[0].ext).toBe('xlsx')
  })
})

describe('recent query ext normalization', () => {
  it('trims whitespace, strips leading dots, and lowercases the filter', () => {
    expect(normalizeRecentQuery({ ext: '.XLSX' }).ext).toBe('xlsx')
    expect(normalizeRecentQuery({ ext: ' xlsx ' }).ext).toBe('xlsx')
    expect(normalizeRecentQuery({ ext: '...md' }).ext).toBe('md')
    expect(normalizeRecentQuery({ ext: '...' }).ext).toBeUndefined()
    expect(normalizeRecentQuery({ ext: '' }).ext).toBeUndefined()
    expect(normalizeRecentQuery({}).ext).toBeUndefined()
  })

  it('applies the normalized filter to the page', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'shell-counts-'))
    tempDirs.push(dir)
    const bookPath = join(dir, 'book.xlsx')
    writeFileSync(bookPath, 'sheet')

    const page = await pageRecentPaths([bookPath], { ext: '.XLSX', limit: 50 }, new Set())
    expect(page.total).toBe(1)
    expect(page.entries.map((entry) => entry.path)).toEqual([bookPath])
  })

  it('coerces string offset and limit from the IPC boundary instead of paging from one', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'shell-counts-'))
    tempDirs.push(dir)
    const paths = [0, 1, 2, 3].map((i) => {
      const p = join(dir, `n${i}.md`)
      writeFileSync(p, 'note')
      return p
    })

    const page = await pageRecentPaths(paths, { offset: '2', limit: '2' } as never, new Set())
    expect(page.entries.map((e) => e.path)).toEqual([paths[2], paths[3]])
    expect(page.total).toBe(4)
    expect(normalizeRecentQuery({ offset: '10' }).offset).toBe(10)
    expect(normalizeRecentQuery({ limit: '5' }).limit).toBe(5)

    expect(normalizeRecentQuery({ offset: 'abc' }).offset).toBe(0)
  })

  it('shares the sheets/markdown families with the starred view (same helper)', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'shell-counts-'))
    tempDirs.push(dir)
    const markdownPath = join(dir, 'notes.markdown')
    const mdPath = join(dir, 'notes.md')
    const legacyPath = join(dir, 'legacy.xls')
    writeFileSync(markdownPath, 'md')
    writeFileSync(mdPath, 'md')
    writeFileSync(legacyPath, 'sheet')

    expect(
      (await pageRecentPaths([markdownPath, legacyPath], { ext: 'md', limit: 50 }, new Set())).total,
    ).toBe(1)
    expect(
      (await pageRecentPaths([markdownPath, legacyPath], { ext: 'xlsx', limit: 50 }, new Set())).total,
    ).toBe(1)
    expect((await pageRecentPaths([mdPath], { ext: 'markdown', limit: 50 }, new Set())).total).toBe(
      0,
    )
  })
})

describe('count labels', () => {
  const translate = createI18n(strings)
  const label = (lang: Lang, n: number) =>
    fileCountLabel(n, lang, (key, params) => translate(lang, key, params))

  it('uses singular and plural file labels', () => {
    expect(label('en', 1)).toBe('1 file')
    expect(label('en', 2)).toBe('2 files')
    expect(label('en', 0)).toBe('0 files')
  })

  it('formats Chinese file counts', () => {
    expect(label('zh', 1)).toBe('1 个文件')
    expect(label('zh-TW', 2)).toBe('2 個檔案')
  })

  it('falls back to the one/other pair in every locale', () => {
    for (const lang of LANGS) {
      for (const n of [0, 1, 2, 5, 11, 21, 100]) expect(label(lang, n)).not.toContain('{n}')
    }
  })
})
