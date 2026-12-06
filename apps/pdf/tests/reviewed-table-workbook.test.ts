import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { afterEach, beforeEach, expect, it } from 'vitest'
import { exportReviewedWorksheet } from '../src/main/reviewed-table-workbook'

let root: string
beforeEach(async () => { root = await mkdtemp(join(tmpdir(), 'neuprose-pdf-reviewed-table-')) })
afterEach(async () => { await rm(root, { recursive: true, force: true }) })

it('preserves original worksheet bytes and writes reviewed numbers, text and blanks as separate cell types', async () => {
  const path = join(root, 'destination.xlsx')
  expect(await exportReviewedWorksheet(path, [['=1+1', -1234.5, null, 0.25]])).toBe('PDF')
  const first = await JSZip.loadAsync(await readFile(path))
  const xml = await first.file('xl/worksheets/sheet1.xml')!.async('string')
  expect(xml).toContain('=1+1')
  expect(xml).not.toContain('<f>')
  expect(xml).not.toContain('r="C1"')
  expect(xml).toContain('<v>-1234.5</v>')
  expect(xml).toContain('<v>0.25</v>')
  expect(await exportReviewedWorksheet(path, [['next']])).toBe('PDF 2')
  const appended = await JSZip.loadAsync(await readFile(path))
  expect(await appended.file('xl/worksheets/sheet1.xml')!.async('string')).toBe(xml)
  expect(await appended.file('xl/worksheets/sheet2.xml')!.async('string')).toContain('next')
  expect(await readdir(root)).toEqual(['destination.xlsx'])
})

it('leaves an open, malformed or structure-protected workbook intact', async () => {
  const path = join(root, 'existing.xlsx')
  await writeFile(path, 'broken')
  await expect(exportReviewedWorksheet(path, [['value']], () => true)).rejects.toThrow(/close/i)
  await expect(exportReviewedWorksheet(path, [['value']])).rejects.toThrow()
  expect(await readFile(path, 'utf8')).toBe('broken')
  const protectedPath = join(root, 'protected.xlsx')
  await exportReviewedWorksheet(protectedPath, [['original']])
  const zip = await JSZip.loadAsync(await readFile(protectedPath))
  const workbook = await zip.file('xl/workbook.xml')!.async('string')
  zip.file('xl/workbook.xml', workbook.replace('<sheets>', '<workbookProtection lockStructure="1"/><sheets>'))
  const original = await zip.generateAsync({ type: 'nodebuffer' })
  await writeFile(protectedPath, original)
  await expect(exportReviewedWorksheet(protectedPath, [['new']])).rejects.toThrow(/protection/)
  expect(await readFile(protectedPath)).toEqual(original)
})
