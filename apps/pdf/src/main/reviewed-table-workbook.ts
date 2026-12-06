import { randomUUID } from 'node:crypto'
import { link, lstat, open, readFile, realpath, rename, unlink } from 'node:fs/promises'
import { basename, dirname, extname, join } from 'node:path'
import { blankXlsxBuffer } from '../../../../packages/xlsx-gateway/src/gateway/csv-import-xlsx'
import { applyCellEditsToXlsx, createBufferEntrySource, type CellEdit } from '../../../../packages/xlsx-gateway/src/gateway/xlsx-gateway'
import { parseSheetElements } from '../../../../packages/xlsx-gateway/src/gateway/xlsx-sheets'
import { reserveNativeDocumentSave } from '../../../../packages/electron-utils/src/agent-native-save-main'

type Value = string | number | null

export async function exportReviewedWorksheet(path: string, rows: Value[][], isOpen?: (path: string) => boolean) {
  if (extname(path).toLowerCase() !== '.xlsx') throw new Error('Select an .xlsx workbook.')
  const width = Array.isArray(rows) && Array.isArray(rows[0]) ? rows[0].length : 0
  if (!width || width > 20 || rows.length > 50 || !rows.every(row => Array.isArray(row) && row.length === width &&
    row.every(value => value === null || Number.isFinite(value) || (typeof value === 'string' && value.length <= 32767)))) {
    throw new Error('Invalid reviewed table.')
  }
  const target = join(await realpath(dirname(path)), basename(path))
  const guard = () => { if (isOpen?.(target)) throw new Error('Save and close the destination workbook before adding a worksheet.') }
  guard()
  const release = reserveNativeDocumentSave(target, 'pdf-table:' + randomUUID())
  try {
    const info = await lstat(target).catch((error: NodeJS.ErrnoException) => {
      if (error.code !== 'ENOENT') throw error
      return null
    })
    if (info && (!info.isFile() || info.size > 64 * 1024 * 1024)) throw new Error('Select a regular workbook of up to 64 MB.')
    const original = info ? await readFile(target) : undefined
    const source = original ?? await blankXlsxBuffer('PDF')
    const pkg = await createBufferEntrySource(source)
    const xml = await pkg.readText('xl/workbook.xml')
    if (/<workbookProtection\b[^>]*\blockStructure\s*=\s*["'](?:1|true)["']/i.test(xml) ||
        (await pkg.paths()).some(part => part.toLowerCase().startsWith('_xmlsignatures/'))) {
      throw new Error('Choose a new workbook to preserve its signature or structure protection.')
    }
    const names = parseSheetElements(xml).map(sheet => sheet.name)
    const taken = new Set(names.map(name => name.toLowerCase()))
    let sheetName = 'PDF'
    for (let n = 2; original && taken.has(sheetName.toLowerCase()); n++) sheetName = 'PDF ' + n
    const edits: CellEdit[] = []
    rows.forEach((row, r) => row.forEach((value, c) => {
      if (value !== null && value !== '') edits.push({ sheetName, row: r, column: c, writeValue: true, cell: { value } })
    }))
    const plan = original ? { additions: [{ name: sheetName }], renames: [], removals: [], order: [...names, sheetName] } : undefined
    const { buffer } = await applyCellEditsToXlsx(source, edits, [], [], plan)
    const temp = join(dirname(target), '.' + randomUUID() + '.tmp')
    const handle = await open(temp, 'wx', info?.mode ?? 0o600)
    try {
      try { await handle.writeFile(buffer); await handle.sync() } finally { await handle.close() }
      if (original) {
        if (!(await readFile(target)).equals(original)) throw new Error('The destination workbook changed. Review it before retrying.')
        guard()
        await rename(temp, target)
      } else {
        guard()
        await link(temp, target)
      }
    } finally { await unlink(temp).catch((error: NodeJS.ErrnoException) => { if (error.code !== 'ENOENT') throw error }) }
    return sheetName
  } finally { release() }
}
