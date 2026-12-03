import { Readable } from 'node:stream'

import JSZip from 'jszip'

import {
  csvGridShape,
  csvRows,
  escapeXml,
  resolveImportDelimiter,
  worksheetXmlChunks,
  type CsvGridShape,
  type CsvImportOptions,
} from './csv-import'
import { DEFAULT_THEME_XML } from './xlsx-default-theme'
import { MINIMAL_STYLESHEET_XML } from './xlsx-default-styles'
import { validateSheetName } from './xlsx-sheets'

export async function csvToXlsxBuffer(
  csvText: string,
  sheetName = 'Sheet1',
  options?: CsvImportOptions,
): Promise<Buffer> {
  const delimiter = resolveImportDelimiter(csvText)
  const shape = csvGridShape(csvText, delimiter, options)
  if (shape.rows === 0) throw new Error('The CSV file has no data rows.')
  return xlsxBufferFromGrid(csvRows(csvText, delimiter), shape, sheetName, options)
}

export async function csvToXlsxBufferForOpen(
  csvText: string,
  sheetName = 'Sheet1',
  delimiter?: string,
  options?: CsvImportOptions,
): Promise<{ buffer: Buffer; empty: boolean }> {
  const resolved = delimiter ?? resolveImportDelimiter(csvText)
  const shape = csvGridShape(csvText, resolved, options)
  const buffer = await xlsxBufferFromGrid(csvRows(csvText, resolved), shape, sheetName, options)
  return { buffer, empty: shape.rows === 0 }
}

export async function sheetCsvToXlsxBuffer(
  csvText: string,
  sheetName = 'Sheet1',
  options?: CsvImportOptions,
): Promise<Buffer> {
  const shape = csvGridShape(csvText, ',', options)
  return xlsxBufferFromGrid(csvRows(csvText, ','), shape, sheetName, options)
}

export async function blankXlsxBuffer(sheetName = 'Sheet1'): Promise<Buffer> {
  const shape: CsvGridShape = { rows: 0, columns: 1 }
  return xlsxBufferFromGrid([], shape, sheetName)
}

async function xlsxBufferFromGrid(
  rows: Iterable<readonly string[]>,
  shape: CsvGridShape,
  sheetName: string,
  options?: CsvImportOptions,
): Promise<Buffer> {
  validateSheetName(sheetName)
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '</Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>',
  )
  zip.file(
    'xl/workbook.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      `<sheets><sheet name="${escapeXml(sheetName)}" sheetId="1" r:id="rId1"/></sheets></workbook>`,
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>' +
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>',
  )
  zip.file('xl/theme/theme1.xml', DEFAULT_THEME_XML)
  zip.file('xl/styles.xml', MINIMAL_STYLESHEET_XML)
  zip.file('xl/worksheets/sheet1.xml', worksheetXmlStream(rows, shape, options))
  return zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',

    streamFiles: true,
  })
}

function worksheetXmlStream(
  rows: Iterable<readonly string[]>,
  shape: CsvGridShape,
  options?: CsvImportOptions,
): Readable {
  return Readable.from(
    (function* (): Generator<Buffer> {

      const chunks = worksheetXmlChunks(rows, shape, {
        onRow: (rowsWritten) => {
          options?.onProgress?.({
            phase: 'write',
            fraction: Math.min(rowsWritten / Math.max(shape.rows, 1), 1),
          })
        },
      })
      for (const chunk of chunks) {
        options?.signal?.throwIfAborted()
        yield Buffer.from(chunk, 'utf8')
      }
    })(),
  )
}
