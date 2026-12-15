import { createHash } from 'node:crypto'
import { realpathSync } from 'node:fs'
import { extname, isAbsolute, relative } from 'node:path'
import { formatAddress, parseAddress } from '@neuprose/xlsx-gateway/domain/cell-address'
import type { CellState } from '@neuprose/xlsx-gateway/domain/workbook.types'
import { decodeCsvBuffer, parseCsv } from '@neuprose/xlsx-gateway/gateway/csv-import'
import { readBasicWorkbook } from '@neuprose/xlsx-gateway/gateway/xlsx-gateway'
import type { ResearchLocation, SceneDataset, SlideSourceExcerpt } from '@neuprose/pipelines/slides'
import { readSavedProjectFile } from '../../../apps/shell/src/main/project-saved-file'
import {
  readResearchDataset,
  readResearchTableGrid,
} from '../../../apps/shell/src/main/research-table'
import { inspectResearchWord } from '../../../apps/shell/src/main/research-word-source'
import type { PaperRegion } from '../../pdf2docx/src/paper-region'
import { readResearchLocation } from '../../pipelines/src/slides/slide-evidence'
import {
  inspectSourceImage,
  type SourceImageMetadata,
} from '../../pipelines/src/slides/source-image-metadata'
import { readResearchPdf } from './research-pdf'
import { sanitizeXmlChars } from '../../pptx-engine/src/xml-utils'

export interface ResearchInput {
  /** Canonical path whose read scope was checked by the CLI input collector. */
  path: string
  /** Project-relative path or stable logical filename to publish as evidence. */
  file: string
  role: 'author' | 'reference'
}
export type ResearchPassage = SlideSourceExcerpt & { research: ResearchLocation; heading?: string }
export interface ResearchImage extends SourceImageMetadata {
  research: ResearchLocation
  bytes: Uint8Array
  sha256: string
  caption?: string
  pageIndex?: number
  normalizedBBox?: PaperRegion['normalizedBBox']
  dpi?: number
}
export interface ResearchEvidence {
  input: ResearchInput
  sourceSha256: string
  passages: ResearchPassage[]
  images: ResearchImage[]
  equations: { research: ResearchLocation; omml: string }[]
  datasets: { research: ResearchLocation; data: SceneDataset }[]
  tables: { research: ResearchLocation; headers: string[]; rows: string[][]; caption?: string }[]
  warnings: string[]
}

const MAX_PASSAGES = 120
const MAX_EXCERPT = 800
const MAX_IMAGE_BYTES = 30 * 1024 * 1024
const MAX_IMAGE_PIXELS = 40_000_000
const MAX_TABLE_ROWS = 60
const MAX_TABLE_COLUMNS = 13
const digest = (bytes: Uint8Array | string) => createHash('sha256').update(bytes).digest('hex')
export const normalizeResearchText = (text: string) =>
  sanitizeXmlChars(text).replace(/\s+/g, ' ').trim()
const shortText = (text: string, size: number) =>
  sanitizeXmlChars(normalizeResearchText(text).slice(0, size))
const issue = (error: unknown) => (error instanceof Error ? error.message : String(error))

function locate(source: ResearchEvidence, anchor: string, label?: string): ResearchLocation {
  const research = readResearchLocation({
    sourcePath: source.input.file,
    sha256: source.sourceSha256,
    anchor,
    ...(label ? { label: shortText(label, 128) } : {}),
  })
  if (!research) throw new Error(`Unpublishable source locator ${source.input.file} (${anchor})`)
  return research
}

function addPassage(source: ResearchEvidence, anchor: string, text: string, heading?: string) {
  let excerpt = normalizeResearchText(text)
  if (!excerpt || source.passages.length >= MAX_PASSAGES) return
  if (excerpt.length > MAX_EXCERPT) {
    excerpt = shortText(excerpt, MAX_EXCERPT)
      .replace(/[A-Za-z0-9]+$/, '')
      .trimEnd()
    if (!excerpt) return
  }
  const research = locate(source, anchor, heading)
  source.passages.push({
    document: source.input.file.split('/').at(-1)!.slice(0, 255),
    research,
    excerpt,
    ...(heading ? { heading: shortText(heading, 128) } : {}),
  })
}

function addImage(
  source: ResearchEvidence,
  research: ResearchLocation,
  bytes: Uint8Array,
  caption?: string,
  crop?: Pick<ResearchImage, 'pageIndex' | 'normalizedBBox' | 'dpi'>,
) {
  try {
    const info = inspectSourceImage(bytes)
    if (bytes.length > MAX_IMAGE_BYTES || info.width * info.height > MAX_IMAGE_PIXELS)
      throw new Error('image exceeds the native source budget')
    source.images.push({
      ...info,
      research,
      bytes,
      sha256: digest(bytes),
      ...(caption ? { caption: normalizeResearchText(caption) } : {}),
      ...crop,
    })
  } catch (error) {
    source.warnings.push(`${research.anchor}: ${issue(error)}`)
  }
}

type CellReader = (row: number, column: number) => CellState | undefined
function leadingTable(cell: CellReader, firstRow: number, firstColumn: number) {
  const start = cell(firstRow, firstColumn)?.value
  if (start !== null && start !== undefined && typeof start !== 'string') return
  // The category header can be empty in the workbook backing a native chart.
  let width = 1
  for (; width <= MAX_TABLE_COLUMNS; width++) {
    const header = cell(firstRow, firstColumn + width)?.value
    if (typeof header !== 'string' || !header.trim()) break
  }
  if (width < 2 || width > MAX_TABLE_COLUMNS) return
  let height = 1
  for (; height <= 1001; height++) {
    const occupied = Array.from({ length: width }, (_, c) =>
      cell(firstRow + height, firstColumn + c),
    ).some(
      (item) =>
        item?.formula || (item?.value !== null && item?.value !== undefined && item.value !== ''),
    )
    if (!occupied) break
  }
  if (height < 2 || height > 1001) return
  return {
    range: `${formatAddress(firstRow, firstColumn)}:${formatAddress(firstRow + height - 1, firstColumn + width - 1)}`,
    category: start ?? '',
  }
}

function withCategoryColumn(headerStart: number, dataStart: number) {
  return dataStart >= 0 && dataStart === headerStart - 1 ? dataStart : headerStart
}

async function workbookMaterial(
  bytes: Buffer,
  file: string,
  warnings: string[],
  includeTextGrids = false,
) {
  const isCsv = /\.csv$/i.test(file)
  const detected: { sheet?: string; range: string; category: string }[] = []
  const datasets: ({ category: string } & Awaited<ReturnType<typeof readResearchDataset>>)[] = []
  const textGrids: Awaited<ReturnType<typeof readResearchTableGrid>>[] = []
  if (isCsv) {
    if (bytes.length > 8 * 1024 * 1024) {
      warnings.push('CSV exceeds the 8 MiB data budget.')
      return { datasets, textGrids }
    }
    const rows = parseCsv(decodeCsvBuffer(bytes))
    const firstRow = rows.findIndex((row) => row.some((value) => value.trim()))
    const firstColumn = withCategoryColumn(
      rows[firstRow]?.findIndex((value) => value.trim()) ?? -1,
      rows[firstRow + 1]?.findIndex((value) => value.trim()) ?? -1,
    )
    const range =
      firstRow >= 0 && firstColumn >= 0
        ? leadingTable((r, c) => ({ value: rows[r]?.[c] ?? null }), firstRow, firstColumn)
        : undefined
    if (range) detected.push(range)
  } else {
    const { snapshot } = await readBasicWorkbook(bytes)
    for (const sheet of snapshot.sheets) {
      const occupied = Object.entries(sheet.cells).flatMap(([address, cell]) =>
        cell.formula || (cell.value !== null && cell.value !== '') ? [parseAddress(address)] : [],
      )
      const first = occupied.reduce<(typeof occupied)[number] | undefined>(
        (head, item) =>
          !head || item.row < head.row || (item.row === head.row && item.column < head.column)
            ? item
            : head,
        undefined,
      )
      const firstDataColumn =
        first &&
        occupied.reduce(
          (min, item) => (item.row === first.row + 1 ? Math.min(min, item.column) : min),
          Infinity,
        )
      const range = first
        ? leadingTable(
            (r, c) => sheet.cells[formatAddress(r, c)],
            first.row,
            withCategoryColumn(first.column, firstDataColumn ?? -1),
          )
        : undefined
      if (range) detected.push({ ...range, sheet: sheet.name })
    }
  }
  for (const item of detected) {
    try {
      datasets.push({
        ...(await readResearchDataset(bytes, file, item.range, item.sheet)),
        category: item.category,
      })
    } catch (error) {
      const locator = `${item.sheet ? `${item.sheet}!` : ''}${item.range}`
      warnings.push(`${locator}: ${issue(error)}`)
      if (includeTextGrids) {
        try {
          textGrids.push(await readResearchTableGrid(bytes, file, item.range, item.sheet))
        } catch (gridError) {
          if (issue(gridError) !== issue(error))
            warnings.push(`${locator} cannot be used as an editable grid: ${issue(gridError)}`)
        }
      }
    }
  }
  if (!detected.length)
    warnings.push('No unambiguous leading grid with a category and numeric series was found.')
  return { datasets, textGrids }
}

function addDataset(
  source: ResearchEvidence,
  research: ResearchLocation,
  data: SceneDataset,
  category: string,
  caption?: string,
) {
  if (
    [category, ...data.categories, ...data.series.map((series) => series.name)].some(
      (value) => sanitizeXmlChars(value) !== value,
    )
  ) {
    source.warnings.push(
      `${research.anchor}: data labels contain text that cannot be stored in Office XML.`,
    )
    return
  }
  source.datasets.push({ research, data })
  if (data.categories.length >= MAX_TABLE_ROWS) return
  const headers = [category, ...data.series.map((series) => series.name)]
  const rows = data.categories.map((name, row) => [
    name,
    ...data.series.map((series) => series.values[row]?.toString() ?? ''),
  ])
  source.tables.push({ research, headers, rows, ...(caption ? { caption } : {}) })
}

async function readWord(source: ResearchEvidence, bytes: Buffer) {
  const books: { bytes: Buffer; paragraph: number; chartIndex: number; caption?: string }[] = []
  const word = await inspectResearchWord(
    source.input.file,
    bytes,
    undefined,
    (workbook, location) => books.push({ bytes: workbook, ...location }),
  )
  source.warnings.push(...word.warnings)
  const sections = new Map(word.sections.map((section) => [section.paragraph, section.text]))
  let heading: string | undefined
  for (const entry of word.paragraphs) {
    heading = sections.get(entry.paragraph) ?? heading
    addPassage(source, `block: ${entry.paragraph}`, entry.text, heading)
  }
  for (const figure of word.figures) {
    if (figure.preview) {
      source.warnings.push(`OLE preview at block: ${figure.paragraph} is not the original object.`)
      continue
    }
    addImage(
      source,
      locate(source, `block: ${figure.paragraph}`, figure.caption),
      figure.data,
      figure.caption,
    )
  }
  for (const equation of word.equations)
    source.equations.push({
      research: locate(source, `block: ${equation.paragraph}`, equation.section || 'Equation'),
      omml: equation.omml,
    })
  for (const table of word.tables) {
    const [headers, ...rows] = table.rows
    if (
      table.nativeImportIssue ||
      !headers ||
      !rows.length ||
      table.rows.length > MAX_TABLE_ROWS ||
      headers.length > MAX_TABLE_COLUMNS
    ) {
      source.warnings.push(
        `Table at block: ${table.paragraph} could not be carried as an editable grid${table.nativeImportIssue ? `: ${table.nativeImportIssue}` : '.'}`,
      )
      continue
    }
    source.tables.push({
      research: locate(source, `block: ${table.paragraph}`, table.caption),
      headers,
      rows,
      ...(table.caption ? { caption: table.caption } : {}),
    })
  }
  for (const book of books) {
    const chart = word.charts.find(
      (item) => item.paragraph === book.paragraph && item.chartIndex === book.chartIndex,
    )?.chart
    const { datasets } = await workbookMaterial(
      book.bytes,
      source.input.file + '.xlsx',
      source.warnings,
    )
    // Display labels identify the referenced workbook grid. Values always come from saved cells.
    const matches = chart
      ? datasets.filter(
          ({ data }) =>
            data.categories.length === chart.categories.length &&
            data.categories.every((category, index) => category === chart.categories[index]) &&
            data.series.length === chart.series.length &&
            data.series.every((series, index) => series.name === chart.series[index]?.name),
        )
      : []
    if (matches.length !== 1) {
      source.warnings.push(
        `No unique verified worksheet grid for chart at block: ${book.paragraph}.`,
      )
      continue
    }
    const selected = matches[0]!
    const research = locate(
      source,
      `block: ${book.paragraph}`,
      `${book.caption ?? 'Embedded chart'} · ${selected.research.anchor}`,
    )
    addDataset(
      source,
      research,
      {
        ...selected.data,
        id: `dataset:${digest(JSON.stringify([source.sourceSha256, book.paragraph, book.chartIndex, selected.data.id])).slice(0, 40)}`,
      },
      selected.category,
      book.caption,
    )
  }
}

function readPlainText(source: ResearchEvidence, bytes: Buffer, tex: boolean) {
  const text = new TextDecoder('utf-8', { fatal: true }).decode(bytes)
  let heading: string | undefined
  let fence: string | undefined
  for (const [index, line] of text.split(/\r\n?|\n/).entries()) {
    if (!tex) {
      const marker = /^\s*(`{3,}|~{3,})/.exec(line)?.[1]
      if (marker) {
        if (!fence) fence = marker
        else if (marker[0] === fence[0] && marker.length >= fence.length) fence = undefined
        continue
      }
      if (fence) continue
    } else if (/^\s*%/.test(line)) continue
    const section = tex
      ? /^\s*\\(?:title|(?:sub){0,2}section)\*?\{([^{}]+)\}/.exec(line)?.[1]
      : /^\s*#{1,6}\s+(.+?)\s*#*\s*$/.exec(line)?.[1]
    heading = section ?? heading
    addPassage(source, `line: ${index + 1}`, line, heading)
  }
}

/** Read the exact authorized file versions. Unsupported material is described in provenance warnings. */
export async function extractResearchSources(
  inputs: readonly ResearchInput[],
): Promise<ResearchEvidence[]> {
  const result: ResearchEvidence[] = []
  for (const input of inputs) {
    const verify = () => {
      if (sanitizeXmlChars(input.file) !== input.file)
        throw new Error('Source filename contains characters that cannot be published')
      if (!isAbsolute(input.path) || relative(input.path, realpathSync.native(input.path)) !== '')
        throw new Error(`Source path changed after selection: ${input.file}`)
    }
    const bytes = await readSavedProjectFile(input.path, verify)
    const source: ResearchEvidence = {
      input,
      sourceSha256: digest(bytes),
      passages: [],
      images: [],
      equations: [],
      datasets: [],
      tables: [],
      warnings: [],
    }
    const extension = extname(input.path).toLowerCase()
    try {
      switch (extension) {
        case '.docx':
        case '.doc':
          await readWord(source, bytes)
          break
        case '.pdf': {
          const pdf = await readResearchPdf(bytes)
          source.warnings.push(...pdf.warnings)
          for (const figure of pdf.figures) {
            const page = `p. ${figure.pageIndex + 1}`
            addImage(source, locate(source, page, figure.label), figure.data, figure.caption, {
              pageIndex: figure.pageIndex,
              normalizedBBox: figure.normalizedBBox,
              dpi: figure.dpi,
            })
          }
          for (const page of pdf.pages) {
            if (page.truncated)
              source.warnings.push(`Selected a bounded excerpt on physical page ${page.page}.`)
            for (const paragraph of page.text.split(/\n\s*\n/).slice(0, 3))
              addPassage(
                source,
                `p. ${page.page}`,
                paragraph,
                page.page === 1 ? pdf.title : undefined,
              )
          }
          break
        }
        case '.xlsx':
        case '.csv': {
          const { datasets, textGrids } = await workbookMaterial(
            bytes,
            input.file,
            source.warnings,
            true,
          )
          for (const item of datasets) {
            const research = locate(source, item.research.anchor, item.research.label)
            addDataset(source, research, item.data, item.category)
          }
          for (const { research, headers, rows } of textGrids) {
            const bound = locate(source, research.anchor, research.label)
            if (
              [headers, ...rows].some((row) =>
                row.some((value) => sanitizeXmlChars(value) !== value),
              )
            ) {
              source.warnings.push(
                `${bound.anchor}: table contains text that cannot be stored in Office XML.`,
              )
              continue
            }
            source.tables.push({ research: bound, headers, rows })
          }
          break
        }
        case '.md':
        case '.tex':
          readPlainText(source, bytes, extension === '.tex')
          break
        case '.png':
        case '.jpg':
        case '.jpeg':
        case '.gif':
        case '.bmp':
        case '.webp':
          addImage(source, locate(source, 'image'), bytes)
          break
        default:
          source.warnings.push(`Unsupported source format ${extension || '(none)'}.`)
      }
    } catch (error) {
      source.warnings.push(issue(error).replaceAll(input.path, input.file))
    }
    result.push(source)
  }
  return result
}
