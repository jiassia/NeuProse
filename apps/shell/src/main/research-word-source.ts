import { createHash } from 'node:crypto'
import { posix } from 'node:path'
import { parseDocx, type ChartDisplay } from '@neuprose/docx-engine'
import { readBasicWorkbook } from '@neuprose/xlsx-gateway/gateway/xlsx-gateway'
import { parseChartPartXml } from '../../../../packages/docx-engine/src/chart'
import { lazyMediaHashOf } from '../../../../packages/docx-engine/src/lazy-media'
import {
  needsOoxmlNormalization,
  normalizeOoxmlXml,
} from '../../../../packages/docx-engine/src/ooxml-normalize'
import {
  parseRels,
  resolveMainDocumentPath,
  resolveRelationshipTargetPath,
} from '../../../../packages/docx-engine/src/parse-package'
import { loadDocxZip } from '../../../../packages/docx-engine/src/zip-load'
import {
  adjacentWordCaption,
  omitWordFragment,
  readWordTableGrid,
  visibleWordChildren,
  wordAttribute,
  wordChildren,
  wordElements,
  wordFragment,
  wordParagraphStyle,
  wordParagraphText,
  type WordFragment,
} from './research-word-structure'

const digest = (bytes: Uint8Array | string) => createHash('sha256').update(bytes).digest('hex')
const relationshipPart = (part: string) =>
  posix.join(posix.dirname(part), '_rels', posix.basename(part) + '.rels')

async function chartWorkbook(
  zip: Awaited<ReturnType<typeof loadDocxZip>>,
  chartPart: string,
  xml: string,
) {
  const root = wordFragment(xml.replace(/^\s*(?:<\?xml[^?]*\?>\s*)?/, ''))
  if (!['c:chartSpace', 'cx:chartSpace'].includes(root.name))
    throw new Error('Invalid Word chart part')
  const externalData = wordChildren(root).filter(
    (node) => node.name === 'c:externalData' || node.name === 'cx:externalData',
  )
  const id = externalData.length === 1 ? wordAttribute(externalData[0], 'r:id') : undefined
  if (!id) throw new Error('Chart has no unambiguous workbook reference')
  const rel = (await parseRels(zip, relationshipPart(chartPart))).get(id)
  if (!rel || rel.targetMode === 'External' || !rel.type.endsWith('/package'))
    throw new Error('Workbook is missing or external')
  const part = resolveRelationshipTargetPath(chartPart, rel.target)
  const entry = part && /\.xlsx$/i.test(part) && zip.file(part)
  if (!entry) throw new Error('Expected an embedded XLSX workbook')
  const bytes = await entry.async('nodebuffer')
  const { snapshot } = await readBasicWorkbook(bytes)
  return {
    bytes,
    metadata: {
      part,
      sha256: digest(bytes),
      sheets: snapshot.sheets.map((sheet) => ({
        name: sheet.name,
        cells: Object.fromEntries(
          Object.entries(sheet.cells).map(([address, cell]) => [
            address,
            { value: cell.value, ...(cell.formula ? { formula: cell.formula } : {}) },
          ]),
        ),
      })),
    },
  }
}

interface WordLocation {
  paragraph: number
  section: string
  location: string
}

export interface ResearchWordTable extends WordLocation {
  tableIndex: number
  rows: string[][]
  xml: string
  caption?: string
  nativeImportIssue?: string
}

interface ResearchWordChart extends WordLocation {
  chartIndex: number
  caption?: string
  chart?: ChartDisplay
  workbook?: Awaited<ReturnType<typeof chartWorkbook>>['metadata']
  dataAvailability: 'workbook' | 'display-only' | 'unavailable'
}

/** Read-only: legacy conversion is in memory, and evidence always hashes the source bytes. */
export async function inspectResearchWord(
  sourcePath: string,
  original: Uint8Array,
  workbookAt?: { paragraph: number; chartIndex?: number; accept: (bytes: Buffer) => void },
  onWorkbook?: (bytes: Buffer, location: WordLocation & { chartIndex: number; caption?: string }) => void,
) {
  const sha256 = digest(original)
  const legacy = /\.doc$/i.test(sourcePath)
    ? await import('../../../../packages/doc2docx/src')
    : undefined
  const converted = legacy
    ? await legacy.convertLegacyDocToDocx(original, { preserveOutline: true })
    : { docx: original, warnings: [] }
  const zip = await loadDocxZip(converted.docx)
  const main = await resolveMainDocumentPath(zip)
  if (!main) throw new Error('Word document has no main part')
  const rels = await parseRels(zip, relationshipPart(main))
  const parsed = await parseDocx(converted.docx, { expandAltChunks: false })
  const { blocks, styles } = parsed
  const paragraphs = blocks.map((block, index) => ({
    paragraph: block.docxIndex ?? index,
    text:
      block.blockRevision?.kind === 'del'
        ? ''
        : block.runs?.map((run) => run.text).join('') ||
          block.strayRuns?.map((run) => run.text).join('') ||
          block.previewText ||
          '',
  }))
  const figures: (WordLocation & {
    figureIndex: number
    part: string
    caption?: string
    preview?: 'ole'
    data: Uint8Array
    sha256: string
  })[] = []
  const sections: { paragraph: number; level: number; text: string }[] = []
  const equations: (WordLocation & { equationIndex: number; omml: string })[] = []
  const tables: ResearchWordTable[] = []
  const charts: ResearchWordChart[] = []
  const media = new Map<string, { data: Uint8Array; sha256: string }>()
  const workbookCache = new Map<string, Awaited<ReturnType<typeof chartWorkbook>> | null>()
  const warnings = new Set<string>(converted.warnings)
  if (legacy?.hasOle2Signature(original)) {
    warnings.add(
      'Legacy Word file read through in-memory conversion. Native charts, OLE equations and other unsupported objects may be unavailable.',
    )
  }

  function relatedPart(id: string | undefined, types: string[]): string | undefined {
    const rel = id && rels.get(id)
    if (rel && rel.targetMode !== 'External' && types.some((type) => rel.type.endsWith('/' + type)))
      return resolveRelationshipTargetPath(main!, rel.target) ?? undefined
  }

  const textOf = (fragment?: WordFragment) =>
    fragment?.name === 'w:p'
      ? { text: wordParagraphText(fragment), style: wordParagraphStyle(fragment) }
      : undefined
  const entries = blocks.map((block) => {
    if (block.blockRevision?.kind === 'del') return []
    const xml = block.originalXml ?? ''
    // A multi-block content control stores partial wrappers on each editor block.
    const open = block.sdtShell?.openXml
    const close = block.sdtShell?.closeXml
    const fragment = wordFragment(
      open !== undefined && close !== undefined && xml.startsWith(open) && xml.endsWith(close)
        ? xml.slice(open.length, xml.length - close.length)
        : xml,
    )
    if (!fragment.name) return []
    const children = wordElements([fragment], ['w:p', 'w:tbl'])
    return children.length ? children : [fragment]
  })

  let section = ''
  for (const [index, block] of blocks.entries()) {
    const paragraph = paragraphs[index]!.paragraph
    if (block.type === 'heading' && block.blockRevision?.kind !== 'del') {
      section = paragraphs[index]!.text
      sections.push({ paragraph, level: block.level ?? 1, text: section })
    }
    let tableIndex = 0
    let chartIndex = 0
    let figureIndex = 0
    let equationIndex = 0
    let textBoxIndex = 0
    const atBlock = `block: ${paragraph}`
    const captionOf = (fragment?: WordFragment) => {
      const text = textOf(fragment)
      if (!text || !text.style || /^caption$/iu.test(text.style)) return text
      return { text: text.text, style: styles.get(text.style)?.name ?? text.style }
    }

    async function visitSiblings(
      children: WordFragment[],
      place: string,
      before?: WordFragment,
      after?: WordFragment,
      depth = 0,
    ) {
      for (const [i, fragment] of children.entries()) {
        const location = place === atBlock && children.length === 1 ? place : `${place}/${i}`
        await visit(
          fragment,
          location,
          depth,
          captionOf(children[i - 1] ?? before),
          captionOf(children[i + 1] ?? after),
        )
      }
    }

    async function visit(
      fragment: WordFragment,
      location: string,
      depth: number,
      before?: ReturnType<typeof captionOf>,
      after?: ReturnType<typeof captionOf>,
      inOleObject = false,
    ) {
      if (depth > 80) {
        warnings.add('Deeply nested Word content skipped at ' + atBlock)
        return
      }
      if (omitWordFragment(fragment)) return
      const metadata = { paragraph, section, location }
      const caption = adjacentWordCaption(
        fragment.name === 'w:tbl' ? 'table' : 'image',
        before,
        after,
      )
      switch (fragment.name) {
        case 'w:tbl': {
          const { rows, title, nativeImportIssue } = readWordTableGrid(fragment)
          const label = caption ?? title
          const table = {
            ...metadata,
            tableIndex: tableIndex++,
            rows,
            xml: fragment.xml,
            ...(label ? { caption: label } : {}),
            ...(nativeImportIssue ? { nativeImportIssue } : {}),
          }
          tables.push(table)
          for (const [r, row] of wordElements(wordChildren(fragment), ['w:tr']).entries())
            for (const [c, cell] of wordElements(wordChildren(row), ['w:tc']).entries())
              await visitSiblings(
                wordElements(wordChildren(cell), ['w:p', 'w:tbl']),
                `${location}/table ${table.tableIndex}/row ${r}/cell ${c}`,
                undefined,
                undefined,
                depth + 1,
              )
          return
        }
        case 'w:txbxContent':
          await visitSiblings(
            wordElements(wordChildren(fragment), ['w:p', 'w:tbl']),
            `${location}/textbox ${textBoxIndex++}`,
            undefined,
            undefined,
            depth + 1,
          )
          return
        case 'm:oMath':
          equations.push({ ...metadata, equationIndex: equationIndex++, omml: fragment.xml })
          return
        case 'w:object':
          warnings.add(
            'An embedded Word OLE object is available only as a picture preview, if present, at ' +
              location,
          )
          inOleObject = true
          break
        case 'w:altChunk':
          warnings.add('An embedded alternative document was skipped at ' + location)
          return
        case 'a:blip':
        case 'v:imagedata':
        case 'asvg:svgBlip': {
          const index = figureIndex++
          const id = wordAttribute(fragment, 'r:embed') ?? wordAttribute(fragment, 'r:id')
          const part = relatedPart(id, ['image'])
          let picture = part ? media.get(part) : undefined
          if (part && !picture) {
            const data = await zip.file(part)?.async('uint8array')
            if (data && data.length && !lazyMediaHashOf(data)) {
              picture = { data, sha256: digest(data) }
              media.set(part, picture)
            }
          }
          if (part && picture)
            figures.push({
              ...metadata,
              figureIndex: index,
              part,
              ...picture,
              ...(caption ? { caption } : {}),
              ...(inOleObject ? { preview: 'ole' } : {}),
            })
          else warnings.add('Original picture bytes unavailable at ' + location)
          break
        }
        case 'c:chart':
        case 'cx:chart': {
          const id = wordAttribute(fragment, 'r:id')
          const part = relatedPart(id, ['chart', 'chartEx'])
          const chart: ResearchWordChart = {
            ...metadata,
            chartIndex: chartIndex++,
            ...(caption ? { caption } : {}),
            dataAvailability: 'unavailable',
          }
          charts.push(chart)
          const raw = part ? await zip.file(part)?.async('string') : undefined
          if (!part || !raw) {
            warnings.add('Original chart part unavailable at ' + location)
            return
          }
          const xml = needsOoxmlNormalization(raw) ? normalizeOoxmlXml(raw) : raw
          try {
            const display =
              block.chartDisplay?.partPath === part
                ? block.chartDisplay
                : parseChartPartXml(xml, part, parsed.themeColors)
            if (display) chart.chart = display
          } catch {
            warnings.add('Chart display at ' + location + ' could not be read')
          }
          let workbook = workbookCache.get(part)
          if (workbook === undefined) {
            try {
              workbook = await chartWorkbook(zip, part, xml)
            } catch {
              workbook = null
            }
            workbookCache.set(part, workbook)
          }
          if (workbook) {
            chart.dataAvailability = 'workbook'
            chart.workbook = workbook.metadata
            if (
              workbookAt?.paragraph === paragraph &&
              (workbookAt.chartIndex === undefined || workbookAt.chartIndex === chart.chartIndex)
            )
              workbookAt.accept(workbook.bytes)
            onWorkbook?.(workbook.bytes, { ...metadata, chartIndex: chart.chartIndex, ...(caption ? { caption } : {}) })
          } else {
            chart.dataAvailability = chart.chart ? 'display-only' : 'unavailable'
            warnings.add('No verified embedded XLSX workbook for the chart at ' + location)
          }
          return
        }
      }
      for (const child of visibleWordChildren(fragment))
        await visit(child, location, depth + 1, before, after, inOleObject)
    }

    await visitSiblings(
      entries[index]!,
      atBlock,
      entries[index - 1]?.at(-1),
      entries[index + 1]?.[0],
    )
  }
  return {
    sourcePath,
    sha256,
    sections,
    figures,
    equations,
    tables,
    charts,
    warnings: [...warnings],
    paragraphs,
  }
}
