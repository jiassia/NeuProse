import { columnIndex, columnLabel } from '../domain/cell-address'
import {
  PIVOT_SHOW_DATA_AS_BASE_FIELD,
  PIVOT_SHOW_DATA_AS_BASE_ITEM,
  showDataAsToOoxml,
} from '../domain/pivot-value-modes'
import { resolveRelTarget, type MutablePackage } from './xlsx-drawing-add'
import { buildCacheDefinitionXml, buildPivotTableXml, type PivotAddition } from './xlsx-pivot-add'

export class PivotExpandError extends Error {}

export interface PivotRefreshUpdate {

  readonly cachePath: string

  readonly worksheetPath?: string | undefined

  readonly sheetName?: string | undefined

  readonly newOutputRef: string

  readonly relayout?: Omit<PivotAddition, 'worksheetPath'> | undefined
}

interface CellRef {
  col: number
  row: number
}

interface AreaRef {
  start: CellRef
  end: CellRef
}

function parseCellRef(ref: string): CellRef {
  const m = /^([A-Z]+)(\d+)$/.exec(ref.trim().toUpperCase())
  if (!m) throw new PivotExpandError(`Cannot parse cell address "${ref}".`)
  return { col: columnIndex(m[1]!), row: Number(m[2]!) - 1 }
}

function parseAreaRef(ref: string): AreaRef {
  const parts = ref.trim().toUpperCase().split(':')
  if (parts.length !== 2) throw new PivotExpandError(`Cannot parse area ref "${ref}".`)
  return { start: parseCellRef(parts[0]!), end: parseCellRef(parts[1]!) }
}

function areaRefToString(area: AreaRef): string {
  return (
    `${columnLabel(area.start.col)}${area.start.row + 1}` +
    `:${columnLabel(area.end.col)}${area.end.row + 1}`
  )
}

async function findPivotTablePathForCache(
  pkg: MutablePackage,
  cachePath: string,
): Promise<string | null> {
  const allPaths = await pkg.paths()
  const tableRelsPattern = /^xl\/pivotTables\/_rels\/[^/]+\.rels$/
  for (const relsPath of allPaths) {
    if (!tableRelsPattern.test(relsPath)) continue
    const relsXml = await pkg.readText(relsPath)

    const targetMatch =
      /Target="([^"]+)"[^>]*Type="[^"]*pivotCacheDefinition[^"]*"/.exec(relsXml) ??
      /Type="[^"]*pivotCacheDefinition[^"]*"[^>]*Target="([^"]+)"/.exec(relsXml)
    if (!targetMatch?.[1]) continue

    const relsDir = relsPath.replace(/\/_rels\/[^/]+$/, '')
    const sourcePart = relsPath.replace(/\/_rels\/([^/]+)\.rels$/, '/$1')
    const resolved = resolveRelTarget(sourcePart, targetMatch[1])
    if (resolved !== cachePath) continue

    const tableFilename = relsPath.replace(/.*\/_rels\//, '').replace(/\.rels$/, '')
    return `${relsDir}/${tableFilename}`
  }
  return null
}

function extractLocationRef(pivotTableXml: string): string | null {
  return /<location\b[^>]*\bref="([^"]+)"/.exec(pivotTableXml)?.[1] ?? null
}

function updateLocationRef(pivotTableXml: string, newRef: string): string {
  return pivotTableXml.replace(
    /<location\b([^>]*)\bref="[^"]*"([^>]*)>/,
    (_, before, after) => `<location${before}ref="${newRef}"${after}>`,
  )
}

function worksheetHasContentInArea(worksheetXml: string, area: AreaRef): boolean {

  const { start, end } = area
  const rowPattern = /<row\b([^>]*?)>([\s\S]*?)<\/row>/g
  for (const rowMatch of worksheetXml.matchAll(rowPattern)) {
    const rAttr = /\br="(\d+)"/.exec(rowMatch[1] ?? '')
    if (!rAttr) continue
    const rowIdx = Number(rAttr[1]) - 1
    if (rowIdx < start.row || rowIdx > end.row) continue

    const cellPattern = /<c\b([^>]*?)(?:\/>|>[\s\S]*?<\/c>)/g
    for (const cellMatch of rowMatch[2]!.matchAll(cellPattern)) {
      const rCell = /\br="([A-Z]+\d+)"/.exec(cellMatch[1] ?? '')
      if (!rCell) continue
      const colMatch = /^([A-Z]+)/.exec(rCell[1]!)
      if (!colMatch) continue
      const colIdx = columnIndex(colMatch[1]!)
      if (colIdx < start.col || colIdx > end.col) continue

      const cellXml = cellMatch[0]!

      if (cellXml.endsWith('/>')) continue
      if (!/<v[^>]*>/.test(cellXml) && !/<is>/.test(cellXml)) continue
      return true
    }
  }
  return false
}

function subtractAreas(outer: AreaRef, inner: AreaRef): AreaRef[] {

  const result: AreaRef[] = []
  if (
    inner.start.col > outer.start.col ||
    inner.end.col < outer.end.col ||
    inner.start.row > outer.start.row ||
    inner.end.row < outer.end.row
  ) {

    if (inner.end.row < outer.end.row) {
      result.push({
        start: { col: outer.start.col, row: inner.end.row + 1 },
        end: { col: outer.end.col, row: outer.end.row },
      })
    }

    if (inner.end.col < outer.end.col) {
      result.push({
        start: { col: inner.end.col + 1, row: outer.start.row },
        end: { col: outer.end.col, row: Math.min(inner.end.row, outer.end.row) },
      })
    }
  }
  return result
}

export async function applyPivotLayoutExpansions(
  pkg: MutablePackage,
  updates: readonly PivotRefreshUpdate[],
  touchedEntries: Set<string>,
): Promise<void> {
  for (const update of updates) {
    const pivotTablePath = await findPivotTablePathForCache(pkg, update.cachePath)
    if (!pivotTablePath) {

      continue
    }

    const pivotTableXml = await pkg.readText(pivotTablePath)
    const currentRef = extractLocationRef(pivotTableXml)
    if (!currentRef) continue

    const oldArea = parseAreaRef(currentRef)
    const newArea = parseAreaRef(update.newOutputRef)
    const sameArea =
      oldArea.start.col === newArea.start.col &&
      oldArea.start.row === newArea.start.row &&
      oldArea.end.col === newArea.end.col &&
      oldArea.end.row === newArea.end.row

    if (sameArea && update.relayout === undefined) continue

    if (oldArea.start.col !== newArea.start.col || oldArea.start.row !== newArea.start.row) {
      throw new PivotExpandError(
        `Pivot "${update.newOutputRef}" cannot change its top-left cell during refresh.`,
      )
    }

    const grows = newArea.end.row > oldArea.end.row || newArea.end.col > oldArea.end.col
    if (grows) {
      if (update.worksheetPath === undefined) {
        throw new PivotExpandError('Pivot expansion needs a resolved worksheet path.')
      }

      const worksheetXml = await pkg.readText(update.worksheetPath)
      const addedAreas = subtractAreas(newArea, oldArea)
      for (const added of addedAreas) {
        if (worksheetHasContentInArea(worksheetXml, added)) {
          const addedRef = areaRefToString(added)
          throw new PivotExpandError(
            `Pivot expansion into ${addedRef} conflicts with existing worksheet content. ` +
              'Clear the area first or move the pivot.',
          )
        }
      }
    }

    if (update.relayout === undefined) {
      const updatedTableXml = updateLocationRef(pivotTableXml, update.newOutputRef)
      pkg.write(pivotTablePath, updatedTableXml)
      touchedEntries.add(pivotTablePath)
      continue
    }
    await applyPivotRelayout(pkg, update, pivotTablePath, pivotTableXml, touchedEntries)
  }
}

async function applyPivotRelayout(
  pkg: MutablePackage,
  update: PivotRefreshUpdate,
  pivotTablePath: string,
  pivotTableXml: string,
  touchedEntries: Set<string>,
): Promise<void> {
  const relayout = update.relayout!
  const cacheXml = await pkg.readText(update.cachePath)

  assertOnlyModelledContent(pivotTableXml, 'table')
  assertOnlyModelledContent(cacheXml, 'cache')
  const name = unescapeAttribute(
    /<pivotTableDefinition\b[^>]*?\bname="([^"]*)"/.exec(pivotTableXml)?.[1] ?? '',
  )
  const cacheId = Number(/\bcacheId="(\d+)"/.exec(pivotTableXml)?.[1])
  if (!name || !Number.isInteger(cacheId)) {
    throw new PivotExpandError('The pivot table definition is missing its name or cacheId.')
  }
  const addition: PivotAddition = {
    ...relayout,
    name,
    worksheetPath: update.worksheetPath ?? '',
    location: refToArea(update.newOutputRef),
  }
  pkg.write(pivotTablePath, buildPivotTableXml(cacheId, addition))
  touchedEntries.add(pivotTablePath)

  const recordsRelId = /<pivotCacheDefinition\b[^>]*?\br:id="([^"]+)"/.exec(cacheXml)?.[1]
  if (!recordsRelId) {
    throw new PivotExpandError('The pivot cache definition is missing its records relationship.')
  }
  pkg.write(update.cachePath, buildCacheDefinitionXml(recordsRelId, addition, 0))
  touchedEntries.add(update.cachePath)

  const cacheRelsPath = update.cachePath.replace(/\/([^/]+)$/, '/_rels/$1.rels')
  if (await pkg.has(cacheRelsPath)) {
    const relsXml = await pkg.readText(cacheRelsPath)
    const target =
      /Target="([^"]+)"[^>]*Type="[^"]*pivotCacheRecords[^"]*"/.exec(relsXml)?.[1] ??
      /Type="[^"]*pivotCacheRecords[^"]*"[^>]*Target="([^"]+)"/.exec(relsXml)?.[1]
    if (target) {
      const recordsPath = resolveRelTarget(update.cachePath, target)
      pkg.write(
        recordsPath,
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
          '<pivotCacheRecords ' +
          'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
          'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
          'count="0"/>',
      )
      touchedEntries.add(recordsPath)
    }
  }
}

interface ScannedTag {
  readonly name: string
  readonly attributes: readonly string[]

  readonly raw: string
}

const MODELLED_ELEMENTS: Readonly<Record<string, { attrs: string; children: string }>> = {
  pivotTableDefinition: {
    attrs:
      'name cacheId applyNumberFormats applyBorderFormats applyFontFormats applyPatternFormats ' +
      'applyAlignmentFormats applyWidthHeightFormats dataCaption updatedVersion createdVersion ' +
      'minRefreshableVersion useAutoFormatting itemPrintTitles compact compactData outline ' +
      'outlineData multipleFieldFilters',
    children:
      'location pivotFields rowFields rowItems pageFields colFields colItems dataFields ' +
      'pivotTableStyleInfo filters extLst',
  },
  location: {
    attrs: 'ref firstHeaderRow firstDataRow firstDataCol rowPageCount colPageCount',
    children: '',
  },
  pivotFields: { attrs: 'count', children: 'pivotField' },
  pivotField: { attrs: 'axis showAll compact outline dataField', children: 'items' },
  items: { attrs: 'count', children: 'item' },
  item: { attrs: 'x h t', children: '' },
  rowFields: { attrs: 'count', children: 'field' },
  colFields: { attrs: 'count', children: 'field' },
  field: { attrs: 'x', children: '' },
  rowItems: { attrs: 'count', children: 'i' },
  colItems: { attrs: 'count', children: 'i' },
  i: { attrs: 'r t i', children: 'x' },
  x: { attrs: 'v', children: '' },
  pageFields: { attrs: 'count', children: 'pageField' },
  pageField: { attrs: 'fld item hier', children: '' },
  dataFields: { attrs: 'count', children: 'dataField' },
  dataField: { attrs: 'name fld subtotal showDataAs baseField baseItem numFmtId', children: '' },
  pivotTableStyleInfo: {
    attrs: 'name showRowHeaders showColHeaders showRowStripes showColStripes showLastColumn',
    children: '',
  },
  filters: { attrs: 'count', children: 'filter' },
  filter: { attrs: 'fld type evalOrder id stringValue1 iMeasureFld', children: 'autoFilter' },
  autoFilter: { attrs: 'ref', children: 'filterColumn' },
  filterColumn: { attrs: 'colId', children: 'customFilters top10' },
  customFilters: { attrs: 'and', children: 'customFilter' },
  customFilter: { attrs: 'operator val', children: '' },
  top10: { attrs: 'val', children: '' },
  extLst: { attrs: '', children: 'ext' },
  ext: { attrs: 'uri', children: 'aio:aioPivotGroupings' },
  'aio:aioPivotGroupings': { attrs: 'v', children: '' },

  pivotCacheDefinition: {
    attrs:
      'r:id refreshedBy createdVersion refreshedVersion minRefreshableVersion recordCount ' +
      'refreshOnLoad',
    children: 'cacheSource cacheFields',
  },
  cacheSource: { attrs: 'type', children: 'worksheetSource' },
  worksheetSource: { attrs: 'ref sheet', children: '' },
  cacheFields: { attrs: 'count', children: 'cacheField' },
  cacheField: { attrs: 'name numFmtId formula databaseField', children: 'sharedItems' },
  sharedItems: { attrs: 'count', children: 's' },
  s: { attrs: 'v', children: '' },
}

const MODELLED_PIVOT_STYLE = 'PivotStyleLight16'

const BASE_FIELD_MODE_OOXML: readonly string[] =
  PIVOT_SHOW_DATA_AS_BASE_FIELD.map(showDataAsToOoxml)
const BASE_ITEM_MODE_OOXML: readonly string[] = PIVOT_SHOW_DATA_AS_BASE_ITEM.map(showDataAsToOoxml)

function scanTags(xml: string): ScannedTag[] {
  const tags: ScannedTag[] = []
  const open: string[] = []

  const pattern = /<(\/?)([A-Za-z_][\w.:-]*)((?:"[^"]*"|'[^']*'|[^>"'])*?)(\/?)>/g
  let match: RegExpExecArray | null
  while ((match = pattern.exec(xml)) !== null) {
    if (match[1] === '/') {
      open.pop()
      continue
    }
    const raw = match[3] ?? ''
    const attributes: string[] = []
    const attributePattern = /([A-Za-z_][\w.:-]*)\s*=/g
    let attribute: RegExpExecArray | null
    while ((attribute = attributePattern.exec(raw)) !== null) {
      if (attribute[1] !== 'xmlns' && !attribute[1]!.startsWith('xmlns:')) {
        attributes.push(attribute[1]!)
      }
    }
    tags.push({ name: match[2]!, attributes, raw })
    if (match[4] !== '/') open.push(match[2]!)
  }
  return tags
}

function attributeValue(tag: ScannedTag, name: string): string | undefined {
  return new RegExp(`\\b${name}="([^"]*)"`).exec(tag.raw)?.[1]
}

function assertOnlyModelledContent(xml: string, part: string): void {
  const unmodelled = (detail: string): PivotExpandError =>
    new PivotExpandError(
      `The pivot ${part} has ${detail}, which a layout edit cannot preserve. ` +
        'Re-create the pivot after changing its layout.',
    )
  for (const tag of scanTags(xml)) {
    const spec = MODELLED_ELEMENTS[tag.name]
    if (spec === undefined) throw unmodelled(`an unmodelled <${tag.name}> section`)
    for (const attribute of tag.attributes) {
      if (!spec.attrs.split(' ').includes(attribute)) {
        throw unmodelled(`an unmodelled <${tag.name} ${attribute}="…"> attribute`)
      }
    }

    if (tag.name === 'pivotTableStyleInfo') {
      const style = attributeValue(tag, 'name')
      if (style !== undefined && style !== MODELLED_PIVOT_STYLE) {
        throw unmodelled(`the pivot table style "${style}"`)
      }
    }

    if (tag.name === 'dataField') {
      const mode = attributeValue(tag, 'showDataAs')
      const carriesBase = (spellings: readonly string[]): boolean =>
        mode !== undefined && spellings.includes(mode)
      const baseFieldModes = carriesBase(BASE_FIELD_MODE_OOXML)
      const baseItemModes = carriesBase(BASE_ITEM_MODE_OOXML)
      for (const [attribute, modelled] of [
        ['baseField', baseFieldModes],
        ['baseItem', baseItemModes],
      ] as const) {
        const value = attributeValue(tag, attribute)
        if (value !== undefined && value !== '0' && !modelled) {
          throw unmodelled(`a dataField ${attribute}`)
        }
      }
    }
  }
}

function refToArea(ref: string): PivotAddition['location'] {
  const area = parseAreaRef(ref)
  return {
    startRow: area.start.row,
    startColumn: area.start.col,
    endRow: area.end.row,
    endColumn: area.end.col,
  }
}

function unescapeAttribute(input: string): string {
  return input
    .replaceAll('&lt;', '<')
    .replaceAll('&gt;', '>')
    .replaceAll('&quot;', '"')
    .replaceAll('&apos;', "'")
    .replaceAll('&amp;', '&')
}
