import { ensureRelationshipNamespace } from './xlsx-namespace'
import { columnLabel } from '../domain/cell-address'
import { shortDateNumFmtId } from '../shared/short-date'
import { isValidPivotFilter, type PivotFilterDef } from '../domain/pivot-filters'
import { formatPivotFormula, parsePivotFormula } from '../domain/pivot-formula'
import { groupLabel, isValidGrouping, type PivotFieldGrouping } from '../domain/pivot-grouping'
import {
  defaultDataFieldCaption,
  showDataAsIsPercent,
  showDataAsNeedsBaseField,
  showDataAsNeedsBaseItem,
  showDataAsToOoxml,
  type PivotAggregation,
  type PivotShowDataAs,
} from '../domain/pivot-value-modes'
import {
  allocatePartPath,
  appendRelationship,
  registerContentTypeOverride,
  relativeTarget,
  relsPathFor,
  type MutablePackage,
} from './xlsx-drawing-add'
import { parseSheetElements } from './xlsx-sheets'

export class PivotAddError extends Error {}

export interface PivotArea {
  readonly startRow: number
  readonly startColumn: number
  readonly endRow: number
  readonly endColumn: number
}

export type PivotAddGrouping = { readonly fieldIndex: number } & PivotFieldGrouping

export interface PivotValueSpec {

  readonly fieldIndex: number
  readonly agg: PivotAggregation

  readonly numFmt?: string | undefined

  readonly showDataAs?: PivotShowDataAs | undefined

  readonly baseFieldIndex?: number | undefined

  readonly baseItemIndex?: number | undefined

  readonly name?: string | undefined

  readonly formula?: string | undefined
  readonly calcName?: string | undefined
}

export interface PivotAddRowLine {
  readonly t: 'data' | 'default'
  readonly members: readonly number[]
}

export interface PivotAddition {

  readonly worksheetPath: string

  readonly sourceSheetName: string
  readonly sourceArea: PivotArea

  readonly location: PivotArea
  readonly name: string

  readonly fieldNames: readonly string[]

  readonly rowFieldIndices: readonly number[]
  readonly columnFieldIndex?: number | undefined

  readonly pageFieldIndices?: readonly number[] | undefined

  readonly pageLevelItems?: readonly (readonly string[])[] | undefined

  readonly pageItems?: readonly (number | null)[] | undefined

  readonly rowItems: readonly string[]

  readonly rowLevelItems?: readonly (readonly string[])[] | undefined

  readonly rowLines?: readonly PivotAddRowLine[] | undefined
  readonly columnItems?: readonly string[] | undefined

  readonly columnFieldIndices?: readonly number[] | undefined

  readonly colLevelItems?: readonly (readonly string[])[] | undefined

  readonly colLines?: readonly PivotAddRowLine[] | undefined

  readonly groupings?: readonly PivotAddGrouping[] | undefined

  readonly filters?: readonly PivotFilterDef[] | undefined

  readonly rowHiddenItems?: readonly (readonly number[])[] | undefined

  readonly colHiddenItems?: readonly (readonly number[])[] | undefined
  readonly values: readonly PivotValueSpec[]
}

function rowLevelItemsOf(addition: PivotAddition): readonly (readonly string[])[] {
  return addition.rowLevelItems ?? [addition.rowItems]
}

function rowLinesOf(addition: PivotAddition): readonly PivotAddRowLine[] {
  return (
    addition.rowLines ??
    addition.rowItems.map((_, index) => ({ t: 'data' as const, members: [index] }))
  )
}

function colFieldIndicesOf(addition: PivotAddition): readonly number[] {
  if (addition.columnFieldIndices !== undefined) return addition.columnFieldIndices
  return addition.columnFieldIndex === undefined ? [] : [addition.columnFieldIndex]
}

function colLevelItemsOf(addition: PivotAddition): readonly (readonly string[])[] {
  if (addition.colLevelItems !== undefined) return addition.colLevelItems
  return addition.columnItems === undefined ? [] : [addition.columnItems]
}

function colLinesOf(addition: PivotAddition): readonly PivotAddRowLine[] {
  return (
    addition.colLines ??
    (addition.columnItems ?? []).map((_, index) => ({ t: 'data' as const, members: [index] }))
  )
}

function calcValueSpecsOf(addition: PivotAddition): readonly PivotValueSpec[] {
  return addition.values.filter((value) => value.formula !== undefined)
}

const PIVOT_TABLE_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable'
const PIVOT_CACHE_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition'
const PIVOT_RECORDS_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords'
const PIVOT_TABLE_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml'
const PIVOT_CACHE_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml'
const PIVOT_RECORDS_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml'
const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const AGG_SUBTOTALS: Record<PivotAggregation, string | null> = {
  sum: null,
  count: 'count',
  average: 'average',
  max: 'max',
  min: 'min',
  product: 'product',
  countNums: 'countNums',
  stdDev: 'stdDev',
  stdDevp: 'stdDevp',
  var: 'var',
  varp: 'varp',
}

function pageLevelItemsByField(addition: PivotAddition): Map<number, readonly string[]> {
  const byField = new Map<number, readonly string[]>()
  ;(addition.pageFieldIndices ?? []).forEach((fieldIdx, index) => {
    const items = addition.pageLevelItems?.[index]
    if (items !== undefined) byField.set(fieldIdx, items)
  })
  return byField
}

export async function applyPivotAdditions(
  pkg: MutablePackage,
  additions: readonly PivotAddition[],
  workbookXml: string,
  touchedEntries: Set<string>,
): Promise<string> {
  if (additions.length === 0) return workbookXml
  const reserved = await collectExistingPivotNames(pkg)
  let nextCacheId = maxCacheId(workbookXml)
  let patchedWorkbookXml = workbookXml
  for (const addition of additions) {
    validateAddition(addition)
    const lowerName = addition.name.toLowerCase()
    if (reserved.has(lowerName)) {
      throw new PivotAddError(`Pivot name "${addition.name}" is already taken in this workbook.`)
    }
    reserved.add(lowerName)
    nextCacheId += 1

    const sourceRows = await readSourceRows(pkg, addition)

    const recordsXml = buildCacheRecordsXml(sourceRows, addition)
    const recordCount = sourceRows.length

    const recordsPath = await allocatePartPath(pkg, 'xl/pivotCache/pivotCacheRecords', '.xml')
    pkg.add(recordsPath, recordsXml)
    touchedEntries.add(recordsPath)
    await registerContentTypeOverride(pkg, recordsPath, PIVOT_RECORDS_CONTENT_TYPE, touchedEntries)

    const cachePath = await allocatePartPath(pkg, 'xl/pivotCache/pivotCacheDefinition', '.xml')
    const recordsRelId = await appendRelationship(
      pkg,
      relsPathFor(cachePath),
      PIVOT_RECORDS_REL_TYPE,
      relativeTarget(cachePath, recordsPath),
    )
    touchedEntries.add(relsPathFor(cachePath))
    pkg.add(cachePath, buildCacheDefinitionXml(recordsRelId, addition, recordCount))
    touchedEntries.add(cachePath)
    await registerContentTypeOverride(pkg, cachePath, PIVOT_CACHE_CONTENT_TYPE, touchedEntries)

    const tablePath = await allocatePartPath(pkg, 'xl/pivotTables/pivotTable', '.xml')

    await appendRelationship(
      pkg,
      relsPathFor(tablePath),
      PIVOT_CACHE_REL_TYPE,
      relativeTarget(tablePath, cachePath),
    )
    touchedEntries.add(relsPathFor(tablePath))
    pkg.add(tablePath, buildPivotTableXml(nextCacheId, addition))
    touchedEntries.add(tablePath)
    await registerContentTypeOverride(pkg, tablePath, PIVOT_TABLE_CONTENT_TYPE, touchedEntries)

    await appendRelationship(
      pkg,
      relsPathFor(addition.worksheetPath),
      PIVOT_TABLE_REL_TYPE,
      relativeTarget(addition.worksheetPath, tablePath),
    )
    touchedEntries.add(relsPathFor(addition.worksheetPath))

    const workbookRelId = await appendRelationship(
      pkg,
      'xl/_rels/workbook.xml.rels',
      PIVOT_CACHE_REL_TYPE,
      relativeTarget('xl/workbook.xml', cachePath),
    )
    touchedEntries.add('xl/_rels/workbook.xml.rels')
    patchedWorkbookXml = addWorkbookPivotCache(patchedWorkbookXml, nextCacheId, workbookRelId)
  }
  return patchedWorkbookXml
}

type SourceValue = string | number | null

async function readPivotSharedStrings(pkg: MutablePackage): Promise<readonly string[]> {
  if (!(await pkg.has('xl/sharedStrings.xml'))) return []
  const xml = await pkg.readText('xl/sharedStrings.xml')
  return [...xml.matchAll(/<si(?:\s[^>]*)?>([\s\S]*?)<\/si>/g)].map((m) =>
    [...(m[1] ?? '').matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)]
      .map((tm) => decodePivotXmlEntities(tm[1] ?? ''))
      .join(''),
  )
}

function decodePivotXmlEntities(s: string): string {
  return s
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&')
}

async function resolveSourcePath(pkg: MutablePackage, sheetName: string): Promise<string> {
  const workbookXml = await pkg.readText('xl/workbook.xml')
  const relationshipId = parseSheetElements(workbookXml).find(
    (element) => element.name === sheetName,
  )?.relationshipId
  if (relationshipId === undefined)
    throw new PivotAddError(`Source sheet "${sheetName}" not found in workbook.xml.`)

  const relXml = await pkg.readText('xl/_rels/workbook.xml.rels')

  const relationshipXml = new RegExp(
    `<Relationship\\b[^>]*\\bId=["']${relationshipId.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}["'][^>]*/?>`,
  ).exec(relXml)?.[0]
  const relTarget =
    relationshipXml === undefined
      ? undefined
      : /\bTarget=(["'])([^"']+)\1/.exec(relationshipXml)?.[2]
  if (!relTarget) throw new PivotAddError(`Relationship ${relationshipId} not found.`)
  const target = relTarget.replace(/^\/?xl\//, '')
  return `xl/${target.replace(/^\.\//, '')}`
}

async function readSourceRows(
  pkg: MutablePackage,
  addition: PivotAddition,
): Promise<SourceValue[][]> {
  let worksheetXml: string
  try {
    const sourcePath = await resolveSourcePath(pkg, addition.sourceSheetName)
    worksheetXml = await pkg.readText(sourcePath)
  } catch {

    return []
  }
  const sharedStrings = await readPivotSharedStrings(pkg)

  const { startRow, startColumn, endRow, endColumn } = addition.sourceArea

  const rows: SourceValue[][] = []
  for (let r = startRow + 1; r <= endRow; r++) {
    const row: SourceValue[] = []
    for (let c = startColumn; c <= endColumn; c++) {
      const address = `${columnLabel(c)}${r + 1}`
      row.push(extractCellValue(worksheetXml, address, sharedStrings))
    }
    rows.push(row)
  }
  return rows
}

function extractCellValue(
  worksheetXml: string,
  address: string,
  sharedStrings: readonly string[],
): SourceValue {
  const cellPattern = new RegExp(
    `<c\\b([^>]*)\\br="${address.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"([^>]*?)(?:/>|>([\\s\\S]*?)</c>)`,
  )
  const match = cellPattern.exec(worksheetXml)
  if (!match) return null

  const attributes = `${match[1] ?? ''}${match[2] ?? ''}`
  const body = match[3] ?? ''
  const type = /\bt="([^"]+)"/.exec(attributes)?.[1]

  if (type === 'inlineStr') {
    return decodePivotXmlEntities(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/.exec(body)?.[1] ?? '')
  }
  const rawValue = /<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/.exec(body)?.[1]
  if (rawValue === undefined) return null
  if (type === 's') {
    const idx = Number(rawValue)
    return sharedStrings[idx] ?? null
  }
  if (type === 'str') return decodePivotXmlEntities(rawValue)
  if (type === 'b') return rawValue === '1' ? 1 : 0
  const n = Number(rawValue)
  return Number.isFinite(n) ? n : decodePivotXmlEntities(rawValue)
}

function buildCacheRecordsXml(
  sourceRows: readonly SourceValue[][],
  addition: PivotAddition,
): string {
  if (sourceRows.length === 0) {
    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      `<pivotCacheRecords xmlns="${MAIN_NS}" xmlns:r="${REL_NS}" count="0"/>`
    )
  }

  const colFieldIndices = colFieldIndicesOf(addition)
  const pageItemsByField = pageLevelItemsByField(addition)
  const dimensionFields = new Set<number>([
    ...addition.rowFieldIndices,
    ...colFieldIndices,
    ...pageItemsByField.keys(),
  ])

  const sharedItemsByField = new Map<number, Map<string, number>>()
  const registerLevelItems = (
    fieldIndices: readonly number[],
    levelItems: readonly (readonly string[])[],
  ): void => {
    levelItems.forEach((items, level) => {
      const fieldIdx = fieldIndices[level]
      if (fieldIdx === undefined) return
      const lookup = new Map<string, number>()
      items.forEach((item, i) => lookup.set(String(item), i))
      sharedItemsByField.set(fieldIdx, lookup)
    })
  }
  registerLevelItems(addition.rowFieldIndices, rowLevelItemsOf(addition))
  registerLevelItems(colFieldIndices, colLevelItemsOf(addition))
  for (const [fieldIdx, items] of pageItemsByField) {
    registerLevelItems([fieldIdx], [items])
  }

  const groupingByField = new Map<number, PivotFieldGrouping>()
  for (const { fieldIndex, ...grouping } of addition.groupings ?? []) {
    groupingByField.set(fieldIndex, grouping)
  }

  const records = sourceRows
    .map((row) => {
      const cells = row.map((value, colOffset) => {
        if (dimensionFields.has(colOffset)) {
          const lookup = sharedItemsByField.get(colOffset)!
          const grouping = groupingByField.get(colOffset)
          const key = grouping ? groupLabel(grouping, value) : value === null ? '' : String(value)
          const idx = lookup.get(key)
          if (idx === undefined) {
            return '<m/>'
          }
          return `<x v="${idx}"/>`
        }
        if (value === null || value === '') return '<m/>'
        if (typeof value === 'number') return `<n v="${value}"/>`
        const n = Number(value)
        if (Number.isFinite(n)) return `<n v="${n}"/>`
        return `<s v="${escapeAttribute(String(value))}"/>`
      })
      return `<r>${cells.join('')}</r>`
    })
    .join('')

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<pivotCacheRecords xmlns="${MAIN_NS}" xmlns:r="${REL_NS}" count="${sourceRows.length}">` +
    records +
    '</pivotCacheRecords>'
  )
}

function validateAddition(addition: PivotAddition): void {
  const fieldCount = addition.fieldNames.length
  const colFieldIndices = colFieldIndicesOf(addition)
  const inBounds = (index: number): boolean => index >= 0 && index < fieldCount
  if (
    addition.rowFieldIndices.length === 0 ||
    addition.rowFieldIndices.some((i) => !inBounds(i)) ||
    colFieldIndices.some((i) => !inBounds(i)) ||
    addition.values.some((value) => value.formula === undefined && !inBounds(value.fieldIndex)) ||
    (addition.pageFieldIndices ?? []).some((i) => !inBounds(i))
  ) {
    throw new PivotAddError(`Pivot "${addition.name}" references a field outside its source.`)
  }
  const pageCount = (addition.pageFieldIndices ?? []).length
  if (
    (addition.pageLevelItems !== undefined && addition.pageLevelItems.length !== pageCount) ||
    (addition.pageItems !== undefined &&
      (addition.pageItems.length !== pageCount ||
        addition.pageItems.some(
          (item, index) =>
            item !== null && (item < 0 || item >= (addition.pageLevelItems?.[index]?.length ?? 0)),
        )))
  ) {
    throw new PivotAddError(`Pivot "${addition.name}" has an inconsistent report filter.`)
  }

  const calcNames = new Set(addition.fieldNames.map((name) => name.trim().toLowerCase()))
  for (const value of calcValueSpecsOf(addition)) {
    const calcName = (value.calcName ?? '').trim()
    if (calcName === '' || calcNames.has(calcName.toLowerCase()) || value.agg !== 'sum') {
      throw new PivotAddError(`Pivot "${addition.name}" has an invalid calculated field.`)
    }
    calcNames.add(calcName.toLowerCase())
    try {
      parsePivotFormula(value.formula ?? '', addition.fieldNames)
    } catch (error) {
      throw new PivotAddError(
        `Pivot "${addition.name}" has a bad calculated-field formula: ` +
          `${error instanceof Error ? error.message : String(error)}`,
      )
    }
  }
  if (colFieldIndices.length > 0 && addition.values.length !== 1) {
    throw new PivotAddError(
      `Pivot "${addition.name}" with a column field supports exactly one values entry.`,
    )
  }

  const dimensionFieldSet = new Set([...addition.rowFieldIndices, ...colFieldIndices])
  for (const value of addition.values) {
    const mode = value.showDataAs
    if (mode === undefined) continue
    if (!showDataAsNeedsBaseField(mode)) continue
    const baseFieldIndex = value.baseFieldIndex
    if (baseFieldIndex === undefined || !inBounds(baseFieldIndex)) {
      throw new PivotAddError(`Pivot "${addition.name}" has a missing base field.`)
    }
    if (!dimensionFieldSet.has(baseFieldIndex)) {
      throw new PivotAddError(
        `Pivot "${addition.name}" has a base field outside the row/column dimensions.`,
      )
    }
    if (showDataAsNeedsBaseItem(mode)) {
      const rowLevel = addition.rowFieldIndices.indexOf(baseFieldIndex)
      const items =
        rowLevel >= 0
          ? rowLevelItemsOf(addition)[rowLevel]!
          : colLevelItemsOf(addition)[colFieldIndices.indexOf(baseFieldIndex)]!
      const baseItemIndex = value.baseItemIndex
      if (baseItemIndex === undefined || baseItemIndex < 0 || baseItemIndex >= items.length) {
        throw new PivotAddError(`Pivot "${addition.name}" has a missing base item.`)
      }
    }
  }

  const validateAxisLines = (
    axis: 'row' | 'column',
    levels: number,
    levelItems: readonly (readonly string[])[] | undefined,
    lines: readonly PivotAddRowLine[] | undefined,
  ): void => {
    if (levels < 2) return
    if (!levelItems || levelItems.length !== levels || !lines) {
      throw new PivotAddError(
        `Pivot "${addition.name}" has ${levels} ${axis} levels but no per-level items/lines.`,
      )
    }
    for (const line of lines) {
      if (
        line.members.length === 0 ||
        line.members.length > levels ||
        (line.t === 'data' && line.members.length !== levels) ||
        line.members.some(
          (member, level) => member < 0 || member >= (levelItems[level]?.length ?? 0),
        )
      ) {
        throw new PivotAddError(`Pivot "${addition.name}" has an inconsistent ${axis} line.`)
      }
    }
  }
  const levels = addition.rowFieldIndices.length
  validateAxisLines('row', levels, addition.rowLevelItems, addition.rowLines)
  validateAxisLines('column', colFieldIndices.length, addition.colLevelItems, addition.colLines)

  const dimensionFields = new Set([...addition.rowFieldIndices, ...colFieldIndices])
  for (const { fieldIndex, ...grouping } of addition.groupings ?? []) {
    if (!dimensionFields.has(fieldIndex) || !isValidGrouping(grouping)) {
      throw new PivotAddError(`Pivot "${addition.name}" has an invalid field grouping.`)
    }
  }

  const filteredFields = new Set<number>()
  for (const filter of addition.filters ?? []) {
    if (
      !isValidPivotFilter(filter) ||
      !dimensionFields.has(filter.field) ||
      filteredFields.has(filter.field) ||
      (filter.kind === 'value' &&
        (filter.dataField < 0 || filter.dataField >= addition.values.length))
    ) {
      throw new PivotAddError(`Pivot "${addition.name}" has an invalid pivot filter.`)
    }
    filteredFields.add(filter.field)
  }
  const validateHidden = (
    hiddenPerLevel: readonly (readonly number[])[] | undefined,
    levelItems: readonly (readonly string[])[],
  ): boolean =>
    (hiddenPerLevel ?? []).every((hidden, level) =>
      hidden.every((member) => member >= 0 && member < (levelItems[level]?.length ?? 0)),
    )
  if (
    !validateHidden(addition.rowHiddenItems, rowLevelItemsOf(addition)) ||
    !validateHidden(addition.colHiddenItems, colLevelItemsOf(addition))
  ) {
    throw new PivotAddError(`Pivot "${addition.name}" has an out-of-range hidden item.`)
  }
  const sourceWidth = addition.sourceArea.endColumn - addition.sourceArea.startColumn + 1
  if (sourceWidth !== addition.fieldNames.length) {
    throw new PivotAddError(
      `Pivot "${addition.name}" has ${addition.fieldNames.length} field names for a ${sourceWidth}-column source.`,
    )
  }
}

async function collectExistingPivotNames(pkg: MutablePackage): Promise<Set<string>> {
  const names = new Set<string>()
  for (const path of await pkg.paths()) {
    if (!/^xl\/pivotTables\/[^/]+\.xml$/.test(path)) continue
    const name = /<pivotTableDefinition\b[^>]*\bname="([^"]+)"/.exec(await pkg.readText(path))?.[1]
    if (name) names.add(name.toLowerCase())
  }
  return names
}

function maxCacheId(workbookXml: string): number {
  let max = 0
  for (const match of workbookXml.matchAll(/<pivotCache\b[^>]*\bcacheId="(\d+)"/g)) {
    max = Math.max(max, Number(match[1]))
  }
  return max
}

function addWorkbookPivotCache(workbookXml: string, cacheId: number, relId: string): string {
  workbookXml = ensureRelationshipNamespace(workbookXml)
  const entry = `<pivotCache cacheId="${cacheId}" r:id="${relId}"/>`
  if (workbookXml.includes('</pivotCaches>')) {
    return workbookXml.replace('</pivotCaches>', `${entry}</pivotCaches>`)
  }
  const element = `<pivotCaches>${entry}</pivotCaches>`
  const extLstAt = workbookXml.search(/<extLst\b/)
  if (extLstAt >= 0) {
    return workbookXml.slice(0, extLstAt) + element + workbookXml.slice(extLstAt)
  }
  const closeAt = workbookXml.lastIndexOf('</workbook>')
  if (closeAt < 0) throw new PivotAddError('xl/workbook.xml is malformed.')
  return workbookXml.slice(0, closeAt) + element + workbookXml.slice(closeAt)
}

export function buildCacheDefinitionXml(
  recordsRelId: string,
  addition: PivotAddition,
  recordCount: number,
): string {

  const colFieldIndices = colFieldIndicesOf(addition)
  const dimensionFieldSet = new Set<number>([
    ...addition.rowFieldIndices,
    ...colFieldIndices,
    ...(addition.pageFieldIndices ?? []),
  ])

  const levelItemsByField = new Map<number, readonly string[]>()
  addition.rowFieldIndices.forEach((fieldIdx, level) => {
    levelItemsByField.set(fieldIdx, rowLevelItemsOf(addition)[level] ?? [])
  })
  colFieldIndices.forEach((fieldIdx, level) => {
    levelItemsByField.set(fieldIdx, colLevelItemsOf(addition)[level] ?? [])
  })
  for (const [fieldIdx, items] of pageLevelItemsByField(addition)) {
    levelItemsByField.set(fieldIdx, items)
  }

  const fields = addition.fieldNames
    .map((name, index) => {
      if (!dimensionFieldSet.has(index)) {
        return `<cacheField name="${escapeAttribute(name)}" numFmtId="0"><sharedItems/></cacheField>`
      }
      const items: readonly string[] = levelItemsByField.get(index) ?? []
      const sharedItems =
        items.length === 0
          ? '<sharedItems/>'
          : `<sharedItems count="${items.length}">` +
            items.map((item) => `<s v="${escapeAttribute(item)}"/>`).join('') +
            '</sharedItems>'
      return `<cacheField name="${escapeAttribute(name)}" numFmtId="0">${sharedItems}</cacheField>`
    })
    .join('')

  const calcFields = calcValueSpecsOf(addition)
    .map(
      (spec) =>
        `<cacheField name="${escapeAttribute(spec.calcName ?? '')}" ` +
        `formula="${escapeAttribute(formatPivotFormula(parsePivotFormula(spec.formula ?? '', addition.fieldNames)))}" ` +
        'databaseField="0" numFmtId="0"/>',
    )
    .join('')
  const cacheFieldCount = addition.fieldNames.length + calcValueSpecsOf(addition).length
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<pivotCacheDefinition xmlns="${MAIN_NS}" xmlns:r="${REL_NS}" r:id="${recordsRelId}" ` +
    `refreshedBy="neuprose" createdVersion="8" refreshedVersion="8" ` +
    `minRefreshableVersion="3" recordCount="${recordCount}">` +
    '<cacheSource type="worksheet">' +
    `<worksheetSource ref="${areaToRef(addition.sourceArea)}" ` +
    `sheet="${escapeAttribute(addition.sourceSheetName)}"/>` +
    '</cacheSource>' +
    `<cacheFields count="${cacheFieldCount}">${fields}${calcFields}</cacheFields>` +
    '</pivotCacheDefinition>'
  )
}

export function buildPivotTableXml(cacheId: number, addition: PivotAddition): string {
  const rowLevelItems = rowLevelItemsOf(addition)
  const levels = addition.rowFieldIndices.length
  const colFieldIndices = colFieldIndicesOf(addition)
  const colLevelItems = colLevelItemsOf(addition)
  const colLevels = colFieldIndices.length

  const tabular = levels >= 2
  const levelByField = new Map<number, number>()
  addition.rowFieldIndices.forEach((fieldIdx, level) => levelByField.set(fieldIdx, level))
  const colLevelByField = new Map<number, number>()
  colFieldIndices.forEach((fieldIdx, level) => colLevelByField.set(fieldIdx, level))
  const pageFieldSet = new Set(addition.pageFieldIndices ?? [])
  const pageItemsByField = pageLevelItemsByField(addition)

  const pivotFields = addition.fieldNames
    .map((_, index) => {
      const level = levelByField.get(index)
      if (level !== undefined) {
        return axisPivotField(
          'axisRow',
          (rowLevelItems[level] ?? []).length,
          tabular,
          new Set(addition.rowHiddenItems?.[level] ?? []),
        )
      }
      const colLevel = colLevelByField.get(index)
      if (colLevel !== undefined) {
        return axisPivotField(
          'axisCol',
          (colLevelItems[colLevel] ?? []).length,
          tabular,
          new Set(addition.colHiddenItems?.[colLevel] ?? []),
        )
      }
      if (addition.values.some((value) => value.fieldIndex === index)) {
        return `<pivotField dataField="1" showAll="0"${tabular ? ' compact="0" outline="0"' : ''}/>`
      }
      if (pageFieldSet.has(index)) {
        return axisPivotField('axisPage', (pageItemsByField.get(index) ?? []).length, tabular)
      }
      return `<pivotField showAll="0"${tabular ? ' compact="0" outline="0"' : ''}/>`
    })
    .join('')

  const calcSpecs = calcValueSpecsOf(addition)
  const calcPivotFields = calcSpecs
    .map(
      () => `<pivotField dataField="1" showAll="0"${tabular ? ' compact="0" outline="0"' : ''}/>`,
    )
    .join('')
  const pivotFieldCount = addition.fieldNames.length + calcSpecs.length

  const rowFieldsXml =
    `<rowFields count="${addition.rowFieldIndices.length}">` +
    addition.rowFieldIndices.map((idx) => `<field x="${idx}"/>`).join('') +
    '</rowFields>'

  const rowItems = buildAxisItemsXml(rowLinesOf(addition), levels, 'rowItems')

  const pageFieldIndices = addition.pageFieldIndices ?? []
  const pageFieldsXml =
    pageFieldIndices.length > 0
      ? `<pageFields count="${pageFieldIndices.length}">` +
        pageFieldIndices
          .map((idx, index) => {
            const item = addition.pageItems?.[index] ?? null
            return `<pageField fld="${idx}"${item === null ? '' : ` item="${item}"`} hier="-1"/>`
          })
          .join('') +
        '</pageFields>'
      : ''

  let columnPart: string
  if (colFieldIndices.length > 0) {
    columnPart =
      `<colFields count="${colFieldIndices.length}">` +
      colFieldIndices.map((index) => `<field x="${index}"/>`).join('') +
      '</colFields>' +
      buildAxisItemsXml(colLinesOf(addition), colLevels, 'colItems')
  } else if (addition.values.length > 1) {
    columnPart =
      '<colFields count="1"><field x="-2"/></colFields>' +
      `<colItems count="${addition.values.length}">` +
      addition.values
        .map((_, index) => (index === 0 ? '<i><x/></i>' : `<i i="${index}"><x v="${index}"/></i>`))
        .join('') +
      '</colItems>'
  } else {
    columnPart = '<colItems count="1"><i/></colItems>'
  }

  const dataFields = addition.values
    .map((value) => {

      const isCalc = value.formula !== undefined
      const field = isCalc ? (value.calcName ?? '') : (addition.fieldNames[value.fieldIndex] ?? '')
      const fld = isCalc ? addition.fieldNames.length + calcSpecs.indexOf(value) : value.fieldIndex
      const caption = value.name ?? defaultDataFieldCaption(value.agg, field)
      const subtotal = isCalc ? null : AGG_SUBTOTALS[value.agg]

      const numFmtId = value.numFmt
        ? resolveNumFmtId(value.numFmt)
        : showDataAsIsPercent(value.showDataAs)
          ? 10
          : 0

      const needsBase = value.showDataAs !== undefined && showDataAsNeedsBaseField(value.showDataAs)
      const needsItem = value.showDataAs !== undefined && showDataAsNeedsBaseItem(value.showDataAs)
      const baseField = needsBase ? (value.baseFieldIndex ?? 0) : 0
      const baseItem = needsItem ? (value.baseItemIndex ?? 0) : 0
      const showDataAsAttr =
        value.showDataAs === undefined ? '' : ` showDataAs="${showDataAsToOoxml(value.showDataAs)}"`
      return (
        `<dataField name="${escapeAttribute(caption)}" fld="${fld}"` +
        `${subtotal === null ? '' : ` subtotal="${subtotal}"`}` +
        `${showDataAsAttr}` +
        ` baseField="${baseField}" baseItem="${baseItem}"` +
        `${numFmtId !== 0 ? ` numFmtId="${numFmtId}"` : ''}/>`
      )
    })
    .join('')

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<pivotTableDefinition xmlns="${MAIN_NS}" name="${escapeAttribute(addition.name)}" ` +
    `cacheId="${cacheId}" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" ` +
    'applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" ' +
    'dataCaption="Values" updatedVersion="8" createdVersion="8" minRefreshableVersion="3" ' +
    'useAutoFormatting="1" itemPrintTitles="1" ' +
    (tabular
      ? 'compact="0" compactData="0" outline="0" outlineData="0" '
      : 'outline="1" outlineData="1" ') +
    'multipleFieldFilters="0">' +

    `<location ref="${areaToRef(addition.location)}" firstHeaderRow="1" ` +
    `firstDataRow="${Math.max(1, colLevels)}" firstDataCol="${levels}"` +
    `${pageFieldIndices.length > 0 ? ` rowPageCount="${pageFieldIndices.length}" colPageCount="1"` : ''}/>` +
    `<pivotFields count="${pivotFieldCount}">${pivotFields}${calcPivotFields}</pivotFields>` +
    rowFieldsXml +
    rowItems +
    pageFieldsXml +
    columnPart +
    `<dataFields count="${addition.values.length}">${dataFields}</dataFields>` +
    '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" ' +
    'showRowStripes="0" showColStripes="0" showLastColumn="1"/>' +
    buildFiltersXml(addition) +
    buildGroupingExtLst(addition) +
    '</pivotTableDefinition>'
  )
}

function buildFiltersXml(addition: PivotAddition): string {
  const filters = addition.filters ?? []
  if (filters.length === 0) return ''
  const entries = filters.map((filter, index) => {
    const id = index + 1
    if (filter.kind === 'label') {
      const type =
        filter.op === 'equal'
          ? 'captionEqual'
          : filter.op === 'contains'
            ? 'captionContains'
            : 'captionBeginsWith'

      const wildcard =
        filter.op === 'equal'
          ? filter.value
          : filter.op === 'contains'
            ? `*${filter.value}*`
            : `${filter.value}*`
      return (
        `<filter fld="${filter.field}" type="${type}" evalOrder="-1" id="${id}" ` +
        `stringValue1="${escapeAttribute(filter.value)}">` +
        '<autoFilter ref="A1"><filterColumn colId="0"><customFilters>' +
        `<customFilter val="${escapeAttribute(wildcard)}"/>` +
        '</customFilters></filterColumn></autoFilter></filter>'
      )
    }
    if (filter.op === 'top') {
      return (
        `<filter fld="${filter.field}" type="count" evalOrder="-1" id="${id}" ` +
        `iMeasureFld="${filter.dataField}">` +
        `<autoFilter ref="A1"><filterColumn colId="0"><top10 val="${filter.count ?? 10}"/>` +
        '</filterColumn></autoFilter></filter>'
      )
    }
    if (filter.op === 'greaterThan') {
      return (
        `<filter fld="${filter.field}" type="valueGreaterThan" evalOrder="-1" id="${id}" ` +
        `iMeasureFld="${filter.dataField}">` +
        '<autoFilter ref="A1"><filterColumn colId="0"><customFilters>' +
        `<customFilter operator="greaterThan" val="${filter.from ?? 0}"/>` +
        '</customFilters></filterColumn></autoFilter></filter>'
      )
    }
    return (
      `<filter fld="${filter.field}" type="valueBetween" evalOrder="-1" id="${id}" ` +
      `iMeasureFld="${filter.dataField}">` +
      '<autoFilter ref="A1"><filterColumn colId="0"><customFilters and="1">' +
      `<customFilter operator="greaterThanOrEqual" val="${filter.from ?? 0}"/>` +
      `<customFilter operator="lessThanOrEqual" val="${filter.to ?? 0}"/>` +
      '</customFilters></filterColumn></autoFilter></filter>'
    )
  })
  return `<filters count="${entries.length}">${entries.join('')}</filters>`
}

function buildGroupingExtLst(addition: PivotAddition): string {
  const groupings = addition.groupings ?? []
  if (groupings.length === 0) return ''
  return (
    '<extLst><ext uri="{AIO-PIVOT-GROUPINGS}" xmlns:aio="urn:aioffice:pivot">' +
    `<aio:aioPivotGroupings v="${escapeAttribute(JSON.stringify(groupings))}"/>` +
    '</ext></extLst>'
  )
}

function resolveNumFmtId(numFmt: string): number {
  const fmt = numFmt.trim()
  const shortDate = shortDateNumFmtId(fmt)
  if (shortDate !== undefined) return shortDate
  const knownFormats: Record<string, number> = {
    '0': 1,
    '0.00': 2,
    '#,##0': 3,
    '#,##0.00': 4,
    '0%': 9,
    '0.00%': 10,
    '0.00E+00': 11,
    '# ?/?': 12,
    '# ??/??': 13,
    'mm-dd-yy': 14,
    'm/d/yyyy': 14,
    'd-mmm-yy': 15,
    'h:mm AM/PM': 18,
    'h:mm:ss AM/PM': 19,
    'h:mm': 20,
    'h:mm:ss': 21,
    '#,##0.00;(#,##0.00)': 4,
    '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)': 164,
  }
  return knownFormats[fmt] ?? 0
}

function axisPivotField(
  axis: 'axisRow' | 'axisCol' | 'axisPage',
  itemCount: number,
  tabular = false,
  hidden?: ReadonlySet<number>,
): string {

  const items = Array.from(
    { length: itemCount },
    (_, index) => `<item x="${index}"${hidden?.has(index) ? ' h="1"' : ''}/>`,
  ).join('')
  return (
    `<pivotField axis="${axis}" showAll="0"${tabular ? ' compact="0" outline="0"' : ''}>` +
    `<items count="${itemCount + 1}">${items}<item t="default"/></items>` +
    '</pivotField>'
  )
}

function buildAxisItemsXml(
  lines: readonly PivotAddRowLine[],
  levels: number,
  tag: 'rowItems' | 'colItems',
): string {
  const parts: string[] = []

  let carried: (number | null)[] = new Array(levels).fill(null)
  for (const line of lines) {
    const fixed = line.members.length
    let repeat = 0

    while (
      repeat < fixed - 1 &&
      carried[repeat] !== null &&
      carried[repeat] === line.members[repeat]
    ) {
      repeat += 1
    }
    const xs = line.members
      .slice(repeat)
      .map((member) => (member === 0 ? '<x/>' : `<x v="${member}"/>`))
      .join('')
    parts.push(
      `<i${repeat === 0 ? '' : ` r="${repeat}"`}${line.t === 'data' ? '' : ` t="${line.t}"`}>${xs}</i>`,
    )

    carried = [...line.members]
    while (carried.length < levels) carried.push(null)
  }
  parts.push('<i t="grand"><x/></i>')
  return `<${tag} count="${lines.length + 1}">${parts.join('')}</${tag}>`
}

function areaToRef(area: PivotArea): string {
  return (
    `${columnLabel(area.startColumn)}${area.startRow + 1}` +
    `:${columnLabel(area.endColumn)}${area.endRow + 1}`
  )
}

function escapeAttribute(input: string): string {
  return input
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
}
