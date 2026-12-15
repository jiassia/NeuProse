import { BorderStyleTypes, CellValueType } from '@univerjs/core'

import type {
  WorkbookCellEdit,
  WorkbookBulkConstantFill,
  WorkbookChartEdit,
  WorkbookHyperlinkEdit,
  WorkbookRichRun,
  WorkbookSheetOp,
  WorkbookStructuralOp,
  WorkbookPivotAdd,
  WorkbookStyleEdit,
  WorkbookTableAdd,
  WorkbookTableEdit,
  WorkbookVisualAdd,
  WorkbookVisualEdit,
  WorkbookVisualObject,
  WorkbookCellImageAdd,
} from '../shared/desktop-api'
import { columnLabel, parseRange } from '@neuprose/xlsx-gateway/domain/cell-address'
import { fillDisplayColor, resolveStyleColor } from '@neuprose/xlsx-gateway/domain/style-color'
import { splitSheetRef } from '@neuprose/xlsx-gateway/domain/chart-visual'
import { CHART_CATEGORY_WIRE_MAX, CHART_TEXT_WIRE_MAX } from '../shared/desktop-api'
import { ADDABLE_SHAPE_TYPES } from '@neuprose/xlsx-gateway/shared/shape-types'
import { INDENT_STEP_PX } from './selection-format'
import type { SharedFormulaResolver } from './shared-formula-journal'
import type { SheetProtectionInfo } from './sheet-protection'

export interface JournalEntry {
  readonly row: number
  readonly column: number

  readonly hasValue: boolean
  readonly value: string | number | boolean | null
  readonly formula?: string
  readonly style?: WorkbookStyleEdit

  readonly rich?: readonly WorkbookRichRun[]

  readonly styleReset?: boolean
}

interface JournalBulkConstantFill extends WorkbookBulkConstantFill {
  readonly journalId: number
}

let bulkConstantFillSequence = 0

export function ooxmlTextRotationToUniver(value: number): { a: number; v?: number } | null {
  if (value === 255) return { a: 0, v: 1 }
  if (value > 180) return null
  if (value > 90) return { a: 90 - value }
  return value > 0 ? { a: value } : null
}

export type StructuralJournalOp =
  | {
      readonly kind: 'insert-rows' | 'remove-rows' | 'insert-cols' | 'remove-cols'
      readonly index: number
      readonly count: number
    }

  | {
      readonly kind: 'move-rows'
      readonly index: number
      readonly count: number
      readonly before: number
    }
  | {
      readonly kind: 'merge-cells' | 'unmerge-cells'
      readonly range: {
        readonly startRow: number
        readonly endRow: number
        readonly startColumn: number
        readonly endColumn: number
      }
    }
  | {
      readonly kind: 'set-row-size' | 'set-col-size'
      readonly start: number
      readonly end: number

      readonly size: number | null
    }
  | {
      readonly kind: 'set-rows-hidden' | 'set-cols-hidden'
      readonly start: number
      readonly end: number
      readonly hidden: boolean
    }
  | {
      readonly kind: 'set-col-style'
      readonly start: number
      readonly end: number

      readonly style: WorkbookStyleEdit
    }
  | {
      readonly kind: 'set-rows-outline' | 'set-cols-outline'
      readonly start: number
      readonly end: number

      readonly level: number
      readonly collapsed?: boolean
    }
  | {
      readonly kind: 'set-outline-pr'
      readonly summaryBelow: boolean
      readonly summaryRight: boolean
    }

export interface SheetJournal {

  readonly added: Map<string, { name: string; sourceSheetId?: string }>

  readonly removed: Set<string>

  readonly renamed: Map<string, string>

  readonly hidden: Map<string, boolean>

  readonly tabColor: Map<string, string | null>

  orderDirty: boolean
}

export interface CellImageAdd {
  readonly sheetId: string
  readonly row: number
  readonly column: number
  readonly mediaType: 'image/png' | 'image/jpeg' | 'image/gif'
  readonly dataUrl: string
}

export interface NotePictureAdd {
  readonly sheetId: string
  readonly row: number
  readonly column: number
  readonly picture: {
    readonly mediaType: 'image/png' | 'image/jpeg' | 'image/gif'
    readonly dataUrl: string
    readonly widthPx: number
    readonly heightPx: number
    readonly name: string
  } | null
}

export interface EditJournal {
  readonly cells: Map<string, Map<string, JournalEntry>>

  readonly bulkConstantFills: Map<string, JournalBulkConstantFill[]>

  readonly structuralOps: Map<string, StructuralJournalOp[]>

  readonly chartEdits: Map<string, Omit<WorkbookChartEdit, 'chartPath'>>

  readonly visualAdds: WorkbookVisualObject[]

  readonly cellImageAdds: CellImageAdd[]

  readonly visualEdits: Map<string, VisualEditEntry>

  readonly tableAdds: WorkbookTableAdd[]

  readonly tableEdits: Map<string, WorkbookTableEdit>

  readonly pivotAdds: WorkbookPivotAdd[]

  readonly sparklineAdds: SparklineAddEntry[]
  readonly sheets: SheetJournal

  readonly filterDirty: Set<string>

  readonly cfDirty: Set<string>

  readonly dvDirty: Set<string>

  readonly sheetProtection: Map<string, SheetProtectionInfo>

  readonly workbookProtection: { desired: boolean | null }

  readonly protectedRangesDirty: Set<string>

  readonly theme: {
    colors?: { name: string; values: string[] }
    fonts?: { name: string; major: string; minor: string }
  }

  readonly definedNames: { dirty: boolean }

  readonly hyperlinks: Map<string, Map<string, string | null>>

  readonly pageSetup: Map<string, PageSetupJournalState>

  readonly noteDirty: Set<string>

  readonly notePictures: NotePictureAdd[]

  readonly pivotCacheRefresh: Set<string>

  readonly pivotRefreshUpdates: Map<
    string,
    {
      sheetId: string
      newOutputRef: string
      relayout?: WorkbookPivotAdd
    }
  >
}

export interface HeaderFooterParts {
  readonly left?: string
  readonly center?: string
  readonly right?: string
}

export interface PageSetupJournalState {
  orientation?: 'portrait' | 'landscape'

  paperSize?: number
  scale?: number

  fitToWidth?: number
  fitToHeight?: number

  fitToPage?: boolean
  margins?: 'normal' | 'wide' | 'narrow'
  printGridlines?: boolean
  printHeadings?: boolean
  showGridlines?: boolean

  zoomScale?: number

  showFormulas?: boolean

  showHeadings?: boolean

  rightToLeft?: boolean

  printArea?: string | null

  printTitles?: string | null

  frozenRows?: number
  frozenColumns?: number

  header?: HeaderFooterParts | null
  footer?: HeaderFooterParts | null

  rowBreaks?: number[]
  colBreaks?: number[]
}

interface CellRange {
  readonly startRow: number
  readonly endRow: number
  readonly startColumn: number
  readonly endColumn: number
}

export function createEditJournal(): EditJournal {
  return {
    cells: new Map(),
    bulkConstantFills: new Map(),
    structuralOps: new Map(),
    chartEdits: new Map(),
    visualAdds: [],
    visualEdits: new Map(),
    cellImageAdds: [],
    tableAdds: [],
    tableEdits: new Map(),
    pivotAdds: [],
    sparklineAdds: [],
    sheets: {
      added: new Map(),
      removed: new Set(),
      renamed: new Map(),
      hidden: new Map(),
      tabColor: new Map(),
      orderDirty: false,
    },
    filterDirty: new Set(),
    cfDirty: new Set(),
    dvDirty: new Set(),
    sheetProtection: new Map(),
    workbookProtection: { desired: null },
    protectedRangesDirty: new Set(),
    theme: {},
    definedNames: { dirty: false },
    hyperlinks: new Map(),
    pageSetup: new Map(),
    noteDirty: new Set(),
    notePictures: [],
    pivotCacheRefresh: new Set(),
    pivotRefreshUpdates: new Map(),
  }
}

export function recordNoteChange(journal: EditJournal, sheetId: string): void {
  journal.noteDirty.add(sheetId)
}

export function recordPivotCacheRefresh(journal: EditJournal, cachePath: string): void {
  journal.pivotCacheRefresh.add(cachePath)
}

export function recordPivotRefreshUpdate(
  journal: EditJournal,
  cachePath: string,
  sheetId: string,
  newOutputRef: string,
  relayout?: WorkbookPivotAdd,
): void {
  journal.pivotRefreshUpdates.set(cachePath, {
    sheetId,
    newOutputRef,
    ...(relayout === undefined ? {} : { relayout }),
  })
}

export function recordPageSetup(
  journal: EditJournal,
  sheetId: string,
  patch: PageSetupJournalState,
): void {
  const state = journal.pageSetup.get(sheetId) ?? {}
  journal.pageSetup.set(sheetId, { ...state, ...patch })
}

export function toSavePageSetupStates(
  journal: EditJournal,
): ({ sheetId: string } & PageSetupJournalState)[] {
  return [...journal.pageSetup]
    .filter(([sheetId]) => !isSheetRemoved(journal, sheetId))
    .filter(([, state]) => Object.keys(state).length > 0)
    .map(([sheetId, state]) => ({ sheetId, ...state }))
}

export function recordDefinedNamesChange(journal: EditJournal): void {
  journal.definedNames.dirty = true
}

export function recordWorkbookProtection(
  journal: EditJournal,
  desired: boolean,
  original: boolean,
): void {
  journal.workbookProtection.desired = desired === original ? null : desired
}

export function recordProtectedRangesChange(journal: EditJournal, sheetId: string): void {
  journal.protectedRangesDirty.add(sheetId)
}

export function recordThemeColors(
  journal: EditJournal,
  name: string,
  values: readonly string[],
): void {
  journal.theme.colors = { name, values: [...values] }
}

export function recordThemeFonts(
  journal: EditJournal,
  name: string,
  major: string,
  minor: string,
): void {
  journal.theme.fonts = { name, major, minor }
}

export function recordSheetProtection(
  journal: EditJournal,
  sheetId: string,
  desired: SheetProtectionInfo,
  original: SheetProtectionInfo | undefined,
): void {
  if (!desired.protected && !(original?.protected ?? false)) journal.sheetProtection.delete(sheetId)
  else journal.sheetProtection.set(sheetId, desired)
}

export function recordCfChange(journal: EditJournal, sheetId: string): void {
  journal.cfDirty.add(sheetId)
}

export function recordDvChange(journal: EditJournal, sheetId: string): void {
  journal.dvDirty.add(sheetId)
}

export function recordHyperlinkEdit(
  journal: EditJournal,
  sheetId: string,
  row: number,
  column: number,
  target: string | null,
): void {
  const links = journal.hyperlinks.get(sheetId) ?? new Map<string, string | null>()
  links.set(`${row}:${column}`, target)
  journal.hyperlinks.set(sheetId, links)
}

export function hyperlinkEditAt(
  journal: EditJournal,
  sheetId: string,
  row: number,
  column: number,
): string | null | undefined {
  return journal.hyperlinks.get(sheetId)?.get(`${row}:${column}`)
}

export function toSaveHyperlinkEdits(journal: EditJournal): WorkbookHyperlinkEdit[] {
  const edits: WorkbookHyperlinkEdit[] = []
  for (const [sheetId, links] of journal.hyperlinks) {
    if (isSheetRemoved(journal, sheetId)) continue
    for (const [key, target] of links) {
      const [row, column] = key.split(':').map(Number)
      if (row === undefined || column === undefined) continue
      edits.push({ sheetId, row, column, target })
    }
  }
  return edits
}

export function recordFilterChange(journal: EditJournal, sheetId: string): void {
  journal.filterDirty.add(sheetId)
}

export function recordSheetInsert(journal: EditJournal, sheetId: string, name: string): void {

  if (journal.sheets.removed.delete(sheetId)) return
  journal.sheets.added.set(sheetId, { name })
}

export function recordSheetRemove(journal: EditJournal, sheetId: string): void {
  journal.sheets.removed.add(sheetId)
}

export function recordSheetDuplicate(
  journal: EditJournal,
  sheetId: string,
  name: string,
  sourceSheetId: string,
): void {
  if (journal.sheets.removed.delete(sheetId)) return
  journal.sheets.added.set(sheetId, { name, sourceSheetId })
  const sourceCells = journal.cells.get(sourceSheetId)
  if (sourceCells && sourceCells.size > 0) {
    journal.cells.set(sheetId, new Map(sourceCells))
  }
  const sourceFills = journal.bulkConstantFills.get(sourceSheetId)
  if (sourceFills && sourceFills.length > 0) {
    const copiedIds = new Map<number, number>()
    journal.bulkConstantFills.set(
      sheetId,
      sourceFills.map((fill) => {
        let journalId = copiedIds.get(fill.journalId)
        if (journalId === undefined) {
          journalId = ++bulkConstantFillSequence
          copiedIds.set(fill.journalId, journalId)
        }
        return { ...fill, sheetId, journalId }
      }),
    )
  }
  const sourceLinks = journal.hyperlinks.get(sourceSheetId)
  if (sourceLinks && sourceLinks.size > 0) {
    journal.hyperlinks.set(sheetId, new Map(sourceLinks))
  }
  const sourceOps = journal.structuralOps.get(sourceSheetId)
  if (sourceOps && sourceOps.length > 0) {
    journal.structuralOps.set(sheetId, [...sourceOps])
  }
  const sourceTabColor = journal.sheets.tabColor.get(sourceSheetId)
  if (sourceTabColor !== undefined) journal.sheets.tabColor.set(sheetId, sourceTabColor)
}

export function resolveDuplicateSource(journal: EditJournal, sheetId: string): string | undefined {
  let current = sheetId
  for (;;) {
    const added = journal.sheets.added.get(current)
    if (!added) return current
    if (added.sourceSheetId === undefined) return undefined
    current = added.sourceSheetId
  }
}

export function recordSheetRename(
  journal: EditJournal,
  sheetId: string,
  name: string,
  originalName: string | undefined,
): void {
  const added = journal.sheets.added.get(sheetId)
  if (added) {

    journal.sheets.added.set(sheetId, { ...added, name })
    return
  }
  if (name === originalName) journal.sheets.renamed.delete(sheetId)
  else journal.sheets.renamed.set(sheetId, name)
}

export function isSheetRemoved(journal: EditJournal, sheetId: string): boolean {
  return journal.sheets.removed.has(sheetId)
}

export function recordSheetOrderChange(journal: EditJournal): void {
  journal.sheets.orderDirty = true
}

export function recordSheetHidden(
  journal: EditJournal,
  sheetId: string,
  hidden: boolean,
  originallyHidden: boolean,
): void {
  if (hidden === originallyHidden) journal.sheets.hidden.delete(sheetId)
  else journal.sheets.hidden.set(sheetId, hidden)
}

export function normalizeTabColor(color: unknown): string | null {
  if (typeof color !== 'string') return null
  const hex = /^#?([0-9a-f]{6})$/i.exec(color.trim())
  return hex ? `#${hex[1]!.toUpperCase()}` : null
}

export function recordSheetTabColor(
  journal: EditJournal,
  sheetId: string,
  color: unknown,
  originalColor: unknown,
): void {
  const desired = normalizeTabColor(color)
  if (desired === normalizeTabColor(originalColor)) journal.sheets.tabColor.delete(sheetId)
  else journal.sheets.tabColor.set(sheetId, desired)
}

export function sheetOpCount(journal: EditJournal): number {
  const { added, removed, renamed, hidden, tabColor, orderDirty } = journal.sheets
  let total = orderDirty ? 1 : 0
  for (const sheetId of added.keys()) if (!removed.has(sheetId)) total += 1
  for (const sheetId of removed) if (!added.has(sheetId)) total += 1
  for (const sheetId of renamed.keys()) if (!removed.has(sheetId)) total += 1
  for (const sheetId of hidden.keys()) if (!removed.has(sheetId)) total += 1
  for (const sheetId of tabColor.keys()) if (!removed.has(sheetId)) total += 1
  return total
}

export function toSaveSheetOps(journal: EditJournal): WorkbookSheetOp[] {
  const { added, removed, renamed, hidden, tabColor, orderDirty } = journal.sheets
  const ops: WorkbookSheetOp[] = []
  for (const [sheetId, sheet] of added) {
    if (removed.has(sheetId)) continue
    const source =
      sheet.sourceSheetId === undefined
        ? undefined
        : resolveDuplicateSource(journal, sheet.sourceSheetId)
    ops.push(
      source === undefined
        ? { kind: 'add-sheet', sheetId, name: sheet.name }
        : { kind: 'duplicate-sheet', sheetId, name: sheet.name, sourceSheetId: source },
    )
  }
  for (const sheetId of removed) {
    if (!added.has(sheetId)) ops.push({ kind: 'remove-sheet', sheetId })
  }
  for (const [sheetId, newName] of renamed) {
    if (!removed.has(sheetId)) ops.push({ kind: 'rename-sheet', sheetId, newName })
  }
  for (const [sheetId, isHidden] of hidden) {
    if (!removed.has(sheetId)) ops.push({ kind: 'set-sheet-hidden', sheetId, hidden: isHidden })
  }
  for (const [sheetId, color] of tabColor) {
    if (!removed.has(sheetId)) ops.push({ kind: 'set-sheet-tab-color', sheetId, color })
  }
  if (orderDirty) ops.push({ kind: 'reorder-sheets' })
  return ops
}

export function recordChartEdit(
  journal: EditJournal,
  chartPath: string,
  edit: Omit<WorkbookChartEdit, 'chartPath'>,
): void {
  let previous = journal.chartEdits.get(chartPath)
  if (edit.seriesSet && previous) {

    const {
      series: _series,
      seriesColors: _colors,
      pointColors: _points,
      pointExplosions: _explosions,
      ...rest
    } = previous
    previous = rest
  }
  journal.chartEdits.set(chartPath, {
    ...previous,
    ...edit,
    ...(previous?.seriesColors || edit.seriesColors
      ? { seriesColors: { ...previous?.seriesColors, ...edit.seriesColors } }
      : {}),
    ...(previous?.pointColors || edit.pointColors
      ? { pointColors: mergePointColorEdits(previous?.pointColors, edit.pointColors) }
      : {}),
    ...(previous?.pointExplosions || edit.pointExplosions
      ? { pointExplosions: { ...previous?.pointExplosions, ...edit.pointExplosions } }
      : {}),
    ...(previous?.axisTitles || edit.axisTitles
      ? { axisTitles: { ...previous?.axisTitles, ...edit.axisTitles } }
      : {}),
    ...(previous?.valueAxis || edit.valueAxis
      ? { valueAxis: { ...previous?.valueAxis, ...edit.valueAxis } }
      : {}),
    ...(previous?.series || edit.series
      ? { series: mergeSeriesEdits(previous?.series, edit.series) }
      : {}),
  })
}

function mergePointColorEdits(
  previous: WorkbookChartEdit['pointColors'],
  next: WorkbookChartEdit['pointColors'],
): NonNullable<WorkbookChartEdit['pointColors']> {
  const merged: Record<string, Record<string, string>> = { ...previous }
  for (const [seriesKey, points] of Object.entries(next ?? {})) {
    merged[seriesKey] = { ...merged[seriesKey], ...points }
  }
  return merged
}

function mergeSeriesEdits(
  previous: WorkbookChartEdit['series'],
  next: WorkbookChartEdit['series'],
): NonNullable<WorkbookChartEdit['series']> {
  const byIndex = new Map<number, NonNullable<WorkbookChartEdit['series']>[number]>()
  for (const entry of [...(previous ?? []), ...(next ?? [])]) {
    byIndex.set(entry.index, { ...byIndex.get(entry.index), ...entry })
  }
  return [...byIndex.values()]
}

export function recordTableAdd(journal: EditJournal, table: WorkbookTableAdd): void {
  journal.tableAdds.push(table)
}

export function updateTableAdd(
  journal: EditJournal,
  sheetId: string,
  name: string,
  patch: Partial<Omit<WorkbookTableAdd, 'sheetId'>>,
): boolean {
  const index = journal.tableAdds.findIndex(
    (t) => t.sheetId === sheetId && t.name.toLowerCase() === name.toLowerCase(),
  )
  if (index < 0) return false
  const existing = journal.tableAdds[index]!
  const next: WorkbookTableAdd = { ...existing }
  for (const [key, value] of Object.entries(patch)) {
    if (value === undefined) continue
    ;(next as Record<string, unknown>)[key] =
      key === 'columnNames' ? [...(value as readonly string[])] : value
  }
  journal.tableAdds[index] = next
  return true
}

function tableEditKey(sheetId: string, tableName: string): string {
  return `${sheetId}\u0000${tableName.toLowerCase()}`
}

export function recordTableEdit(journal: EditJournal, edit: WorkbookTableEdit): void {
  const key = tableEditKey(edit.sheetId, edit.tableName)
  if (edit.remove) {
    journal.tableEdits.set(key, { sheetId: edit.sheetId, tableName: edit.tableName, remove: true })
    return
  }
  const previous = journal.tableEdits.get(key)
  const merged: WorkbookTableEdit = { ...(previous ?? {}), ...edit }
  journal.tableEdits.set(key, merged)
}

export function tableEditFor(
  journal: EditJournal,
  sheetId: string,
  tableName: string,
): WorkbookTableEdit | undefined {
  return journal.tableEdits.get(tableEditKey(sheetId, tableName))
}

export function toSaveTableEdits(journal: EditJournal): WorkbookTableEdit[] {
  return [...journal.tableEdits.values()].filter((edit) => !isSheetRemoved(journal, edit.sheetId))
}

export function recordPivotAdd(journal: EditJournal, pivot: WorkbookPivotAdd): void {
  journal.pivotAdds.push(pivot)
}

export interface SparklineAddEntry {
  readonly id: string
  readonly sheetId: string
  readonly type: 'line' | 'column' | 'stacked'
  readonly color?: string | undefined
  readonly cells: readonly { cell: string; sourceRef: string }[]
}

export function recordSparklineAdd(journal: EditJournal, entry: SparklineAddEntry): void {
  journal.sparklineAdds.push(entry)
}

export function removeSparklineAdd(journal: EditJournal, id: string): boolean {
  const index = journal.sparklineAdds.findIndex((entry) => entry.id === id)
  if (index < 0) return false
  journal.sparklineAdds.splice(index, 1)
  return true
}

export function toSaveSparklineAdds(journal: EditJournal): {
  sheetId: string
  type: 'line' | 'column' | 'stacked'
  color?: string
  cells: { cell: string; sourceRef: string }[]
}[] {
  return journal.sparklineAdds
    .filter((entry) => !isSheetRemoved(journal, entry.sheetId))
    .map((entry) => ({
      sheetId: entry.sheetId,
      type: entry.type,
      ...(entry.color === undefined ? {} : { color: entry.color }),
      cells: entry.cells.map((cell) => ({ ...cell })),
    }))
}

export function removeTableAdd(journal: EditJournal, sheetId: string, name: string): boolean {
  const index = journal.tableAdds.findIndex(
    (table) => table.sheetId === sheetId && table.name.toLowerCase() === name.toLowerCase(),
  )
  if (index < 0) return false
  journal.tableAdds.splice(index, 1)
  return true
}

export function toSavePivotAdds(journal: EditJournal): WorkbookPivotAdd[] {

  const clampCaptions = (items: readonly string[]): string[] =>
    items.map((item) => clampWireText(item, 255))
  return journal.pivotAdds
    .filter(
      (pivot) =>
        !isSheetRemoved(journal, pivot.sheetId) && !isSheetRemoved(journal, pivot.sourceSheetId),
    )
    .map((pivot) => ({
      ...pivot,
      fieldNames: clampCaptions(pivot.fieldNames),
      rowItems: clampCaptions(pivot.rowItems),
      ...(pivot.rowLevelItems === undefined
        ? {}
        : { rowLevelItems: pivot.rowLevelItems.map(clampCaptions) }),
      ...(pivot.columnItems === undefined ? {} : { columnItems: clampCaptions(pivot.columnItems) }),
      ...(pivot.colLevelItems === undefined
        ? {}
        : { colLevelItems: pivot.colLevelItems.map(clampCaptions) }),
    }))
}

export function recordVisualAdd(journal: EditJournal, visual: WorkbookVisualObject): void {
  journal.visualAdds.push(visual)
}

export function recordCellImageAdd(
  journal: EditJournal,
  entry: CellImageAdd,
): CellImageAdd | undefined {
  const displaced = removeCellImageAdd(journal, entry.sheetId, entry.row, entry.column)
  journal.cellImageAdds.push(entry)
  return displaced
}

export function removeCellImageAdd(
  journal: EditJournal,
  sheetId: string,
  row: number,
  column: number,
): CellImageAdd | undefined {
  const at = journal.cellImageAdds.findIndex(
    (existing) =>
      existing.sheetId === sheetId && existing.row === row && existing.column === column,
  )
  return at >= 0 ? journal.cellImageAdds.splice(at, 1)[0] : undefined
}

export function cellImageAddAt(
  journal: EditJournal,
  sheetId: string,
  row: number,
  column: number,
): CellImageAdd | undefined {
  return journal.cellImageAdds.find(
    (entry) => entry.sheetId === sheetId && entry.row === row && entry.column === column,
  )
}

export function recordNotePicture(journal: EditJournal, entry: NotePictureAdd): void {
  removeNotePicture(journal, entry.sheetId, entry.row, entry.column)
  journal.notePictures.push(entry)
}

export function removeNotePicture(
  journal: EditJournal,
  sheetId: string,
  row: number,
  column: number,
): void {
  const at = journal.notePictures.findIndex(
    (entry) => entry.sheetId === sheetId && entry.row === row && entry.column === column,
  )
  if (at >= 0) journal.notePictures.splice(at, 1)
}

export function notePicturesFor(
  journal: EditJournal,
  sheetId: string,
): Map<string, NotePictureAdd['picture']> {
  const pictures = new Map<string, NotePictureAdd['picture']>()
  for (const entry of journal.notePictures) {
    if (entry.sheetId === sheetId) pictures.set(`${entry.row}:${entry.column}`, entry.picture)
  }
  return pictures
}

export interface VisualArrangeChanges {
  readonly rotation?: number
  readonly flipH?: boolean
  readonly flipV?: boolean
  readonly altText?: string
  readonly editAs?: 'twoCell' | 'oneCell' | 'absolute'

  readonly hyperlink?: string
}

export interface VisualEditEntry extends VisualArrangeChanges {
  readonly sheetId: string
  readonly drawingPath: string
  readonly drawingIndex: number
  readonly remove?: true
  readonly anchor?: WorkbookVisualObject['anchor']

  readonly frameSize?: { readonly width: number; readonly height: number }

  readonly fillColor?: string
  readonly lineColor?: string

  readonly zIndex?: number
}

export interface VisualEditChanges extends VisualArrangeChanges {
  readonly remove?: true
  readonly anchor?: WorkbookVisualObject['anchor']
  readonly frameSize?: { width: number; height: number }
  readonly fillColor?: string
  readonly lineColor?: string
  readonly zIndex?: number
}

const ARRANGE_KEYS = [
  'rotation',
  'flipH',
  'flipV',
  'altText',
  'editAs',
  'hyperlink',
] as const satisfies readonly (keyof VisualArrangeChanges)[]

function mergeArrange(
  previous: VisualArrangeChanges | undefined,
  changes: VisualArrangeChanges,
): VisualArrangeChanges {
  const merged: Record<string, unknown> = {}
  for (const key of ARRANGE_KEYS) {
    const value = changes[key] ?? previous?.[key]
    if (value !== undefined) merged[key] = value
  }
  return merged as VisualArrangeChanges
}

export function recordVisualEdit(
  journal: EditJournal,
  visual: WorkbookVisualObject,
  changes: VisualEditChanges,
): boolean {
  if (visual.drawingPath === undefined || visual.drawingIndex === undefined) return false
  const previous = journal.visualEdits.get(visual.id)

  const remove = changes.remove ?? previous?.remove
  const anchor = changes.anchor ?? previous?.anchor
  const frameSize = changes.frameSize ?? previous?.frameSize
  const fillColor = changes.fillColor ?? previous?.fillColor
  const lineColor = changes.lineColor ?? previous?.lineColor
  const zIndex = changes.zIndex ?? previous?.zIndex
  journal.visualEdits.set(visual.id, {
    sheetId: visual.sheetId,
    drawingPath: visual.drawingPath,
    drawingIndex: visual.drawingIndex,
    ...(remove ? { remove: true as const } : {}),
    ...(anchor ? { anchor } : {}),
    ...(frameSize ? { frameSize } : {}),
    ...(remove
      ? {}
      : {
          ...(fillColor ? { fillColor } : {}),
          ...(lineColor ? { lineColor } : {}),
          ...(zIndex === undefined ? {} : { zIndex }),
          ...mergeArrange(previous, changes),
        }),
  })
  return true
}

export function removeVisualAdd(journal: EditJournal, visualId: string): boolean {
  const index = journal.visualAdds.findIndex((visual) => visual.id === visualId)
  if (index < 0) return false
  journal.visualAdds.splice(index, 1)
  return true
}

export function updateVisualAdd(
  journal: EditJournal,
  visualId: string,
  changes: VisualArrangeChanges & {
    anchor?: WorkbookVisualObject['anchor']
    frameSize?: { width: number; height: number }
    text?: string
    fillColor?: string
    lineColor?: string
  },
): boolean {
  const index = journal.visualAdds.findIndex((visual) => visual.id === visualId)
  const current = journal.visualAdds[index]
  if (!current) return false
  const next: WorkbookVisualObject = {
    ...current,
    ...(changes.anchor === undefined ? {} : { anchor: changes.anchor }),
    ...(changes.frameSize === undefined
      ? {}
      : { frameWidth: changes.frameSize.width, frameHeight: changes.frameSize.height }),
    ...(changes.text === undefined ? {} : { text: changes.text }),
    ...(changes.fillColor === undefined ? {} : { fillColor: changes.fillColor }),
    ...(changes.lineColor === undefined ? {} : { lineColor: changes.lineColor }),
    ...(changes.rotation === undefined ? {} : { rotation: changes.rotation }),
    ...(changes.flipH === undefined ? {} : { flipH: changes.flipH }),
    ...(changes.flipV === undefined ? {} : { flipV: changes.flipV }),
    ...(changes.altText === undefined ? {} : { altText: changes.altText }),
    ...(changes.editAs === undefined ? {} : { editAs: changes.editAs }),
    ...(changes.hyperlink === undefined ? {} : { hyperlink: changes.hyperlink }),
  }
  journal.visualAdds[index] = next
  return true
}

export function reorderVisualAdd(journal: EditJournal, visualId: string, to: number): boolean {
  const from = journal.visualAdds.findIndex((visual) => visual.id === visualId)
  if (from < 0) return false
  const [visual] = journal.visualAdds.splice(from, 1)
  journal.visualAdds.splice(Math.max(0, Math.min(to, journal.visualAdds.length)), 0, visual!)
  return true
}

export function toSaveTableAdds(journal: EditJournal): WorkbookTableAdd[] {
  return journal.tableAdds.filter((table) => !isSheetRemoved(journal, table.sheetId))
}

export function toSaveVisualEdits(journal: EditJournal): WorkbookVisualEdit[] {
  const edits: WorkbookVisualEdit[] = []
  for (const entry of journal.visualEdits.values()) {
    if (isSheetRemoved(journal, entry.sheetId)) continue
    edits.push({
      drawingPath: entry.drawingPath,
      drawingIndex: entry.drawingIndex,
      ...(entry.remove ? { remove: true as const } : {}),
      ...(entry.anchor ? { anchor: entry.anchor } : {}),
      ...(entry.frameSize ? { frameSize: entry.frameSize } : {}),
      ...(entry.fillColor ? { fillColor: entry.fillColor } : {}),
      ...(entry.lineColor ? { lineColor: entry.lineColor } : {}),
      ...(entry.zIndex === undefined ? {} : { zIndex: entry.zIndex }),
      ...mergeArrange(undefined, entry),
    })
  }
  return edits
}

function visualAddProperties(visual: WorkbookVisualObject): WorkbookVisualAddProperties {
  return {
    ...(visual.rotation ? { rotation: visual.rotation } : {}),
    ...(visual.flipH ? { flipH: true } : {}),
    ...(visual.flipV ? { flipV: true } : {}),
    ...(visual.rotation && visual.frameWidth && visual.frameHeight
      ? {
          frameSize: {
            width: Math.max(1, Math.round(visual.frameWidth)),
            height: Math.max(1, Math.round(visual.frameHeight)),
          },
        }
      : {}),
    ...(visual.altText ? { altText: clampWireText(visual.altText, 2_000) } : {}),
    ...(visual.hyperlink ? { hyperlink: clampWireText(visual.hyperlink, 2_048) } : {}),
    ...(visual.editAs && visual.editAs !== 'twoCell' ? { editAs: visual.editAs } : {}),
  }
}

type WorkbookVisualAddProperties = Pick<
  NonNullable<WorkbookVisualAdd['shape']>,
  'rotation' | 'flipH' | 'flipV' | 'frameSize' | 'altText' | 'hyperlink' | 'editAs'
>

function clampWireText(text: string, max: number): string {
  return text.length > max ? text.slice(0, max) : text
}

function clampCategories(categories: readonly string[]): string[] {
  return categories.map((label) => clampWireText(label, CHART_CATEGORY_WIRE_MAX))
}

export function toSaveCellImageAdds(journal: EditJournal): WorkbookCellImageAdd[] {
  const additions: WorkbookCellImageAdd[] = []
  for (const entry of journal.cellImageAdds) {
    if (isSheetRemoved(journal, entry.sheetId)) continue
    const base64 = entry.dataUrl.split(',')[1]
    if (!base64) continue
    additions.push({
      sheetId: entry.sheetId,
      row: entry.row,
      column: entry.column,
      mediaType: entry.mediaType,
      base64,
    })
  }
  return additions
}

export function toSaveVisualAdds(journal: EditJournal): WorkbookVisualAdd[] {
  const additions: WorkbookVisualAdd[] = []
  for (const visual of journal.visualAdds) {
    if (isSheetRemoved(journal, visual.sheetId)) continue
    if (visual.kind === 'image') {
      const mediaType = (['image/png', 'image/jpeg', 'image/gif'] as const).find(
        (type) => type === visual.mediaType,
      )
      const base64 = visual.mediaDataUrl?.split(',')[1]
      if (!mediaType || !base64) continue
      additions.push({
        sheetId: visual.sheetId,
        anchor: visual.anchor,
        image: {
          mediaType,
          base64,
          ...(visual.opacity !== undefined && visual.opacity < 1
            ? { opacity: visual.opacity }
            : {}),
          ...(visual.crop ? { crop: visual.crop } : {}),
          ...visualAddProperties(visual),
        },
      })
      continue
    }
    if (visual.kind === 'shape') {
      const shapeType = ADDABLE_SHAPE_TYPES.find((type) => type === visual.shapeType)
      if (!shapeType) continue
      additions.push({
        sheetId: visual.sheetId,
        anchor: visual.anchor,
        shape: {
          shapeType,
          ...(visual.fillColor === undefined || visual.fillColor === 'none'
            ? {}
            : { fillColor: visual.fillColor }),
          ...(visual.lineColor === undefined ? {} : { lineColor: visual.lineColor }),
          ...(visual.text === undefined ? {} : { text: clampWireText(visual.text, 1_000) }),
          ...(visual.name === 'TextBox' ? { isTextBox: true } : {}),
          ...visualAddProperties(visual),
        },
      })
      continue
    }
    if (visual.kind !== 'chart' || !visual.chart) continue
    const chartType =
      visual.chart.chartTypes.includes('barChart') && visual.chart.chartTypes.includes('lineChart')
        ? 'combo'
        : visual.chart.chartTypes.includes('pieChart')
          ? 'pie'
          : visual.chart.chartTypes.includes('doughnutChart')
            ? 'doughnut'
            : visual.chart.chartTypes.includes('scatterChart')
              ? 'scatter'
              : visual.chart.chartTypes.includes('radarChart')
                ? 'radar'
                : visual.chart.chartTypes.includes('lineChart')
                  ? 'line'
                  : visual.chart.chartTypes.includes('areaChart')
                    ? 'area'
                    : visual.chart.chartTypes.includes('barChart')
                      ? visual.chart.barDirection === 'bar'
                        ? 'bar'
                        : 'column'
                      : null
    if (chartType === null) continue
    const axisTitles = {
      ...(typeof visual.chart.axisTitles?.category === 'string' && visual.chart.axisTitles.category
        ? { category: clampWireText(visual.chart.axisTitles.category, CHART_TEXT_WIRE_MAX) }
        : {}),
      ...(typeof visual.chart.axisTitles?.value === 'string' && visual.chart.axisTitles.value
        ? { value: clampWireText(visual.chart.axisTitles.value, CHART_TEXT_WIRE_MAX) }
        : {}),
    }
    const chartProperties = visualAddProperties(visual)
    additions.push({
      sheetId: visual.sheetId,
      anchor: visual.anchor,
      chart: {
        chartType,
        ...(chartProperties.altText ? { altText: chartProperties.altText } : {}),
        ...(chartProperties.editAs ? { editAs: chartProperties.editAs } : {}),
        title: clampWireText(visual.chart.title, CHART_TEXT_WIRE_MAX),
        series: visual.chart.series.map((series) => ({
          name: clampWireText(series.name, CHART_TEXT_WIRE_MAX),
          categories: clampCategories(series.categories),
          values: series.values,
          ...(series.valuesRef === undefined ? {} : { valuesRef: series.valuesRef }),
          ...(series.categoriesRef === undefined ? {} : { categoriesRef: series.categoriesRef }),
          ...(series.color === undefined ? {} : { color: series.color }),
          ...(series.pointColors === undefined || series.pointColors.length === 0
            ? {}
            : {
                pointColors: Object.fromEntries(
                  series.pointColors.map((point) => [String(point.index), point.color]),
                ),
              }),
          ...(series.explosionPct === undefined
            ? {}
            : { explosionPct: Math.round(series.explosionPct) }),
          ...(series.pointExplosions === undefined || series.pointExplosions.length === 0
            ? {}
            : {
                pointExplosions: Object.fromEntries(
                  series.pointExplosions.map((point) => [
                    String(point.index),
                    Math.round(point.pct),
                  ]),
                ),
              }),

          ...(series.plot === 'barChart' || series.plot === 'lineChart'
            ? { plot: series.plot }
            : {}),
          ...(series.secondaryAxis === undefined ? {} : { secondaryAxis: series.secondaryAxis }),
        })),
        ...(visual.chart.legend === undefined ? {} : { legend: visual.chart.legend }),

        ...(visual.chart.dataLabels === undefined
          ? {}
          : {
              dataLabels:
                visual.chart.dataLabels === 'category-value-percent'
                  ? 'category-percent'
                  : visual.chart.dataLabels,
            }),
        ...(visual.chart.dataLabelPosition === undefined
          ? {}
          : { dataLabelPosition: visual.chart.dataLabelPosition }),
        ...(visual.chart.dataLabelFormat === undefined
          ? {}
          : { dataLabelFormat: visual.chart.dataLabelFormat }),
        ...(Object.keys(axisTitles).length === 0 ? {} : { axisTitles }),
        ...(visual.chart.grouping === undefined ? {} : { grouping: visual.chart.grouping }),
        ...(visual.chart.gridlines === undefined ? {} : { gridlines: visual.chart.gridlines }),
        ...(visual.chart.valueAxis === undefined ? {} : { valueAxis: visual.chart.valueAxis }),
        ...(visual.chart.gapWidthPct === undefined
          ? {}
          : { gapWidthPct: Math.round(visual.chart.gapWidthPct) }),
        ...(visual.chart.holeSizePct === undefined
          ? {}
          : { holeSizePct: Math.round(visual.chart.holeSizePct) }),

        ...(visual.chart.pivotTablePath === undefined
          ? {}
          : { pivotTablePath: visual.chart.pivotTablePath }),
      },
    })
  }
  return additions
}

export function toSaveChartEdits(journal: EditJournal): WorkbookChartEdit[] {
  return [...journal.chartEdits].map(([chartPath, edit]) => ({
    chartPath,
    ...edit,
    ...(edit.title === undefined ? {} : { title: clampWireText(edit.title, CHART_TEXT_WIRE_MAX) }),
    ...(edit.axisTitles === undefined
      ? {}
      : {
          axisTitles: {
            ...(edit.axisTitles.category === undefined
              ? {}
              : {
                  category:
                    edit.axisTitles.category === null
                      ? null
                      : clampWireText(edit.axisTitles.category, CHART_TEXT_WIRE_MAX),
                }),
            ...(edit.axisTitles.value === undefined
              ? {}
              : {
                  value:
                    edit.axisTitles.value === null
                      ? null
                      : clampWireText(edit.axisTitles.value, CHART_TEXT_WIRE_MAX),
                }),
          },
        }),
    ...(edit.series === undefined
      ? {}
      : {
          series: edit.series.map((entry) => ({
            ...entry,
            ...(entry.name === undefined
              ? {}
              : { name: clampWireText(entry.name, CHART_TEXT_WIRE_MAX) }),
            ...(entry.categories === undefined
              ? {}
              : { categories: clampCategories(entry.categories) }),
          })),
        }),
    ...(edit.seriesSet === undefined
      ? {}
      : {
          seriesSet: edit.seriesSet.map((entry) => ({
            ...entry,
            name: clampWireText(entry.name, CHART_TEXT_WIRE_MAX),
            ...(entry.categories === undefined
              ? {}
              : { categories: clampCategories(entry.categories) }),
          })),
        }),
  }))
}

interface RowColumnShift {
  readonly axis: 'row' | 'column'
  readonly removing: boolean
  readonly index: number
  readonly count: number

  readonly swap?: SwapSpans
}

interface SwapSpans {
  readonly first: { readonly start: number; readonly end: number }
  readonly second: { readonly start: number; readonly end: number }
}

export function toSwapSpans(op: { index: number; count: number; before: number }): SwapSpans {
  return op.before > op.index
    ? {
        first: { start: op.index, end: op.index + op.count - 1 },
        second: { start: op.index + op.count, end: op.before - 1 },
      }
    : {
        first: { start: op.before, end: op.index - 1 },
        second: { start: op.index, end: op.index + op.count - 1 },
      }
}

export function swapPosition(position: number, swap: SwapSpans): number {
  if (position >= swap.first.start && position <= swap.first.end) {
    return position + (swap.second.end - swap.second.start + 1)
  }
  if (position >= swap.second.start && position <= swap.second.end) {
    return position - (swap.first.end - swap.first.start + 1)
  }
  return position
}

function toRowColumnShift(op: {
  kind: string
  index: number
  count: number
  before?: number
}): RowColumnShift {
  return {
    axis: op.kind === 'insert-cols' || op.kind === 'remove-cols' ? 'column' : 'row',
    removing: op.kind === 'remove-rows' || op.kind === 'remove-cols',
    index: op.index,
    count: op.count,
    ...(op.kind === 'move-rows' && op.before !== undefined
      ? { swap: toSwapSpans({ index: op.index, count: op.count, before: op.before }) }
      : {}),
  }
}

function moveAnchorMark(
  position: number,
  shift: RowColumnShift,
): { position: number; clamped: boolean } {
  if (shift.removing) {
    if (position >= shift.index + shift.count) {
      return { position: position - shift.count, clamped: false }
    }
    if (position >= shift.index) return { position: shift.index, clamped: true }
    return { position, clamped: false }
  }
  return {
    position: position >= shift.index ? position + shift.count : position,
    clamped: false,
  }
}

function shiftVisualAnchor(
  anchor: WorkbookVisualObject['anchor'],
  shift: RowColumnShift,
): WorkbookVisualObject['anchor'] {
  if (shift.swap) {

    const fromRow = anchor.fromRow
    const toRow = anchor.toRow
    const { first, second } = shift.swap
    const inside = (span: { start: number; end: number }): boolean =>
      fromRow >= span.start && toRow <= span.end
    if (!inside(first) && !inside(second)) return anchor
    const mappedFrom = swapPosition(fromRow, shift.swap)
    return { ...anchor, fromRow: mappedFrom, toRow: mappedFrom + (toRow - fromRow) }
  }
  const from = moveAnchorMark(shift.axis === 'row' ? anchor.fromRow : anchor.fromColumn, shift)
  const to = moveAnchorMark(shift.axis === 'row' ? anchor.toRow : anchor.toColumn, shift)
  return shift.axis === 'row'
    ? {
        ...anchor,
        fromRow: from.position,
        toRow: to.position,
        fromRowOffset: from.clamped ? 0 : anchor.fromRowOffset,
        toRowOffset: to.clamped ? 0 : anchor.toRowOffset,
      }
    : {
        ...anchor,
        fromColumn: from.position,
        toColumn: to.position,
        fromColumnOffset: from.clamped ? 0 : anchor.fromColumnOffset,
        toColumnOffset: to.clamped ? 0 : anchor.toColumnOffset,
      }
}

function shiftSeriesRef(ref: string, sheetName: string, shift: RowColumnShift): string | null {
  const split = splitSheetRef(ref)
  if (!split || split.sheetName !== sheetName) return ref
  let area
  try {
    area = parseRange(split.range)
  } catch {
    return ref
  }
  let start = shift.axis === 'row' ? area.startRow : area.startColumn
  let end = shift.axis === 'row' ? area.endRow : area.endColumn
  const { index, count } = shift
  if (shift.swap) {

    const { first, second } = shift.swap
    const inside = (span: { start: number; end: number }): boolean =>
      start >= span.start && end <= span.end
    if (!inside(first) && !inside(second)) return ref
    const delta = swapPosition(start, shift.swap) - start
    start += delta
    end += delta
  } else if (shift.removing) {
    if (start >= index && end < index + count) return null
    start = start >= index + count ? start - count : start >= index ? index : start
    end = end >= index + count ? end - count : end >= index ? index - 1 : end
  } else if (end >= index) {

    if (start >= index) start += count
    end += count
  }
  const moved =
    shift.axis === 'row'
      ? { ...area, startRow: start, endRow: end }
      : { ...area, startColumn: start, endColumn: end }
  const name = sheetName.replace(/'/g, "''")
  const cell = (row: number, column: number): string => `$${columnLabel(column)}$${row + 1}`
  const head = cell(moved.startRow, moved.startColumn)
  const tail = cell(moved.endRow, moved.endColumn)
  return `'${name}'!${head}${head === tail ? '' : `:${tail}`}`
}

function shiftSeriesEntry<
  T extends { valuesRef?: string | undefined; categoriesRef?: string | undefined },
>(entry: T, sheetName: string, shift: RowColumnShift): T {
  const next = { ...entry }
  if (entry.valuesRef !== undefined) {
    const moved = shiftSeriesRef(entry.valuesRef, sheetName, shift)
    if (moved === null) delete next.valuesRef
    else next.valuesRef = moved
  }
  if (entry.categoriesRef !== undefined) {
    const moved = shiftSeriesRef(entry.categoriesRef, sheetName, shift)
    if (moved === null) delete next.categoriesRef
    else next.categoriesRef = moved
  }
  return next
}

export function shiftVisualForStructuralOp(
  visual: WorkbookVisualObject,
  sheetId: string,
  sheetName: string | undefined,
  op: StructuralJournalOp,
): WorkbookVisualObject {
  if (!('index' in op)) return visual
  const shift = toRowColumnShift(op)
  const anchor =
    visual.sheetId === sheetId ? shiftVisualAnchor(visual.anchor, shift) : visual.anchor
  const chart =
    visual.chart === undefined || sheetName === undefined
      ? visual.chart
      : {
          ...visual.chart,
          series: visual.chart.series.map((series) => shiftSeriesEntry(series, sheetName, shift)),
        }
  return { ...visual, anchor, ...(chart === undefined ? {} : { chart }) }
}

export function removeStructuralOp(
  journal: EditJournal,
  sheetId: string,
  op: StructuralJournalOp,
): void {
  const ops = journal.structuralOps.get(sheetId)
  if (!ops) return
  const index = ops.lastIndexOf(op)
  if (index === -1) return
  ops.splice(index, 1)
  if (ops.length === 0) journal.structuralOps.delete(sheetId)
}

export function recordStructuralOp(
  journal: EditJournal,
  sheetId: string,
  op: StructuralJournalOp,
  sheetName?: string,
): void {
  const ops = journal.structuralOps.get(sheetId) ?? []

  const last = ops[ops.length - 1]
  const cancels =
    'index' in op &&
    last !== undefined &&
    'index' in last &&
    ((op.kind === 'remove-rows' || op.kind === 'remove-cols') &&
    last.kind === (op.kind === 'remove-rows' ? 'insert-rows' : 'insert-cols') &&
    last.index === op.index &&
    last.count === op.count
      ? true
      :
        op.kind === 'move-rows' &&
        last.kind === 'move-rows' &&
        op.count === last.count &&
        op.index === (last.before > last.index ? last.before - last.count : last.before) &&
        op.before === (last.before > last.index ? last.index : last.index + last.count))
  if (cancels) {
    ops.pop()
    if (ops.length === 0) journal.structuralOps.delete(sheetId)
    else journal.structuralOps.set(sheetId, ops)
  } else {
    ops.push(op)
    journal.structuralOps.set(sheetId, ops)
  }

  if (!('index' in op)) return
  const rowColumnOp = op
  const axis = op.kind === 'insert-cols' || op.kind === 'remove-cols' ? 'column' : 'row'
  const removing = op.kind === 'remove-rows' || op.kind === 'remove-cols'
  const swap = rowColumnOp.kind === 'move-rows' ? toSwapSpans(rowColumnOp) : null
  const movePosition = (position: number): number | null => {
    const { index, count } = rowColumnOp
    if (swap) return swapPosition(position, swap)
    if (removing) {
      if (position >= index && position < index + count) return null
      return position >= index + count ? position - count : position
    }
    return position >= index ? position + count : position
  }
  const sheetEntries = journal.cells.get(sheetId)
  if (sheetEntries && sheetEntries.size > 0) {
    const shifted = new Map<string, JournalEntry>()
    for (const entry of sheetEntries.values()) {
      const moved = movePosition(axis === 'row' ? entry.row : entry.column)
      if (moved === null) continue
      const next = axis === 'row' ? { ...entry, row: moved } : { ...entry, column: moved }
      shifted.set(`${next.row}:${next.column}`, next)
    }
    journal.cells.set(sheetId, shifted)
  }
  const fills = journal.bulkConstantFills.get(sheetId)
  if (fills && fills.length > 0) {
    const shiftedFills: JournalBulkConstantFill[] = []
    for (const fill of fills) {
      const start = axis === 'row' ? fill.startRow : fill.startColumn
      const end = axis === 'row' ? fill.endRow : fill.endColumn
      let segmentStart: number | null = null
      let segmentEnd: number | null = null
      const flush = () => {
        if (segmentStart === null || segmentEnd === null) return
        shiftedFills.push(
          axis === 'row'
            ? { ...fill, startRow: segmentStart, endRow: segmentEnd }
            : { ...fill, startColumn: segmentStart, endColumn: segmentEnd },
        )
        segmentStart = null
        segmentEnd = null
      }
      for (let position = start; position <= end; position += 1) {
        const moved = movePosition(position)
        if (moved === null) {
          flush()
          continue
        }
        if (segmentStart === null || segmentEnd === null) {
          segmentStart = moved
          segmentEnd = moved
        } else if (moved === segmentEnd + 1) {
          segmentEnd = moved
        } else {
          flush()
          segmentStart = moved
          segmentEnd = moved
        }
      }
      flush()
    }
    if (shiftedFills.length > 0) journal.bulkConstantFills.set(sheetId, shiftedFills)
    else journal.bulkConstantFills.delete(sheetId)
  }
  const links = journal.hyperlinks.get(sheetId)
  if (links && links.size > 0) {
    const shiftedLinks = new Map<string, string | null>()
    for (const [key, target] of links) {
      const [row, column] = key.split(':').map(Number)
      if (row === undefined || column === undefined) continue
      const moved = movePosition(axis === 'row' ? row : column)
      if (moved === null) continue
      const next = axis === 'row' ? `${moved}:${column}` : `${row}:${moved}`
      shiftedLinks.set(next, target)
    }
    journal.hyperlinks.set(sheetId, shiftedLinks)
  }

  const pageSetup = journal.pageSetup.get(sheetId)
  const breaksKey = axis === 'row' ? 'rowBreaks' : 'colBreaks'
  const breaks = pageSetup?.[breaksKey]
  if (pageSetup && breaks !== undefined) {
    const moved = [
      ...new Set(
        breaks
          .map(movePosition)
          .filter((position): position is number => position !== null && position > 0),
      ),
    ].sort((a, b) => a - b)
    journal.pageSetup.set(sheetId, { ...pageSetup, [breaksKey]: moved })
  }

  const shift = toRowColumnShift(rowColumnOp)
  journal.visualAdds.forEach((visual, at) => {
    journal.visualAdds[at] = shiftVisualForStructuralOp(visual, sheetId, sheetName, op)
  })
  for (let at = journal.cellImageAdds.length - 1; at >= 0; at -= 1) {
    const entry = journal.cellImageAdds[at]
    if (!entry || entry.sheetId !== sheetId) continue
    const moved = movePosition(axis === 'row' ? entry.row : entry.column)
    if (moved === null) journal.cellImageAdds.splice(at, 1)
    else if (axis === 'row') journal.cellImageAdds[at] = { ...entry, row: moved }
    else journal.cellImageAdds[at] = { ...entry, column: moved }
  }
  for (const [id, entry] of journal.visualEdits) {
    if (entry.sheetId !== sheetId || entry.anchor === undefined) continue
    journal.visualEdits.set(id, { ...entry, anchor: shiftVisualAnchor(entry.anchor, shift) })
  }
  if (sheetName !== undefined) {
    for (const [chartPath, edit] of journal.chartEdits) {
      if (edit.series === undefined && edit.seriesSet === undefined) continue
      journal.chartEdits.set(chartPath, {
        ...edit,
        ...(edit.series === undefined
          ? {}
          : { series: edit.series.map((entry) => shiftSeriesEntry(entry, sheetName, shift)) }),
        ...(edit.seriesSet === undefined
          ? {}
          : {
              seriesSet: edit.seriesSet.map((entry) => shiftSeriesEntry(entry, sheetName, shift)),
            }),
      })
    }
  }
}

export function structuralOpCount(journal: EditJournal): number {
  let total = 0
  for (const ops of journal.structuralOps.values()) total += ops.length
  return total
}

export function toSaveStructuralOps(journal: EditJournal): WorkbookStructuralOp[] {
  const ops: WorkbookStructuralOp[] = []
  for (const [sheetId, sheetOps] of journal.structuralOps) {
    if (isSheetRemoved(journal, sheetId)) continue
    for (const op of sheetOps) ops.push({ sheetId, ...op })
  }
  return ops
}

export interface BulkConstantFillRecord {
  readonly fill: JournalBulkConstantFill

  readonly purgedCells: JournalEntry[]
}

export function recordBulkConstantFill(
  journal: EditJournal,
  fill: WorkbookBulkConstantFill,
): BulkConstantFillRecord {
  const entry: JournalBulkConstantFill =
    'journalId' in fill && typeof fill.journalId === 'number'
      ? (fill as JournalBulkConstantFill)
      : { ...fill, journalId: ++bulkConstantFillSequence }
  const fills = journal.bulkConstantFills.get(fill.sheetId) ?? []
  fills.push(entry)
  journal.bulkConstantFills.set(fill.sheetId, fills)

  const purgedCells: JournalEntry[] = []
  const cells = journal.cells.get(fill.sheetId)
  if (cells) {
    for (const [key, cell] of cells) {
      if (
        !cell.hasValue ||
        cell.row < fill.startRow ||
        cell.row > fill.endRow ||
        cell.column < fill.startColumn ||
        cell.column > fill.endColumn
      )
        continue
      purgedCells.push(cell)
      if (cell.style !== undefined || cell.styleReset !== undefined) {
        cells.set(key, {
          row: cell.row,
          column: cell.column,
          hasValue: false,
          value: null,
          ...(cell.style === undefined ? {} : { style: cell.style }),
          ...(cell.styleReset === undefined ? {} : { styleReset: cell.styleReset }),
        })
      } else {
        cells.delete(key)
      }
    }
  }
  return { fill: entry, purgedCells }
}

export function restoreJournalCells(
  journal: EditJournal,
  sheetId: string,
  entries: readonly JournalEntry[],
): void {
  if (entries.length === 0) return
  let cells = journal.cells.get(sheetId)
  if (!cells) {
    cells = new Map()
    journal.cells.set(sheetId, cells)
  }
  for (const entry of entries) cells.set(`${entry.row}:${entry.column}`, entry)
}

export function removeBulkConstantFill(journal: EditJournal, fill: WorkbookBulkConstantFill): void {
  const fills = journal.bulkConstantFills.get(fill.sheetId)
  if (!fills) return
  const journalId =
    'journalId' in fill && typeof fill.journalId === 'number' ? fill.journalId : undefined
  if (journalId === undefined) {
    const at = fills.lastIndexOf(fill as JournalBulkConstantFill)
    if (at >= 0) fills.splice(at, 1)
  } else {
    for (let at = fills.length - 1; at >= 0; at -= 1) {
      if (fills[at]?.journalId === journalId) fills.splice(at, 1)
    }
  }
  if (fills.length === 0) journal.bulkConstantFills.delete(fill.sheetId)
}

export function toSaveBulkConstantFills(journal: EditJournal): WorkbookBulkConstantFill[] {
  const fills: WorkbookBulkConstantFill[] = []
  for (const [sheetId, entries] of journal.bulkConstantFills) {
    if (isSheetRemoved(journal, sheetId)) continue
    for (const { journalId: _journalId, ...fill } of entries) fills.push(fill)
  }
  return fills
}

export function bulkConstantFillValueAt(
  journal: EditJournal,
  sheetId: string,
  row: number,
  column: number,
): { found: true; value: WorkbookBulkConstantFill['value'] } | { found: false } {
  if (journal.cells.get(sheetId)?.get(`${row}:${column}`)?.hasValue) return { found: false }
  const fills = journal.bulkConstantFills.get(sheetId)
  if (!fills) return { found: false }
  for (let at = fills.length - 1; at >= 0; at -= 1) {
    const fill = fills[at]
    if (
      fill &&
      row >= fill.startRow &&
      row <= fill.endRow &&
      column >= fill.startColumn &&
      column <= fill.endColumn
    ) {
      return { found: true, value: fill.value }
    }
  }
  return { found: false }
}

export function journalCellContentAt(
  journal: EditJournal,
  sheetId: string,
  row: number,
  column: number,
):
  | {
      found: true
      value: WorkbookBulkConstantFill['value']
      formula: string | null
    }
  | { found: false } {
  const entry = journal.cells.get(sheetId)?.get(`${row}:${column}`)
  if (entry?.hasValue) {
    return {
      found: true,
      value: entry.value,
      formula: entry.formula ?? null,
    }
  }
  const fill = bulkConstantFillValueAt(journal, sheetId, row, column)
  return fill.found ? { found: true, value: fill.value, formula: null } : fill
}

export function recordSetRangeValues(
  journal: EditJournal,
  sheetId: string,
  cellValue: unknown,
  resolveSharedFormula?: SharedFormulaResolver,
): JournalEntry[] {
  if (typeof cellValue !== 'object' || cellValue === null) return []
  const recorded: JournalEntry[] = []
  for (const [rowKey, rowValue] of Object.entries(cellValue)) {
    const row = Number(rowKey)
    if (!Number.isInteger(row) || row < 0) continue
    if (typeof rowValue !== 'object' || rowValue === null) continue
    for (const [columnKey, cell] of Object.entries(rowValue as Record<string, unknown>)) {
      const column = Number(columnKey)
      if (!Number.isInteger(column) || column < 0) continue
      let ingest = cell
      if (resolveSharedFormula && typeof cell === 'object' && cell !== null) {
        const data = cell as { f?: unknown; si?: unknown }
        const hasFormula = typeof data.f === 'string' && data.f.length > 0
        if (!hasFormula && typeof data.si === 'string' && data.si.length > 0) {
          const materialized = resolveSharedFormula(row, column, data.si)
          if (materialized) ingest = { ...cell, f: materialized }
        }
      }
      const entry = mergeIntoJournal(journal, sheetId, row, column, ingest)
      if (entry) recorded.push(entry)
    }
  }
  return recorded
}

export function recordSetNumfmt(
  journal: EditJournal,
  sheetId: string,
  params: unknown,
): JournalEntry[] {
  if (typeof params !== 'object' || params === null) return []
  const { refMap, values } = params as { refMap?: unknown; values?: unknown }
  if (
    typeof refMap !== 'object' ||
    refMap === null ||
    typeof values !== 'object' ||
    values === null
  ) {
    return []
  }
  const recorded: JournalEntry[] = []
  for (const [key, group] of Object.entries(values as Record<string, unknown>)) {
    const pattern = (refMap as Record<string, { pattern?: unknown } | undefined>)[key]?.pattern
    if (typeof pattern !== 'string' || pattern.length === 0) continue
    const ranges = (group as { ranges?: unknown }).ranges
    if (!Array.isArray(ranges)) continue
    for (const range of ranges) {
      if (typeof range !== 'object' || range === null) continue
      const { startRow, endRow, startColumn, endColumn } = range as Record<string, unknown>
      if (![startRow, endRow, startColumn, endColumn].every(isBoundedIndex)) continue
      for (let row = startRow as number; row <= (endRow as number); row += 1) {
        for (let column = startColumn as number; column <= (endColumn as number); column += 1) {
          const entry = mergeIntoJournal(journal, sheetId, row, column, {
            s: { n: { pattern } },
          })
          if (entry) recorded.push(entry)
        }
      }
    }
  }
  return recorded
}

export function recordRemoveNumfmt(
  journal: EditJournal,
  sheetId: string,
  params: unknown,
): JournalEntry[] {
  if (typeof params !== 'object' || params === null) return []
  const { ranges } = params as { ranges?: unknown }
  if (!Array.isArray(ranges)) return []
  const recorded: JournalEntry[] = []
  for (const range of ranges) {
    if (typeof range !== 'object' || range === null) continue
    const { startRow, endRow, startColumn, endColumn } = range as Record<string, unknown>
    if (![startRow, endRow, startColumn, endColumn].every(isBoundedIndex)) continue
    for (let row = startRow as number; row <= (endRow as number); row += 1) {
      for (let column = startColumn as number; column <= (endColumn as number); column += 1) {
        const entry = mergeIntoJournal(journal, sheetId, row, column, {
          s: { n: { pattern: 'General' } },
        })
        if (entry) recorded.push(entry)
      }
    }
  }
  return recorded
}

function isBoundedIndex(value: unknown): boolean {
  return typeof value === 'number' && Number.isInteger(value) && value >= 0 && value < 1_048_576
}

export function recordNeutralStyleEdit(
  journal: EditJournal,
  sheetId: string,
  row: number,
  column: number,
  delta: WorkbookStyleEdit,
): void {
  let sheetEntries = journal.cells.get(sheetId)
  const previous = sheetEntries?.get(`${row}:${column}`)
  const entry: JournalEntry = previous
    ? { ...previous, style: { ...previous.style, ...delta } }
    : { row, column, hasValue: false, value: null, style: delta }
  if (!sheetEntries) {
    sheetEntries = new Map()
    journal.cells.set(sheetId, sheetEntries)
  }
  sheetEntries.set(`${row}:${column}`, entry)
}

function mergeIntoJournal(
  journal: EditJournal,
  sheetId: string,
  row: number,
  column: number,
  cell: unknown,
): JournalEntry | null {
  let sheetEntries = journal.cells.get(sheetId)
  const previous = sheetEntries?.get(`${row}:${column}`)
  const entry = mergeCellIntoEntry(previous, row, column, cell)
  if (!entry) return null
  if (!sheetEntries) {
    sheetEntries = new Map()
    journal.cells.set(sheetId, sheetEntries)
  }
  sheetEntries.set(`${row}:${column}`, entry)
  return entry
}

function mergeCellIntoEntry(
  previous: JournalEntry | undefined,
  row: number,
  column: number,
  cell: unknown,
): JournalEntry | null {

  if (cell === null || cell === undefined) {
    return { row, column, hasValue: true, value: null, styleReset: true }
  }
  if (typeof cell !== 'object') return null
  const data = cell as Record<string, unknown>

  const styleDelta =
    typeof data.s === 'object' && data.s !== null
      ? toNeutralStyle(data.s as Record<string, unknown>)
      : undefined
  let style = styleDelta ? { ...previous?.style, ...styleDelta } : previous?.style
  let styleReset = previous?.styleReset === true

  if ('s' in data && data.s === null) {
    styleReset = true
    style = undefined
  }

  let hasValue = previous?.hasValue ?? false
  let value: JournalEntry['value'] = previous?.value ?? null
  let formula = previous?.formula
  const formulaText =
    typeof data.f === 'string' && data.f.length > 0
      ? data.f.startsWith('=')
        ? data.f
        : `=${data.f}`
      : undefined
  let rich = previous?.rich
  const richText = extractRichText(data.p)
  if (formulaText) {
    hasValue = true
    value = null
    formula = formulaText
    rich = undefined
  } else if (richText !== undefined) {
    hasValue = true
    value = richText.text
    formula = undefined
    rich = richText.runs
  } else if ('v' in data) {

    const isCalculationResult = previous?.formula !== undefined && !('f' in data)
    const raw = plainCellValue(data.v, data.t)
    if (isCalculationResult) { /* Recalculation does not change the authored cell. */ } else if (raw === null || raw === undefined) {
      hasValue = true
      value = null
      formula = undefined
      rich = undefined
    } else if (
      typeof raw === 'string' ||
      typeof raw === 'boolean' ||
      (typeof raw === 'number' && Number.isFinite(raw))
    ) {
      hasValue = true
      value = raw
      formula = undefined
      rich = undefined
    }
  }

  if (!hasValue && !style && !styleReset) return null
  return {
    row,
    column,
    hasValue,
    value,
    ...(formula === undefined ? {} : { formula }),
    ...(style === undefined ? {} : { style }),
    ...(rich === undefined ? {} : { rich }),
    ...(styleReset ? { styleReset: true } : {}),
  }
}

export function plainCellValue(v: unknown, t: unknown): unknown {
  if (t !== CellValueType.BOOLEAN) return v
  if (typeof v === 'number') return v !== 0
  if (typeof v === 'string') return v === '1' || v.toUpperCase() === 'TRUE'
  return v
}

export function escapeCssLeadingDigit(family: string): string {
  return /^[0-9]/.test(family) ? `\\3${family[0]} ${family.slice(1)}` : family
}

export function unescapeCssLeadingDigit(family: string): string {
  return family.replace(/^\\3([0-9]) /, '$1')
}

function extractRichText(p: unknown): { text: string; runs?: WorkbookRichRun[] } | undefined {
  if (typeof p !== 'object' || p === null) return undefined
  const body = (p as Record<string, unknown>).body
  if (typeof body !== 'object' || body === null) return undefined
  const dataStream = (body as Record<string, unknown>).dataStream
  if (typeof dataStream !== 'string') return undefined

  const text = dataStream
    .replace(/\r?\n$/, '')
    .replace(/\r$/, '')
    .replace(/\r/g, '\n')
  const runs = extractRichRuns(text, (body as Record<string, unknown>).textRuns)
  return runs === undefined ? { text } : { text, runs }
}

function extractRichRuns(text: string, textRuns: unknown): WorkbookRichRun[] | undefined {
  if (!Array.isArray(textRuns) || text.length === 0) return undefined
  const runs: WorkbookRichRun[] = []
  let cursor = 0
  let anyStyled = false
  const plain = (segment: string): WorkbookRichRun => ({
    text: segment,
    bold: false,
    italic: false,
    underline: false,
    strikethrough: false,
  })
  for (const raw of textRuns) {
    if (typeof raw !== 'object' || raw === null) continue
    const { st, ed, ts } = raw as { st?: unknown; ed?: unknown; ts?: unknown }
    if (typeof st !== 'number' || typeof ed !== 'number' || st < cursor || ed <= st) continue
    const start = Math.min(st, text.length)
    const end = Math.min(ed, text.length)
    if (start > cursor) runs.push(plain(text.slice(cursor, start)))
    const style = (typeof ts === 'object' && ts !== null ? ts : {}) as Record<string, unknown>
    const color = (style.cl as { rgb?: unknown } | undefined)?.rgb
    const run: WorkbookRichRun = {
      text: text.slice(start, end),
      bold: style.bl === 1,
      italic: style.it === 1,
      underline: (style.ul as { s?: unknown } | undefined)?.s === 1,
      strikethrough: (style.st as { s?: unknown } | undefined)?.s === 1,
      ...(typeof color === 'string' ? { color } : {}),
      ...(typeof style.fs === 'number' ? { size: style.fs } : {}),
      ...(typeof style.ff === 'string' ? { family: unescapeCssLeadingDigit(style.ff) } : {}),

      ...(style.va === 2
        ? { vertAlign: 'subscript' as const }
        : style.va === 3
          ? { vertAlign: 'superscript' as const }
          : {}),
    }
    if (
      run.bold ||
      run.italic ||
      run.underline ||
      run.strikethrough ||
      run.color !== undefined ||
      run.size !== undefined ||
      run.family !== undefined ||
      run.vertAlign !== undefined
    ) {
      anyStyled = true
    }
    runs.push(run)
    cursor = end
  }
  if (!anyStyled) return undefined
  if (cursor < text.length) runs.push(plain(text.slice(cursor)))
  return runs.filter((run) => run.text.length > 0)
}

const UNIVER_BORDER_TO_XLSX: Record<number, string> = {
  1: 'thin',
  2: 'hair',
  3: 'dotted',
  4: 'dashed',
  5: 'dashDot',
  6: 'dashDotDot',
  7: 'double',
  8: 'medium',
  9: 'mediumDashed',
  10: 'mediumDashDot',
  11: 'mediumDashDotDot',
  12: 'slantDashDot',
  13: 'thick',
}
const XLSX_BORDER_TO_UNIVER: Record<string, number> = Object.fromEntries(
  Object.entries(UNIVER_BORDER_TO_XLSX).map(([value, name]) => [name, Number(value)]),
)
const BORDER_EDGE_KEYS: readonly (readonly [
  't' | 'b' | 'l' | 'r',
  'borderTop' | 'borderBottom' | 'borderLeft' | 'borderRight',
])[] = [
  ['t', 'borderTop'],
  ['b', 'borderBottom'],
  ['l', 'borderLeft'],
  ['r', 'borderRight'],
]

type NeutralBorderEdge = NonNullable<WorkbookStyleEdit['borderTop']>

function univerBorderEdgeToNeutral(edge: unknown): NeutralBorderEdge | undefined {
  if (typeof edge !== 'object' || edge === null) return undefined
  const { s, cl } = edge as { s?: unknown; cl?: unknown }
  const style = typeof s === 'number' ? UNIVER_BORDER_TO_XLSX[s] : undefined
  if (style === undefined) return undefined
  const color = extractRgb(cl)
  return {
    style: style as NonNullable<NeutralBorderEdge>['style'],
    ...(color === undefined ? {} : { color }),
  }
}

const UNIVER_HORIZONTAL: Record<number, WorkbookStyleEdit['horizontalAlignment']> = {
  1: 'left',
  2: 'center',
  3: 'right',
  4: 'justify',
  6: 'distributed',
}
const UNIVER_VERTICAL: Record<number, WorkbookStyleEdit['verticalAlignment']> = {
  1: 'top',
  2: 'center',
  3: 'bottom',
}

/// pin it. An empty rgb is defined (blocks the compose fallthrough) yet falsy

export const NO_FILL_STYLE: { readonly rgb: '' } = { rgb: '' }

export const NO_BORDER_STYLE: {
  readonly t: { readonly s: BorderStyleTypes.NONE; readonly cl: { readonly rgb: '#000000' } }
} = { t: { s: BorderStyleTypes.NONE, cl: { rgb: '#000000' } } }

export function toNeutralStyle(s: Record<string, unknown>): WorkbookStyleEdit | undefined {
  const style: Record<string, unknown> = {}
  if ('bl' in s) style.bold = s.bl === 1
  if ('it' in s) style.italic = s.it === 1
  if ('ul' in s) {
    style.underline = isLineOn(s.ul)

    if (style.underline) {
      style.underlineStyle = (s.ul as Record<string, unknown>).t === 10 ? 'double' : 'single'
    }
  }
  if ('st' in s) style.strikethrough = isLineOn(s.st)
  if ('va' in s) {

    style.vertAlign = s.va === 2 ? 'subscript' : s.va === 3 ? 'superscript' : null
  }
  if (typeof s.ff === 'string' && s.ff.length > 0) {
    style.fontFamily = unescapeCssLeadingDigit(s.ff)
  }
  if (typeof s.fs === 'number' && Number.isFinite(s.fs) && s.fs > 0) style.fontSize = s.fs
  if ('cl' in s) {
    if (isColorClear(s.cl)) style.fontColor = null
    else {
      const fontColor = extractRgb(s.cl)
      if (fontColor) style.fontColor = fontColor
    }
  }
  if ('bg' in s) {
    if (isColorClear(s.bg)) style.fillColor = null
    else {
      const fillColor = extractRgb(s.bg)
      if (fillColor) style.fillColor = fillColor
    }
  }
  if (typeof s.ht === 'number' && UNIVER_HORIZONTAL[s.ht]) {
    style.horizontalAlignment = UNIVER_HORIZONTAL[s.ht]
  }
  if (typeof s.vt === 'number' && UNIVER_VERTICAL[s.vt]) {
    style.verticalAlignment = UNIVER_VERTICAL[s.vt]
  }
  if ('tb' in s && typeof s.tb === 'number') style.wrapText = s.tb === 3
  if ('tr' in s) {

    const tr = s.tr as { a?: unknown; v?: unknown } | null
    if (tr === null) style.textRotation = 0
    else if (tr.v === 1) style.textRotation = 255
    else if (typeof tr.a === 'number' && Number.isFinite(tr.a)) {
      const angle = Math.max(-90, Math.min(90, Math.round(tr.a)))
      style.textRotation = angle >= 0 ? angle : 90 - angle
    }
  }
  if ('pd' in s) {

    if (s.pd === null) style.indent = 0
    else if (typeof s.pd === 'object') {
      const left = (s.pd as Record<string, unknown>).l
      if (typeof left === 'number' && Number.isFinite(left)) {
        style.indent = Math.min(250, Math.max(0, Math.round(left / INDENT_STEP_PX)))
      }
    }
  }
  const pattern =
    typeof s.n === 'object' && s.n !== null ? (s.n as Record<string, unknown>).pattern : undefined
  if (typeof pattern === 'string' && pattern.length > 0 && pattern.length <= 255) {
    style.numberFormat = pattern
  }
  if ('bd' in s && typeof s.bd === 'object' && s.bd !== null) {
    const bd = s.bd as Record<string, unknown>
    for (const [univerKey, neutralKey] of BORDER_EDGE_KEYS) {
      if (!(univerKey in bd)) continue
      if (bd[univerKey] === null) {
        style[neutralKey] = null
        continue
      }
      const edge = univerBorderEdgeToNeutral(bd[univerKey])
      if (edge) style[neutralKey] = edge
    }
  }
  return Object.keys(style).length === 0 ? undefined : (style as WorkbookStyleEdit)
}

function isLineOn(value: unknown): boolean {
  return typeof value === 'object' && value !== null && (value as Record<string, unknown>).s === 1
}

function extractRgb(value: unknown): string | undefined {
  if (typeof value !== 'object' || value === null) return undefined
  const rgb = (value as Record<string, unknown>).rgb
  if (typeof rgb !== 'string') return undefined
  const match = /^#?([0-9a-fA-F]{6})$/.exec(rgb)
  return match?.[1] ? `#${match[1].toUpperCase()}` : undefined
}

function isColorClear(value: unknown): boolean {
  if (value === null) return true
  if (typeof value !== 'object') return false
  const rgb = (value as Record<string, unknown>).rgb
  return rgb === null || rgb === ''
}

const XLSX_HORIZONTAL_TO_UNIVER: Record<string, number> = {
  left: 1,
  center: 2,
  right: 3,
  justify: 4,
  distributed: 6,
}
const XLSX_VERTICAL_TO_UNIVER: Record<string, number> = {
  top: 1,
  center: 2,
  bottom: 3,
}

export function fromNeutralStyle(style: WorkbookStyleEdit): Record<string, unknown> {
  const s: Record<string, unknown> = {}
  if (style.bold !== undefined) s.bl = style.bold ? 1 : null
  if (style.italic !== undefined) s.it = style.italic ? 1 : null
  if (style.underline !== undefined) {
    s.ul = style.underline
      ? { s: 1, ...(style.underlineStyle === 'double' ? { t: 10 } : {}) }
      : null
  }
  if (style.strikethrough !== undefined) s.st = style.strikethrough ? { s: 1 } : null
  if (style.vertAlign !== undefined) {
    s.va = style.vertAlign === null ? null : style.vertAlign === 'subscript' ? 2 : 3
  }
  if (style.fontFamily !== undefined) s.ff = escapeCssLeadingDigit(style.fontFamily)
  if (style.fontSize !== undefined) s.fs = style.fontSize
  if (style.fontColor !== undefined) {
    s.cl = style.fontColor === null ? null : { rgb: resolveStyleColor(style.fontColor) }
  }

  const fill =
    style.fill !== undefined
      ? style.fill === null
        ? null
        : fillDisplayColor(style.fill)
      : style.fillColor
  if (fill !== undefined) {

    s.bg =
      fill === null || fill === undefined ? { ...NO_FILL_STYLE } : { rgb: resolveStyleColor(fill) }
  }
  if (style.horizontalAlignment !== undefined) {
    s.ht = XLSX_HORIZONTAL_TO_UNIVER[style.horizontalAlignment]
  }
  if (style.verticalAlignment !== undefined) {
    s.vt = XLSX_VERTICAL_TO_UNIVER[style.verticalAlignment]
  }
  if (style.wrapText !== undefined) s.tb = style.wrapText ? 3 : null
  if (style.textRotation !== undefined) {
    s.tr = ooxmlTextRotationToUniver(style.textRotation)
  }
  if (style.numberFormat !== undefined) s.n = { pattern: style.numberFormat }
  if (style.indent !== undefined) {
    s.pd = style.indent === 0 ? null : { l: style.indent * INDENT_STEP_PX }
  }
  const bd: Record<string, unknown> = {}
  for (const [univerKey, neutralKey] of BORDER_EDGE_KEYS) {
    const edge = style[neutralKey]
    if (edge === undefined) continue
    bd[univerKey] =
      edge === null
        ? null
        : {
            s: XLSX_BORDER_TO_UNIVER[edge.style] ?? 1,
            cl: { rgb: edge.color ?? '#000000' },
          }
  }
  if (Object.keys(bd).length > 0) s.bd = bd
  return s
}

export function journalEntriesInRange(
  journal: EditJournal,
  sheetId: string,
  range: CellRange,
): JournalEntry[] {
  const sheetEntries = journal.cells.get(sheetId)
  if (!sheetEntries) return []
  const matches: JournalEntry[] = []
  for (const entry of sheetEntries.values()) {
    if (
      entry.row >= range.startRow &&
      entry.row <= range.endRow &&
      entry.column >= range.startColumn &&
      entry.column <= range.endColumn
    ) {
      matches.push(entry)
    }
  }
  return matches
}

export interface JournalCellSnapshot {
  readonly cells: ReadonlyMap<string, ReadonlyMap<string, JournalEntry>>
  readonly structuralOps: ReadonlyMap<string, number>
}

export function snapshotJournalCells(journal: EditJournal): JournalCellSnapshot {
  return {
    cells: new Map([...journal.cells].map(([sheetId, entries]) => [sheetId, new Map(entries)])),
    structuralOps: new Map(
      [...journal.structuralOps].map(([sheetId, ops]) => [sheetId, ops.length]),
    ),
  }
}

export function carryLateJournalCells(
  journal: EditJournal,
  snapshot: JournalCellSnapshot,
  into: EditJournal,
  resolveSheet?: (id: string) => string | undefined,
): number {
  let carried = 0
  for (const [sheetId, entries] of journal.cells) {
    const nextSheetId = resolveSheet ? resolveSheet(sheetId) : sheetId
    if (!nextSheetId || (!resolveSheet && journal.sheets.added.has(sheetId))) continue
    const opsBefore = snapshot.structuralOps.get(sheetId) ?? 0
    if ((journal.structuralOps.get(sheetId)?.length ?? 0) !== opsBefore) continue
    const before = snapshot.cells.get(sheetId)
    for (const [key, entry] of entries) {
      if (before?.get(key) === entry) continue
      let target = into.cells.get(nextSheetId)
      if (!target) {
        target = new Map()
        into.cells.set(nextSheetId, target)
      }
      target.set(key, entry)
      carried += 1
    }
  }
  return carried
}

export function journalSize(journal: EditJournal): number {
  let total = journal.chartEdits.size + sheetOpCount(journal)
  for (const visual of journal.visualAdds) {
    if (!isSheetRemoved(journal, visual.sheetId)) total += 1
  }
  for (const edit of journal.visualEdits.values()) {
    if (!isSheetRemoved(journal, edit.sheetId)) total += 1
  }
  for (const table of journal.tableAdds) {
    if (!isSheetRemoved(journal, table.sheetId)) total += 1
  }
  for (const edit of journal.tableEdits.values()) {
    if (!isSheetRemoved(journal, edit.sheetId)) total += 1
  }
  for (const pivot of journal.pivotAdds) {
    if (!isSheetRemoved(journal, pivot.sheetId) && !isSheetRemoved(journal, pivot.sourceSheetId)) {
      total += 1
    }
  }
  for (const sparkline of journal.sparklineAdds) {
    if (!isSheetRemoved(journal, sparkline.sheetId)) total += 1
  }
  for (const image of journal.cellImageAdds) {
    if (!isSheetRemoved(journal, image.sheetId)) total += 1
  }
  for (const sheetId of journal.filterDirty) {
    if (!isSheetRemoved(journal, sheetId)) total += 1
  }
  for (const sheetId of journal.cfDirty) {
    if (!isSheetRemoved(journal, sheetId)) total += 1
  }
  for (const sheetId of journal.dvDirty) {
    if (!isSheetRemoved(journal, sheetId)) total += 1
  }
  for (const sheetId of journal.sheetProtection.keys()) {
    if (!isSheetRemoved(journal, sheetId)) total += 1
  }
  if (journal.definedNames.dirty) total += 1
  if (journal.workbookProtection.desired !== null) total += 1
  for (const sheetId of journal.protectedRangesDirty) {
    if (!isSheetRemoved(journal, sheetId)) total += 1
  }
  if (journal.theme.colors !== undefined) total += 1
  if (journal.theme.fonts !== undefined) total += 1
  for (const [sheetId, state] of journal.pageSetup) {
    if (!isSheetRemoved(journal, sheetId) && Object.keys(state).length > 0) total += 1
  }
  for (const sheetId of journal.noteDirty) {
    if (!isSheetRemoved(journal, sheetId)) total += 1
  }
  for (const picture of journal.notePictures) {
    if (!isSheetRemoved(journal, picture.sheetId)) total += 1
  }
  total += journal.pivotCacheRefresh.size
  for (const [sheetId, links] of journal.hyperlinks) {
    if (!isSheetRemoved(journal, sheetId)) total += links.size
  }
  for (const [sheetId, ops] of journal.structuralOps) {
    if (!isSheetRemoved(journal, sheetId)) total += ops.length
  }
  for (const [sheetId, sheetEntries] of journal.cells) {
    if (!isSheetRemoved(journal, sheetId)) total += sheetEntries.size
  }
  for (const [sheetId, fills] of journal.bulkConstantFills) {
    if (!isSheetRemoved(journal, sheetId)) total += fills.length
  }
  return total
}

export function toRecalcUserInput(entry: JournalEntry): string {
  if (entry.formula) return entry.formula
  const { value } = entry
  if (value === null) return ''
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  if (typeof value === 'number') return String(value)
  return value.startsWith('=') || value.startsWith("'") ? `'${value}` : value
}

export function toSaveEdits(journal: EditJournal): WorkbookCellEdit[] {
  const edits: WorkbookCellEdit[] = []
  for (const [sheetId, sheetEntries] of journal.cells) {
    if (isSheetRemoved(journal, sheetId)) continue
    for (const entry of sheetEntries.values()) {
      edits.push({
        sheetId,
        row: entry.row,
        column: entry.column,
        writeValue: entry.hasValue,
        value: entry.value,
        ...(entry.formula === undefined ? {} : { formula: entry.formula }),
        ...(entry.style === undefined ? {} : { style: entry.style }),
        ...(entry.rich === undefined ? {} : { rich: [...entry.rich] }),
        ...(entry.styleReset ? { styleReset: true } : {}),
      })
    }
  }
  return edits
}
