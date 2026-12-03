import type { CellFormatPatch } from '@neuprose/xlsx-gateway/domain/workbook-dsl'
import type { WorkbookSnapshot } from '@neuprose/xlsx-gateway/domain/workbook.types'
import type { ChartEditData } from './WorkbookVisuals'

export const CHART_TYPE_COMMANDS = ['column', 'bar', 'line', 'area', 'pie', 'doughnut'] as const

export const EMPTY_CHART_EDITS: ReadonlyMap<string, ChartEditData> = new Map()
export const CHART_LEGEND_COMMANDS = ['right', 'bottom', 'top', 'left', 'none'] as const
export const CHART_LABEL_COMMANDS = ['value', 'percent', 'category-percent', 'none'] as const

export const CHART_PALETTES: Record<string, readonly string[]> = {
  office: [
    '#4472c4',
    '#ed7d31',
    '#a5a5a5',
    '#ffc000',
    '#5b9bd5',
    '#70ad47',
    '#264478',
    '#9e480e',
    '#636363',
    '#997300',
  ],
  blue: ['#1f4e79', '#2e75b6', '#5b9bd5', '#9dc3e6', '#bdd7ee', '#2f5597'],
  green: ['#375623', '#548235', '#70ad47', '#a9d18e', '#c5e0b4', '#7fab55'],
  warm: ['#c00000', '#ed7d31', '#ffc000', '#bf8f00', '#843c0c', '#f4b183'],
  gray: ['#404040', '#7f7f7f', '#a6a6a6', '#bfbfbf', '#d0cece', '#595959'],
}

export const initialSnapshot: WorkbookSnapshot = {
  revision: 0,
  sheets: [
    {
      id: 'sheet-1',
      name: 'Sheet1',
      cells: {},
    },
  ],
}

export const FORMULA_MODE_MAX_CELLS = 50_000
export const SET_RANGE_VALUES_MUTATION = 'sheet.mutation.set-range-values'

export const SET_RANGE_VALUES_COMMAND = 'sheet.command.set-range-values'
export const SET_NUMFMT_MUTATION = 'sheet.mutation.set.numfmt'

export const SET_FROZEN_MUTATION = 'sheet.mutation.set-frozen'
export const TOGGLE_GRIDLINES_MUTATION = 'sheet.mutation.toggle-gridlines'
export const SET_RIGHT_TO_LEFT_MUTATION = 'sheet.mutation.set-worksheet-right-to-left'
export const SET_ZOOM_OPERATION = 'sheet.operation.set-zoom-ratio'
export const SET_ZOOM_COMMAND = 'sheet.command.set-zoom-ratio'
export const OPEN_FILTER_PANEL_OPERATION = 'sheet.operation.open-filter-panel'

export const FULL_LOAD_MAX_CELLS = 1_000_000

export const FULL_LOAD_MAX_STORED_CELLS = 2_000_000

export const FULL_LOAD_MAX_GRID_CELLS = 10_000_000

export const REORDER_JOURNAL_MAX_CELLS = 200_000

export const REMOVE_NUMFMT_MUTATION = 'sheet.mutation.remove.numfmt'

export const STRUCTURAL_EDIT_COMMAND_PATTERN =
  /^sheet\.command\.(insert-row|remove-row|insert-col|remove-col|add-worksheet-merge|remove-worksheet-merge)/
export const ROW_COLUMN_MUTATIONS: Record<
  string,
  { kind: 'insert-rows' | 'remove-rows' | 'insert-cols' | 'remove-cols'; axis: 'row' | 'column' }
> = {
  'sheet.mutation.insert-row': { kind: 'insert-rows', axis: 'row' },
  'sheet.mutation.remove-rows': { kind: 'remove-rows', axis: 'row' },
  'sheet.mutation.insert-col': { kind: 'insert-cols', axis: 'column' },
  'sheet.mutation.remove-col': { kind: 'remove-cols', axis: 'column' },
}
export const MERGE_MUTATIONS: Record<string, 'merge-cells' | 'unmerge-cells'> = {
  'sheet.mutation.add-worksheet-merge': 'merge-cells',
  'sheet.mutation.remove-worksheet-merge': 'unmerge-cells',
}

export const AXIS_ATTR_MUTATIONS: Record<
  string,
  { kind: 'size' | 'hidden' | 'auto-size'; axis: 'row' | 'column'; hidden?: boolean }
> = {
  'sheet.mutation.set-worksheet-row-height': { kind: 'size', axis: 'row' },
  'sheet.mutation.set-worksheet-col-width': { kind: 'size', axis: 'column' },
  'sheet.mutation.set-worksheet-row-is-auto-height': { kind: 'auto-size', axis: 'row' },
  'sheet.mutation.set-row-hidden': { kind: 'hidden', axis: 'row', hidden: true },
  'sheet.mutation.set-row-visible': { kind: 'hidden', axis: 'row', hidden: false },
  'sheet.mutation.set-col-hidden': { kind: 'hidden', axis: 'column', hidden: true },
  'sheet.mutation.set-col-visible': { kind: 'hidden', axis: 'column', hidden: false },
}

let workbookMdw = 7

export function setWorkbookMdw(mdw: number): void {
  workbookMdw = Number.isFinite(mdw) && mdw >= 4 && mdw <= 30 ? Math.round(mdw) : 7
}

export function getWorkbookMdw(): number {
  return workbookMdw
}

export function pixelsToCharacterWidth(pixels: number): number {
  return Math.max(Math.round((pixels / workbookMdw) * 256) / 256, 1 / 256)
}

export const REORDER_RANGE_MUTATION = 'sheet.mutation.reorder-range'

export const MOVE_RANGE_MUTATION = 'sheet.mutation.move-range'
export const MOVE_RANGE_COMMAND = 'sheet.command.move-range'

export const RANGE_SHIFT_COMMAND_PATTERN =
  /^sheet\.command\.(insert|delete)-range-move-(left|right|up|down)$/
export const CF_RULE_COMMAND_PATTERN = /^sheet\.command\.(add|set)-conditional-rule$/
export const SORT_COMMAND_PATTERN =
  /^sheet\.command\.(sort-range|reorder-range|split-text-to-columns)$/

export const FILTER_MUTATIONS = new Set([
  'sheet.mutation.set-filter-criteria',
  'sheet.mutation.set-filter-range',
  'sheet.mutation.remove-filter',
  'sheet.mutation.re-calc-filter',
])

export const CF_MUTATIONS = new Set([
  'sheet.mutation.add-conditional-rule',
  'sheet.mutation.set-conditional-rule',
  'sheet.mutation.delete-conditional-rule',
  'sheet.mutation.move-conditional-rule',
])

export const DV_MUTATIONS = new Set([
  'data-validation.mutation.addRule',
  'data-validation.mutation.updateRule',
  'data-validation.mutation.removeRule',
])

export const DEFINED_NAME_MUTATIONS = new Set([
  'formula.mutation.set-defined-name',
  'formula.mutation.remove-defined-name',
])

export const NOTE_MUTATIONS = new Set(['sheet.mutation.update-note', 'sheet.mutation.remove-note'])

export const DV_EDIT_COMMAND_PATTERN =
  /^sheets?\.command\.(addDataValidation|updateDataValidationRuleRange|update-data-validation-(?:setting|options)|clear-range-data-validation|remove-data-validation-rule|remove-all-data-validation)$/
export const FILTER_COMMAND_PATTERN =
  /^sheet\.command\.(set-filter-criteria|set-filter-range|smart-toggle-filter|clear-filter-criteria|remove-sheet-filter|re-calc-filter)$/

export const SHEET_LIFECYCLE_MUTATIONS = new Set([
  'sheet.mutation.insert-sheet',
  'sheet.mutation.remove-sheet',
  'sheet.mutation.set-worksheet-name',
  'sheet.mutation.set-worksheet-order',
  'sheet.mutation.set-worksheet-hidden',
  'sheet.mutation.set-tab-color',
])

export const BLOCKED_COMMAND_PATTERN = /^sheet\.command\.move-cols/
export const MOVE_ROWS_COMMAND = 'sheet.command.move-rows'

export const MOVE_ROWS_MUTATION = 'sheet.mutation.move-rows'

export const COPY_SHEET_COMMAND = 'sheet.command.copy-sheet'

export const STRUCTURE_LOCK_COMMANDS = new Set([
  'sheet.command.insert-sheet',
  'sheet.command.remove-sheet',
  'sheet.command.set-worksheet-name',
  'sheet.command.set-worksheet-order',
  'sheet.command.copy-sheet',
  'sheet.command.set-worksheet-hidden',
  'sheet.command.set-worksheet-show',
])

export const AUTO_FILL_COMMAND = 'sheet.command.auto-fill'

export const CELL_STYLE_PRESETS: Record<string, CellFormatPatch[]> = {
  good: [{ fillColor: '#C6EFCE', fontColor: '#006100' }],
  bad: [{ fillColor: '#FFC7CE', fontColor: '#9C0006' }],
  neutral: [{ fillColor: '#FFEB9C', fontColor: '#9C6500' }],
  input: [
    { fillColor: '#FFCC99', fontColor: '#3F3F76', border: { type: 'all', color: '#7F7F7F' } },
  ],
  output: [
    {
      fillColor: '#F2F2F2',
      fontColor: '#3F3F3F',
      bold: true,
      border: { type: 'all', color: '#3F3F3F' },
    },
  ],
  calculation: [
    {
      fillColor: '#F2F2F2',
      fontColor: '#FA7D00',
      bold: true,
      border: { type: 'all', color: '#7F7F7F' },
    },
  ],
  'warning-text': [{ fontColor: '#FF0000' }],
  title: [{ bold: true, fontSize: 18, fontColor: '#44546A' }],
  'heading-1': [
    {
      bold: true,
      fontSize: 15,
      fontColor: '#44546A',
      border: { type: 'bottom', color: '#4472C4' },
    },
  ],
  'heading-2': [
    {
      bold: true,
      fontSize: 13,
      fontColor: '#44546A',
      border: { type: 'bottom', color: '#8EA9DB' },
    },
  ],

  total: [{ bold: true, border: { type: 'top', color: '#4472C4' } }],
  'accent1-20': [{ fillColor: '#DDEBF7' }],
  'accent1-40': [{ fillColor: '#BDD7EE' }],
  accent1: [{ fillColor: '#4472C4', fontColor: '#FFFFFF' }],
}
