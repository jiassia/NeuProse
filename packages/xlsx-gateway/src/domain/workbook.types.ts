import type {
  BorderPatch,
  CellFormatPatch,
  ClearRangeOperation,
  ConvertToValuesOperation,
  CopyRangeOperation,
  FillRangeOperation,
  FindReplaceOperation,
  LayoutOperation,
  SortRangeOperation,
  StructuralOperation,
} from './workbook-dsl'
import type { SheetVisual } from './chart-visual'

export type CellScalar = string | number | boolean | null

export interface CellState {
  readonly value: CellScalar
  readonly formula?: string | undefined

  readonly rawValue?: CellScalar | undefined
}

export interface CellFormatState {
  readonly bold?: boolean | undefined
  readonly italic?: boolean | undefined
  readonly underline?: boolean | undefined
  readonly strikethrough?: boolean | undefined
  readonly fontFamily?: string | undefined
  readonly fontSize?: number | undefined
  readonly fontColor?: string | undefined
  readonly fillColor?: string | undefined
  readonly numberFormat?: string | undefined
  readonly horizontalAlign?: 'left' | 'center' | 'right' | undefined
  readonly verticalAlign?: 'top' | 'center' | 'bottom' | undefined
  readonly wrapText?: boolean | undefined
  readonly textRotation?: number | 'vertical' | undefined
  readonly indent?: number | undefined
  readonly border?: BorderPatch | undefined
}

export interface WorksheetState {
  readonly id: string
  readonly name: string
  readonly cells: Readonly<Record<string, CellState>>

  readonly gridRows?: number | undefined
  readonly gridColumns?: number | undefined

  readonly styles?: Readonly<Record<string, CellFormatState>> | undefined

  readonly merges?: readonly string[] | undefined

  readonly rowHeights?: Readonly<Record<string, number>> | undefined

  readonly colWidths?: Readonly<Record<string, number>> | undefined

  readonly visuals?: readonly SheetVisual[] | undefined
}

export interface WorkbookSnapshot {
  readonly revision: number
  readonly sheets: readonly WorksheetState[]
}

export interface CellChange {
  readonly sheetId: string
  readonly address: string
  readonly before: CellState
  readonly after: CellState
}

export interface SheetRename {
  readonly sheetId: string
  readonly before: string
  readonly after: string
}

export interface StructuralChange {

  readonly op:
    | StructuralOperation
    | LayoutOperation
    | FillRangeOperation
    | CopyRangeOperation
    | ConvertToValuesOperation
    | ClearRangeOperation
    | FindReplaceOperation
    | SortRangeOperation
  readonly label: string
}

export interface FormatChange {
  readonly sheetId: string
  readonly range: string
  readonly format: CellFormatPatch
  readonly label: string
}

export interface ChangePlan {
  readonly transactionId: string
  readonly baseRevision: number
  readonly cellChanges: readonly CellChange[]
  readonly sheetRenames: readonly SheetRename[]
  readonly structuralChanges: readonly StructuralChange[]
  readonly formatChanges: readonly FormatChange[]
  readonly warnings: readonly string[]
}

export interface ApplyOutcome {
  readonly ok: boolean
  readonly reason?: string

  readonly partiallyApplied?: boolean

  readonly undoDropped?: boolean

  readonly notices?: readonly string[]
}

export interface CommitReceipt {
  readonly transactionId: string
  readonly previousRevision: number
  readonly revision: number
}

export interface WorkbookAdapter {
  getSnapshot(): WorkbookSnapshot
  plan(input: unknown): ChangePlan
  apply(plan: ChangePlan): CommitReceipt
  undo(): CommitReceipt
}
