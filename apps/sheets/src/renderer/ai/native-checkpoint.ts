import { IUndoRedoService, IUniverInstanceService, type IWorkbookData } from '@univerjs/core'
import {
  AgentWorkspaceAuthorityError,
  type AgentNativeCheckpointAdapter,
} from '@neuprose/electron-utils/agent-workspace-wire'
import { canonicalNativeFingerprint } from '../../../../../packages/electron-utils/src/agent-workspace-checkpoint-wire'
import { InMemoryWorkbookAdapter } from '@neuprose/xlsx-gateway/domain/in-memory-workbook'
import type { WorkbookSharedFormulaGroup } from '../../shared/desktop-api'
import { SharedFormulaLookup } from '../shared-formula-index'
import { journalSuppression, type LazyWorkbookState } from '../univer-state'
import type { WorkbookReadContext } from './workbook-readers'

export const SHEETS_CHECKPOINT_SIDE_KEYS = [
  'redactions',
  'loadedRedactions',
  'slicers',
  'timelines',
  'slicersDirty',
  'removedSlicers',
  'externalLinks',
  'threads',
  'calcManual',
  'watchCells',
] as const
type LazySnapshot = Omit<LazyWorkbookState, 'sharedFormulaGroups'> & {
  sharedFormulaGroups: Map<string, readonly WorkbookSharedFormulaGroup[]>
}
interface NativeWorkbookState {
  schema: 1
  workbook: IWorkbookData
  lazy: LazySnapshot | null
  adapter: ReturnType<InMemoryWorkbookAdapter['getSnapshot']>
  side: Record<string, unknown>
}
function fail(code: string, message: string): never {
  throw new AgentWorkspaceAuthorityError(code, message)
}
function sameBytes(a: Uint8Array | undefined, b: Uint8Array | undefined): boolean {
  return (
    !!a && !!b && a.byteLength === b.byteLength && a.every((value, index) => value === b[index])
  )
}
function authoredWorkbook(input: IWorkbookData) {
  const snapshot = structuredClone(input) as unknown as Record<string, unknown>
  delete snapshot.id
  for (const sheet of Object.values(snapshot.sheets as Record<string, Record<string, unknown>>)) {
    for (const key of ['scrollTop', 'scrollLeft', 'zoomRatio', 'selections']) delete sheet[key]
  }
  return snapshot
}
function authoredJournal(input: LazyWorkbookState['editJournal']) {
  const journal = structuredClone(input) as unknown as Record<string, unknown>
  for (const key of [
    'filterDirty',
    'cfDirty',
    'dvDirty',
    'noteDirty',
    'protectedRangesDirty',
    'definedNames',
  ])
    delete journal[key]
  return journal
}
export function createSheetsNativeCheckpoint(deps: {
  context(): WorkbookReadContext
  captureSide(): Record<string, unknown>
  restoreSide(side: Record<string, unknown>): void
  canRestore(): boolean
  beforeRestore?(): void
  restoredDirty(): void
}): AgentNativeCheckpointAdapter {
  const current = () => {
    const ctx = deps.context(),
      runtime = ctx.univerRef.current,
      workbook = runtime?.univerAPI.getActiveWorkbook()
    if (!runtime || !workbook)
      fail('DOCUMENT_NOT_READY', 'A native workbook is required for checkpointing')
    return { ctx, runtime, workbook, lazy: ctx.lazyWorkbookRef.current }
  }
  const validate = (value: unknown): NativeWorkbookState => {
    const { lazy } = current(),
      state = value as NativeWorkbookState
    if (
      !state ||
      state.schema !== 1 ||
      !state.workbook?.sheets ||
      !Array.isArray(state.workbook.sheetOrder) ||
      !state.workbook.sheetOrder.length ||
      !state.adapter?.sheets?.length ||
      !state.side ||
      SHEETS_CHECKPOINT_SIDE_KEYS.some((key) => !Object.hasOwn(state.side, key))
    )
      fail('CHECKPOINT_INVALID', 'Native workbook, adapter and authored side stores are incomplete')
    const side = state.side,
      threads = side.threads as { threads?: unknown; converted?: unknown } | null
    if (
      Object.keys(side).length !== SHEETS_CHECKPOINT_SIDE_KEYS.length ||
      !['redactions', 'slicers', 'timelines', 'removedSlicers', 'watchCells'].every((key) =>
        Array.isArray(side[key]),
      ) ||
      (side.loadedRedactions !== null && !Array.isArray(side.loadedRedactions)) ||
      typeof side.slicersDirty !== 'boolean' ||
      typeof side.calcManual !== 'boolean' ||
      !(threads?.threads instanceof Map) ||
      !(threads.converted instanceof Map) ||
      (side.externalLinks !== null &&
        (!side.externalLinks || typeof side.externalLinks !== 'object'))
    )
      fail('CHECKPOINT_INVALID', 'Workbook authored side-store shapes are invalid')
    if (!!lazy !== !!state.lazy)
      fail('CHECKPOINT_INCOMPATIBLE', 'Native workbook backing mode changed')
    if (
      lazy &&
      (!state.lazy?.file.nativeSourceBytes?.byteLength ||
        !sameBytes(lazy.file.nativeSourceBytes, state.lazy.file.nativeSourceBytes))
    )
      fail(
        'CHECKPOINT_INCOMPATIBLE',
        'The current native OPC package differs from the checkpoint source',
      )
    if (
      state.lazy &&
      (!(state.lazy.editJournal.cells instanceof Map) ||
        !(state.lazy.sharedFormulaGroups instanceof Map) ||
        !(state.lazy.sheetProtectedRanges instanceof Map) ||
        !(state.lazy.pivotDefinitions instanceof Map))
    )
      fail('CHECKPOINT_INVALID', 'Native workbook journal and sidecar stores are incomplete')
    if (lazy && state.lazy && Object.keys(lazy).some((key) => !Object.hasOwn(state.lazy!, key)))
      fail('CHECKPOINT_INVALID', 'Native sidecar state is missing a required store')
    for (const sheetId of state.workbook.sheetOrder) {
      const sheet = state.workbook.sheets[sheetId]
      if (
        !sheet ||
        !Number.isSafeInteger(sheet.rowCount) ||
        !Number.isSafeInteger(sheet.columnCount) ||
        (sheet.rowCount ?? 0) < 1 ||
        (sheet.columnCount ?? 0) < 1
      )
        fail('CHECKPOINT_INVALID', 'Native worksheet dimensions are invalid')
    }
    new InMemoryWorkbookAdapter(state.adapter)
    if (state.lazy)
      for (const groups of state.lazy.sharedFormulaGroups.values()) {
        if (!Array.isArray(groups))
          fail('CHECKPOINT_INVALID', 'Native shared-formula groups are invalid')
        new SharedFormulaLookup(groups)
      }
    canonicalNativeFingerprint(state)
    return state
  }
  return {
    adapterVersion: 'sheets-native-v1',
    components: [
      'original-opc-package',
      'univer-workbook-resources',
      'cell-formula-style-model',
      'edit-journal',
      'sidecar-native-state',
      'sheet-structure-protection',
      'charts-images-tables-pivots',
      'threads-notes',
      'slicers-timelines',
      'redactions-external-links',
    ],
    capture() {
      const { ctx, workbook, lazy } = current()
      if (lazy && !lazy.file.nativeSourceBytes?.byteLength)
        fail('CHECKPOINT_INCOMPLETE', 'Original native OPC bytes have not reached this editor')
      const nativeLazy = lazy
        ? {
            ...lazy,
            retryTimers: new Map(),
            loadingKeys: new Map(),
            sharedFormulaGroups: new Map(
              [...lazy.sharedFormulaGroups].map(([id, lookup]) => [id, lookup.groups]),
            ),
            recalc: { ...lazy.recalc, timer: null, running: false },
            flags: { ...lazy.flags, preloadRunning: false },
          }
        : null
      const state: NativeWorkbookState = structuredClone({
        schema: 1 as const,
        workbook: workbook.save(),
        lazy: nativeLazy,
        adapter: ctx.adapterRef.current.getSnapshot(),
        side: deps.captureSide(),
      })
      validate(state)
      const side = { ...state.side }
      delete side.slicersDirty
      delete side.loadedRedactions
      delete side.watchCells
      return {
        state,
        complete: true,
        fingerprint: {
          workbook:
            !state.lazy || state.lazy.flags.preloadComplete
              ? authoredWorkbook(state.workbook)
              : undefined,
          originalOpc: state.lazy?.file.nativeSourceBytes,
          journal: state.lazy ? authoredJournal(state.lazy.editJournal) : undefined,
          authorStores: state.lazy
            ? {
                sheetProtection: state.lazy.sheetProtections,
                protectedRanges: state.lazy.sheetProtectedRanges,
                pageSetup: state.lazy.sheetFilePageSetups,
                pivotDefinitions: state.lazy.pivotDefinitions,
                outline: state.lazy.outline,
              }
            : undefined,
          side,
          adapter: !state.lazy ? state.adapter : undefined,
        },
      }
    },
    validate(value) {
      if (!deps.canRestore())
        fail('CAPABILITY_DENIED', 'Workbook restoration is blocked by an active editor or save')
      validate(value)
    },
    restore(value) {
      if (!deps.canRestore())
        fail('CAPABILITY_DENIED', 'Workbook restoration is blocked by an active editor or save')
      const snapshot = structuredClone(validate(value)),
        { ctx, runtime, workbook, lazy } = current()
      deps.beforeRestore?.()
      if (lazy) {
        for (const timer of lazy.retryTimers.values()) clearTimeout(timer)
        if (lazy.recalc.timer) clearTimeout(lazy.recalc.timer)
      }
      const unitId = workbook.getId(),
        activeSheet = workbook.getActiveSheet()?.getSheetId()
      runtime.univer.__getInjector().get(IUndoRedoService).clearUndoRedo(unitId)
      journalSuppression.active = true
      try {
        runtime.univerAPI.disposeUnit(unitId)
        const restoredWorkbook = runtime.univerAPI.createWorkbook({
          ...snapshot.workbook,
          id: unitId,
        })
        runtime.univer.__getInjector().get(IUniverInstanceService).focusUnit(unitId)
        if (activeSheet && restoredWorkbook.getSheetBySheetId(activeSheet))
          restoredWorkbook.setActiveSheet(activeSheet)
        if (snapshot.lazy && lazy) {
          ;(ctx.lazyWorkbookRef as { current: LazyWorkbookState | null }).current = {
            ...snapshot.lazy,
            file: lazy.file,
            generation: lazy.generation + 1,
            retryTimers: new Map(),
            loadingKeys: new Map(),
            sharedFormulaGroups: new Map(
              [...snapshot.lazy.sharedFormulaGroups].map(([id, groups]) => [
                id,
                new SharedFormulaLookup(groups),
              ]),
            ),
            recalc: {
              ...snapshot.lazy.recalc,
              timer: null,
              running: false,
              generation: snapshot.lazy.recalc.generation + 1,
            },
            flags: { ...snapshot.lazy.flags, preloadRunning: false },
          }
        }
        ;(ctx.adapterRef as { current: InMemoryWorkbookAdapter }).current =
          new InMemoryWorkbookAdapter(snapshot.adapter)
        deps.restoreSide(snapshot.side)
      } finally {
        journalSuppression.active = false
      }
      deps.restoredDirty()
    },
  }
}
