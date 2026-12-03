import { IUndoRedoService } from '@univerjs/core'

import type { UniverRuntime } from './univer-state'

export const VISUAL_UNDO_COMMAND_ID = 'sheets.mutation.visual-edit-step'

interface CarriedMutation {
  id: string
  params?: unknown
}

export interface CarriedUndoItem {
  unitID: string
  undoMutations: readonly CarriedMutation[]
  redoMutations: readonly CarriedMutation[]
}

export interface UndoCarry {
  unitId: string
  items: readonly unknown[]
  redoItems: readonly unknown[]
}

export function carriableSuffix<T extends CarriedUndoItem>(items: readonly T[]): T[] {
  let cut = 0
  for (let index = 0; index < items.length; index += 1) {
    const item = items[index]!
    const visual = [...item.undoMutations, ...item.redoMutations].some(
      (mutation) => mutation.id === VISUAL_UNDO_COMMAND_ID,
    )
    if (visual) cut = index + 1
  }
  return items.slice(cut)
}

export function rewriteCarriedValue(
  value: unknown,
  oldUnitId: string,
  newUnitId: string,
  styles: Readonly<Record<string, unknown>>,
): unknown {
  if (typeof value === 'string') return value === oldUnitId ? newUnitId : value
  if (Array.isArray(value)) {
    return value.map((entry) => rewriteCarriedValue(entry, oldUnitId, newUnitId, styles))
  }
  if (typeof value === 'object' && value !== null) {
    const out: Record<string, unknown> = {}
    for (const [key, entry] of Object.entries(value)) {
      if (key === 's' && typeof entry === 'string' && styles[entry] != null) {
        out[key] = rewriteCarriedValue(styles[entry], oldUnitId, newUnitId, styles)
      } else {
        out[key] = rewriteCarriedValue(entry, oldUnitId, newUnitId, styles)
      }
    }
    return out
  }
  return value
}

const DECORATION_MUTATIONS = new Set([
  'sheet.mutation.add-table',
  'sheet.mutation.delete-table',
  'sheet.mutation.set-sheet-table',
  'sheet.mutation.set-table-filter',
  'sheet.mutation.update-note',
  'sheet.mutation.update-note-position',
  'sheet.mutation.remove-note',
  'sheet.mutation.toggle-note-popup',
  'formula.mutation.set-defined-name',
  'formula.mutation.remove-defined-name',
])

export function isLoadArtifact(item: CarriedUndoItem): boolean {
  const mutations = [...item.undoMutations, ...item.redoMutations]
  return (
    mutations.length > 0 && mutations.every((mutation) => DECORATION_MUTATIONS.has(mutation.id))
  )
}

interface UndoRedoServiceInternals {
  _undoStacks?: Map<string, CarriedUndoItem[]>
  _redoStacks?: Map<string, CarriedUndoItem[]>
  _updateStatus?: () => void
  clearUndoRedo(unitId: string): void
  pushUndoRedo(item: unknown): void
}

function undoRedoService(runtime: UniverRuntime): UndoRedoServiceInternals {
  return runtime.univer.__getInjector().get<UndoRedoServiceInternals>(IUndoRedoService)
}

export function undoStackDepth(runtime: UniverRuntime | null): number {
  if (!runtime) return 0
  try {
    const unitId = runtime.univerAPI.getActiveWorkbook()?.getId()
    if (!unitId) return 0
    return undoRedoService(runtime)._undoStacks?.get(unitId)?.length ?? 0
  } catch {
    return 0
  }
}

export function captureUndoCarry(runtime: UniverRuntime | null, newSha: string): UndoCarry | null {
  try {
    const workbook = runtime?.univerAPI.getActiveWorkbook()
    if (!runtime || !workbook) return null
    const oldUnitId = workbook.getId()
    const newUnitId = `file-${newSha}`
    const service = undoRedoService(runtime)
    const undoable = carriableSuffix(service._undoStacks?.get(oldUnitId) ?? [])
    const redoable = carriableSuffix(service._redoStacks?.get(oldUnitId) ?? [])
    if (undoable.length === 0 && redoable.length === 0) return null
    const styles = (workbook.getSnapshot().styles ?? {}) as Record<string, unknown>
    const rewrite = (item: CarriedUndoItem): unknown =>
      rewriteCarriedValue(item, oldUnitId, newUnitId, styles)
    return {
      unitId: newUnitId,
      items: undoable.map(rewrite),
      redoItems: redoable.map(rewrite),
    }
  } catch {

    return null
  }
}

let pending: UndoCarry | null = null

export function stashUndoCarry(carry: UndoCarry | null): void {
  pending = carry
}

export function hasPendingUndoCarry(): boolean {
  return pending !== null
}

export function consumePendingUndoCarry(runtime: UniverRuntime, unitId: string): void {
  const carry = pending !== null && pending.unitId === unitId ? pending : null
  pending = null
  let service: UndoRedoServiceInternals
  try {
    service = undoRedoService(runtime)
  } catch {
    return
  }
  try {
    const notArtifact = (item: CarriedUndoItem): boolean => !isLoadArtifact(item)
    const racedUndo = (service._undoStacks?.get(unitId) ?? []).filter(notArtifact)

    const racedRedo = (service._redoStacks?.get(unitId) ?? []).filter(notArtifact)
    service.clearUndoRedo(unitId)
    for (const item of carry?.items ?? []) service.pushUndoRedo(item)
    for (const item of racedUndo) service.pushUndoRedo(item)

    const redoTail =
      racedUndo.length > 0 || racedRedo.length > 0
        ? racedRedo
        : ((carry?.redoItems ?? []) as CarriedUndoItem[])
    if (redoTail.length > 0) {

      const stacks = service._redoStacks
      if (stacks) {
        const stack = stacks.get(unitId) ?? []
        stack.length = 0
        stack.push(...redoTail)
        stacks.set(unitId, stack)

        service._updateStatus?.()
      }
    }
  } catch {

    try {
      service.clearUndoRedo(unitId)
    } catch {

    }
  }
}
