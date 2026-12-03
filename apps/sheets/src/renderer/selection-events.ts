import { SheetsSelectionsService } from '@univerjs/sheets'
import { DOCS_NORMAL_EDITOR_UNIT_ID_KEY } from '@univerjs/core'
import { IRenderManagerService, SHEET_VIEWPORT_KEY, Vector2 } from '@univerjs/engine-render'
import { SheetSkeletonManagerService } from '@univerjs/sheets-ui'
import type { UniverRuntime } from './univer-state'
import { isSelectionDrag } from './ai/selection-ask'
import { isGridKeyTarget } from './clear-selection-keyboard'

export function observeSelectionChanges(
  runtime: UniverRuntime,
  onChange: () => void,
): { dispose(): void } {
  const selections = runtime.univer.__getInjector().get(SheetsSelectionsService)
  const subscription = selections.selectionChanged$.subscribe(onChange)
  return { dispose: () => subscription.unsubscribe() }
}

export interface SelectionSnapshot {
  readonly sessionId: string
  readonly workbookId: string
  readonly sheetId: string
  readonly startRow: number
  readonly endRow: number
  readonly startColumn: number
  readonly endColumn: number
}

export function singleSelectionKey(selection: SelectionSnapshot): string | null {
  if (selection.startRow !== selection.endRow || selection.startColumn !== selection.endColumn)
    return null
  return JSON.stringify([
    selection.sessionId,
    selection.workbookId,
    selection.sheetId,
    selection.startRow,
    selection.startColumn,
  ])
}

export function isGridNavigationTarget(host: HTMLElement, target: EventTarget | null): boolean {
  if (!(target instanceof Element)) return false
  const normalEditor = target.closest(`[id="${DOCS_NORMAL_EDITOR_UNIT_ID_KEY}"]`)
  if (normalEditor) return true
  return host.contains(target) && isGridKeyTarget(target)
}

export function selectionCellAtPoint(
  runtime: UniverRuntime,
  event: Pick<PointerEvent, 'target' | 'clientX' | 'clientY'>,
): { row: number; column: number } | null {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  if (!workbook) return null
  const render = runtime.univer
    .__getInjector()
    .get(IRenderManagerService)
    .getRenderById(workbook.getId())
  const skeleton = render?.with(SheetSkeletonManagerService).getCurrentSkeleton()
  if (!render || !skeleton) return null
  const canvas = render.engine.getCanvasElement()
  if (event.target !== canvas) return null
  const bounds = canvas.getBoundingClientRect()
  if (
    event.clientX < bounds.left ||
    event.clientX >= bounds.right ||
    event.clientY < bounds.top ||
    event.clientY >= bounds.bottom
  )
    return null
  const point = Vector2.FromArray([event.clientX - bounds.left, event.clientY - bounds.top])
  const scene = render.scene
  const viewport = scene.getActiveViewportByCoord(point)
  if (
    !viewport ||
    ![
      SHEET_VIEWPORT_KEY.VIEW_MAIN,
      SHEET_VIEWPORT_KEY.VIEW_MAIN_TOP,
      SHEET_VIEWPORT_KEY.VIEW_MAIN_LEFT,
      SHEET_VIEWPORT_KEY.VIEW_MAIN_LEFT_TOP,
    ].includes(viewport.viewportKey as SHEET_VIEWPORT_KEY)
  )
    return null
  const relative = scene.getCoordRelativeToViewport(point)
  const scroll = scene.getScrollXYInfoByViewport(relative)
  const { scaleX, scaleY } = scene.getAncestorScale()
  const { row, column } = skeleton.getCellIndexByOffset(
    relative.x,
    relative.y,
    scaleX,
    scaleY,
    scroll,
  )
  return row < 0 || column < 0 ? null : { row, column }
}

const NAVIGATION_KEYS = new Set([
  'ArrowLeft',
  'ArrowRight',
  'ArrowUp',
  'ArrowDown',
  'Tab',
  'Enter',
  'Home',
  'End',
  'PageUp',
  'PageDown',
])

export function installSingleCellSelectionIntent(
  host: HTMLElement,
  options: {
    readSelection(): SelectionSnapshot | null
    hitCell(event: PointerEvent): { row: number; column: number } | null
    isGridKeyboard(event: KeyboardEvent): boolean
    onSelect(selection: SelectionSnapshot): void
  },
): { dispose(): void } {
  let gesture: {
    sessionId: string
    workbookId: string
    sheetId: string
    row: number
    column: number
    x: number
    y: number
    dragged: boolean
  } | null = null
  const frames = new Set<number>()
  const schedule = (callback: () => void): void => {
    const id = requestAnimationFrame(() => {
      frames.delete(id)
      callback()
    })
    frames.add(id)
  }
  const sameBinding = (a: SelectionSnapshot, b: SelectionSnapshot): boolean =>
    a.sessionId === b.sessionId && a.workbookId === b.workbookId && a.sheetId === b.sheetId
  const onPointerDown = (event: PointerEvent): void => {
    gesture = null
    if (event.button !== 0) return
    const selection = options.readSelection()
    const cell = options.hitCell(event)
    if (!selection || !cell) return
    gesture = {
      sessionId: selection.sessionId,
      workbookId: selection.workbookId,
      sheetId: selection.sheetId,
      ...cell,
      x: event.clientX,
      y: event.clientY,
      dragged: false,
    }
  }
  const onPointerMove = (event: PointerEvent): void => {
    if (
      gesture &&
      isSelectionDrag({ x: gesture.x, y: gesture.y }, { x: event.clientX, y: event.clientY })
    )
      gesture.dragged = true
  }
  const onPointerUp = (event: PointerEvent): void => {
    const completed = gesture
    gesture = null
    if (!completed || completed.dragged || event.type === 'pointercancel' || event.button !== 0)
      return
    if (isSelectionDrag({ x: completed.x, y: completed.y }, { x: event.clientX, y: event.clientY }))
      return
    schedule(() => {
      const selection = options.readSelection()
      if (!selection || !singleSelectionKey(selection)) return
      if (
        selection.sessionId !== completed.sessionId ||
        selection.workbookId !== completed.workbookId ||
        selection.sheetId !== completed.sheetId ||
        selection.startRow !== completed.row ||
        selection.startColumn !== completed.column
      )
        return
      options.onSelect(selection)
    })
  }
  const onKeyDown = (event: KeyboardEvent): void => {
    if (
      !NAVIGATION_KEYS.has(event.key) ||
      event.altKey ||
      event.isComposing ||
      !options.isGridKeyboard(event)
    )
      return
    const before = options.readSelection()
    if (!before) return
    schedule(() => {

      const after = options.readSelection()
      const key = after && singleSelectionKey(after)
      if (!after || !key || !sameBinding(before, after)) return
      options.onSelect(after)
    })
  }
  const cancelGesture = (): void => {
    gesture = null
  }
  host.addEventListener('pointerdown', onPointerDown, true)
  window.addEventListener('pointermove', onPointerMove, true)
  window.addEventListener('pointerup', onPointerUp, true)
  window.addEventListener('pointercancel', onPointerUp, true)
  window.addEventListener('keydown', onKeyDown, true)
  window.addEventListener('blur', cancelGesture)
  return {
    dispose() {
      host.removeEventListener('pointerdown', onPointerDown, true)
      window.removeEventListener('pointermove', onPointerMove, true)
      window.removeEventListener('pointerup', onPointerUp, true)
      window.removeEventListener('pointercancel', onPointerUp, true)
      window.removeEventListener('keydown', onKeyDown, true)
      window.removeEventListener('blur', cancelGesture)
      for (const frame of frames) cancelAnimationFrame(frame)
    },
  }
}
