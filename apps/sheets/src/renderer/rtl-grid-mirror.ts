import {
  BooleanNumber,
  createInterceptorKey,
  ICommandService,
  IUniverInstanceService,
  WrapStrategy,
} from '@univerjs/core'
import type { IRange, Nullable } from '@univerjs/core'
import {
  Border,
  ColumnHeaderLayout,
  CURSOR_TYPE,
  Font,
  getDocsSkeletonPageSize,
  IRenderManagerService,
  SHEET_VIEWPORT_KEY,
  Spreadsheet,
  SpreadsheetColumnHeader,
  SpreadsheetRowHeader,
  SpreadsheetSkeleton,
  Viewport,
} from '@univerjs/engine-render'
import { getSheetCommandTarget, SetFrozenCommand } from '@univerjs/sheets'
import {
  getCoordByOffset,
  HeaderFreezeRenderController,
  ScrollCommand,
  SetScrollOperation,
  SetScrollRelativeCommand,
  SheetSkeletonManagerService,
  SheetsScrollRenderController,
} from '@univerjs/sheets-ui'

const rtlScenes = new WeakSet<object>()

const sceneScrollManagers = new WeakMap<object, any>()

let reapplyingRtlMainScroll = false

let rtlMirrorSuspended = false

const anchoredRtlSheets = new WeakMap<object, Set<string>>()

function isAtHorizontalHome(scene: object): boolean {
  const state = sceneScrollManagers.get(scene)?.getCurrentScrollState?.()
  return !state || ((state.sheetViewStartColumn ?? 0) === 0 && (state.offsetX ?? 0) === 0)
}

export const RTL_BORDER_TYPE_SWAP: Record<string, string> = {
  l: 'r',
  r: 'l',
  tl_br: 'bl_tr',
  bl_tr: 'tl_br',
  tl_bc: 'bc_tr',
  bc_tr: 'tl_bc',
  tl_mr: 'ml_tr',
  ml_tr: 'tl_mr',
}

export function mirrorSpanX(
  startX: number,
  endX: number,
  totalWidth: number,
  headerOffset = 0,
): { startX: number; endX: number } {
  return {
    startX: headerOffset + totalWidth - (endX - headerOffset),
    endX: headerOffset + totalWidth - (startX - headerOffset),
  }
}

export function rtlFreezeLayout(params: {
  engineWidth: number
  scaleX: number
  headerWidth: number
  totalWidth: number
  freezeStartX: number
  freezeEndX: number
}): {
  stripLeft: number
  freezeGap: number
  paneLeft: number

  mainRightInset: number

  frozenScrollX: number
} {
  const { engineWidth, scaleX, headerWidth, totalWidth, freezeStartX, freezeEndX } = params
  const stripLeft = engineWidth / scaleX - headerWidth - 1
  const freezeGap = Math.max(0, freezeEndX - freezeStartX)
  return {
    stripLeft,
    freezeGap,
    paneLeft: stripLeft - freezeGap,
    mainRightInset: (headerWidth + 1 + freezeGap) * scaleX,
    frozenScrollX: headerWidth + totalWidth - freezeStartX - stripLeft,
  }
}

export function rtlMaxViewportScrollX(
  sceneWidth: number,
  viewportWidth: number,
  scaleX: number,
  paddingStartX = 0,
  paddingEndX = 0,
): number {
  return sceneWidth - Math.max(0, paddingEndX - paddingStartX) - viewportWidth / scaleX
}

export function rtlMainPaneCollapsed(
  width: number | undefined,
  height: number | undefined,
): boolean {
  return !((width ?? 0) > 1 && (height ?? 0) > 1)
}

interface SkeletonLike {
  worksheet?: { getConfig?(): { rightToLeft?: BooleanNumber } } | null
  columnTotalWidth: number
  columnWidthAccumulation: number[]
  rowHeaderWidthAndMarginLeft: number
  columnHeaderHeightAndMarginTop: number
}

export function isRtlSkeleton(skeleton: SkeletonLike | null | undefined): boolean {
  if (rtlMirrorSuspended) return false
  try {
    return skeleton?.worksheet?.getConfig?.().rightToLeft === BooleanNumber.TRUE
  } catch {
    return false
  }
}

interface CellCoordLike {
  startX: number
  endX: number
  startY: number
  endY: number
  mergeInfo?: { startX: number; endX: number; startY: number; endY: number }
}

interface ViewBoundLike {
  left: number
  right: number
  top: number
  bottom: number
}

interface RenderCtxLike {
  save(): void
  restore(): void
  translate(x: number, y: number): void
  scale(x: number, y: number): void
  fillText?: unknown
  rectByPrecision(x: number, y: number, w: number, h: number): void
  clip(): void
}

function mirrorCellCoord<T extends CellCoordLike>(
  cell: T,
  totalWidth: number,
  headerOffset: number,
): T {
  const span = mirrorSpanX(cell.startX, cell.endX, totalWidth, headerOffset)
  const mirrored = { ...cell, startX: span.startX, endX: span.endX }
  if (cell.mergeInfo) {
    const merge = mirrorSpanX(cell.mergeInfo.startX, cell.mergeInfo.endX, totalWidth, headerOffset)
    mirrored.mergeInfo = { ...cell.mergeInfo, startX: merge.startX, endX: merge.endX }
  }
  return mirrored
}

let installed = false

export function installRtlGridMirror(): void {
  if (installed) return
  installed = true
  patchSkeletonGeometry()
  patchSpreadsheetGridlines()
  patchBorderExtension()
  patchFontExtension()
  patchColumnHeader()
  patchRowHeader()
  patchViewportMargin()
  patchFreezeViewportAnchors()
  patchFreezeBars()
  patchRelativeScroll()
  patchRevealScroll()
  patchFreezeDrag()
}

function patchFreezeBars(): void {
  const proto = HeaderFreezeRenderController.prototype as any
  const origCreate = proto._createFreeze
  proto._createFreeze = function (freezeDirectionType = 0, freezeConfig?: any) {
    const result = origCreate.call(this, freezeDirectionType, freezeConfig)
    if (freezeDirectionType === 0) return result
    const skeleton = this._sheetSkeletonManagerService?.getCurrentParam?.()?.skeleton
    const config = freezeConfig ?? this._getFreeze?.()

    if (!isRtlSkeleton(skeleton) || !config || !(config.startColumn > 0)) return result

    const anchorRow = Math.max(0, config.startRow)
    const boundary = this._getPositionByIndex?.(anchorRow, config.startColumn)?.endX
    if (typeof boundary === 'number' && Number.isFinite(boundary)) {
      this._columnFreezeHeaderRect?.translate(boundary)
      this._columnFreezeMainRect?.translate(boundary)
    }
    return result
  }
}

function patchViewportMargin(): void {
  const proto = Viewport.prototype as any
  const origSetMargin = proto.setMargin
  proto.setMargin = function (marginLeft: number, marginTop: number) {
    const rtl = rtlScenes.has(this._scene) && this.viewportKey === SHEET_VIEWPORT_KEY.VIEW_MAIN
    origSetMargin.call(this, rtl ? 0 : marginLeft, marginTop)
  }

  const origScrollToViewportPos = proto.scrollToViewportPos
  proto.scrollToViewportPos = function (
    pos: { viewportScrollX?: number; viewportScrollY?: number },
    isTrigger?: boolean,
  ) {
    if (
      rtlScenes.has(this._scene) &&
      this.viewportKey === SHEET_VIEWPORT_KEY.VIEW_MAIN &&
      typeof pos?.viewportScrollX === 'number'
    ) {
      const scaleX = this._scene.scaleX || 1
      const maxUseful = rtlMaxViewportScrollX(
        this._scene.width,
        this.width || 0,
        scaleX,
        this._paddingStartX,
        this._paddingEndX,
      )
      const collapsed = rtlMainPaneCollapsed(this.width, this.height)
      if (maxUseful > 0 && pos.viewportScrollX >= maxUseful) {

        const home = { ...pos, viewportScrollX: maxUseful }
        const result = collapsed
          ? recordCollapsedScroll(this, home)
          : origScrollToViewportPos.call(this, home, false)
        syncRtlStrips(this)
        recordHomeScrollState(this)
        return result
      }
      if (collapsed) {
        const result = recordCollapsedScroll(this, {
          ...pos,
          viewportScrollX: Math.max(0, pos.viewportScrollX),
        })
        syncRtlStrips(this)
        return result
      }
      if (reapplyingRtlMainScroll) isTrigger = false
    }
    return origScrollToViewportPos.call(this, pos, isTrigger)
  }

  const origUpdateScroll = proto._updateScrollByViewportScrollValue
  proto._updateScrollByViewportScrollValue = function () {
    const rtlMain = rtlScenes.has(this._scene) && this.viewportKey === SHEET_VIEWPORT_KEY.VIEW_MAIN
    if (!rtlMain) return origUpdateScroll.call(this)
    reapplyingRtlMainScroll = true
    try {
      origUpdateScroll.call(this)
    } finally {
      reapplyingRtlMainScroll = false
    }
    if (isAtHorizontalHome(this._scene)) {
      this.scrollToViewportPos({
        viewportScrollX: Number.MAX_SAFE_INTEGER,
        viewportScrollY: this.viewportScrollY,
      })
    }
  }
}

function syncRtlStrips(viewport: any): void {
  for (const key of [SHEET_VIEWPORT_KEY.VIEW_COLUMN_RIGHT, SHEET_VIEWPORT_KEY.VIEW_MAIN_TOP]) {
    const sibling = viewport._scene.getViewport(key)
    if (sibling) sibling.viewportScrollX = viewport.viewportScrollX
  }
  for (const key of [SHEET_VIEWPORT_KEY.VIEW_ROW_BOTTOM, SHEET_VIEWPORT_KEY.VIEW_MAIN_LEFT]) {
    const sibling = viewport._scene.getViewport(key)
    if (sibling) sibling.viewportScrollY = viewport.viewportScrollY
  }
}

function recordCollapsedScroll(
  viewport: any,
  pos: { viewportScrollX?: number; viewportScrollY?: number },
): { viewportScrollX: number; viewportScrollY: number; isLimitedX: boolean; isLimitedY: boolean } {
  viewport.updateScrollVal(pos)
  viewport._scene?.makeDirty?.(true)
  return {
    viewportScrollX: viewport.viewportScrollX,
    viewportScrollY: viewport.viewportScrollY,
    isLimitedX: false,
    isLimitedY: false,
  }
}

function recordHomeScrollState(viewport: any): void {
  const sm = sceneScrollManagers.get(viewport._scene)
  const skeleton = sm?._sheetSkeletonManagerService?.getCurrentSkeleton?.()
  if (!sm || !skeleton) return
  const { viewportScrollX, viewportScrollY, scrollX, scrollY } = viewport
  const { row, rowOffset } = skeleton.getOffsetRelativeToRowCol(viewportScrollX, viewportScrollY)
  const state = {
    sheetViewStartRow: row,
    sheetViewStartColumn: 0,
    offsetX: 0,
    offsetY: rowOffset,
    viewportScrollX,
    viewportScrollY,
    scrollX,
    scrollY,
  }
  sm.setValidScrollStateToCurrSheet?.(state)
  sm.validViewportScrollInfo$?.next?.(state)
}

interface RtlMainViewport {
  scene: any
  skeleton: any
  viewMain: any
  scaleX: number

  paneWidth: number

  minScrollX: number
  maxScrollX: number
}

function rtlMainViewport(scene: any, skeleton: any): RtlMainViewport | null {
  if (!scene || !skeleton || !rtlScenes.has(scene) || !isRtlSkeleton(skeleton)) return null
  const viewMain = scene.getViewport(SHEET_VIEWPORT_KEY.VIEW_MAIN)
  if (!viewMain) return null
  const scaleX = scene.scaleX || 1
  const maxScrollX = rtlMaxViewportScrollX(
    scene.width,
    viewMain.width || 0,
    scaleX,
    viewMain._paddingStartX,
    viewMain._paddingEndX,
  )
  return {
    scene,
    skeleton,
    viewMain,
    scaleX,
    paneWidth: (viewMain.width || 0) / scaleX,

    minScrollX: 0,
    maxScrollX,
  }
}

export function rtlHorizontalScrollState(
  targetScrollX: number,
  bounds: { minScrollX: number; maxScrollX: number },
  offsetRelativeToColumn: (scrollX: number) => { column: number; columnOffset: number },
): { sheetViewStartColumn: number; offsetX: number } {
  if (bounds.maxScrollX <= 0 || targetScrollX >= bounds.maxScrollX) {
    return { sheetViewStartColumn: 0, offsetX: 0 }
  }
  const clamped = Math.max(bounds.minScrollX, targetScrollX)
  const { column, columnOffset } = offsetRelativeToColumn(clamped)
  return { sheetViewStartColumn: column, offsetX: columnOffset }
}

function patchRelativeScroll(): void {
  const command = SetScrollRelativeCommand as unknown as {
    handler: (accessor: any, params?: { offsetX?: number; offsetY?: number }) => unknown
  }
  const origHandler = command.handler
  command.handler = (accessor, params) => {
    const target = getSheetCommandTarget(accessor.get(IUniverInstanceService))
    const render = target ? accessor.get(IRenderManagerService).getRenderById(target.unitId) : null
    const rtl = rtlMainViewport(
      render?.scene,
      render?.with(SheetSkeletonManagerService)?.getCurrentSkeleton(),
    )
    if (!target || !rtl) return origHandler(accessor, params)
    const { offsetX = 0, offsetY = 0 } = params ?? {}
    const { viewMain, skeleton } = rtl
    const targetX = viewMain.viewportScrollX + offsetX
    const targetY = Math.max(0, viewMain.viewportScrollY + offsetY)
    const { row, rowOffset } = skeleton.getOffsetRelativeToRowCol(0, targetY)
    const horizontal = rtlHorizontalScrollState(targetX, rtl, (scrollX) =>
      skeleton.getOffsetRelativeToRowCol(scrollX, 0),
    )
    return accessor.get(ICommandService).executeCommand(SetScrollOperation.id, {
      unitId: target.unitId,
      sheetId: target.subUnitId,
      sheetViewStartRow: row,
      offsetY: rowOffset,
      ...horizontal,
    })
  }
}

export function rtlRevealScrollX(
  cell: { startX: number; endX: number },
  view: { scrollX: number; paneWidth: number },
): number | null {
  const viewLeft = view.scrollX
  const viewRight = view.scrollX + view.paneWidth
  if (cell.startX < viewLeft) return cell.startX
  if (cell.endX > viewRight) return cell.endX - view.paneWidth
  return null
}

function patchRevealScroll(): void {
  const proto = SheetsScrollRenderController.prototype as any
  const origScrollToCell = proto._scrollToCell
  proto._scrollToCell = function (
    row: number,
    column: number,
    forceTop = false,
    forceLeft = false,
  ) {
    const rtl = rtlMainViewport(
      this._context?.scene,
      this._sheetSkeletonManagerService?.getCurrentSkeleton?.(),
    )
    if (!rtl) return origScrollToCell.call(this, row, column, forceTop, forceLeft)
    const { skeleton, viewMain } = rtl
    const { rowHeightAccumulation, columnWidthAccumulation } = skeleton
    const worksheet = this._context.unit.getActiveSheet()
    if (!rowHeightAccumulation || !columnWidthAccumulation || !worksheet) return false
    row = Math.max(0, Math.min(row, rowHeightAccumulation.length - 1))
    column = Math.max(0, Math.min(column, columnWidthAccumulation.length - 1))
    const {
      startColumn: scrollableStartCol,
      startRow: scrollableStartRow,
      ySplit: freezedRowCount,
    } = worksheet.getFreeze()
    const bounds = this._getViewportBounding()
    if (!bounds) return false
    const { startRow: viewMainStartRow, endRow: viewMainEndRow } = bounds

    let startSheetViewRow: number | undefined
    if (row >= scrollableStartRow && column >= scrollableStartCol - freezedRowCount) {
      if (row <= viewMainStartRow) {
        startSheetViewRow = row
        forceTop = true
      }
      if (row >= viewMainEndRow) {
        const minRowAccumulation = rowHeightAccumulation[row] - viewMain.height
        for (let r = viewMainStartRow; r <= row; r += 1) {
          startSheetViewRow = r + 1
          if (rowHeightAccumulation[r] >= minRowAccumulation) break
        }
      }
    }

    let horizontal: { sheetViewStartColumn: number; offsetX: number } | undefined
    if (column >= scrollableStartCol && row >= scrollableStartRow - freezedRowCount) {
      const cell = skeleton.getNoMergeCellWithCoordByIndex(row, column)
      const targetX =
        cell && Number.isFinite(cell.startX) && Number.isFinite(cell.endX)
          ? rtlRevealScrollX(cell, { scrollX: viewMain.viewportScrollX, paneWidth: rtl.paneWidth })
          : null
      if (targetX !== null) {
        horizontal = rtlHorizontalScrollState(targetX, rtl, (scrollX) =>
          skeleton.getOffsetRelativeToRowCol(scrollX, 0),
        )
      }
    }
    if (startSheetViewRow === undefined && horizontal === undefined) return false

    const current: {
      offsetY?: number
      sheetViewStartRow?: number
      sheetViewStartColumn?: number
      offsetX?: number
    } = this._scrollManagerService.getCurrentScrollState() || {}
    let offsetY = current.offsetY
    let rowStart: number = startSheetViewRow
      ? Math.min(startSheetViewRow, row)
      : (current.sheetViewStartRow ?? 0) + freezedRowCount
    if (forceTop) {
      offsetY = 0
      rowStart = row
      const hiddenRows = skeleton.getHiddenRowsInRange({
        startRow: rowStart - freezedRowCount,
        endRow: rowStart,
      })
      rowStart -= hiddenRows.length
    }
    return this._commandService.syncExecuteCommand(ScrollCommand.id, {
      sheetViewStartRow: Math.max(0, rowStart - freezedRowCount),
      offsetY,
      ...(horizontal ?? {
        sheetViewStartColumn: current.sheetViewStartColumn,
        offsetX: current.offsetX,
      }),
    })
  }
}

export function rtlFreezeXSplit(params: {
  column: number
  lowestVisibleColumn: number
  oldFreeze: { startColumn: number; xSplit: number }
  droppedInFrozenBand: boolean
}): number {
  const { column, lowestVisibleColumn, oldFreeze, droppedInFrozenBand } = params
  const anchor = droppedInFrozenBand
    ? oldFreeze.startColumn - oldFreeze.xSplit
    : lowestVisibleColumn - oldFreeze.xSplit
  return Math.max(0, column - anchor)
}

const FREEZE_BAR_SIZE = 2
const FREEZE_PERMISSION_KEY = createInterceptorKey('freezePermissionCheck')
const FROZEN_SIDE_VIEWPORTS: string[] = [
  SHEET_VIEWPORT_KEY.VIEW_LEFT_TOP,
  SHEET_VIEWPORT_KEY.VIEW_MAIN_LEFT_TOP,
  SHEET_VIEWPORT_KEY.VIEW_MAIN_LEFT,
  SHEET_VIEWPORT_KEY.VIEW_COLUMN_LEFT,
]

function patchFreezeDrag(): void {
  const proto = HeaderFreezeRenderController.prototype as any
  const origDown = proto._freezeDown
  proto._freezeDown = function (
    evt: unknown,
    headerRect: any,
    mainRect: any,
    freezeDirectionType = 0,
  ) {
    const skeleton = this._sheetSkeletonManagerService?.getCurrentParam?.()?.skeleton
    const scene = this._getSheetObject?.()?.scene
    const rtl =
      freezeDirectionType === 1 && !!scene && rtlScenes.has(scene) && isRtlSkeleton(skeleton)
    const before = this._scenePointerMoveSub
    const result = origDown.call(this, evt, headerRect, mainRect, freezeDirectionType)

    if (!rtl || !this._scenePointerMoveSub || this._scenePointerMoveSub === before) return result
    this._clearObserverEvent()
    const barSize = FREEZE_BAR_SIZE / Math.max(scene.scaleX, scene.scaleY)
    const columnCount = skeleton.columnWidthAccumulation.length
    this._scenePointerMoveSub = scene.onPointerMove$.subscribeEvent((moveEvt: any) => {
      if (!this.interceptor.fetchThroughInterceptors(FREEZE_PERMISSION_KEY)(true, null))
        return false
      const activeViewport = this._getActiveViewport(moveEvt)
      const { row, column: hovered } = getCoordByOffset(
        moveEvt.offsetX,
        moveEvt.offsetY,
        scene,
        skeleton,
        activeViewport || undefined,
        true,
      )
      scene.setCursor(CURSOR_TYPE.GRABBING)
      const column = Math.max(0, Math.min(hovered, columnCount - 1))

      const boundary = this._getPositionByIndex(Math.max(0, row), column)?.endX
      if (typeof boundary === 'number' && Number.isFinite(boundary)) {
        headerRect
          .transformByState({ left: boundary - barSize / 2 })
          ?.setProps({ fill: this._freezeActiveColor })
        mainRect
          .transformByState({ left: boundary - barSize / 2 })
          ?.setProps({ fill: this._freezeNormalHeaderColor })
        this._changeToOffsetX = boundary
      }
      this._changeToColumn = column
      this._activeViewport = activeViewport
    })
    this._scenePointerUpSub = scene.onPointerUp$.subscribeEvent(() => {
      scene.resetCursor()
      scene.enableObjectsEvent()
      this._clearObserverEvent()
      const cancelled = this._changeToColumn === 0 || this._changeToColumn === -1
      headerRect?.setProps({ fill: this._freezeNormalHeaderColor })
      mainRect?.setProps({
        fill: cancelled ? this._freezeNormalMainColor : this._freezeNormalHeaderColor,
      })
      if (cancelled) {

        const ghostLeft = skeleton.rowHeaderWidthAndMarginLeft - barSize
        headerRect?.transformByState({ left: ghostLeft })
        mainRect?.transformByState({ left: ghostLeft })
      }
      const workbook = this._context.unit
      const worksheet = workbook.getActiveSheet()
      const oldFreeze = worksheet?.getConfig?.()?.freeze
      if (!worksheet || !oldFreeze) return
      const viewportKey = this._activeViewport?.viewportKey
      const visible = skeleton.getRangeByViewBound(
        scene.getViewport(SHEET_VIEWPORT_KEY.VIEW_MAIN)?.calcViewportInfo?.().viewBound,
      )
      const xSplit = rtlFreezeXSplit({
        column: this._changeToColumn,
        lowestVisibleColumn: visible?.startColumn ?? 0,
        oldFreeze,
        droppedInFrozenBand: !viewportKey || FROZEN_SIDE_VIEWPORTS.includes(viewportKey),
      })
      const ySplit = oldFreeze.ySplit || 0
      this._commandService.executeCommand(SetFrozenCommand.id, {
        startRow: ySplit === 0 ? -1 : this._changeToRow,
        startColumn: xSplit === 0 ? -1 : this._changeToColumn,
        ySplit,
        xSplit,
        unitId: workbook.getUnitId(),
        subUnitId: worksheet.getSheetId(),
      })
    })
    return result
  }
}

function patchSkeletonGeometry(): void {
  const proto = SpreadsheetSkeleton.prototype as any

  const origCellByIndex = proto.getCellWithCoordByIndex
  proto.getCellWithCoordByIndex = function (row: number, column: number, header = true) {
    const cell = origCellByIndex.call(this, row, column, header)
    if (!isRtlSkeleton(this) || !cell) return cell
    const offset = header === false ? 0 : this.rowHeaderWidthAndMarginLeft
    return mirrorCellCoord(cell, this.columnTotalWidth, offset)
  }

  const origNoMerge = proto.getNoMergeCellWithCoordByIndex
  proto.getNoMergeCellWithCoordByIndex = function (row: number, column: number, header = true) {
    const cell = origNoMerge.call(this, row, column, header)
    if (!isRtlSkeleton(this) || !cell) return cell
    const offset = header === false ? 0 : this.rowHeaderWidthAndMarginLeft
    return mirrorCellCoord(cell, this.columnTotalWidth, offset)
  }

  const origColByOffset = proto.getColumnIndexByOffsetX
  proto.getColumnIndexByOffsetX = function (
    evtOffsetX: number,
    scaleX: number,
    scrollXY: { x: number; y: number },
    options?: unknown,
  ) {
    if (!isRtlSkeleton(this))
      return origColByOffset.call(this, evtOffsetX, scaleX, scrollXY, options)
    const gridX = evtOffsetX / scaleX + scrollXY.x - this.rowHeaderWidthAndMarginLeft
    const mirroredEvt =
      (this.columnTotalWidth - gridX + this.rowHeaderWidthAndMarginLeft - scrollXY.x) * scaleX
    return origColByOffset.call(this, mirroredEvt, scaleX, scrollXY, options)
  }

  const origOffsetRelative = proto.getOffsetRelativeToRowCol
  proto.getOffsetRelativeToRowCol = function (offsetX: number, offsetY: number) {
    if (!isRtlSkeleton(this)) return origOffsetRelative.call(this, offsetX, offsetY)
    const total = this.columnTotalWidth
    const result = origOffsetRelative.call(this, total - offsetX, offsetY)
    const accumulation = this.columnWidthAccumulation
    const mirroredStart = total - (accumulation[result.column] ?? total)
    return { ...result, columnOffset: Math.max(0, offsetX - mirroredStart) }
  }

  const origRangeByBounding = proto._getRangeByViewBounding
  proto._getRangeByViewBounding = function (
    rowAcc: number[],
    colAcc: number[],
    viewBound: ViewBoundLike | undefined,
    isPrinting?: boolean,
  ) {
    if (!isRtlSkeleton(this) || !viewBound) {
      return origRangeByBounding.call(this, rowAcc, colAcc, viewBound, isPrinting)
    }
    const offset = this.rowHeaderWidthAndMarginLeft
    const span = mirrorSpanX(viewBound.left, viewBound.right, this.columnTotalWidth, offset)
    return origRangeByBounding.call(
      this,
      rowAcc,
      colAcc,
      { ...viewBound, left: span.startX, right: span.endX },
      isPrinting,
    )
  }
}

function patchSpreadsheetGridlines(): void {
  const proto = Spreadsheet.prototype as any
  const origAuxiliary = proto._drawAuxiliary
  proto._drawAuxiliary = function (ctx: RenderCtxLike) {
    const skeleton = this.getSkeleton()
    if (!isRtlSkeleton(skeleton)) return origAuxiliary.call(this, ctx)

    ctx.save()
    ctx.translate(skeleton.columnTotalWidth, 0)
    ctx.scale(-1, 1)
    origAuxiliary.call(this, ctx)
    ctx.restore()
  }
}

interface BorderCacheValue {
  type: string
  style: number
  color?: string
}

function patchBorderExtension(): void {
  const proto = Border.prototype as any
  const origRender = proto.renderBorderByCell
  proto.renderBorderByCell = function (
    renderBorderContext: { spreadsheetSkeleton: SkeletonLike },
    row: number,
    col: number,
    borderCacheItem: Record<string, BorderCacheValue>,
  ) {
    if (!isRtlSkeleton(renderBorderContext.spreadsheetSkeleton)) {
      return origRender.call(this, renderBorderContext, row, col, borderCacheItem)
    }
    const swapped: Record<string, BorderCacheValue> = {}
    for (const key of Object.keys(borderCacheItem)) {
      const item = borderCacheItem[key]
      if (!item) continue
      const mapped = RTL_BORDER_TYPE_SWAP[item.type]
      swapped[key] = mapped ? { ...item, type: mapped } : item
    }
    return origRender.call(this, renderBorderContext, row, col, swapped)
  }
}

let activeRtlFontSkeleton: SkeletonLike | null = null

function patchFontExtension(): void {
  const proto = Font.prototype as any

  const origDraw = proto.draw
  proto.draw = function (...args: unknown[]) {
    const skeleton = args[2] as SkeletonLike
    activeRtlFontSkeleton = isRtlSkeleton(skeleton) ? skeleton : null
    try {
      return origDraw.apply(this, args)
    } finally {
      activeRtlFontSkeleton = null
    }
  }

  const origClip = proto._clipRectangleForOverflow
  proto._clipRectangleForOverflow = function (
    ctx: RenderCtxLike,
    startRow: number,
    endRow: number,
    startColumn: number,
    endColumn: number,
    scale: number,
    rowAcc: number[],
    colAcc: number[],
    padding = 0,
  ) {
    if (!activeRtlFontSkeleton) {
      return origClip.call(
        this,
        ctx,
        startRow,
        endRow,
        startColumn,
        endColumn,
        scale,
        rowAcc,
        colAcc,
        padding,
      )
    }
    const startY = rowAcc[startRow - 1] || 0
    const endY = rowAcc[endRow] ?? rowAcc[rowAcc.length - 1] ?? 0
    const startX = colAcc[startColumn - 1] || 0
    const endX = colAcc[endColumn] ?? colAcc[colAcc.length - 1] ?? 0
    const span = mirrorSpanX(startX, endX, activeRtlFontSkeleton.columnTotalWidth)
    ctx.rectByPrecision(
      span.startX + padding,
      startY + padding,
      span.endX - span.startX - 2 * padding,
      endY - startY - 2 * padding,
    )
    ctx.clip()
  }

  const origRenderDocuments = proto._renderDocuments
  proto._renderDocuments = function (
    ctx: unknown,
    row: number,
    col: number,
    renderFontCtx: any,
    overflowCache: { getValue(row: number, col: number): Nullable<IRange> },
  ) {
    if (!activeRtlFontSkeleton) {
      return origRenderDocuments.call(this, ctx, row, col, renderFontCtx, overflowCache)
    }
    const documents = this.getDocuments()
    if (documents == null) throw new Error('documents is null')
    const { fontCache } = renderFontCtx
    if (!fontCache) return
    const { documentSkeleton, vertexAngle = 0, wrapStrategy } = fontCache
    if (!documentSkeleton) return
    const documentDataModel = documentSkeleton.getViewModel().getDataModel()
    let { startX, startY, endX, endY } = renderFontCtx
    const cellWidth = endX - startX
    const cellHeight = endY - startY
    if (wrapStrategy === WrapStrategy.WRAP && vertexAngle === 0) {
      documentDataModel.updateDocumentDataPageSize(endX - startX)
      documentSkeleton.calculate()
    } else {
      documentDataModel.updateDocumentDataPageSize(Number.POSITIVE_INFINITY)
    }
    const overflowRectangle = overflowCache.getValue(row, col)
    if (!(wrapStrategy === WrapStrategy.WRAP && vertexAngle === 0) && overflowRectangle) {
      const contentSize = getDocsSkeletonPageSize(documentSkeleton)
      const documentStyle = documentDataModel.getSnapshot().documentStyle
      if (contentSize && documentStyle) {
        const { width } = contentSize
        const { marginRight = 0, marginLeft = 0 } = documentStyle
        documentSkeleton
          .getViewModel()
          .getDataModel()
          .updateDocumentDataPageSize(width + marginLeft + marginRight)
        documentSkeleton.calculate()
      }
      const skeleton = renderFontCtx.spreadsheetSkeleton
      const endCell = skeleton.getCellWithCoordByIndex(
        overflowRectangle.endRow,
        overflowRectangle.endColumn,
      )
      const startCell = skeleton.getCellWithCoordByIndex(
        overflowRectangle.startRow,
        overflowRectangle.startColumn,
      )
      startX = Math.min(startCell.startX, endCell.startX)
      endX = Math.max(startCell.endX, endCell.endX)
      startY = startCell.startY
      endY = endCell.endY
    }
    documentSkeleton.makeDirty(false)
    documents.resize(cellWidth, cellHeight)
    documents.changeSkeleton(documentSkeleton).render(ctx, {
      viewBound: { left: 0, top: 0, right: endX - startX, bottom: endY - startY },
    })
  }
}

function withMirroredTextCtx(ctx: any, totalWidth: number, run: () => void): void {
  ctx.save()
  ctx.translate(totalWidth, 0)
  ctx.scale(-1, 1)
  const origFillText = ctx.fillText
  ctx.fillText = function (text: string, x: number, y: number) {
    this.save()
    this.translate(x, y)
    this.scale(-1, 1)
    origFillText.call(this, text, 0, 0)
    this.restore()
  }
  try {
    run()
  } finally {
    delete ctx.fillText
    ctx.restore()
  }
}

function patchColumnHeader(): void {
  const layoutProto = ColumnHeaderLayout.prototype as any
  const origLayoutDraw = layoutProto.draw
  layoutProto.draw = function (ctx: any, parentScale: unknown, skeleton: SkeletonLike) {
    if (!isRtlSkeleton(skeleton)) return origLayoutDraw.call(this, ctx, parentScale, skeleton)
    withMirroredTextCtx(ctx, skeleton.columnTotalWidth, () =>
      origLayoutDraw.call(this, ctx, parentScale, skeleton),
    )
  }

  const headerProto = SpreadsheetColumnHeader.prototype as any
  const origHeaderDraw = headerProto.draw
  headerProto.draw = function (ctx: unknown, bounds?: { viewportKey?: string }) {
    if (isRtlSkeleton(this.getSkeleton())) {
      const key = bounds?.viewportKey
      if (
        key !== SHEET_VIEWPORT_KEY.VIEW_COLUMN_RIGHT &&
        key !== SHEET_VIEWPORT_KEY.VIEW_COLUMN_LEFT
      )
        return
    }
    return origHeaderDraw.call(this, ctx, bounds)
  }
}

function rowHeaderRtlShift(component: any, skeleton: SkeletonLike): number {
  const scene = component.getScene?.()
  const engine = scene?.getEngine?.()
  if (!engine) return 0
  const scaleX = scene.scaleX || 1
  return Math.max(0, engine.width / scaleX - skeleton.rowHeaderWidthAndMarginLeft)
}

function patchRowHeader(): void {
  const proto = SpreadsheetRowHeader.prototype as any
  const origDraw = proto.draw
  proto.draw = function (ctx: any, bounds?: { viewportKey?: string }) {
    const skeleton = this.getSkeleton()
    if (!isRtlSkeleton(skeleton)) return origDraw.call(this, ctx, bounds)
    const key = bounds?.viewportKey
    if (key !== SHEET_VIEWPORT_KEY.VIEW_ROW_BOTTOM && key !== SHEET_VIEWPORT_KEY.VIEW_ROW_TOP)
      return
    ctx.save()
    ctx.translate(rowHeaderRtlShift(this, skeleton), 0)
    origDraw.call(this, ctx, bounds)
    ctx.restore()
  }

  const origIsHit = proto.isHit
  proto.isHit = function (coord: { x: number; y: number }) {
    const skeleton = this.getSkeleton()
    if (!isRtlSkeleton(skeleton)) return origIsHit.call(this, coord)
    const shift = rowHeaderRtlShift(this, skeleton)
    return origIsHit.call(this, { ...coord, x: coord.x - shift })
  }
}

function patchFreezeViewportAnchors(): void {
  const proto = HeaderFreezeRenderController.prototype as any
  const origUpdate = proto._updateViewport
  proto._updateViewport = function (
    row = -1,
    column = -1,
    ySplit = 0,
    xSplit = 0,
    resetScroll = 3,
  ) {
    const skeleton = this._sheetSkeletonManagerService?.getCurrentParam?.()?.skeleton
    const scene = this._context?.scene
    const engine = scene?.getEngine?.()
    const rtl = isRtlSkeleton(skeleton)

    let freezeStartX = 0
    let freezeEndX = 0
    rtlMirrorSuspended = rtl
    try {
      origUpdate.call(this, row, column, ySplit, xSplit, resetScroll)
      if (rtl && column > 0 && skeleton) {
        freezeStartX =
          skeleton.getNoMergeCellWithCoordByIndex(row - ySplit, column - xSplit, false)?.startX ?? 0
        freezeEndX = skeleton.getNoMergeCellWithCoordByIndex(row, column, false)?.startX ?? 0
      }
    } finally {
      rtlMirrorSuspended = false
    }
    if (!scene || !engine) return
    if (!rtl) {
      if (rtlScenes.has(scene)) {
        rtlScenes.delete(scene)
        const viewMain = scene.getViewport(SHEET_VIEWPORT_KEY.VIEW_MAIN)
        viewMain?.setMargin(
          skeleton?.rowHeaderWidthAndMarginLeft ?? 0,
          skeleton?.columnHeaderHeightAndMarginTop ?? 0,
        )
        const corner = scene.getViewport(SHEET_VIEWPORT_KEY.VIEW_LEFT_TOP)
        if (corner) corner.viewportScrollX = 0

        const sm = this._scrollManagerService
        const restored = sm?.calcViewportScrollFromRowColOffset?.(sm?.getCurrentScrollState?.())
        if (viewMain && restored) viewMain.scrollToViewportPos(restored)
        scene.makeDirty(true)
      }
      return
    }
    rtlScenes.add(scene)
    if (this._scrollManagerService) sceneScrollManagers.set(scene, this._scrollManagerService)
    const scaleX = scene.scaleX || 1
    const headerWidth = skeleton.rowHeaderWidthAndMarginLeft
    const { stripLeft, freezeGap, paneLeft, mainRightInset, frozenScrollX } = rtlFreezeLayout({
      engineWidth: engine.width,
      scaleX,
      headerWidth,
      totalWidth: skeleton.columnTotalWidth,
      freezeStartX,
      freezeEndX,
    })
    const viewMain = scene.getViewport(SHEET_VIEWPORT_KEY.VIEW_MAIN)
    const viewColumnRight = scene.getViewport(SHEET_VIEWPORT_KEY.VIEW_COLUMN_RIGHT)
    const viewRowBottom = scene.getViewport(SHEET_VIEWPORT_KEY.VIEW_ROW_BOTTOM)
    const viewRowTop = scene.getViewport(SHEET_VIEWPORT_KEY.VIEW_ROW_TOP)
    const viewLeftTop = scene.getViewport(SHEET_VIEWPORT_KEY.VIEW_LEFT_TOP)
    viewMain?.setMargin(0, skeleton.columnHeaderHeightAndMarginTop)
    viewMain?.resizeWhenFreezeChange({ left: 0, right: mainRightInset })

    viewMain?.setPadding({
      startX: 0,
      endX: freezeEndX,
      startY: viewMain._paddingStartY,
      endY: viewMain._paddingEndY,
    })
    viewColumnRight?.resizeWhenFreezeChange({ left: 0, right: mainRightInset })
    const viewMainTop = scene.getViewport(SHEET_VIEWPORT_KEY.VIEW_MAIN_TOP)
    if (viewMainTop?.isActive)
      viewMainTop.resizeWhenFreezeChange({ left: 0, right: mainRightInset })
    if (freezeGap > 0) {

      for (const key of [
        SHEET_VIEWPORT_KEY.VIEW_MAIN_LEFT,
        SHEET_VIEWPORT_KEY.VIEW_MAIN_LEFT_TOP,
        SHEET_VIEWPORT_KEY.VIEW_COLUMN_LEFT,
      ]) {
        const pane = scene.getViewport(key)
        if (!pane?.isActive) continue
        pane.resizeWhenFreezeChange({ left: paneLeft, width: freezeGap })
        pane.updateScrollVal({ viewportScrollX: frozenScrollX })
      }
    }
    viewRowBottom?.resizeWhenFreezeChange({ left: stripLeft, width: headerWidth + 1 })
    if (viewRowTop?.isActive) viewRowTop.resizeWhenFreezeChange({ left: stripLeft })
    if (viewLeftTop) {
      viewLeftTop.resizeWhenFreezeChange({ left: stripLeft, width: headerWidth + 1 })

      viewLeftTop.viewportScrollX = -1 - stripLeft
    }
    filterCornerPlaceholder(this)

    const sheetId = skeleton.worksheet?.getSheetId?.()
    let anchored = anchoredRtlSheets.get(this)
    if (!anchored) anchoredRtlSheets.set(this, (anchored = new Set()))
    const firstActivation = typeof sheetId === 'string' && !anchored.has(sheetId)
    if (firstActivation) anchored.add(sheetId)
    const columnReset = (resetScroll & 1) !== 0
    if (viewMain && (firstActivation || columnReset) && !isAtHorizontalHome(scene)) {
      const state = this._scrollManagerService?.getCurrentScrollState?.() ?? {}
      this._scrollManagerService?.setValidScrollStateToCurrSheet?.({
        ...state,
        sheetViewStartColumn: 0,
        offsetX: 0,
        viewportScrollX: 0,
        viewportScrollY: viewMain.viewportScrollY ?? 0,
      })
    }
    if (viewMain && isAtHorizontalHome(scene)) {
      viewMain.scrollToViewportPos({
        viewportScrollX: Number.MAX_SAFE_INTEGER,
        viewportScrollY: viewMain.viewportScrollY,
      })
    }
    scene.makeDirty(true)
  }
}

function filterCornerPlaceholder(controller: any): void {
  const placeholder = controller._context?.components?.get('__SpreadsheetLeftTopPlaceholder__')
  if (!placeholder || placeholder.__rtlViewportFiltered) return
  placeholder.__rtlViewportFiltered = true
  const origRender = placeholder.render.bind(placeholder)
  placeholder.render = (ctx: unknown, vpInfo?: { viewportKey?: string }) => {
    const skeleton = controller._sheetSkeletonManagerService?.getCurrentParam?.()?.skeleton
    if (isRtlSkeleton(skeleton) && vpInfo?.viewportKey !== SHEET_VIEWPORT_KEY.VIEW_LEFT_TOP) {
      return placeholder
    }
    return origRender(ctx, vpInfo)
  }
}
