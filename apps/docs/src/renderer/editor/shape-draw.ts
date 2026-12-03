import type { Editor } from '@tiptap/core'
import { shapeClipCss } from '@neuprose/ui'
import { LINE_KINDS } from '@neuprose/docx-engine'
import { isStraightLineKind, shapeBackgroundImage } from './shape-svg'

const EMU_PER_PX = 9525

export const DEFAULT_SHAPE_EMU = 914400

const CLICK_THRESHOLD_PX = 3

export interface DrawRectPx {
  x: number
  y: number
  w: number
  h: number
}

export function resolveDrawRect(
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  shift: boolean,
): DrawRectPx {
  let dx = x2 - x1
  let dy = y2 - y1
  if (shift) {
    const side = Math.max(Math.abs(dx), Math.abs(dy))
    dx = dx < 0 ? -side : side
    dy = dy < 0 ? -side : side
  }
  return {
    x: Math.min(x1, x1 + dx),
    y: Math.min(y1, y1 + dy),
    w: Math.abs(dx),
    h: Math.abs(dy),
  }
}

export function commitTargetY(
  rect: DrawRectPx,
  boxHeightPx: number,
  straightLine: boolean,
): number {
  return straightLine ? rect.y + rect.h / 2 - boxHeightPx / 2 : rect.y
}

export function drawRectToEmu(
  rect: DrawRectPx,
  zoom: number,
): { widthEmu: number; heightEmu: number } {
  return {
    widthEmu: Math.max(EMU_PER_PX, Math.round((rect.w / zoom) * EMU_PER_PX)),
    heightEmu: Math.max(EMU_PER_PX, Math.round((rect.h / zoom) * EMU_PER_PX)),
  }
}

const CANCEL_KEY = '__shapeDrawCancel'

const cancelStore = (): Record<string, (() => void) | undefined> =>
  window as unknown as Record<string, (() => void) | undefined>
const activeCancel = () => cancelStore()[CANCEL_KEY]

export interface DrawSizeEmu {
  widthEmu: number
  heightEmu: number
}

export function commitSizeEmu(
  rect: DrawRectPx,
  isClick: boolean,
  zoom: number,
  clickSize: DrawSizeEmu = { widthEmu: DEFAULT_SHAPE_EMU, heightEmu: DEFAULT_SHAPE_EMU },
): DrawSizeEmu {
  return isClick ? clickSize : drawRectToEmu(rect, zoom)
}

export interface ShapeDrawOptions {

  clickSize?: DrawSizeEmu

  ghost?: { fill: string; border: string }

  onInserted?: (pos: number) => void
}

export function startShapeDrawMode(
  editor: Editor,
  prst: string,
  insert: (opts: { widthEmu: number; heightEmu: number; atPos?: number }) => number | null,
  options?: ShapeDrawOptions,
): void {
  activeCancel()?.()
  const view = editor.view
  const dom = view.dom as HTMLElement
  dom.classList.add('doc-shape-drawing')

  let start: { x: number; y: number } | null = null
  let cur: { x: number; y: number } | null = null
  let shift = false
  let ghost: HTMLDivElement | null = null

  const zoomOf = () => {
    const el = document.querySelector('.doc-zoom') as HTMLElement | null
    return el ? parseFloat(getComputedStyle(el).zoom || '1') || 1 : 1
  }

  const isLine = prst in LINE_KINDS

  const updateGhost = () => {
    if (!start || !cur) return
    if (Math.hypot(cur.x - start.x, cur.y - start.y) <= CLICK_THRESHOLD_PX) return
    const r = resolveDrawRect(start.x, start.y, cur.x, cur.y, shift)
    if (!ghost) {
      ghost = document.createElement('div')
      ghost.style.position = 'fixed'
      ghost.style.zIndex = '9999'
      ghost.style.pointerEvents = 'none'
      if (!isLine) {

        ghost.style.background = options?.ghost?.fill ?? 'rgba(68,114,196,0.45)'
        ghost.style.border = `1px solid ${options?.ghost?.border ?? '#2F5496'}`
      }
      ghost.style.boxSizing = 'border-box'
      document.body.appendChild(ghost)
    }
    if (isLine) {

      const image = shapeBackgroundImage(
        prst,
        Math.max(8, r.w),
        Math.max(8, r.h),
        undefined,
        '000000',
      )
      ghost.style.backgroundImage = image ?? ''
      ghost.style.backgroundSize = '100% 100%'
      ghost.style.backgroundRepeat = 'no-repeat'
    } else {

      const clip = shapeClipCss(prst, r.w, r.h)
      ghost.style.clipPath = clip?.clipPath ?? ''
      ghost.style.borderRadius = clip?.borderRadius ?? ''
    }
    ghost.style.left = `${r.x}px`
    ghost.style.top = `${r.y}px`
    ghost.style.width = `${r.w}px`
    ghost.style.height = `${r.h}px`
  }

  const commit = (rect: DrawRectPx, isClick: boolean) => {
    const zoom = zoomOf()
    const { widthEmu, heightEmu } = commitSizeEmu(rect, isClick, zoom, options?.clickSize)

    const found = view.posAtCoords({ left: rect.x, top: rect.y })
    let atPos: number | undefined
    if (found) {
      const $p = view.state.doc.resolve(found.pos)
      atPos = $p.depth > 0 ? $p.after(1) : found.pos
    }
    const insertedAt = insert({ widthEmu, heightEmu, atPos })
    if (insertedAt == null) return

    requestAnimationFrame(() =>
      requestAnimationFrame(() => {
        const node = view.state.doc.nodeAt(insertedAt)
        if (!node || node.type.name !== 'docProtected' || !Array.isArray(node.attrs.textboxes))
          return
        const wrapper = view.nodeDOM(insertedAt) as HTMLElement | null
        const box = wrapper?.querySelector('.doc-textbox') as HTMLElement | null
        if (!box) return
        const at = box.getBoundingClientRect()
        const dx = (rect.x - at.left) / zoom
        const dy = (commitTargetY(rect, at.height, isStraightLineKind(prst)) - at.top) / zoom
        if (Math.abs(dx) >= 1 || Math.abs(dy) >= 1) {
          view.dispatch(
            view.state.tr.setNodeMarkup(insertedAt, undefined, {
              ...node.attrs,
              imageWrap: node.attrs.imageWrap ?? 'square-left',
              imageOffsetXEmu:
                Number(node.attrs.imageOffsetXEmu ?? 0) + Math.round(dx * EMU_PER_PX),
              imageOffsetYEmu:
                Number(node.attrs.imageOffsetYEmu ?? 0) + Math.round(dy * EMU_PER_PX),
              imagePosH: null,
              imagePosV: null,
            }),
          )
        }
        options?.onInserted?.(insertedAt)
      }),
    )
  }

  const onMouseDown = (e: MouseEvent) => {
    if (e.button !== 0) return
    e.preventDefault()
    e.stopPropagation()
    start = { x: e.clientX, y: e.clientY }
    cur = { ...start }
    shift = e.shiftKey
    window.addEventListener('mousemove', onWinMove, true)
    window.addEventListener('mouseup', onWinUp, true)
  }
  const onWinMove = (e: MouseEvent) => {
    if (!start) return
    cur = { x: e.clientX, y: e.clientY }
    shift = e.shiftKey
    updateGhost()
  }
  const onWinUp = (e: MouseEvent) => {
    if (!start) return
    const s = start
    const isClick = Math.hypot(e.clientX - s.x, e.clientY - s.y) <= CLICK_THRESHOLD_PX
    const rect = isClick
      ? { x: s.x, y: s.y, w: 0, h: 0 }
      : resolveDrawRect(s.x, s.y, e.clientX, e.clientY, e.shiftKey)
    cleanup()
    commit(rect, isClick)
  }
  const onKey = (e: KeyboardEvent) => {
    if (e.key === 'Escape') {
      cleanup()
      return
    }
    if (e.key === 'Shift' && start) {
      shift = e.type === 'keydown'
      updateGhost()
    }
  }

  const cleanup = () => {
    delete cancelStore()[CANCEL_KEY]
    dom.classList.remove('doc-shape-drawing')
    dom.removeEventListener('mousedown', onMouseDown, true)
    window.removeEventListener('mousemove', onWinMove, true)
    window.removeEventListener('mouseup', onWinUp, true)
    window.removeEventListener('keydown', onKey, true)
    window.removeEventListener('keyup', onKey, true)
    ghost?.remove()
    ghost = null
    start = null
  }

  dom.addEventListener('mousedown', onMouseDown, true)
  window.addEventListener('keydown', onKey, true)
  window.addEventListener('keyup', onKey, true)
  cancelStore()[CANCEL_KEY] = cleanup
}
