import type {
  ShapeRenderNode,
  PictureRenderNode,
  RenderNode,
  RenderFill,
} from '@neuprose/pptx-render'
import type { EditParagraph, EditRun } from '../shared/ipc'

export interface BrushFormat {
  sourceType: 'shape' | 'text' | 'picture'

  fillColor?: string

  stroke?: { color: string; widthPt: number }

  run?: {
    fontFamily?: string
    fontSize?: number
    bold?: boolean
    italic?: boolean
    underline?: boolean
    color?: string
  }

  align?: 'left' | 'center' | 'right' | 'justify'
}

function pxToPt(px: number): number {
  return Math.round(((px * 72) / 96) * 100) / 100
}

function renderFillToColor(fill: RenderFill | undefined): string | undefined {
  if (!fill || fill.kind === 'none') return 'none'
  if (fill.kind === 'solid') return fill.color

  return undefined
}

export function extractBrushFormat(node: RenderNode): BrushFormat | null {
  if (node.type === 'shape' || node.type === 'text') {
    const shape = node as ShapeRenderNode
    const fmt: BrushFormat = { sourceType: node.type as 'shape' | 'text' }

    const fc = renderFillToColor(shape.fill)
    if (fc !== undefined) fmt.fillColor = fc

    if (shape.stroke) {
      fmt.stroke = { color: shape.stroke.color, widthPt: shape.stroke.widthPt }
    }

    if (shape.text?.lines?.length) {
      const firstLine = shape.text.lines.find((l) => l.paraStart !== false) ?? shape.text.lines[0]
      const firstRun = firstLine?.runs?.find((r) => !r.isBullet) ?? firstLine?.runs?.[0]
      if (firstRun) {
        fmt.run = {
          fontFamily: firstRun.fontFamily,
          fontSize: pxToPt(firstRun.fontSizePx),
          bold: firstRun.bold,
          italic: firstRun.italic,
          underline: firstRun.underline,
          color: firstRun.color,
        }
      }

      const firstParaLine =
        shape.text.lines.find((l) => l.paraStart !== false) ?? shape.text.lines[0]
      if (firstParaLine?.align) fmt.align = firstParaLine.align
    }

    return fmt
  }

  if (node.type === 'picture') {
    const pic = node as PictureRenderNode
    const fmt: BrushFormat = { sourceType: 'picture' }
    if (pic.stroke) {
      fmt.stroke = { color: pic.stroke.color, widthPt: pic.stroke.widthPt }
    }
    return fmt
  }

  return null
}

export interface BrushApplyPlan {

  fillColor?: string

  stroke?: { color: string; widthPt: number } | null

  runFormat?: BrushFormat['run']

  align?: 'left' | 'center' | 'right' | 'justify'
}

export function computeBrushApply(fmt: BrushFormat, targetNode: RenderNode): BrushApplyPlan {
  const plan: BrushApplyPlan = {}

  if (targetNode.type === 'picture') {
    if (fmt.stroke !== undefined) plan.stroke = fmt.stroke
    return plan
  }

  if (targetNode.type === 'shape' || targetNode.type === 'text') {
    if (fmt.fillColor !== undefined) plan.fillColor = fmt.fillColor
    if (fmt.stroke !== undefined) plan.stroke = fmt.stroke
    if (fmt.run) plan.runFormat = fmt.run
    if (fmt.align) plan.align = fmt.align
    return plan
  }

  return plan
}

export function buildEditParagraphsWithFormat(
  node: RenderNode,
  runFmt: BrushFormat['run'] | undefined,
  align: 'left' | 'center' | 'right' | 'justify' | undefined,
): EditParagraph[] | null {
  if (node.type !== 'shape' && node.type !== 'text') return null
  const shape = node as ShapeRenderNode
  const lines = shape.text?.lines ?? []
  if (lines.length === 0) return null

  const paraGroups: (typeof lines)[number][][] = []
  for (const line of lines) {
    if (line.paraStart !== false || paraGroups.length === 0) {
      paraGroups.push([line])
    } else {
      paraGroups[paraGroups.length - 1]!.push(line)
    }
  }

  return paraGroups.map((group) => {
    const firstLine = group[0]!
    const effectiveAlign = align ?? firstLine.align

    const runs: EditRun[] = []
    for (const line of group) {
      for (const r of line.runs) {
        if (r.isBullet) continue
        const run: EditRun = { text: r.text }
        if (runFmt) {
          if (runFmt.fontFamily) run.fontFamily = runFmt.fontFamily
          if (runFmt.fontSize) run.fontSize = runFmt.fontSize
          if (runFmt.bold != null) run.bold = runFmt.bold
          if (runFmt.italic != null) run.italic = runFmt.italic
          if (runFmt.underline != null) run.underline = runFmt.underline
          if (runFmt.color) run.color = runFmt.color
        } else {

          run.bold = r.bold
          run.italic = r.italic
          run.underline = r.underline
          run.fontFamily = r.fontFamily
          run.fontSize = pxToPt(r.fontSizePx)
          run.color = r.color
        }
        runs.push(run)
      }
    }

    if (runs.length === 0) runs.push({ text: '' })

    return {
      runs,
      ...(effectiveAlign ? { align: effectiveAlign } : {}),
    }
  })
}
