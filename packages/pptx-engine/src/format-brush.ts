import type { Fill, Stroke, TextElement } from './types'

export interface ShapeFormat {
  fill?: Fill
  stroke?: Stroke

  adjust?: Record<string, number>
}

export interface TextRunFormat {
  fontFamily?: string
  fontSize?: number
  bold?: boolean
  italic?: boolean
  underline?: boolean
  color?: string
}

export interface ParagraphFormat {
  align?: 'left' | 'center' | 'right' | 'justify'
}

export interface CopiedFormat {

  sourceType: 'text' | 'shape' | 'picture'
  shape?: ShapeFormat
  run?: TextRunFormat
  paragraph?: ParagraphFormat
}

export function extractFormat(el: TextElement): CopiedFormat {
  const shape: ShapeFormat = {}
  if (el.fill) shape.fill = el.fill
  if (el.stroke) shape.stroke = el.stroke
  if (el.adjust && Object.keys(el.adjust).length > 0) shape.adjust = el.adjust

  const run: TextRunFormat = {}
  const para: ParagraphFormat = {}

  const firstPara = el.text?.paragraphs?.[0]
  if (firstPara) {
    if (firstPara.align) para.align = firstPara.align
    const firstRun = firstPara.runs?.[0]
    if (firstRun) {
      if (firstRun.fontFamily != null) run.fontFamily = firstRun.fontFamily
      if (firstRun.fontSize != null) run.fontSize = firstRun.fontSize
      if (firstRun.bold != null) run.bold = firstRun.bold
      if (firstRun.italic != null) run.italic = firstRun.italic
      if (firstRun.underline != null) run.underline = firstRun.underline
      if (firstRun.color != null) run.color = firstRun.color
    }
  }

  return {
    sourceType: el.type as 'text' | 'shape',
    shape: Object.keys(shape).length > 0 ? shape : undefined,
    run: Object.keys(run).length > 0 ? run : undefined,
    paragraph: Object.keys(para).length > 0 ? para : undefined,
  }
}

export interface FormatPatchResult {

  fill?: Fill

  stroke?: Fill extends Fill ? Stroke | null : Stroke | null

  runFormat?: TextRunFormat

  align?: 'left' | 'center' | 'right' | 'justify'
}

export function applyFormat(
  fmt: CopiedFormat,
  targetType: 'text' | 'shape' | 'picture',
): FormatPatchResult {
  const result: FormatPatchResult = {}

  if (targetType === 'picture') {

    if (fmt.shape?.stroke !== undefined) result.stroke = fmt.shape.stroke
    return result
  }

  if (fmt.shape?.fill !== undefined) result.fill = fmt.shape.fill
  if (fmt.shape?.stroke !== undefined) result.stroke = fmt.shape.stroke
  if (fmt.run && Object.keys(fmt.run).length > 0) result.runFormat = fmt.run
  if (fmt.paragraph?.align) result.align = fmt.paragraph.align

  return result
}
