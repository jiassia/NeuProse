import type { ParaAlign, ParaFormat } from '../../docx-engine/src/index'
import { hwpToTwips } from './units'
import {
  attr,
  descendants,
  elements,
  firstChild,
  firstDescendant,
  intAttr,
  unwrapSwitch,
  type XNode,
} from './xml'

export interface CharShape {
  sizeHalfPoints?: number

  color?: string
  shading?: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strike?: boolean
  vertAlign?: 'superscript' | 'subscript'

  fontHangul?: string

  fontLatin?: string

  scalePct?: number

  spacingPct?: number
}

export interface BorderSide {

  val: string

  sz: number
  color: string
}

export interface BorderFill {
  left: BorderSide | null
  right: BorderSide | null
  top: BorderSide | null
  bottom: BorderSide | null

  fill?: string
}

export interface ParaShape {
  format: ParaFormat

  eastAsian?: { autoSpaceDE: boolean; autoSpaceDN: boolean; wordWrap: boolean }

  linePercent?: number
  numbering?: 'outline' | 'number' | 'bullet'
  level?: number

  headingIdRef?: string
}

export interface HeaderTables {
  charShape(id: string | undefined): CharShape
  paraShape(id: string | undefined): ParaShape
  borderFill(id: string | undefined): BorderFill | null
}

const ALIGN: Record<string, ParaAlign> = {
  LEFT: 'left',
  RIGHT: 'right',
  CENTER: 'center',
  JUSTIFY: 'justify',
  DISTRIBUTE: 'distribute',
  DISTRIBUTE_SPACE: 'distribute',
}

const BORDER_VAL: Record<string, string> = {
  SOLID: 'single',
  DASH: 'dashed',
  DOT: 'dotted',
  DASH_DOT: 'dotDash',
  DASH_DOT_DOT: 'dotDotDash',
  LONG_DASH: 'dashed',
  CIRCLE: 'dotted',
  DOUBLE_SLIM: 'double',
  SLIM_THICK: 'thinThickSmallGap',
  THICK_SLIM: 'thickThinSmallGap',
  SLIM_THICK_SLIM: 'thinThickThinSmallGap',
  WAVE: 'wave',
  DOUBLE_WAVE: 'doubleWave',
  THICK_3D: 'threeDEmboss',
  THICK_3D_REVERS: 'threeDEngrave',
  '3D': 'threeDEmboss',
  '3D_REVERS': 'threeDEngrave',
}

function hexColor(value: string | undefined): string | undefined {
  if (!value || value === 'none') return undefined
  const match = /^#?([0-9a-f]{6})([0-9a-f]{2})?$/i.exec(value)
  if (!match) return undefined

  if (match[2]) return (match[1].slice(2) + match[2]).toUpperCase()
  return match[1].toUpperCase()
}

function widthToEighths(width: string | undefined): number {
  const mm = Number.parseFloat(width ?? '0.1')
  if (!Number.isFinite(mm) || mm <= 0) return 4

  return Math.min(96, Math.max(2, Math.round(((mm * 72) / 25.4) * 8)))
}

function borderSide(node: XNode | null): BorderSide | null {
  if (!node) return null
  const type = attr(node, 'type') ?? 'NONE'
  if (type === 'NONE') return null
  const val = BORDER_VAL[type] ?? 'single'
  const total = widthToEighths(attr(node, 'width'))
  return {
    val,

    sz: COMPOUND.has(val) ? Math.max(2, Math.round(total / 3)) : total,
    color: hexColor(attr(node, 'color')) ?? '000000',
  }
}

export const COMPOUND = new Set([
  'double',
  'thinThickSmallGap',
  'thickThinSmallGap',
  'thinThickThinSmallGap',
])

function slotValue(node: XNode | null, slot: 'hangul' | 'latin'): string | undefined {
  return attr(node, slot)
}

export function readHeader(root: XNode[]): HeaderTables {

  const fonts = new Map<string, Map<string, string>>()
  for (const face of descendants(root, 'hh:fontface')) {
    const lang = attr(face, 'lang') ?? ''
    const byId = new Map<string, string>()
    for (const font of elements(face)) {
      if (font.name !== 'hh:font') continue
      const id = attr(font.node, 'id')
      const name = attr(font.node, 'face')
      if (id !== undefined && name) byId.set(id, name)
    }
    fonts.set(lang, byId)
  }
  const fontOf = (lang: string, id: string | undefined): string | undefined =>
    id === undefined ? undefined : fonts.get(lang)?.get(id)

  const chars = new Map<string, CharShape>()
  for (const node of descendants(root, 'hh:charPr')) {
    const id = attr(node, 'id')
    if (id === undefined) continue
    const shape: CharShape = {}
    const height = intAttr(node, 'height', 0)
    if (height > 0) shape.sizeHalfPoints = Math.max(2, Math.round(height / 50))
    const color = hexColor(attr(node, 'textColor'))
    if (color && color !== '000000') shape.color = color
    const shade = hexColor(attr(node, 'shadeColor'))
    if (shade && shade !== 'FFFFFF') shape.shading = shade
    const fontRef = firstChild(node, 'hh:fontRef')
    shape.fontHangul = fontOf('HANGUL', slotValue(fontRef, 'hangul'))
    shape.fontLatin = fontOf('LATIN', slotValue(fontRef, 'latin'))
    const ratio = Number(slotValue(firstChild(node, 'hh:ratio'), 'hangul'))
    if (Number.isFinite(ratio) && ratio > 0 && ratio !== 100) shape.scalePct = ratio
    const spacing = Number(slotValue(firstChild(node, 'hh:spacing'), 'hangul'))
    if (Number.isFinite(spacing) && spacing !== 0) shape.spacingPct = spacing
    for (const child of elements(node)) {
      switch (child.name) {
        case 'hh:bold':
          shape.bold = true
          break
        case 'hh:italic':
          shape.italic = true
          break
        case 'hh:underline': {
          const type = attr(child.node, 'type') ?? 'NONE'
          if (type !== 'NONE') shape.underline = true
          break
        }
        case 'hh:strikeout': {

          const shapeName = attr(child.node, 'shape') ?? 'NONE'
          if (shapeName !== 'NONE' && shapeName !== '3D') shape.strike = true
          break
        }
        case 'hh:supscript':
          shape.vertAlign = 'superscript'
          break
        case 'hh:subscript':
          shape.vertAlign = 'subscript'
          break
      }
    }
    chars.set(id, shape)
  }

  const paras = new Map<string, ParaShape>()
  for (const node of descendants(root, 'hh:paraPr')) {
    const id = attr(node, 'id')
    if (id === undefined) continue
    const format: ParaFormat = {}
    const content = unwrapSwitch(node)
    const find = (name: string): XNode | null =>
      content.find((child) => Object.prototype.hasOwnProperty.call(child, name)) ?? null
    const align = ALIGN[attr(find('hh:align'), 'horizontal') ?? '']
    if (align) format.align = align
    const margin = find('hh:margin')
    if (margin) {
      const value = (name: string): number | undefined => {
        const child = firstChild(margin, name)
        if (!child) return undefined
        const unit = attr(child, 'unit') ?? 'HWPUNIT'
        if (unit !== 'HWPUNIT') return undefined
        return hwpToTwips(intAttr(child, 'value', 0))
      }
      const left = value('hc:left')
      const right = value('hc:right')
      const first = value('hc:intent')
      const before = value('hc:prev')
      const after = value('hc:next')
      if (left) format.indentLeft = left
      if (right) format.indentRight = right
      if (first) format.indentFirstLine = first

      if (first && first < 0) format.indentLeft = (left ?? 0) - first
      format.spaceBefore = Math.max(0, before ?? 0)
      format.spaceAfter = Math.max(0, after ?? 0)
    }
    const line = find('hh:lineSpacing')
    if (line) {

      const type = attr(line, 'type') ?? 'PERCENT'
      const value = intAttr(line, 'value', 160)
      if (type === 'FIXED' && value > 0) {
        format.lineRule = 'exact'
        format.lineRawTwips = hwpToTwips(value)
      } else if (type === 'AT_LEAST' && value > 0) {
        format.lineRule = 'atLeast'
        format.lineRawTwips = hwpToTwips(value)
      }
    }
    const brk = find('hh:breakSetting')
    if (attr(brk, 'pageBreakBefore') === '1') format.pageBreakBefore = true
    if (attr(brk, 'keepWithNext') === '1') format.keepNext = true
    if (attr(brk, 'keepLines') === '1') format.keepLines = true
    const shape: ParaShape = { format }

    const auto = find('hh:autoSpacing')
    shape.eastAsian = {
      autoSpaceDE: attr(auto, 'eAsianEng') === '1',
      autoSpaceDN: attr(auto, 'eAsianNum') === '1',
      wordWrap: attr(brk, 'breakNonLatinWord') === 'BREAK_WORD',
    }
    if (line && (attr(line, 'type') ?? 'PERCENT') === 'PERCENT') {
      const percent = intAttr(line, 'value', 160)
      if (percent > 0) shape.linePercent = percent
    }
    const heading = find('hh:heading')
    const headingType = attr(heading, 'type')
    if (headingType === 'OUTLINE') shape.numbering = 'outline'
    else if (headingType === 'NUMBER') shape.numbering = 'number'
    else if (headingType === 'BULLET') shape.numbering = 'bullet'
    if (shape.numbering) {
      shape.level = intAttr(heading, 'level', 0)
      shape.headingIdRef = attr(heading, 'idRef')
    }
    paras.set(id, shape)
  }

  const fills = new Map<string, BorderFill>()
  for (const node of descendants(root, 'hh:borderFill')) {
    const id = attr(node, 'id')
    if (id === undefined) continue
    const brush = firstDescendant(node, 'hc:winBrush')
    fills.set(id, {
      left: borderSide(firstChild(node, 'hh:leftBorder')),
      right: borderSide(firstChild(node, 'hh:rightBorder')),
      top: borderSide(firstChild(node, 'hh:topBorder')),
      bottom: borderSide(firstChild(node, 'hh:bottomBorder')),
      fill: hexColor(attr(brush, 'faceColor')),
    })
  }

  return {
    charShape: (id) => (id !== undefined ? chars.get(id) : undefined) ?? {},
    paraShape: (id) => (id !== undefined ? paras.get(id) : undefined) ?? { format: {} },
    borderFill: (id) => (id !== undefined ? fills.get(id) : undefined) ?? null,
  }
}
