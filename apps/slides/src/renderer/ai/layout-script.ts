import type { EditParagraph } from '../../shared/ipc'
import { FONT_SIZE_PT_MIN, FONT_SIZE_PT_MAX } from '@neuprose/pptx-ops/font-size'
import { interpretLayoutScript } from './layout-script-interpreter'
import { boundedJsonStringify, truncateString } from './bounded-json'

const LOG_MAX_TOTAL_CHARS = 20_000
const LOG_MAX_ENTRY_CHARS = 4_000

export interface LayoutScriptElement {
  id: string
  type: string

  text: string
  x: number
  y: number
  w: number
  h: number
  rotation: number

  fontSizePt?: number

  fill?: string

  textColor?: string

  strokeColor?: string

  inGroup?: boolean

  groupId?: string

  locked?: boolean
}

export interface LayoutOp {
  id: string
  x: number
  y: number
  w: number
  h: number
  rotation: number

  groupId?: string
}

export interface SlideStylePatch {
  fontSize?: number
  color?: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  fontFamily?: string
  align?: 'left' | 'center' | 'right'
}

export type SlideEditOp = (
  | { kind: 'text'; id: string; paragraphs: EditParagraph[] }
  | { kind: 'style'; id: string; style: SlideStylePatch }
  | { kind: 'fill'; id: string; fill: string }
  | { kind: 'stroke'; id: string; stroke: { color: string; widthPt: number } | null }
) & {

  groupId?: string
}

export interface LayoutScriptResult {

  ops: LayoutOp[]

  edits: SlideEditOp[]

  returned?: string

  logs: string[]
  error?: string
}

function normalizeHex(v: unknown): string | null {
  if (typeof v !== 'string') return null
  const s = v.trim()
  if (!/^#?[0-9a-fA-F]{6}$/.test(s)) return null
  return s.startsWith('#') ? s : `#${s}`
}

export function runLayoutScript(
  code: string,
  elements: LayoutScriptElement[],
  canvas: { w: number; h: number },
): LayoutScriptResult {
  const logs: string[] = []

  const byId = new Map(elements.map((e) => [e.id, e]))

  const pending = new Map<string, LayoutOp>()

  const edits: SlideEditOp[] = []

  const guard = (fn: string, id: unknown): LayoutScriptElement => {
    const key = String(id)
    const el = byId.get(key)
    if (!el) throw new Error(`${fn}: element "${key}" does not exist (see the ids in els)`)
    if (el.inGroup && !el.groupId)
      throw new Error(
        `${fn}: "${key}" is nested inside a sub-group (read-only); ungroup the outer group first (apply_ops ungroupElement), or operate on the sub-group as a whole`,
      )
    if (el.locked)
      throw new Error(`${fn}: "${key}" is a layout decoration element, read-only and unmodifiable`)
    return el
  }

  const reqNum = (ctx: string, name: string, v: unknown): number => {
    const n = Number(v)
    if (!Number.isFinite(n)) throw new Error(`${ctx}: ${name} is not a valid number`)
    return n
  }

  const setBox = (id: unknown, patch: unknown) => {
    const key = String(id)
    const el = guard('setBox', id)
    const p = (patch ?? {}) as Record<string, unknown>
    const cur = pending.get(key) ?? {
      id: key,
      x: el.x,
      y: el.y,
      w: el.w,
      h: el.h,
      rotation: el.rotation,
    }
    const num = (v: unknown, name: string, fallback: number): number => {
      if (v === undefined) return fallback
      const n = Number(v)
      if (!Number.isFinite(n)) throw new Error(`setBox("${key}"): ${name} is not a valid number`)
      return n
    }
    const next: LayoutOp = {
      id: key,
      x: num(p.x, 'x', cur.x),
      y: num(p.y, 'y', cur.y),
      w: num(p.w, 'w', cur.w),
      h: num(p.h, 'h', cur.h),
      rotation: num(p.rotation, 'rotation', cur.rotation),
      ...(el.groupId ? { groupId: el.groupId } : {}),
    }
    if (next.w < 1 || next.h < 1) throw new Error(`setBox("${key}"): w/h must be ≥ 1px`)
    pending.set(key, next)
  }

  const moveBy = (id: unknown, dx: unknown, dy: unknown) => {
    const key = String(id)
    const el = guard('moveBy', id)
    const base = pending.get(key) ?? el
    setBox(id, {
      x: base.x + reqNum(`moveBy("${key}")`, 'dx', dx),
      y: base.y + reqNum(`moveBy("${key}")`, 'dy', dy),
    })
  }

  const resizeBy = (id: unknown, dw: unknown, dh: unknown) => {
    const key = String(id)
    const el = guard('resizeBy', id)
    const base = pending.get(key) ?? el
    setBox(id, {
      w: Math.max(1, base.w + reqNum(`resizeBy("${key}")`, 'dw', dw)),
      h: Math.max(1, base.h + reqNum(`resizeBy("${key}")`, 'dh', dh)),
    })
  }

  const normalizeParagraphs = (ctx: string, v: unknown): EditParagraph[] => {
    if (typeof v === 'string') {
      return v.split('\n').map((line) => ({ runs: [{ text: line }] }))
    }
    if (!Array.isArray(v) || v.length === 0) {
      throw new Error(`${ctx}: the argument must be a string or a non-empty paragraph array`)
    }
    return v.map((item, i) => {
      if (typeof item === 'string') return { runs: [{ text: item }] }
      const p = (item ?? {}) as Record<string, unknown>

      if (Array.isArray(p.runs)) return item as EditParagraph
      if (typeof p.text !== 'string')
        throw new Error(`${ctx}: paragraph ${i + 1} is missing a text string`)
      const fontSize =
        p.fontSize === undefined
          ? undefined
          : reqNum(ctx, `paragraph ${i + 1} fontSize`, p.fontSize)
      return {
        runs: [
          {
            text: p.text,
            ...(p.bold ? { bold: true } : {}),
            ...(p.italic ? { italic: true } : {}),
            ...(p.underline ? { underline: true } : {}),
            ...(fontSize !== undefined ? { fontSize } : {}),
            ...(typeof p.fontFamily === 'string' && p.fontFamily
              ? { fontFamily: p.fontFamily }
              : {}),
            ...(typeof p.color === 'string' && p.color
              ? { color: normalizeHex(p.color) ?? p.color }
              : {}),
          },
        ],
        ...(p.align === 'left' || p.align === 'center' || p.align === 'right'
          ? { align: p.align }
          : {}),
      }
    })
  }

  const setText = (id: unknown, textOrParagraphs: unknown) => {
    const key = String(id)
    const el = guard('setText', id)
    edits.push({
      kind: 'text',
      id: key,
      paragraphs: normalizeParagraphs(`setText("${key}")`, textOrParagraphs),
      ...(el.groupId ? { groupId: el.groupId } : {}),
    })
  }

  const setStyle = (id: unknown, patch: unknown) => {
    const key = String(id)
    const el = guard('setStyle', id)
    const p = (patch ?? {}) as Record<string, unknown>
    const style: SlideStylePatch = {}
    if (p.fontSize !== undefined) {
      const n = reqNum(`setStyle("${key}")`, 'fontSize', p.fontSize)
      if (n < FONT_SIZE_PT_MIN || n > FONT_SIZE_PT_MAX) {
        throw new Error(
          `setStyle("${key}"): fontSize must be ${FONT_SIZE_PT_MIN}..${FONT_SIZE_PT_MAX} (points)`,
        )
      }
      style.fontSize = n
    }
    if (p.color !== undefined) {
      const hex = normalizeHex(p.color)
      if (!hex) throw new Error(`setStyle("${key}"): color must be #RRGGBB`)
      style.color = hex
    }
    if (p.bold !== undefined) style.bold = Boolean(p.bold)
    if (p.italic !== undefined) style.italic = Boolean(p.italic)
    if (p.underline !== undefined) style.underline = Boolean(p.underline)
    if (p.fontFamily !== undefined) {
      if (typeof p.fontFamily !== 'string' || !p.fontFamily)
        throw new Error(`setStyle("${key}"): fontFamily must be a non-empty string`)
      style.fontFamily = p.fontFamily
    }
    if (p.align !== undefined) {
      if (p.align !== 'left' && p.align !== 'center' && p.align !== 'right') {
        throw new Error(`setStyle("${key}"): align must be one of left/center/right`)
      }
      style.align = p.align
    }
    if (Object.keys(style).length === 0) {
      throw new Error(
        `setStyle("${key}"): pass at least one style field (fontSize/color/bold/italic/underline/fontFamily/align)`,
      )
    }
    edits.push({ kind: 'style', id: key, style, ...(el.groupId ? { groupId: el.groupId } : {}) })
  }

  const setFill = (id: unknown, fill: unknown) => {
    const key = String(id)
    const el = guard('setFill', id)
    const grp = el.groupId ? { groupId: el.groupId } : {}
    if (fill === 'none') {
      edits.push({ kind: 'fill', id: key, fill: 'none', ...grp })
      return
    }
    const hex = normalizeHex(fill)
    if (!hex) throw new Error(`setFill("${key}"): fill must be #RRGGBB or 'none'`)
    edits.push({ kind: 'fill', id: key, fill: hex, ...grp })
  }

  const setStroke = (id: unknown, stroke: unknown) => {
    const key = String(id)
    const el = guard('setStroke', id)
    const grp = el.groupId ? { groupId: el.groupId } : {}
    if (stroke === null || stroke === undefined) {
      edits.push({ kind: 'stroke', id: key, stroke: null, ...grp })
      return
    }
    const p = stroke as Record<string, unknown>
    const hex = p.color === undefined ? '#000000' : normalizeHex(p.color)
    if (!hex) throw new Error(`setStroke("${key}"): color must be #RRGGBB`)
    const widthPt =
      p.widthPt === undefined ? 1 : reqNum(`setStroke("${key}")`, 'widthPt', p.widthPt)
    if (widthPt <= 0) throw new Error(`setStroke("${key}"): widthPt must be > 0`)
    edits.push({ kind: 'stroke', id: key, stroke: { color: hex, widthPt }, ...grp })
  }

  let logChars = 0
  const log = (...args: unknown[]) => {
    if (logs.length >= 50 || logChars >= LOG_MAX_TOTAL_CHARS) return
    const entry = args
      .map((a) =>
        typeof a === 'string'
          ? truncateString(a, LOG_MAX_ENTRY_CHARS)
          : (boundedJsonStringify(a, LOG_MAX_ENTRY_CHARS) ?? ''),
      )
      .join(' ')
    logs.push(entry)
    logChars += entry.length
  }

  let returned: unknown
  try {
    returned = interpretLayoutScript(code, {
      els: elements,
      canvas,
      setBox,
      moveBy,
      resizeBy,
      setText,
      setStyle,
      setFill,
      setStroke,
      log,
    })
  } catch (err) {

    const msg = err instanceof Error ? err.message : String(err)
    return { ops: [], edits: [], logs, error: truncateString(msg, LOG_MAX_ENTRY_CHARS) }
  }

  let returnedStr: string | undefined
  if (returned !== undefined) {
    try {
      returnedStr =
        typeof returned === 'string'
          ? truncateString(returned, LOG_MAX_ENTRY_CHARS)
          : (boundedJsonStringify(returned, LOG_MAX_ENTRY_CHARS) ?? '')
    } catch {
      returnedStr = String(returned)
    }
  }
  return {
    ops: [...pending.values()],
    edits,
    logs,
    ...(returnedStr !== undefined ? { returned: returnedStr } : {}),
  }
}
