import { checkPlaceholders, placeholderSource, REDACT_MARK } from './redact'
import type { Editor } from '@tiptap/core'
import type { Node as PmDocNode, Schema } from '@tiptap/pm/model'
import type { Transaction } from '@tiptap/pm/state'
import { generateTocFieldXml, type TabStop, type TocEntry } from '@neuprose/docx-engine'
import { isEastAsianFontName } from '../font-list'
import { t } from '../i18n/locale'
import { blockRangePositions, isTrackedDeleted, liveText } from './doc-utils'
import { tabSpecsToStops, validateTabs, type TabSpec } from './tab-stops'
import { styleOpDefs, type AiStyleAccess } from './style-ops'
import { fieldOpDefs } from './field-ops'
import { tableOpDefs } from './table-ops'

export interface Target {

  nodeType?: 'docHeading' | 'docParagraph' | 'docListItem' | 'image' | 'table'

  headingLevel?: number

  containsText?: string
  matchCase?: boolean

  blockIndexes?: number[]

  scope?: 'selection' | 'document'

  range?: { from: number; to: number }
}

export interface FontFields {
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strike?: boolean
  color?: string | null
  highlight?: string | null

  fontSize?: number | null
  fontFamily?: string | null
  baseline?: 'superscript' | 'subscript' | 'none' | null
  link?: { url: string } | null
}

export interface ParagraphFields {
  align?: 'left' | 'center' | 'right' | 'justify' | null
  lineSpacing?: number | null
  indentLeft?: number | null
  indentRight?: number | null

  indentFirstLine?: number | null
  spaceBefore?: number | null
  spaceAfter?: number | null
  pageBreakBefore?: boolean
  shadingFill?: string | null

  borders?: string | null

  tabs?: TabSpec[] | null
}

export interface Op {
  op: string
  target?: Target
  [key: string]: unknown
}

export interface OpContext {

  numIds?: { bullet: string | null; ordered: string | null } | null

  track?: { author: string } | null

  selection?: { startIndex: number; endIndex: number; from?: number; to?: number } | null

  source?: 'ai' | 'ui'

  markAi?: boolean

  dryRun?: boolean

  // 仅模拟执行全量校验与事务构建，不实际派发事务（用于 authority prepare 阶段）
  dryRunApply?: boolean

  // 当前文档权威版本号，用于定位失败报错附带诊断线索
  revision?: string

  styles?: AiStyleAccess
}

const wantsAiMark = (ctx: OpContext): boolean => ctx.markAi ?? ctx.source !== 'ui'

export interface OpResult {
  op: string
  matched: number
  changed: number
  skippedProtected: number

  skippedDeleted?: number
  detail?: string
}

export interface ExecuteOutcome {
  ok: boolean
  results: OpResult[]
  summary: string
  error?: string

  plan?: string[]
}

export interface SelRange {
  from: number
  to: number
}

export interface RunEnv {
  tr: Transaction
  schema: Schema
  sel: SelRange
  ctx: OpContext
  editor: Editor
}

export interface OpDef {
  name: string

  signature: string

  keys: readonly string[]

  target: 'required' | 'optional' | 'none'

  hidden?: boolean
  validate(op: Op, where: string): string | null
  apply(op: Op, env: RunEnv): OpResult
}

const REGISTRY = new Map<string, OpDef>()

function register(def: OpDef): void {
  REGISTRY.set(def.name, def)
}

const callable = () => [...REGISTRY.values()].filter((d) => !d.hidden)

export function opNames(): string[] {
  return callable().map((d) => d.name)
}

export function opSignatures(): string[] {
  return callable().map((d) => d.signature)
}

export function opCatalog(): Pick<OpDef, 'name' | 'signature' | 'keys' | 'target'>[] {
  return callable().map((d) => ({
    name: d.name,
    signature: d.signature,
    keys: d.keys,
    target: d.target,
  }))
}

const NODE_TYPES = ['docHeading', 'docParagraph', 'docListItem', 'image', 'table'] as const
const BASELINES = ['superscript', 'subscript', 'none'] as const
const ALIGNS = ['left', 'center', 'right', 'justify'] as const
const FONT_KEYS = [
  'bold',
  'italic',
  'underline',
  'strike',
  'color',
  'highlight',
  'fontSize',
  'fontFamily',
  'baseline',
  'link',
] as const
const PARA_KEYS = [
  'align',
  'lineSpacing',
  'indentLeft',
  'indentRight',
  'indentFirstLine',
  'spaceBefore',
  'spaceAfter',
  'pageBreakBefore',
  'shadingFill',
  'borders',
  'tabs',
] as const
const IMAGE_KEYS = ['widthPx', 'heightPx', 'align'] as const

function validateTarget(target: unknown, where: string): string | null {
  if (!target || typeof target !== 'object') return `${where}: missing target`
  const tg = target as Target
  if (tg.nodeType !== undefined && !NODE_TYPES.includes(tg.nodeType)) {
    return `${where}: unknown nodeType "${String(tg.nodeType)}"`
  }
  if (
    tg.headingLevel !== undefined &&
    (!Number.isInteger(tg.headingLevel) || tg.headingLevel < 1 || tg.headingLevel > 6)
  ) {
    return `${where}: headingLevel must be an integer between 1 and 6`
  }
  if (
    tg.blockIndexes !== undefined &&
    (!Array.isArray(tg.blockIndexes) || tg.blockIndexes.some((i) => !Number.isInteger(i) || i < 0))
  ) {
    return `${where}: blockIndexes must be an array of non-negative integers`
  }
  if (tg.range !== undefined) {
    const r = tg.range as { from?: unknown; to?: unknown } | null
    if (!r || typeof r.from !== 'number' || typeof r.to !== 'number' || r.from > r.to) {
      return `${where}: range must be { from, to } positions with from ≤ to`
    }
  }
  const hasCondition =
    tg.nodeType !== undefined ||
    tg.headingLevel !== undefined ||
    typeof tg.containsText === 'string' ||
    (Array.isArray(tg.blockIndexes) && tg.blockIndexes.length > 0) ||
    tg.scope === 'selection' ||
    tg.scope === 'document' ||
    tg.range !== undefined
  if (!hasCondition)
    return `${where}: target requires at least one condition (use {"scope":"document"} for the whole document)`
  return null
}

const isEmptyTarget = (v: unknown): boolean =>
  !!v && typeof v === 'object' && !Array.isArray(v) && Object.keys(v).length === 0

function validateShape(op: Op, def: OpDef, where: string): string | null {
  if (def.target === 'none' && op.target !== undefined) {
    return `${where}: does not take a target`
  }
  if (def.target === 'optional' && isEmptyTarget(op.target)) delete op.target
  if (def.target === 'required' || op.target !== undefined) {
    const error = validateTarget(op.target, where)
    if (error) return error
  }
  const unknown = Object.keys(op).filter(
    (k) => k !== 'op' && k !== 'target' && !def.keys.includes(k),
  )
  if (unknown.length > 0) {
    return `${where}: unknown field(s) ${unknown.join(', ')}; allowed: ${def.keys.join(', ')}`
  }
  return null
}

const present = (op: Op, keys: readonly string[]): string[] =>
  keys.filter((k) => op[k] !== undefined)

const HEX = /^#?([0-9a-f]{6})$/i

function normalizeHex(value: unknown, where: string, field: string): string | null {
  if (value === null) return null
  const m = typeof value === 'string' ? HEX.exec(value.trim()) : null
  if (!m)
    throw new Error(
      `${where}: ${field} must be a 6-digit hex color like "#1A73E8" (or null to clear)`,
    )
  return m[1].toUpperCase()
}

function checkHex(value: unknown, where: string, field: string): string | null {
  try {
    normalizeHex(value, where, field)
    return null
  } catch (e) {
    return e instanceof Error ? e.message : String(e)
  }
}

const isNumberOrNull = (v: unknown) => v === null || (typeof v === 'number' && Number.isFinite(v))

const isPositiveOrNull = (v: unknown) =>
  v === null || (typeof v === 'number' && Number.isFinite(v) && v > 0)

export const MIN_FONT_SIZE_PT = 1
export const MAX_FONT_SIZE_PT = 1638
const isFontSizeOrNull = (v: unknown) =>
  v === null ||
  (typeof v === 'number' && Number.isFinite(v) && v >= MIN_FONT_SIZE_PT && v <= MAX_FONT_SIZE_PT)
const isStringOrNull = (v: unknown) => v === null || typeof v === 'string'

function validateFontFields(op: Op, where: string): string | null {
  for (const k of ['bold', 'italic', 'underline', 'strike'] as const) {
    if (op[k] !== undefined && typeof op[k] !== 'boolean') return `${where}: ${k} must be a boolean`
  }
  if (op.color !== undefined) {
    const error = checkHex(op.color, where, 'color')
    if (error) return error
  }
  if (op.highlight !== undefined && !isStringOrNull(op.highlight)) {
    return `${where}: highlight must be a color name / hex string or null`
  }
  if (op.fontSize !== undefined && !isFontSizeOrNull(op.fontSize)) {
    return `${where}: fontSize must be ${MIN_FONT_SIZE_PT}-${MAX_FONT_SIZE_PT}pt (or null to clear)`
  }
  if (op.fontFamily !== undefined && !isStringOrNull(op.fontFamily)) {
    return `${where}: fontFamily must be a string or null`
  }
  if (
    op.baseline !== undefined &&
    op.baseline !== null &&
    !(BASELINES as readonly string[]).includes(String(op.baseline))
  ) {
    return `${where}: baseline must be superscript / subscript / none (or null)`
  }
  if (op.link !== undefined && op.link !== null) {
    const link = op.link as { url?: unknown }
    if (!link || typeof link !== 'object' || typeof link.url !== 'string') {
      return `${where}: link must be { url } or null`
    }
  }
  if (present(op, FONT_KEYS).length === 0) {
    return `${where}: give at least one font field (${FONT_KEYS.join(', ')})`
  }
  return null
}

function validateParagraphFields(op: Op, where: string): string | null {
  if (
    op.align !== undefined &&
    op.align !== null &&
    !(ALIGNS as readonly string[]).includes(String(op.align))
  ) {
    return `${where}: align must be left / center / right / justify (or null)`
  }
  for (const k of [
    'lineSpacing',
    'indentLeft',
    'indentRight',
    'indentFirstLine',
    'spaceBefore',
    'spaceAfter',
  ] as const) {
    if (op[k] !== undefined && !isNumberOrNull(op[k]))
      return `${where}: ${k} must be a number or null`
  }
  if (op.pageBreakBefore !== undefined && typeof op.pageBreakBefore !== 'boolean') {
    return `${where}: pageBreakBefore must be a boolean`
  }
  if (op.shadingFill !== undefined) {
    const error = checkHex(op.shadingFill, where, 'shadingFill')
    if (error) return error
  }
  if (op.borders !== undefined && op.borders !== null) {
    if (typeof op.borders !== 'string' || !/^[tblr]*$/.test(op.borders)) {
      return `${where}: borders must be a subset of "tblr" (or null)`
    }
  }
  if (op.tabs !== undefined) {
    const error = validateTabs(op.tabs, where)
    if (error) return error
  }
  if (present(op, PARA_KEYS).length === 0) {
    return `${where}: give at least one paragraph field (${PARA_KEYS.join(', ')})`
  }
  return null
}

function mergeTabStopsAttr(existing: unknown, direct: TabStop[]): string {
  let displayOnly: TabStop[] = []
  if (typeof existing === 'string') {
    try {
      const parsed: unknown = JSON.parse(existing)
      if (Array.isArray(parsed))
        displayOnly = (parsed as TabStop[]).filter((s) => s.inherited || s.rel)
    } catch {

    }
  }
  const taken = new Set(direct.map((s) => s.pos))
  const kept = displayOnly.filter((s) => !taken.has(s.pos))
  return JSON.stringify([...direct, ...kept].sort((a, b) => a.pos - b.pos))
}

function validateAfterBlockIndex(op: Op, where: string): string | null {
  if (!Number.isInteger(op.afterBlockIndex) || Number(op.afterBlockIndex) < -1) {
    return `${where}: afterBlockIndex must be an integer ≥ -1 (-1 = start of document)`
  }
  return null
}

export interface TopBlock {
  index: number
  pos: number
  node: PmDocNode

  clip?: SelRange
}

function topLevelBlocks(doc: PmDocNode): TopBlock[] {
  const out: TopBlock[] = []
  let index = 0
  doc.forEach((node, offset) => {
    out.push({ index, pos: offset, node })
    index++
  })
  return out
}

function blockText(node: PmDocNode): string {
  if (node.type.name === 'docProtected') {
    return [node.attrs.label, node.attrs.previewText].filter(Boolean).join(' ')
  }

  return liveText(node)
}

function matchTarget(doc: PmDocNode, target: Target, sel: SelRange): TopBlock[] {
  return topLevelBlocks(doc).filter((b) => {
    if (target.blockIndexes && !target.blockIndexes.includes(b.index)) return false
    if (target.nodeType === 'image') {
      if (b.node.type.name !== 'docProtected' || b.node.attrs.blockType !== 'image') return false
    } else if (target.nodeType === 'table') {
      if (b.node.type.name !== 'docTable') return false
    } else if (target.nodeType && b.node.type.name !== target.nodeType) {
      return false
    }
    if (target.headingLevel !== undefined) {
      if (b.node.type.name !== 'docHeading') return false
      if (Number(b.node.attrs.level) !== target.headingLevel) return false
    }
    if (target.containsText) {
      const text = blockText(b.node)
      const hit =
        target.matchCase === false
          ? text.toLowerCase().includes(target.containsText.toLowerCase())
          : text.includes(target.containsText)
      if (!hit) return false
    }
    const scoped = scopedRange(target, sel)
    if (scoped) {
      const from = b.pos
      const to = b.pos + b.node.nodeSize
      const overlaps = to > scoped.from && from < scoped.to
      const caretInside = scoped.from === scoped.to && scoped.from >= from && scoped.from <= to
      if (!overlaps && !caretInside) return false
      if (overlaps && scoped.from < scoped.to && b.node.isTextblock) {
        const contentFrom = from + 1
        const contentTo = contentFrom + b.node.content.size
        const clipFrom = Math.max(scoped.from, contentFrom)
        const clipTo = Math.min(scoped.to, contentTo)
        if (clipFrom > contentFrom || clipTo < contentTo) b.clip = { from: clipFrom, to: clipTo }
      }
    }
    return true
  })
}

function scopedRange(target: Target, sel: SelRange): SelRange | null {
  if (target.range) return target.range
  return target.scope === 'selection' ? sel : null
}

const PARAGRAPH_TYPES = new Set(['docParagraph', 'docHeading', 'docListItem'])

interface ParagraphHit {
  node: PmDocNode
  pos: number
}

function paragraphsIn(b: TopBlock, scoped: SelRange | null): ParagraphHit[] {
  if (b.node.type.name === 'docProtected') return []
  if (b.node.isTextblock) return [{ node: b.node, pos: b.pos }]
  const hits: ParagraphHit[] = []
  b.node.descendants((node, offset) => {
    if (!PARAGRAPH_TYPES.has(node.type.name)) return true
    const pos = b.pos + 1 + offset
    const end = pos + node.nodeSize
    if (scoped) {
      const overlaps = end > scoped.from && pos < scoped.to
      const caretInside = scoped.from === scoped.to && scoped.from >= pos && scoped.from <= end
      if (!overlaps && !caretInside) return false
    }
    hits.push({ node, pos })
    return false
  })
  return hits
}

function scanParagraphs(b: TopBlock, scoped: SelRange | null): ParagraphHit[] {
  return paragraphsIn(b, scoped)
}

function insideScope(b: TopBlock, scoped: SelRange | null, from: number, to: number): boolean {
  if (!insideClip(b, from, to)) return false
  if (!scoped || b.node.isTextblock || scoped.from === scoped.to) return true
  return from >= scoped.from && to <= scoped.to
}

function insideClip(b: TopBlock, from: number, to: number): boolean {
  return !b.clip || (from >= b.clip.from && to <= b.clip.to)
}

const targetOf = (op: Op): Target => op.target as Target

const BOOL_MARK_TYPES: Record<string, string> = {
  bold: 'bold',
  italic: 'italic',
  underline: 'underline',
  strike: 'strike',
}

function changedAttrs(ctx: OpContext, attrs: Record<string, unknown>): Record<string, unknown> {
  return wantsAiMark(ctx) ? { ...attrs, aiChanged: true } : attrs
}

function markChanged(tr: Transaction, pos: number, ctx: OpContext): void {
  if (!wantsAiMark(ctx)) return
  const node = tr.doc.nodeAt(pos)
  if (node) tr.setNodeMarkup(pos, undefined, { ...node.attrs, aiChanged: true })
}

function applyParagraphPatch(
  env: RunEnv,
  op: Op,
  patch: Record<string, unknown>,
  imageAlign?: unknown,
): OpResult {
  const { tr, ctx, sel } = env
  const target = targetOf(op)
  const matched = matchTarget(tr.doc, target, sel)
  const scoped = scopedRange(target, sel)
  if ('spaceBefore' in patch && !('spaceBeforeAuto' in patch)) patch.spaceBeforeAuto = false
  if ('spaceAfter' in patch && !('spaceAfterAuto' in patch)) patch.spaceAfterAuto = false
  let changed = 0
  let skippedProtected = 0
  for (const b of matched) {
    if (b.node.type.name === 'docProtected') {
      if (imageAlign !== undefined && b.node.attrs.blockType === 'image') {
        const align = imageAlign ?? null
        if (b.node.attrs.imageAlign !== align) {
          tr.setNodeMarkup(b.pos, undefined, { ...b.node.attrs, imageAlign: align })
          changed++
        }
      } else {
        skippedProtected++
      }
      continue
    }
    for (const p of paragraphsIn(b, scoped)) {
      const attrs = { ...p.node.attrs, ...patch }
      if (Array.isArray(patch.tabStops))
        attrs.tabStops = mergeTabStopsAttr(p.node.attrs.tabStops, patch.tabStops as TabStop[])
      const dirty = Object.keys(patch).some((k) => attrs[k] !== p.node.attrs[k])
      if (!dirty) continue
      tr.setNodeMarkup(p.pos, undefined, changedAttrs(ctx, attrs))
      changed++
    }
  }
  return { op: op.op, matched: matched.length, changed, skippedProtected }
}

function buildTextMarkPatch(op: Op): Record<string, unknown> {
  const patch: Record<string, unknown> = {}
  if (op.fontFamily !== undefined) {

    const v = op.fontFamily as string | null
    if (!v) Object.assign(patch, { font: null, fontAscii: null, eastAsiaFont: null })
    else if (isEastAsianFontName(v))
      Object.assign(patch, { font: v, eastAsiaFont: v, eaSlotEmpty: false })
    else patch.fontAscii = v
  }
  if (op.color !== undefined) patch.color = normalizeHex(op.color, op.op, 'color')
  if (op.highlight !== undefined) patch.highlight = op.highlight ?? null
  if (op.fontSize !== undefined) {
    patch.sizeHalfPoints = op.fontSize === null ? null : Math.round((op.fontSize as number) * 2)
  }
  if (op.baseline !== undefined) {
    const v = op.baseline
    patch.vertAlign = v === 'superscript' || v === 'subscript' ? v : null
  }
  return patch
}

function applyFontRange(
  env: RunEnv,
  op: Op,
  boolKeys: string[],
  markPatch: Record<string, unknown>,
  from: number,
  to: number,
  node: PmDocNode,
  contentFrom: number,
): void {
  const { tr, schema } = env
  for (const k of boolKeys) {
    const markType = schema.marks[BOOL_MARK_TYPES[k]]
    if (op[k]) tr.addMark(from, to, markType.create())
    else tr.removeMark(from, to, markType)
  }
  if (op.link !== undefined) {
    const url = (op.link as { url?: string } | null)?.url
    if (url) tr.addMark(from, to, schema.marks.link.create({ href: url, rId: null }))
    else tr.removeMark(from, to, schema.marks.link)
  }
  if (Object.keys(markPatch).length === 0) return

  node.forEach((child, offset) => {
    if (!child.isText) return
    const childFrom = Math.max(contentFrom + offset, from)
    const childTo = Math.min(contentFrom + offset + child.nodeSize, to)
    if (childFrom >= childTo) return
    const existing = child.marks.find((m) => m.type.name === 'docTextStyle')?.attrs ?? {}

    const merged: Record<string, unknown> = { ...existing, ...markPatch }
    const empty = Object.values(merged).every((v) => v === null)
    if (empty) tr.removeMark(childFrom, childTo, schema.marks.docTextStyle)
    else tr.addMark(childFrom, childTo, schema.marks.docTextStyle.create(merged))
  })
}

function runSetFont(op: Op, env: RunEnv): OpResult {
  const { tr, ctx, sel } = env
  const matched = matchTarget(tr.doc, targetOf(op), sel)
  const boolKeys = present(op, Object.keys(BOOL_MARK_TYPES))
  const markPatch = buildTextMarkPatch(op)
  let changed = 0
  let skippedProtected = 0
  for (const b of matched) {
    if (b.node.type.name === 'docProtected') {
      skippedProtected++
      continue
    }
    const before = b.node
    const contentFrom = b.pos + 1
    const from = b.clip?.from ?? contentFrom
    const to = b.clip?.to ?? contentFrom + b.node.content.size
    if (from < to) applyFontRange(env, op, boolKeys, markPatch, from, to, b.node, contentFrom)
    const after = tr.doc.nodeAt(b.pos)
    if (after && !after.eq(before)) {
      changed++
      markChanged(tr, b.pos, ctx)
    }
  }
  return { op: 'setFont', matched: matched.length, changed, skippedProtected }
}

function runSetParagraphFormat(op: Op, env: RunEnv): OpResult {
  const patch: Record<string, unknown> = {}
  for (const k of present(op, PARA_KEYS)) {
    if (k === 'shadingFill') patch.shadingFill = normalizeHex(op.shadingFill, op.op, 'shadingFill')
    else if (k === 'pageBreakBefore') patch.pageBreakBefore = op.pageBreakBefore === true
    else if (k === 'tabs') patch.tabStops = tabSpecsToStops(op.tabs as TabSpec[] | null)
    else patch[k] = op[k] ?? null
  }
  return applyParagraphPatch(env, op, patch)
}

function runSetParagraphAttrs(op: Op, env: RunEnv): OpResult {
  const attrs = { ...(op.attrs as Record<string, unknown>) }
  return applyParagraphPatch(env, op, attrs, 'align' in attrs ? attrs.align : undefined)
}

const INDENT_STEP = 720

function runStepIndent(op: Op, env: RunEnv): OpResult {
  const { tr, ctx, sel } = env
  const delta = Number(op.delta)
  const target = targetOf(op)
  const matched = matchTarget(tr.doc, target, sel)
  const scoped = scopedRange(target, sel)
  let changed = 0
  for (const b of matched) {
    for (const p of paragraphsIn(b, scoped)) {
      if (p.node.type.name === 'docListItem') {
        const ilvl = Number(p.node.attrs.ilvl) || 0
        const next = Math.min(Math.max(ilvl + delta, 0), 8)
        if (next === ilvl) continue
        tr.setNodeMarkup(p.pos, undefined, changedAttrs(ctx, { ...p.node.attrs, ilvl: next }))
        changed++
        continue
      }
      const cur = Number(p.node.attrs.indentLeft) || 0
      const next =
        delta > 0
          ? Math.floor(cur / INDENT_STEP) * INDENT_STEP + INDENT_STEP
          : Math.max(Math.ceil(cur / INDENT_STEP) * INDENT_STEP - INDENT_STEP, 0)
      if (next === cur) continue
      tr.setNodeMarkup(
        p.pos,
        undefined,
        changedAttrs(ctx, { ...p.node.attrs, indentLeft: next || null }),
      )
      changed++
    }
  }
  return { op: 'stepIndent', matched: matched.length, changed, skippedProtected: 0 }
}

function runStepHangingIndent(op: Op, env: RunEnv): OpResult {
  const { tr, ctx, sel } = env
  const delta = Number(op.delta)
  const target = targetOf(op)
  const matched = matchTarget(tr.doc, target, sel)
  const scoped = scopedRange(target, sel)
  let changed = 0
  for (const b of matched) {
    for (const p of paragraphsIn(b, scoped)) {
      const left = Number(p.node.attrs.indentLeft) || 0
      const nextLeft = Math.max(
        delta > 0
          ? Math.floor(left / INDENT_STEP) * INDENT_STEP + INDENT_STEP
          : Math.ceil(left / INDENT_STEP) * INDENT_STEP - INDENT_STEP,
        0,
      )
      const nextHanging = nextLeft > 0 ? -Math.min(nextLeft, INDENT_STEP) : 0
      if (nextLeft === left && nextHanging === (Number(p.node.attrs.indentFirstLine) || 0)) continue
      tr.setNodeMarkup(
        p.pos,
        undefined,
        changedAttrs(ctx, {
          ...p.node.attrs,
          indentLeft: nextLeft || null,
          indentFirstLine: nextHanging || null,
        }),
      )
      changed++
    }
  }
  return { op: 'stepHangingIndent', matched: matched.length, changed, skippedProtected: 0 }
}

function runSetHeadingLevel(op: Op, env: RunEnv): OpResult {
  const { tr, schema, ctx, sel } = env
  const level = Number(op.level)
  const matched = matchTarget(tr.doc, targetOf(op), sel)
  let changed = 0
  let skippedProtected = 0
  for (const b of matched) {
    if (b.node.type.name === 'docProtected') {
      skippedProtected++
      continue
    }
    const isHeading = b.node.type.name === 'docHeading'
    if (level === 0 && b.node.type.name === 'docParagraph') continue
    if (level > 0 && isHeading && Number(b.node.attrs.level) === level) continue
    const type = level === 0 ? schema.nodes.docParagraph : schema.nodes.docHeading

    const attrs: Record<string, unknown> = { ...b.node.attrs, styleId: null }
    if (level > 0) attrs.level = level
    tr.setNodeMarkup(b.pos, type, changedAttrs(ctx, attrs))
    changed++
  }
  return { op: 'setHeadingLevel', matched: matched.length, changed, skippedProtected }
}

function runSetOutlineLevel(op: Op, env: RunEnv): OpResult {
  const { tr, schema, ctx, sel } = env
  const level = Number(op.level)
  const target = targetOf(op)
  const matched = matchTarget(tr.doc, target, sel)
  const scoped = scopedRange(target, sel)
  let changed = 0
  let skippedProtected = 0
  for (const b of matched) {
    if (b.node.type.name === 'docProtected') {
      skippedProtected++
      continue
    }
    for (const p of paragraphsIn(b, scoped)) {
      const name = p.node.type.name
      const isHeading = name === 'docHeading'

      if (isHeading ? !p.node.attrs.outlineOnly : name !== 'docParagraph') continue
      if (level === 0) {
        if (!isHeading) continue
        const { level: _l, outlineOnly: _o, ...rest } = p.node.attrs
        tr.setNodeMarkup(p.pos, schema.nodes.docParagraph, changedAttrs(ctx, rest))
      } else {
        if (isHeading && Number(p.node.attrs.level) === level) continue
        const attrs = { ...p.node.attrs, level, outlineOnly: true }
        tr.setNodeMarkup(p.pos, schema.nodes.docHeading, changedAttrs(ctx, attrs))
      }
      changed++
    }
  }
  return { op: 'setOutlineLevel', matched: matched.length, changed, skippedProtected }
}

function modelViewOf(node: PmDocNode): { text: string; markers: string[] } {
  const markers: string[] = []
  let out = ''
  const visit = (n: PmDocNode) => {
    const mark = n.marks.find((m) => m.type.name === REDACT_MARK)
    if (mark) {
      const label = mark.attrs?.label
      const source = placeholderSource(typeof label === 'string' ? label : 'private')
      markers.push(source)
      out += source
      return
    }
    if (n.isText) {
      out += n.text ?? ''
      return
    }
    if (n.isLeaf) return
    n.forEach(visit)
  }
  node.forEach(visit)
  return { text: out, markers }
}

function redactionRangesOf(node: PmDocNode, base: number): Array<{ from: number; to: number }> {
  const out: Array<{ from: number; to: number }> = []
  node.descendants((child, pos) => {
    if (!child.isText || !child.text) return
    if (!child.marks.some((m) => m.type.name === REDACT_MARK)) return
    out.push({ from: base + pos, to: base + pos + child.text.length })
  })
  return out
}

function runFindReplace(op: Op, env: RunEnv): OpResult {
  const { tr, schema, ctx, sel } = env
  const find = String(op.find)
  const replace = String(op.replace ?? '')
  const matchCase = op.matchCase !== false
  const needle = matchCase ? find : find.toLowerCase()
  const blocks = op.target ? matchTarget(tr.doc, targetOf(op), sel) : topLevelBlocks(tr.doc)
  const scoped = op.target ? scopedRange(targetOf(op), sel) : null
  const replacements: Array<{ from: number; to: number; marks: PmDocNode['marks'] }> = []
  const touchedIndexes = new Set<number>()
  let skippedProtected = 0
  let skippedDeleted = 0

  for (const b of blocks) {
    if (b.node.type.name === 'docProtected') {
      if (blockText(b.node).includes(find)) skippedProtected++
      continue
    }
    const blockDeleted = isTrackedDeleted(b.node)
    for (const p of scanParagraphs(b, scoped)) {
      const paraDeleted = blockDeleted || isTrackedDeleted(p.node)
      p.node.forEach((child, offset) => {
        if (!child.isText || !child.text) return
        const struck = paraDeleted || child.marks.some((m) => m.type.name === 'del')
        const hay = matchCase ? child.text : child.text.toLowerCase()
        let at = hay.indexOf(needle)
        while (at !== -1) {
          const from = p.pos + 1 + offset + at
          if (struck) {
            skippedDeleted++
          } else if (insideScope(b, scoped, from, from + needle.length)) {
            replacements.push({ from, to: from + needle.length, marks: child.marks })
            touchedIndexes.add(b.index)
          }
          at = hay.indexOf(needle, at + needle.length)
        }
      })
    }
  }

  if (replacements.length > 0) {

    let overlaps = 0
    for (const b of blocks) {
      if (!touchedIndexes.has(b.index)) continue
      for (const span of redactionRangesOf(b.node, b.pos + 1)) {
        for (const r of replacements) {
          if (r.from < span.to && r.to > span.from) overlaps++
        }
      }
    }
    if (overlaps > 0) {
      throw new Error(
        `this edit would overwrite ${overlaps} private placeholder(s) — those words are withheld from the model, so rewrite around them instead of replacing them`,
      )
    }

    const before = new Map<number, { text: string; markers: string[] }>()
    for (const b of blocks) {
      if (touchedIndexes.has(b.index)) before.set(b.index, modelViewOf(b.node))
    }

    for (const r of [...replacements].reverse()) {
      const marks = r.marks.filter((m) => m.type.name !== REDACT_MARK)
      if (replace) tr.replaceWith(r.from, r.to, schema.text(replace, marks))
      else tr.delete(r.from, r.to)
    }

    let damaged = 0
    for (const b of topLevelBlocks(tr.doc)) {
      const was = before.get(b.index)
      if (was === undefined || was.markers.length === 0) continue
      damaged += checkPlaceholders(was.text, modelViewOf(b.node).text).length
    }
    if (damaged > 0) {
      throw new Error(
        `this edit would damage ${damaged} private placeholder(s) (dropped, renamed, split or duplicated) — reproduce each {{...}} exactly and rephrase around them instead`,
      )
    }
  }

  if (touchedIndexes.size > 0) {
    for (const b of topLevelBlocks(tr.doc)) {
      if (touchedIndexes.has(b.index)) markChanged(tr, b.pos, ctx)
    }
  }
  return {
    op: 'findReplace',
    matched: touchedIndexes.size,
    changed: touchedIndexes.size,
    skippedProtected,
    skippedDeleted,
    detail: t('aiCmdReplacedCount', { count: replacements.length }),
  }
}

function runStyleMatches(child: PmDocNode, op: Op): boolean {
  const ts = child.marks.find((m) => m.type.name === 'docTextStyle')
  if (op.matchColor !== undefined) {
    const raw = ts?.attrs.color
    const have = typeof raw === 'string' && raw && raw !== 'auto' ? raw.toUpperCase() : null
    const want = op.matchColor === 'auto' ? null : normalizeHex(op.matchColor, op.op, 'matchColor')
    if (have !== want) return false
  }
  if (op.matchFontSize !== undefined) {
    const have = typeof ts?.attrs.sizeHalfPoints === 'number' ? ts.attrs.sizeHalfPoints : null
    const want =
      op.matchFontSize === 'default' ? null : Math.round((op.matchFontSize as number) * 2)
    if (have !== want) return false
  }
  return true
}

function runSetMatchedFont(op: Op, env: RunEnv): OpResult {
  const { tr, ctx, sel } = env
  const text = typeof op.text === 'string' ? op.text : null
  const matchCase = op.matchCase !== false
  const needle = text === null ? null : matchCase ? text : text.toLowerCase()
  const blocks = op.target ? matchTarget(tr.doc, targetOf(op), sel) : topLevelBlocks(tr.doc)
  const scoped = op.target ? scopedRange(targetOf(op), sel) : null
  const boolKeys = present(op, Object.keys(BOOL_MARK_TYPES))
  const markPatch = buildTextMarkPatch(op)
  const touched = new Set<number>()
  let styledCount = 0
  let skippedProtected = 0
  let skippedDeleted = 0

  for (const b of blocks) {
    if (b.node.type.name === 'docProtected') {
      if (text === null || blockText(b.node).includes(text)) skippedProtected++
      continue
    }
    const blockDeleted = isTrackedDeleted(b.node)
    for (const p of scanParagraphs(b, scoped)) {
      const paraDeleted = blockDeleted || isTrackedDeleted(p.node)
      const contentFrom = p.pos + 1
      p.node.forEach((child, offset) => {
        if (!child.isText || !child.text) return
        if (!runStyleMatches(child, op)) return
        const struck = paraDeleted || child.marks.some((m) => m.type.name === 'del')

        const ranges: Array<[number, number]> = []
        if (needle === null) {
          ranges.push([0, child.text.length])
        } else {
          const hay = matchCase ? child.text : child.text.toLowerCase()
          let at = hay.indexOf(needle)
          while (at !== -1) {
            ranges.push([at, at + needle.length])
            at = hay.indexOf(needle, at + needle.length)
          }
        }
        for (const [start, end] of ranges) {
          let from = contentFrom + offset + start
          let to = contentFrom + offset + end
          if (needle === null) {

            if (b.clip) [from, to] = [Math.max(from, b.clip.from), Math.min(to, b.clip.to)]
            if (scoped && !b.node.isTextblock && scoped.from !== scoped.to)
              [from, to] = [Math.max(from, scoped.from), Math.min(to, scoped.to)]
            if (from >= to) continue
          }
          if (struck) {
            skippedDeleted++
          } else if (insideScope(b, scoped, from, to)) {
            applyFontRange(env, op, boolKeys, markPatch, from, to, p.node, contentFrom)
            styledCount++
            touched.add(b.index)
          }
        }
      })
    }
  }

  for (const b of topLevelBlocks(tr.doc)) {
    if (touched.has(b.index)) markChanged(tr, b.pos, ctx)
  }
  return {
    op: 'setMatchedFont',
    matched: touched.size,
    changed: touched.size,
    skippedProtected,
    skippedDeleted,
    detail: String(styledCount),
  }
}

function runDeleteBlocks(op: Op, env: RunEnv): OpResult {
  const { tr, schema, sel } = env
  const blocks = topLevelBlocks(tr.doc)
  const matchedAll = matchTarget(tr.doc, targetOf(op), sel)

  const matched = matchedAll.filter((b) => !isTrackedDeleted(b.node))
  const skippedDeleted = matchedAll.length - matched.length
  if (matched.length === blocks.length && matched.length > 0) {

    tr.replaceWith(0, tr.doc.content.size, schema.nodes.docParagraph.create())
  } else {
    for (const b of [...matched].sort((a, z) => z.pos - a.pos)) {
      tr.delete(b.pos, b.pos + b.node.nodeSize)
    }
  }
  return {
    op: 'deleteBlocks',
    matched: matchedAll.length,
    changed: matched.length,
    skippedProtected: 0,
    skippedDeleted,
  }
}

function runMoveBlocks(op: Op, env: RunEnv): OpResult {
  const { tr, ctx } = env
  const blockIndexes = op.blockIndexes as number[]
  const afterBlockIndex = Number(op.afterBlockIndex)
  const blocks = topLevelBlocks(tr.doc)
  const movedSet = new Set(blockIndexes)
  const outOfRange = blockIndexes.filter((i) => i >= blocks.length)
  if (outOfRange.length > 0) {
    const valid = blocks.length > 0 ? `0..${blocks.length - 1}` : 'none'
    throw new Error(
      `moveBlocks: block indexes out of range ${outOfRange.join(', ')} (totalBlocks: ${blocks.length}, valid: ${valid})`,
    )
  }
  if (afterBlockIndex >= blocks.length) {
    throw new Error(
      `moveBlocks: afterBlockIndex out of range ${afterBlockIndex} (totalBlocks: ${blocks.length}, valid: -1..${blocks.length - 1})`,
    )
  }
  if (movedSet.has(afterBlockIndex)) {
    throw new Error('moveBlocks: afterBlockIndex must not be one of the moved blocks')
  }

  const moved = [...movedSet]
    .sort((a, z) => a - z)
    .map((i) => {
      const node = blocks[i].node
      if (node.type.name === 'docProtected' || !wantsAiMark(ctx)) return node
      return node.type.create({ ...node.attrs, aiChanged: true }, node.content, node.marks)
    })
  const rest = blocks.filter((b) => !movedSet.has(b.index))
  let insertAt = 0
  if (afterBlockIndex >= 0) {
    insertAt = rest.findIndex((b) => b.index === afterBlockIndex) + 1
  }
  const children = [
    ...rest.slice(0, insertAt).map((b) => b.node),
    ...moved,
    ...rest.slice(insertAt).map((b) => b.node),
  ]
  tr.replaceWith(0, tr.doc.content.size, children)
  return { op: 'moveBlocks', matched: moved.length, changed: moved.length, skippedProtected: 0 }
}

function runSetList(op: Op, env: RunEnv): OpResult {
  const { tr, schema, ctx, sel } = env
  const matched = matchTarget(tr.doc, targetOf(op), sel)
  const kind = op.kind === 'number' ? 'ordered' : 'bullet'
  const numId = ctx.numIds?.[kind] ?? null
  let changed = 0
  let skippedProtected = 0
  for (const b of matched) {
    if (b.node.type.name === 'docProtected') {
      skippedProtected++
      continue
    }

    if (b.node.type.name === 'docHeading') continue
    if (b.node.type.name === 'docListItem') {
      if (b.node.attrs.kind === kind) continue
      tr.setNodeMarkup(
        b.pos,
        undefined,

        changedAttrs(ctx, { ...b.node.attrs, kind, numId: numId ?? null }),
      )
      changed++
      continue
    }
    tr.setNodeMarkup(
      b.pos,
      schema.nodes.docListItem,
      changedAttrs(ctx, { ...b.node.attrs, styleId: null, kind, numId, ilvl: 0 }),
    )
    changed++
  }
  return { op: 'setList', matched: matched.length, changed, skippedProtected }
}

function runClearList(op: Op, env: RunEnv): OpResult {
  const { tr, schema, ctx, sel } = env
  const matched = matchTarget(tr.doc, targetOf(op), sel)
  let changed = 0
  let skippedProtected = 0
  for (const b of matched) {
    if (b.node.type.name === 'docProtected') {
      skippedProtected++
      continue
    }
    if (b.node.type.name !== 'docListItem') continue
    tr.setNodeMarkup(
      b.pos,
      schema.nodes.docParagraph,
      changedAttrs(ctx, { ...b.node.attrs, styleId: null }),
    )
    changed++
  }
  return { op: 'clearList', matched: matched.length, changed, skippedProtected }
}

function runSetImageProperties(op: Op, env: RunEnv): OpResult {
  const { tr, sel } = env
  const matched = matchTarget(tr.doc, targetOf(op), sel)
  let changed = 0
  for (const b of matched) {
    if (b.node.type.name !== 'docProtected' || b.node.attrs.blockType !== 'image') continue
    const attrs: Record<string, unknown> = { ...b.node.attrs }
    if (op.align !== undefined) attrs.imageAlign = op.align ?? null
    const wantW = (op.widthPx as number | null | undefined) ?? null
    const wantH = (op.heightPx as number | null | undefined) ?? null
    const curW = Number(b.node.attrs.imageWidthPx) || null
    const curH = Number(b.node.attrs.imageHeightPx) || null
    if (wantW && wantH) {
      attrs.imageWidthPx = Math.round(wantW)
      attrs.imageHeightPx = Math.round(wantH)
    } else if (wantW && curW && curH) {
      attrs.imageWidthPx = Math.round(wantW)
      attrs.imageHeightPx = Math.round((wantW * curH) / curW)
    } else if (wantH && curW && curH) {
      attrs.imageHeightPx = Math.round(wantH)
      attrs.imageWidthPx = Math.round((wantH * curW) / curH)
    }

    const dirty = Object.keys(attrs).some((k) => attrs[k] !== b.node.attrs[k])
    if (!dirty) continue
    tr.setNodeMarkup(b.pos, undefined, attrs)
    changed++
  }
  return { op: 'setImageProperties', matched: matched.length, changed, skippedProtected: 0 }
}

function runInsertToc(op: Op, env: RunEnv): OpResult {
  const { tr, schema } = env
  const afterBlockIndex = Number(op.afterBlockIndex)
  const blocks = topLevelBlocks(tr.doc)
  const entries: TocEntry[] = []
  for (const b of blocks) {
    if (b.node.type.name === 'docHeading' && b.node.textContent.trim()) {
      entries.push({ level: Number(b.node.attrs.level) || 1, text: b.node.textContent })
    }
  }
  if (entries.length === 0) {
    throw new Error(
      'insertToc: the document has no headings (levels 1-6), cannot generate a table of contents',
    )
  }
  if (afterBlockIndex >= blocks.length) {
    throw new Error(`insertToc: afterBlockIndex out of range ${afterBlockIndex}`)
  }

  const nodes = generateTocFieldXml(entries).map((xml, i) =>
    schema.nodes.docProtected.create({
      docxIndex: null,
      blockType: 'passthrough',
      label: 'TOC field',
      genXml: xml,
      fieldDisplay: { kind: 'tocLine', left: entries[i].text, right: '', level: entries[i].level },
    }),
  )
  const pos =
    afterBlockIndex === -1 ? 0 : blocks[afterBlockIndex].pos + blocks[afterBlockIndex].node.nodeSize
  tr.insert(pos, nodes)
  return { op: 'insertToc', matched: entries.length, changed: nodes.length, skippedProtected: 0 }
}

const FONT_SIGNATURE_FIELDS =
  'bold?, italic?, underline?, strike?, color?: "#RRGGBB"|null, highlight?, fontSize?: pt|null, fontFamily?: string|null, baseline?: "superscript"|"subscript"|"none"|null, link?: {url}|null'

register({
  name: 'setFont',
  signature: `{ op: "setFont", target, ${FONT_SIGNATURE_FIELDS} }  // run-level style of the targeted blocks (only the selected characters when the target is a partial selection); a present field is set, null clears it, absent fields stay; fontFamily applies to its own script slot (an East Asian font keeps the run's Latin font and vice versa)`,
  keys: FONT_KEYS,
  target: 'required',
  validate(op, where) {
    return validateShape(op, this, where) ?? validateFontFields(op, where)
  },
  apply: runSetFont,
})

register({
  name: 'setMatchedFont',
  signature: `{ op: "setMatchedFont", text?, matchCase?, matchColor?: "#RRGGBB"|"auto", matchFontSize?: pt|"default", target?, ${FONT_SIGNATURE_FIELDS} }  // character-level: styles only the runs that match (not the whole block) — occurrences of text, and/or runs currently in matchColor / at matchFontSize (as shown by read_blocks spans); give at least one of text / matchColor / matchFontSize; target narrows the scanned blocks, omitted = whole document (table cells included)`,
  keys: ['text', 'matchCase', 'matchColor', 'matchFontSize', ...FONT_KEYS],
  target: 'optional',
  validate(op, where) {
    const shape = validateShape(op, this, where)
    if (shape) return shape
    if (op.text !== undefined && (typeof op.text !== 'string' || op.text === ''))
      return `${where}: text must not be empty`
    if (op.matchCase !== undefined && typeof op.matchCase !== 'boolean') {
      return `${where}: matchCase must be a boolean`
    }
    if (op.matchColor !== undefined && op.matchColor !== 'auto') {
      const error = checkHex(op.matchColor, where, 'matchColor')
      if (error) return error
    }
    if (
      op.matchFontSize !== undefined &&
      op.matchFontSize !== 'default' &&
      !(typeof op.matchFontSize === 'number' && isFontSizeOrNull(op.matchFontSize))
    ) {
      return `${where}: matchFontSize must be ${MIN_FONT_SIZE_PT}-${MAX_FONT_SIZE_PT}pt or "default" (runs without an explicit size)`
    }
    if (op.text === undefined && op.matchColor === undefined && op.matchFontSize === undefined) {
      return `${where}: give text, matchColor or matchFontSize (what to match)`
    }
    return validateFontFields(op, where)
  },
  apply: runSetMatchedFont,
})

register({
  name: 'setParagraphFormat',
  signature:
    '{ op: "setParagraphFormat", target, align?: "left"|"center"|"right"|"justify"|null, lineSpacing?, indentLeft?, indentRight?, indentFirstLine?, spaceBefore?, spaceAfter?, pageBreakBefore?: boolean, shadingFill?: "#RRGGBB"|null, borders?: subset of "tblr"|null, tabs?: [{ pos: twips|"6.5in", align?: "left"|"center"|"right"|"decimal"|"bar", leader?: "none"|"dot"|"hyphen"|"underscore"|"middleDot", clear?: true }]|null }  // paragraph format of the targeted blocks (whole blocks, even for a partial selection); lengths in twips, lineSpacing as a multiple; indentFirstLine positive = first-line indent, negative = hanging; a two-character CJK indent ≈ font size in pt × 40 twips; tabs replaces the paragraph\'s own stops ([] / null clears them, clear: true cancels a style stop); a tab character in HTML is <span data-tab></span>',
  keys: PARA_KEYS,
  target: 'required',
  validate(op, where) {
    return validateShape(op, this, where) ?? validateParagraphFields(op, where)
  },
  apply: runSetParagraphFormat,
})

register({
  name: 'setHeadingLevel',
  signature: '{ op: "setHeadingLevel", target, level: 0-6 }  // 0 = demote to body paragraph',
  keys: ['level'],
  target: 'required',
  validate(op, where) {
    const shape = validateShape(op, this, where)
    if (shape) return shape
    if (!Number.isInteger(op.level) || Number(op.level) < 0 || Number(op.level) > 6) {
      return `${where}: level must be an integer between 0 and 6`
    }
    return null
  },
  apply: runSetHeadingLevel,
})

register({
  name: 'findReplace',
  signature:
    '{ op: "findReplace", find, replace, matchCase?, target? }  // plain-text find & replace inside runs (no cross-block matching); the replacement keeps the matched text\'s formatting — the right op for small in-place fixes; target narrows the scanned blocks (blockIndexes / scope:"selection" / nodeType), omitted = whole document',
  keys: ['find', 'replace', 'matchCase'],
  target: 'optional',
  validate(op, where) {
    const shape = validateShape(op, this, where)
    if (shape) return shape
    if (typeof op.find !== 'string' || op.find === '') return `${where}: find must not be empty`
    if (typeof op.replace !== 'string')
      return `${where}: replace must be a string (empty deletes the match)`
    if (op.matchCase !== undefined && typeof op.matchCase !== 'boolean') {
      return `${where}: matchCase must be a boolean`
    }
    return null
  },
  apply: runFindReplace,
})

register({
  name: 'deleteBlocks',
  signature: '{ op: "deleteBlocks", target }',
  keys: [],
  target: 'required',
  validate(op, where) {
    return validateShape(op, this, where)
  },
  apply: runDeleteBlocks,
})

register({
  name: 'moveBlocks',
  signature:
    '{ op: "moveBlocks", blockIndexes: number[], afterBlockIndex }  // move the blocks (relative order kept) after afterBlockIndex; -1 = start of document',
  keys: ['blockIndexes', 'afterBlockIndex'],
  target: 'none',
  validate(op, where) {
    const shape = validateShape(op, this, where)
    if (shape) return shape
    const indexes = op.blockIndexes
    if (
      !Array.isArray(indexes) ||
      indexes.length === 0 ||
      indexes.some((i) => !Number.isInteger(i) || Number(i) < 0)
    ) {
      return `${where}: blockIndexes must be a non-empty array of non-negative integers`
    }
    return validateAfterBlockIndex(op, where)
  },
  apply: runMoveBlocks,
})

register({
  name: 'setList',
  signature:
    '{ op: "setList", target, kind?: "bullet"|"number" }  // paragraphs to list items (default bullet); heading blocks are not converted',
  keys: ['kind'],
  target: 'required',
  validate(op, where) {
    const shape = validateShape(op, this, where)
    if (shape) return shape
    if (op.kind !== undefined && op.kind !== 'bullet' && op.kind !== 'number') {
      return `${where}: kind must be "bullet" or "number"`
    }
    return null
  },
  apply: runSetList,
})

register({
  name: 'clearList',
  signature: '{ op: "clearList", target }  // list items back to body paragraphs',
  keys: [],
  target: 'required',
  validate(op, where) {
    return validateShape(op, this, where)
  },
  apply: runClearList,
})

register({
  name: 'setImageProperties',
  signature:
    '{ op: "setImageProperties", target, widthPx?, heightPx?, align?: "left"|"center"|"right"|null }  // image blocks only (target nodeType "image"); giving one dimension scales the other proportionally',
  keys: IMAGE_KEYS,
  target: 'required',
  validate(op, where) {
    const shape = validateShape(op, this, where)
    if (shape) return shape
    for (const k of ['widthPx', 'heightPx'] as const) {
      if (op[k] !== undefined && !isPositiveOrNull(op[k])) {
        return `${where}: ${k} must be a positive number (or null)`
      }
    }
    if (
      op.align !== undefined &&
      op.align !== null &&
      !['left', 'center', 'right'].includes(String(op.align))
    ) {
      return `${where}: align must be left / center / right (or null)`
    }
    if (present(op, IMAGE_KEYS).length === 0) {
      return `${where}: give at least one of ${IMAGE_KEYS.join(', ')}`
    }
    return null
  },
  apply: runSetImageProperties,
})

register({
  name: 'insertToc',
  signature:
    '{ op: "insertToc", afterBlockIndex }  // insert a TOC field after that block (-1 = start of document); entries come from the current headings, Word computes page numbers on open; fails if the document has no headings',
  keys: ['afterBlockIndex'],
  target: 'none',
  validate(op, where) {
    return validateShape(op, this, where) ?? validateAfterBlockIndex(op, where)
  },
  apply: runInsertToc,
})

for (const def of fieldOpDefs({ validateShape, matchTarget, markChanged })) {
  register(def)
}

for (const def of tableOpDefs({
  validateShape,
  matchTarget,
  markChanged,
  normalizeHex,
  checkHex,
})) {
  register(def)
}

const validDelta = (op: Op, where: string): string | null =>
  op.delta === 1 || op.delta === -1 ? null : `${where}: delta must be 1 or -1`

register({
  name: 'setParagraphAttrs',
  signature: '{ op: "setParagraphAttrs", target, attrs: Record<string, unknown> }',
  keys: ['attrs'],
  target: 'required',
  hidden: true,
  validate(op, where) {
    const shape = validateShape(op, this, where)
    if (shape) return shape
    if (!op.attrs || typeof op.attrs !== 'object' || Object.keys(op.attrs).length === 0) {
      return `${where}: attrs must be a non-empty object`
    }
    return null
  },
  apply: runSetParagraphAttrs,
})

register({
  name: 'setOutlineLevel',
  signature: '{ op: "setOutlineLevel", target, level: 0-9 }',
  keys: ['level'],
  target: 'required',
  hidden: true,
  validate(op, where) {
    const shape = validateShape(op, this, where)
    if (shape) return shape
    if (!Number.isInteger(op.level) || Number(op.level) < 0 || Number(op.level) > 9) {
      return `${where}: level must be an integer between 0 and 9`
    }
    return null
  },
  apply: runSetOutlineLevel,
})

register({
  name: 'stepIndent',
  signature: '{ op: "stepIndent", target, delta: 1|-1 }',
  keys: ['delta'],
  target: 'required',
  hidden: true,
  validate(op, where) {
    return validateShape(op, this, where) ?? validDelta(op, where)
  },
  apply: runStepIndent,
})

register({
  name: 'stepHangingIndent',
  signature: '{ op: "stepHangingIndent", target, delta: 1|-1 }',
  keys: ['delta'],
  target: 'required',
  hidden: true,
  validate(op, where) {
    return validateShape(op, this, where) ?? validDelta(op, where)
  },
  apply: runStepHangingIndent,
})

for (const def of styleOpDefs({
  validateShape,
  matchTarget,
  changedAttrs,
  paragraphsIn,
  scopedRange,
})) {
  register(def)
}

function frozenSelectionRange(editor: Editor, frozen: OpContext['selection']): SelRange | null {
  if (!frozen) return null
  if (frozen.from !== undefined && frozen.to !== undefined) {
    const size = editor.state.doc.content.size
    const from = Math.min(Math.max(frozen.from, 0), size)
    return { from, to: Math.min(Math.max(frozen.to, from), size) }
  }
  const last = editor.state.doc.childCount - 1
  const start = Math.min(Math.max(frozen.startIndex, 0), last)
  const end = Math.min(Math.max(frozen.endIndex, start), last)
  return blockRangePositions(editor, start, end)
}

function summarize(results: OpResult[]): string {
  const total = results.reduce((sum, r) => sum + r.changed, 0)
  if (total === 0) {
    const skipped = results.reduce((sum, r) => sum + r.skippedProtected, 0)
    if (skipped > 0) return t('aiCmdNoneSkipped', { count: skipped })

    const unchanged = results.reduce(
      (sum, r) => sum + Math.max(0, r.matched - (r.skippedDeleted ?? 0)),
      0,
    )
    return unchanged > 0 ? t('aiCmdNoneUnchanged', { count: unchanged }) : t('aiCmdNone')
  }
  const parts = results.map((r) => {
    let part: string
    switch (r.op) {
      case 'setFont':
        part = t('aiCmdTextStyle', { count: r.changed })
        break
      case 'setMatchedFont':
        part = t('aiCmdMatchedStyle', { count: r.detail ?? '0', blocks: r.changed })
        break
      case 'setParagraphFormat':
        part = t('aiCmdParaStyle', { count: r.changed })
        break
      case 'setHeadingLevel':
        part = t('aiCmdHeading', { count: r.changed })
        break
      case 'findReplace':
        part = t('aiCmdReplaceAll', {
          count: r.changed,
          detail: r.detail ?? t('aiCmdReplaceFallback'),
        })
        break
      case 'deleteBlocks':
        part = t('aiCmdDeleted', { count: r.changed })
        break
      case 'moveBlocks':
        part = t('aiCmdMoved', { count: r.changed })
        break
      case 'setList':
        part = t('aiCmdToList', { count: r.changed })
        break
      case 'clearList':
        part = t('aiCmdToBody', { count: r.changed })
        break
      case 'setImageProperties':
        part = t('aiCmdImages', { count: r.changed })
        break
      case 'insertToc':
        part = t('aiCmdToc', { count: r.matched })
        break
      default:
        part = `${r.op}: ${r.changed}`
    }
    if (r.skippedProtected > 0) part += t('aiCmdSkipped', { count: r.skippedProtected })
    return part
  })
  return parts.join(';')
}

const failure = (error: string): ExecuteOutcome => ({ ok: false, results: [], summary: '', error })

function normalizeOpAliases(raw: Op): Op {
  const op: Op = { ...raw }
  if (op.target && typeof op.target === 'object' && !Array.isArray(op.target)) {
    const tg = { ...(op.target as Record<string, unknown>) }
    if (tg.blockIndexes === undefined && Number.isInteger(tg.blockIndex)) {
      tg.blockIndexes = [tg.blockIndex as number]
      delete tg.blockIndex
    }
    op.target = tg as Target
  }
  if (op.op === 'setFont' || op.op === 'setMatchedFont') {
    if (op.fontFamily === undefined && op.font !== undefined) {
      op.fontFamily = op.font
      delete op.font
    }
    if (op.fontSize === undefined && op.sizePt !== undefined) {
      op.fontSize = op.sizePt
      delete op.sizePt
    } else if (op.fontSize === undefined && op.size !== undefined) {
      op.fontSize = op.size
      delete op.size
    }
  } else if (op.op === 'setParagraphFormat') {
    if (op.align === undefined && op.alignment !== undefined) {
      op.align = op.alignment
      delete op.alignment
    } else if (op.align === undefined && op.textAlign !== undefined) {
      op.align = op.textAlign
      delete op.textAlign
    }
    if (op.lineSpacing === undefined && op.lineHeight !== undefined) {
      op.lineSpacing = op.lineHeight
      delete op.lineHeight
    }
    if (op.indentFirstLine === undefined && op.firstLineIndent !== undefined) {
      op.indentFirstLine = op.firstLineIndent
      delete op.firstLineIndent
    }
    if (op.indentFirstLine === undefined && typeof op.firstLineIndentChars === 'number') {
      const refPt = typeof op.fontSizePt === 'number' && op.fontSizePt > 0 ? op.fontSizePt : 12
      op.indentFirstLine = Math.round(op.firstLineIndentChars * refPt * 20)
      delete op.firstLineIndentChars
      delete op.fontSizePt
    }
    if (op.spaceBefore === undefined && typeof op.spaceBeforePt === 'number') {
      op.spaceBefore = Math.round(op.spaceBeforePt * 20)
      delete op.spaceBeforePt
    }
    if (op.spaceAfter === undefined && typeof op.spaceAfterPt === 'number') {
      op.spaceAfter = Math.round(op.spaceAfterPt * 20)
      delete op.spaceAfterPt
    }
  } else if (op.op === 'applyStyle') {
    if (op.styleId === undefined && op.style !== undefined) {
      op.styleId = op.style
      delete op.style
    }
  }
  return op
}

// 构造当前选区及总块数诊断尾巴，方便调用方重新定位
function opContextDiagnostic(editor: Editor, selection: SelRange, ctx: OpContext): string {
  const doc = editor.state.doc
  const totalBlocks = doc.childCount
  const valid = totalBlocks > 0 ? `0..${totalBlocks - 1}` : 'none'
  let selText = `pos ${selection.from}-${selection.to}`
  if (totalBlocks > 0) {
    const from = Math.max(0, Math.min(selection.from, doc.content.size))
    const to = Math.max(from, Math.min(selection.to, doc.content.size))
    const $from = doc.resolve(from)
    const $to = doc.resolve(to)
    const startIdx = $from.depth > 0 ? Math.min($from.index(0), totalBlocks - 1) : 0
    const endIdx = $to.depth > 0 ? Math.min($to.index(0), totalBlocks - 1) : startIdx
    const span = startIdx === endIdx ? `block ${startIdx}` : `blocks ${startIdx}-${endIdx}`
    selText = from === to ? `${span} (caret pos ${from})` : `${span} (pos ${from}-${to})`
  }
  const revPart = ctx.revision ? `, revision: ${ctx.revision}` : ''
  return `[totalBlocks: ${totalBlocks}, valid: ${valid}, selection: ${selText}${revPart}]`
}

export function executeOps(editor: Editor, ops: unknown, ctx: OpContext = {}): ExecuteOutcome {
  if (!Array.isArray(ops) || ops.length === 0) return failure('ops must be a non-empty array')
  const selection = frozenSelectionRange(editor, ctx.selection) ?? editor.state.selection
  const diag = opContextDiagnostic(editor, selection, ctx)
  const plan: string[] = []
  const errors: string[] = []
  const planned: Array<[Op, OpDef]> = []
  ops.forEach((raw, i) => {
    const where = `op #${i}`
    if (!raw || typeof raw !== 'object' || typeof (raw as Op).op !== 'string') {
      errors.push(`${where}: must be an object with an "op" name field`)
      return
    }
    const op = normalizeOpAliases(raw as Op)
    const def = REGISTRY.get(op.op)
    if (!def || (def.hidden && ctx.source !== 'ui')) {
      errors.push(`${where}: unknown op "${op.op}". Supported ops: [${opNames().join(', ')}]`)
      return
    }
    const error = def.validate(op, `${where} ${op.op}`)
    if (error) {
      errors.push(`${error}\n  usage: ${def.signature}`)
      return
    }
    planned.push([op, def])
    plan.push(`#${i} ${op.op}${op.target ? ` ${JSON.stringify(op.target)}` : ''}`)
  })
  if (errors.length > 0) {
    return failure(
      `${errors.join('\n')}\nNothing was applied (atomic): fix the op(s) and resend the whole batch. ${diag}`,
    )
  }
  if (ctx.dryRun) return { ok: true, results: [], summary: '', plan }

  const tr = editor.state.tr
  const schema = editor.schema
  const results: OpResult[] = []
  try {
    for (const [op, def] of planned) {
      const sel: SelRange = {
        from: tr.mapping.map(selection.from),
        to: tr.mapping.map(selection.to),
      }
      results.push(def.apply(op, { tr, schema, sel, ctx, editor }))
    }
  } catch (e) {
    const msg = e instanceof Error ? e.message : String(e)
    return failure(msg.includes('selection:') ? msg : `${msg} ${diag}`)
  }

  if (ctx.dryRunApply) {
    return { ok: true, results, summary: summarize(results), plan }
  }

  if (tr.steps.length > 0) {

    tr.setMeta('docsOps', { source: ctx.source ?? 'ai', ops: planned.map(([op]) => op.op) })

    const storage = editor.storage.trackChanges as { enabled: boolean; author: string } | undefined
    if (ctx.track && storage) {
      const prev = { enabled: storage.enabled, author: storage.author }
      storage.enabled = true
      storage.author = ctx.track.author
      try {
        editor.view.dispatch(tr)
      } finally {
        storage.enabled = prev.enabled
        storage.author = prev.author
      }
    } else {
      editor.view.dispatch(tr)
    }
  }
  return { ok: true, results, summary: summarize(results), plan }
}

export function runUiOps(editor: Editor, ops: Op[], opts: { focus?: boolean } = {}): boolean {
  const outcome = executeOps(editor, ops, { source: 'ui' })
  if (!outcome.ok) {
    console.error('runUiOps rejected', outcome.error)
    return false
  }
  if (opts.focus !== false) editor.commands.focus()
  return outcome.results.some((r) => r.changed > 0)
}
