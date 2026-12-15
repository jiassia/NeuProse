import { Extension, type Editor } from '@tiptap/core'
import { Fragment, type Mark as PmMark, type Node as PmNode } from '@tiptap/pm/model'
import {
  Plugin,
  PluginKey,
  TextSelection,
  type EditorState,
  type Transaction,
} from '@tiptap/pm/state'
import { TableMap, removeColumn } from '@tiptap/pm/tables'
import {
  AddMarkStep,
  canJoin,
  Mapping,
  RemoveMarkStep,
  ReplaceAroundStep,
  ReplaceStep,
} from '@tiptap/pm/transform'
import { authorName } from '../author-name'
import { charScaleEm, wordKerns } from '../line-metrics'
import type { StoryLocation } from './story-revisions'
import {
  gridColTwips,
  tblPrRestoreAttrs,
  tcPrRestoreAttrs,
  trPrRestoreAttrs,
} from './prop-change-restore'
import { columnWidthsPx, pctOf, reflowColumns } from '../ai/table-ops'

export interface RevisionRange {
  from: number
  to: number
  kind:
    | 'ins'
    | 'del'
    | 'pPrChange'
    | 'paraMarkDel'
    | 'paraMarkIns'
    | 'paraMarkRPrChange'
    | 'moveFrom'
    | 'moveTo'
    | 'rPrChange'
    | 'rowIns'
    | 'rowDel'
    | 'cellIns'
    | 'cellDel'
    | 'blockIns'
    | 'blockDel'
    | 'tblPrChange'
    | 'tblGridChange'
    | 'trPrChange'
    | 'tblPrExChange'
    | 'tcPrChange'
    | 'cellMerge'
    | 'numberingChange'
    | 'sectPrChange'
  author: string
  date?: string

  overlapped?: true

  moveId?: string

  story?: StoryLocation
}

export const TRACK_IGNORE = 'trackIgnore'

export const TRACK_AUTHOR = 'trackAuthor'

const recorderKey = new PluginKey('trackChangesRecorder')

export function activeTracking(state: EditorState): { author: string } | null {
  const storage = (recorderKey.get(state)?.spec as { storage?: TrackChangesStorage } | undefined)
    ?.storage
  return storage?.enabled ? { author: storage.author } : null
}

export const revisionDateNow = () => new Date().toISOString().replace(/\.\d{3}Z$/, 'Z')
const markRecord = (author: string, date: string) => JSON.stringify({ author, date })
const recordAuthor = (raw: unknown): string | null => {
  if (typeof raw !== 'string' || !raw) return null
  try {
    return String(JSON.parse(raw)?.author ?? '')
  } catch {
    return null
  }
}

export function withTrackMarker(
  raw: string | null,
  tag: string,
  container: string,
  author: string,
  date: string,
): string {
  const marker = `<${tag} w:id="" w:author="${xmlAttr(author)}" w:date="${date}"/>`
  if (raw && raw.endsWith(`</${container}>`))
    return raw.replace(`</${container}>`, `${marker}</${container}>`)
  return `<${container}>${marker}</${container}>`
}

const TRACKED_FORMAT_MARKS = new Set(['bold', 'italic', 'underline', 'strike', 'docTextStyle'])

export const TEXT_STYLE_FIELDS = [
  'color',
  'sizeHalfPoints',
  'font',
  'fontAscii',
  'charSpacingTwips',
  'charScaleEm',
  'highlight',
  'vertAlign',
  'styleId',
] as const

const PARAGRAPH_NODE_TYPES = new Set(['docParagraph', 'docHeading', 'docListItem'])
export const PARAGRAPH_FORMAT_FIELDS = [
  'align',
  'lineSpacing',
  'lineRule',
  'lineRawTwips',
  'indentLeft',
  'indentRight',
  'indentFirstLine',
  'indentFirstLineChars',
  'spaceBefore',
  'spaceAfter',
  'pageBreakBefore',
  'shadingFill',
  'borders',
  'tabStops',
  'dropCap',
  'bidi',
] as const
const PARAGRAPH_STRUCTURE_FIELDS = ['styleId', 'level', 'kind', 'numId', 'ilvl'] as const
const xmlAttr = (value: string) =>
  value.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;')

interface ParagraphSnapshot {
  type: string
  format: Record<string, unknown>
  styleId: unknown
  level: unknown
  kind: unknown
  numId: unknown
  ilvl: unknown
}

function paragraphSnapshot(node: PmNode): ParagraphSnapshot {
  const format: Record<string, unknown> = {}
  for (const field of PARAGRAPH_FORMAT_FIELDS) format[field] = node.attrs[field] ?? null
  return {
    type: node.type.name,
    format,
    styleId: node.attrs.styleId ?? null,
    level: node.attrs.level ?? null,
    kind: node.attrs.kind ?? null,
    numId: node.attrs.numId ?? null,
    ilvl: node.attrs.ilvl ?? null,
  }
}

function paragraphPropertiesChanged(before: PmNode, after: PmNode): boolean {
  if (before.type !== after.type) return true
  return [...PARAGRAPH_FORMAT_FIELDS, ...PARAGRAPH_STRUCTURE_FIELDS].some(
    (field) => (before.attrs[field] ?? null) !== (after.attrs[field] ?? null),
  )
}

function formatSnapshot(node: PmNode): Record<string, unknown> {
  const textStyle = node.marks.find((m) => m.type.name === 'docTextStyle')
  const snapshot: Record<string, unknown> = {
    bold: node.marks.some((m) => m.type.name === 'bold'),
    italic: node.marks.some((m) => m.type.name === 'italic'),
    underline: node.marks.some((m) => m.type.name === 'underline'),
    strike: node.marks.some((m) => m.type.name === 'strike'),
  }
  for (const field of TEXT_STYLE_FIELDS) {
    const value = textStyle?.attrs[field]
    if (value !== null && value !== undefined) snapshot[field] = value
  }
  return snapshot
}

function rejectedTextStyleAttrs(
  specAttrs: Record<string, unknown>,
  old: Record<string, unknown>,
  text: string,
): Record<string, unknown> {
  const next: Record<string, unknown> = {}
  for (const key of Object.keys(specAttrs)) next[key] = null
  for (const field of TEXT_STYLE_FIELDS) next[field] = old[field] ?? null
  for (const field of [
    'charScalePct',
    'caps',
    'dstrike',
    'vanishOwn',
    'kernHalfPoints',
    'positionHalfPoints',
    'shading',
    'rtl',
    'themeColor',
  ])
    next[field] = old[field] ?? null
  if (old.vanishOwn != null) next.vanish = old.vanishOwn
  next.cs = old.rtl ?? null
  const kern = old.kernHalfPoints as number | undefined
  const size = old.sizeHalfPoints as number | undefined
  next.kern = wordKerns(kern ?? undefined, size ?? undefined) ?? null
  const scale = old.charScalePct as number | undefined
  next.charScaleEm = scale ? charScaleEm(text, scale) : null
  return next
}

export function collectRevisions(doc: PmNode): RevisionRange[] {
  const out: RevisionRange[] = []

  const tableRevs: RevisionRange[] = []
  const suppressed: Array<{ from: number; to: number; kind: 'ins' | 'del' }> = []
  doc.forEach((node, pos) => {
    const revision = node.attrs?.blockRevision as {
      kind?: 'ins' | 'del'
      author?: string
      date?: string
    } | null
    if (!revision?.kind) return
    out.push({
      from: pos,
      to: pos + node.nodeSize,
      kind: revision.kind === 'ins' ? 'blockIns' : 'blockDel',
      author: revision.author ?? '',
      ...(revision.date ? { date: revision.date } : {}),
    })
    suppressed.push({ from: pos, to: pos + node.nodeSize, kind: revision.kind })
  })
  const propRev = (record: unknown, kind: RevisionRange['kind'], from: number, to: number) => {
    const info = pendingPropChange(record)
    if (info)
      tableRevs.push({
        from,
        to,
        kind,
        author: info.author,
        ...(info.date ? { date: info.date } : {}),
      })
  }
  doc.descendants((node, pos) => {
    const name = node.type.name
    const end = pos + node.nodeSize
    if (name === 'docTable') {
      propRev(node.attrs?.tblPrChange, 'tblPrChange', pos, end)

      const grid = pendingPropChange(node.attrs?.tblGridChange)
      const credit = pendingPropChange(node.attrs?.tblPrChange)
      if (grid)
        tableRevs.push({
          from: pos,
          to: end,
          kind: 'tblGridChange',
          author: grid.author || credit?.author || '',
          ...((grid.date ?? credit?.date) ? { date: grid.date ?? credit!.date } : {}),
        })
      return
    }
    if (name !== 'docTableRow' && name !== 'docTableCell' && name !== 'docTableHeader') return
    const isRow = name === 'docTableRow'
    if (isRow) {
      propRev(node.attrs?.trPrChange, 'trPrChange', pos, end)
      propRev(node.attrs?.tblPrExChange, 'tblPrExChange', pos, end)
    } else {
      propRev(node.attrs?.tcPrChange, 'tcPrChange', pos, end)
      propRev(node.attrs?.cellMerge, 'cellMerge', pos, end)
    }
    const rev = (isRow ? node.attrs?.rowRevision : node.attrs?.cellRevision) as {
      kind?: 'ins' | 'del'
      author?: string
      date?: string
    } | null
    if (!rev?.kind) return
    tableRevs.push({
      from: pos,
      to: pos + node.nodeSize,
      kind: isRow
        ? rev.kind === 'ins'
          ? 'rowIns'
          : 'rowDel'
        : rev.kind === 'ins'
          ? 'cellIns'
          : 'cellDel',
      author: rev.author ?? '',
      ...(rev.date ? { date: rev.date } : {}),
    })
    suppressed.push({ from: pos, to: pos + node.nodeSize, kind: rev.kind })
  })
  const isSuppressed = (pos: number, kind: 'ins' | 'del') =>
    suppressed.some((s) => pos >= s.from && pos < s.to && s.kind === kind)

  const moveParas: Array<{
    from: number
    to: number
    kind: 'moveFrom' | 'moveTo'
    hasRuns?: boolean
  }> = []
  const credit = (raw: string | null): { author: string; date?: string } => {
    try {
      const parsed = raw ? JSON.parse(raw) : null
      return { author: parsed?.author ?? '', ...(parsed?.date ? { date: parsed.date } : {}) }
    } catch {
      return { author: '' }
    }
  }
  doc.descendants((node, pos) => {
    const range = { from: pos, to: pos + node.nodeSize }
    const sectPrChange = node.attrs?.sectPrChange as string | null | undefined
    if (sectPrChange && !sectPrChange.includes('"resolved"'))
      out.push({ ...range, kind: 'sectPrChange', ...credit(sectPrChange) })
    if (!PARAGRAPH_NODE_TYPES.has(node.type.name)) return
    const numberingChange = node.attrs?.numberingChange as string | null
    if (numberingChange) out.push({ ...range, kind: 'numberingChange', ...credit(numberingChange) })
    const pPrChange = node.attrs?.pPrChange as string | null
    const paraMarkDel = node.attrs?.paraMarkDel as string | null
    const paraMarkIns = node.attrs?.paraMarkIns as string | null
    const paraMarkRPrChange = node.attrs?.paraMarkRPrChange as string | null
    const moveRevision = node.attrs?.moveRevision as string | null
    if (pPrChange) out.push({ ...range, kind: 'pPrChange', ...credit(pPrChange) })
    if (paraMarkDel) out.push({ ...range, kind: 'paraMarkDel', ...credit(paraMarkDel) })
    if (paraMarkIns) out.push({ ...range, kind: 'paraMarkIns', ...credit(paraMarkIns) })
    if (paraMarkRPrChange && !paraMarkRPrChange.includes('"resolved"'))
      out.push({ ...range, kind: 'paraMarkRPrChange', ...credit(paraMarkRPrChange) })
    if (moveRevision === 'from' || moveRevision === 'to')
      moveParas.push({
        ...range,
        kind: moveRevision === 'from' ? 'moveFrom' : 'moveTo',

        hasRuns: !!(paraMarkDel || paraMarkIns),
      })
  })
  const moveKindAt = (pos: number, kind: 'ins' | 'del'): 'moveFrom' | 'moveTo' | null => {
    const para = moveParas.find((m) => pos >= m.from && pos < m.to)
    if (!para) return null
    const match = para.kind === 'moveFrom' ? kind === 'del' : kind === 'ins'
    if (match) para.hasRuns = true
    return match ? para.kind : null
  }

  const formatRevs: RevisionRange[] = []
  doc.descendants((node, pos) => {
    if (!node.isInline) return
    const rpr = node.isText ? node.marks.find((m) => m.type.name === 'rprChange') : undefined
    if (rpr) {
      const author = String(rpr.attrs.author ?? '')
      const prev = formatRevs[formatRevs.length - 1]
      if (prev && prev.to === pos && prev.author === author) {
        prev.to = pos + node.nodeSize
      } else {
        formatRevs.push({
          from: pos,
          to: pos + node.nodeSize,
          kind: 'rPrChange',
          author,
          ...(rpr.attrs.date ? { date: String(rpr.attrs.date) } : {}),
        })
      }
    }

    const marks: Array<['ins' | 'del', PmMark]> = []
    const del = node.marks.find((m) => m.type.name === 'del')
    const ins = node.marks.find((m) => m.type.name === 'ins')
    if (del) marks.push(['del', del])
    if (ins) marks.push(['ins', ins])
    const overlapped = marks.length === 2
    for (const [textKind, src] of marks) {
      if (isSuppressed(pos, textKind)) continue
      const moveId = src.attrs.move ? String(src.attrs.move) : undefined
      const paraKind = moveKindAt(pos, textKind)
      const kind = moveId ? (textKind === 'del' ? 'moveFrom' : 'moveTo') : (paraKind ?? textKind)
      const author = String(src.attrs.author ?? '')
      const prev = out
        .slice(-2)
        .find(
          (r) =>
            r.to === pos &&
            r.kind === kind &&
            r.author === author &&
            !!r.overlapped === overlapped &&
            r.moveId === moveId,
        )
      if (prev) {
        prev.to = pos + node.nodeSize
      } else {
        out.push({
          from: pos,
          to: pos + node.nodeSize,
          kind,
          author,
          ...(src.attrs.date ? { date: String(src.attrs.date) } : {}),
          ...(overlapped ? { overlapped: true } : {}),
          ...(moveId ? { moveId } : {}),
        })
      }
    }
  })

  for (const m of moveParas)
    if (!m.hasRuns) out.push({ from: m.from, to: m.to, kind: m.kind, author: '' })
  out.push(...formatRevs, ...tableRevs)
  return out.sort((a, b) => a.from - b.from)
}

function pendingPropChange(
  record: unknown,
): { author: string; date?: string; oldXml?: string } | null {
  if (!record || typeof record !== 'object') return null
  const r = record as { author?: string; date?: string; oldXml?: string; resolved?: string }
  if (r.resolved) return null
  return {
    author: r.author ?? '',
    ...(r.date ? { date: r.date } : {}),
    ...(r.oldXml ? { oldXml: r.oldXml } : {}),
  }
}

const PROP_CHANGE_ATTR: Partial<Record<RevisionRange['kind'], string>> = {
  tblPrChange: 'tblPrChange',
  tblGridChange: 'tblGridChange',
  trPrChange: 'trPrChange',
  tblPrExChange: 'tblPrExChange',
  tcPrChange: 'tcPrChange',
  cellMerge: 'cellMerge',
}

function withRowRecord(raw: unknown, kind: 'ins' | 'del', author: string, date: string): string {
  const record = `<w:${kind} w:id="" w:author="${xmlAttr(author)}" w:date="${date}"/>`
  const base =
    typeof raw === 'string' && /^<w:trPr(?:\s[^>]*)?>[\s\S]*<\/w:trPr>$/.test(raw)
      ? raw.replace(/<w:(?:ins|del)\b[^>]*\/>|<w:(?:ins|del)\b[^>]*>[\s\S]*?<\/w:(?:ins|del)>/g, '')
      : '<w:trPr></w:trPr>'
  const at = base.search(/<w:trPrChange\b|<\/w:trPr>/)
  return base.slice(0, at) + record + base.slice(at)
}

function stripTrackMarker(raw: string | null, tag: string, container: string): string | null {
  if (!raw) return raw
  const out = raw
    .replace(new RegExp(`<${tag}[^>]*/>`, 'g'), '')
    .replace(new RegExp(`<${tag}[^>]*>[\\s\\S]*?</${tag}>`, 'g'), '')
  if (new RegExp(`^<${container}(?:\\s[^>]*)?>\\s*</${container}>$`).test(out)) return null
  return out
}

export function revisionCount(ranges: Array<Pick<RevisionRange, 'moveId'>>): number {
  const moves = new Set<string>()
  let n = 0
  for (const r of ranges) {
    if (r.moveId) moves.add(r.moveId)
    else n++
  }
  return n + moves.size
}

function withMovePairs(doc: PmNode, ranges: RevisionRange[]): RevisionRange[] {
  if (!ranges.some((r) => r.kind === 'moveFrom' || r.kind === 'moveTo')) return ranges
  const live = collectRevisions(doc)
  const same = (a: RevisionRange, b: RevisionRange) =>
    a.kind === b.kind && a.from === b.from && a.to === b.to
  const ids = new Set<string>()
  for (const r of ranges) {
    const id = r.moveId ?? live.find((l) => same(l, r))?.moveId
    if (id) ids.add(id)
  }
  if (ids.size === 0) return ranges
  const out = [...ranges]
  for (const l of live)
    if (l.moveId && ids.has(l.moveId) && !out.some((o) => same(o, l))) out.push(l)
  return out
}

export function applyRevisions(
  editor: Editor,
  ranges: RevisionRange[],
  mode: 'accept' | 'reject',
): void {
  if (ranges.length === 0) return
  const { state } = editor
  const tr = state.tr
  tr.setMeta(TRACK_IGNORE, true)

  for (const r of withMovePairs(state.doc, ranges).sort((a, b) => b.from - a.from)) {
    if (r.kind === 'blockIns' || r.kind === 'blockDel') {
      const revisionKind = r.kind === 'blockIns' ? 'ins' : 'del'
      const removeNode = mode === 'accept' ? revisionKind === 'del' : revisionKind === 'ins'
      const nodePos = tr.mapping.map(r.from, -1)
      const node = tr.doc.nodeAt(nodePos)
      if (!node) continue
      if (removeNode) {
        if (tr.doc.childCount > 1) tr.delete(nodePos, nodePos + node.nodeSize)
      } else {
        tr.setNodeMarkup(nodePos, undefined, {
          ...node.attrs,
          blockRevision: null,
          paraMarkIns: null,
          paraMarkDel: null,
        })

        const markType = state.schema.marks[revisionKind]
        if (markType) {
          const from = nodePos
          const to = nodePos + node.nodeSize
          if (tr.doc.rangeHasMark(from, to, markType)) tr.removeMark(from, to, markType)
        }
      }
      continue
    }

    if (r.kind === 'numberingChange' || r.kind === 'sectPrChange') {

      const pos = tr.mapping.map(r.from, -1)
      const node = tr.doc.nodeAt(pos)
      const raw = node?.attrs?.[r.kind] as string | null | undefined
      if (!node || !raw) continue

      const keep = mode === 'reject' || raw.includes('"trailing":true')
      const next =
        !keep || r.kind === 'numberingChange'
          ? null
          : JSON.stringify({ ...JSON.parse(raw), resolved: mode })
      tr.setNodeMarkup(pos, undefined, { ...node.attrs, [r.kind]: next })
      continue
    }

    const propAttr = PROP_CHANGE_ATTR[r.kind]
    if (propAttr) {
      const mapped = tr.mapping.mapResult(r.from, -1)
      const node = tr.doc.nodeAt(mapped.pos)
      const record = node?.attrs?.[propAttr] as { oldXml?: string } | null | undefined
      if (mapped.deleted || !node || !record) continue
      const pos = mapped.pos
      if (mode === 'accept') {
        tr.setNodeMarkup(pos, undefined, { ...node.attrs, [propAttr]: null })
        continue
      }

      const resolved = { ...record, resolved: 'reject' }
      const oldXml = record.oldXml ?? ''
      if (r.kind === 'tblPrChange') {
        tr.setNodeMarkup(pos, undefined, {
          ...node.attrs,
          ...tblPrRestoreAttrs(oldXml),
          [propAttr]: resolved,
        })
      } else if (r.kind === 'tblGridChange') {
        tr.setNodeMarkup(pos, undefined, { ...node.attrs, [propAttr]: resolved })
        const twips = gridColTwips(oldXml)
        const map = TableMap.get(node)
        if (twips.length === map.width) {
          const widths = twips.map((w) => Math.max(1, Math.round(w / 15)))
          reflowColumns(tr, pos, widths, pctOf(node, map, widths))
        }
      } else if (r.kind === 'trPrChange') {
        tr.setNodeMarkup(pos, undefined, {
          ...node.attrs,
          ...trPrRestoreAttrs(oldXml),
          [propAttr]: resolved,
        })
      } else if (r.kind === 'tcPrChange') {
        tr.setNodeMarkup(pos, undefined, {
          ...node.attrs,
          ...tcPrRestoreAttrs(oldXml),
          [propAttr]: resolved,
        })
      } else if (r.kind === 'cellMerge') {
        tr.setNodeMarkup(pos, undefined, { ...node.attrs, [propAttr]: resolved })
        unmergeCellRows(tr, pos)
      } else {
        tr.setNodeMarkup(pos, undefined, { ...node.attrs, [propAttr]: resolved })
      }
      continue
    }

    if (r.kind === 'pPrChange') {
      const $pos = state.doc.resolve(r.from + 1)
      if ($pos.parent.attrs && $pos.parent.attrs.pPrChange != null) {
        const nodePos = $pos.before($pos.depth)
        if (mode === 'reject') {
          const oldFormatStr = $pos.parent.attrs.pPrChange as string
          let old: Record<string, unknown> = {}
          try {
            const info = JSON.parse(oldFormatStr)
            old = (info?.old ?? {}) as Record<string, unknown>
            if (info?.oldAlign !== undefined) old = { ...old, align: info.oldAlign }
          } catch {

          }
          const oldFormat = (
            old.format && typeof old.format === 'object' ? old.format : old
          ) as Record<string, unknown>
          const restore: Record<string, unknown> = {}
          for (const field of PARAGRAPH_FORMAT_FIELDS) restore[field] = oldFormat[field] ?? null
          const hasStructureSnapshot = typeof old.type === 'string'
          if (hasStructureSnapshot) {
            for (const field of PARAGRAPH_STRUCTURE_FIELDS) restore[field] = old[field] ?? null
          }
          const oldTypeName = typeof old.type === 'string' ? old.type : $pos.parent.type.name
          const oldType = state.schema.nodes[oldTypeName] ?? $pos.parent.type
          tr.setNodeMarkup(nodePos, oldType, {
            ...$pos.parent.attrs,
            pPrChange: null,
            ...restore,
          })
        } else {

          tr.setNodeMarkup(nodePos, undefined, { ...$pos.parent.attrs, pPrChange: null })
        }
      }
      continue
    }

    if (r.kind === 'rPrChange') {

      state.doc.nodesBetween(r.from, r.to, (node, pos) => {
        if (!node.isText) return
        const from = tr.mapping.map(Math.max(pos, r.from), 1)
        const to = tr.mapping.map(Math.min(pos + node.nodeSize, r.to), -1)
        if (from >= to) return
        const rpr = node.marks.find((m) => m.type.name === 'rprChange')
        const ts = node.marks.find((m) => m.type.name === 'docTextStyle')
        if (mode === 'reject' && rpr) {
          const old = (rpr.attrs.old ?? {}) as Record<string, unknown>
          for (const flag of ['bold', 'italic', 'underline', 'strike'] as const) {
            const markType = state.schema.marks[flag]
            if (!markType) continue
            if (old[flag]) tr.addMark(from, to, markType.create())
            else tr.removeMark(from, to, markType)
          }
          const tsType = state.schema.marks.docTextStyle
          if (tsType) {
            const nextAttrs = rejectedTextStyleAttrs(tsType.spec.attrs ?? {}, old, node.text ?? '')
            const oldRPr = rpr.attrs.oldRPr as string | null

            if (oldRPr != null) nextAttrs.rawRPr = oldRPr ? `<w:rPr>${oldRPr}</w:rPr>` : null
            if (ts) nextAttrs.tblRun = ts.attrs.tblRun ?? null
            const hasAny = Object.values(nextAttrs).some((v) => v !== null && v !== undefined)
            if (ts || hasAny) tr.addMark(from, to, tsType.create(nextAttrs))
          }
        }
        if (ts?.attrs.rawRPr && /<w:rPrChange/.test(String(ts.attrs.rawRPr))) {
          const raw = String(ts.attrs.rawRPr).replace(
            /<w:rPrChange[\s\S]*?<\/w:rPrChange>|<w:rPrChange[^>]*\/>/,
            '',
          )

          const cur = mode === 'reject' ? null : ts
          if (cur) tr.addMark(from, to, cur.type.create({ ...cur.attrs, rawRPr: raw }))
          else if (mode === 'reject') { /* Leave document content unchanged in this branch. */ }
        }
      })
      const mf = tr.mapping.map(r.from, 1)
      const mt = tr.mapping.map(r.to, -1)
      if (mf < mt) tr.removeMark(mf, mt, state.schema.marks.rprChange)
      continue
    }

    if (r.kind === 'paraMarkRPrChange') {
      const pos = tr.mapping.map(r.from, 1)
      const node = tr.doc.nodeAt(pos)
      const raw = node?.attrs?.paraMarkRPrChange as string | null | undefined
      if (!node || !raw) continue

      const next =
        mode === 'accept' ? null : JSON.stringify({ ...JSON.parse(raw), resolved: 'reject' })
      tr.setNodeMarkup(pos, undefined, { ...node.attrs, paraMarkRPrChange: next })
      continue
    }

    if (r.kind === 'paraMarkDel' || r.kind === 'paraMarkIns') {

      const pos = tr.mapping.map(r.from, 1)
      const node = tr.doc.nodeAt(pos)
      if (!node || !node.attrs?.[r.kind]) continue

      tr.setNodeMarkup(pos, undefined, { ...node.attrs, [r.kind]: null, moveRevision: null })
      const join = (mode === 'accept') === (r.kind === 'paraMarkDel')
      const after = pos + node.nodeSize
      if (join && tr.doc.resolve(after).nodeAfter?.isTextblock && canJoin(tr.doc, after))
        tr.join(after)
      continue
    }

    if (
      r.kind === 'rowIns' ||
      r.kind === 'rowDel' ||
      r.kind === 'cellIns' ||
      r.kind === 'cellDel'
    ) {
      const isRow = r.kind === 'rowIns' || r.kind === 'rowDel'
      const revKind = r.kind === 'rowIns' || r.kind === 'cellIns' ? 'ins' : 'del'
      const removeNode = mode === 'accept' ? revKind === 'del' : revKind === 'ins'

      const mapped = tr.mapping.mapResult(r.from, 1)
      const from = mapped.pos
      const to = tr.mapping.map(r.to, -1)
      const node = tr.doc.nodeAt(from)
      if (mapped.deleted || !node || to <= from) continue
      if (removeNode && isRow) {

        const $pos = tr.doc.resolve(from)
        if ($pos.parent.childCount <= 1) tr.delete($pos.before(), $pos.after())
        else tr.delete(from, to)
      } else if (removeNode) {
        const cellPos = from
        const cell = node
        if (!cell.attrs.cellRevision) continue
        const $cell = tr.doc.resolve(cellPos)
        const tablePos = $cell.before($cell.depth - 1)
        const table = $cell.node($cell.depth - 1)
        const map = TableMap.get(table)
        const rect = map.findCell(cellPos - tablePos - 1)
        const wholeColumn =
          map.width > 1 &&
          rect.right - rect.left === 1 &&
          Array.from({ length: map.height }, (_, row) =>
            table.nodeAt(map.map[row * map.width + rect.left]!),
          ).every((c) => (c?.attrs.cellRevision as { kind?: string } | null)?.kind === revKind)
        if (wholeColumn) {
          const widths = columnWidthsPx(table, map)
          const pct = pctOf(table, map, widths)
          removeColumn(tr, { ...rect, map, table, tableStart: tablePos + 1 }, rect.left)
          reflowColumns(
            tr,
            tablePos,
            widths?.filter((_, col) => col !== rect.left) ?? null,
            pct.filter((_, col) => col !== rect.left),
          )
          continue
        }

        tr.setNodeMarkup(cellPos, undefined, {
          ...cell.attrs,
          cellRevision: null,
          rawTcPr: stripTrackMarker(
            cell.attrs.rawTcPr as string | null,
            revKind === 'ins' ? 'w:cellIns' : 'w:cellDel',
            'w:tcPr',
          ),
        })
        const empty = state.schema.nodes.docParagraph.createAndFill()
        if (empty) tr.replaceWith(cellPos + 1, cellPos + cell.nodeSize - 1, empty)
      } else {

        const attrs = isRow
          ? {
              ...node.attrs,
              rowRevision: null,
              rawTrPr: stripTrackMarker(
                node.attrs.rawTrPr as string | null,
                revKind === 'ins' ? 'w:ins' : 'w:del',
                'w:trPr',
              ),
            }
          : {
              ...node.attrs,
              cellRevision: null,
              rawTcPr: stripTrackMarker(
                node.attrs.rawTcPr as string | null,
                revKind === 'ins' ? 'w:cellIns' : 'w:cellDel',
                'w:tcPr',
              ),
            }
        tr.setNodeMarkup(from, undefined, attrs)
        const markType = state.schema.marks[revKind]
        if (markType) tr.removeMark(from + 1, to - 1, markType)
      }
      continue
    }

    const textKind = r.kind === 'moveFrom' ? 'del' : r.kind === 'moveTo' ? 'ins' : r.kind
    if (r.kind === 'moveFrom' || r.kind === 'moveTo') {
      const block = state.doc.nodeAt(r.from)
      if (block && PARAGRAPH_NODE_TYPES.has(block.type.name) && r.to === r.from + block.nodeSize) {

        const pos = tr.mapping.map(r.from, 1)
        const node = tr.doc.nodeAt(pos)
        if (!node?.attrs?.moveRevision) continue
        const drop = (mode === 'accept') === (r.kind === 'moveFrom')
        if (drop && tr.doc.resolve(pos).parent.childCount > 1) tr.delete(pos, pos + node.nodeSize)
        else tr.setNodeMarkup(pos, undefined, { ...node.attrs, moveRevision: null })
        continue
      }
      const $para = state.doc.resolve(r.from)
      if ($para.parent.attrs?.moveRevision)
        tr.setNodeMarkup($para.before(), undefined, { ...$para.parent.attrs, moveRevision: null })
    }

    const from = tr.mapping.map(r.from, 1)
    const to = tr.mapping.map(r.to, -1)
    if (from >= to) continue
    const removeText = mode === 'accept' ? textKind !== 'ins' : textKind !== 'del'
    if (removeText) {

      const $from = tr.doc.resolve(from)
      const $to = tr.doc.resolve(to)
      if (
        $from.parent.isTextblock &&
        $from.sameParent($to) &&
        from === $from.start() &&
        to === $to.end() &&
        $from.depth === 1 &&
        tr.doc.childCount > 1
      ) {
        tr.delete($from.before(), $to.after())
      } else {
        tr.delete(from, to)
      }
    } else if (mode === 'accept') {
      tr.removeMark(from, to, state.schema.marks.ins)
    } else {
      tr.removeMark(from, to, state.schema.marks.del)
    }
  }
  editor.view.dispatch(tr)
}

function unmergeCellRows(tr: Transaction, cellPos: number): void {
  const $cell = tr.doc.resolve(cellPos)
  const table = $cell.node(-1)
  const tableStart = $cell.start(-1)
  const map = TableMap.get(table)
  const rect = map.findCell(cellPos - tableStart)
  if (rect.bottom - rect.top <= 1) return
  const cell = tr.doc.nodeAt(cellPos)!
  tr.setNodeMarkup(cellPos, undefined, { ...cell.attrs, rowspan: 1 })
  const rowEnds: number[] = []
  let offset = 0
  table.forEach((row) => {
    offset += row.nodeSize
    rowEnds.push(tableStart + offset - 1)
  })

  for (let row = rect.bottom - 1; row > rect.top; row--) {
    let insertAt = rowEnds[row]
    for (let col = rect.right; col < map.width; col++) {
      const idx = row * map.width + col
      const pos = map.map[idx]!
      if (row > 0 && map.map[idx - map.width] === pos) continue
      if (col > 0 && map.map[idx - 1] === pos) continue
      insertAt = tableStart + pos
      break
    }
    const empty = cell.type.createAndFill({
      colspan: rect.right - rect.left,
      colwidth: cell.attrs.colwidth,
    })
    if (empty) tr.insert(insertAt, empty)
  }
}

export function acceptAllRevisions(editor: Editor): void {
  applyRevisions(editor, collectRevisions(editor.state.doc), 'accept')
}

export function rejectAllRevisions(editor: Editor): void {
  applyRevisions(editor, collectRevisions(editor.state.doc), 'reject')
}

export function applyRevisionsBy(editor: Editor, author: string, mode: 'accept' | 'reject'): void {
  applyRevisions(
    editor,
    collectRevisions(editor.state.doc).filter((r) => r.author === author),
    mode,
  )
}

function currentRevision(editor: Editor): RevisionRange | null {
  const ranges = collectRevisions(editor.state.doc)
  if (ranges.length === 0) return null
  const head = editor.state.selection.head
  return (
    ranges.find((r) => head >= r.from && head <= r.to) ??
    ranges.find((r) => r.from > head) ??
    ranges[0]
  )
}

export function acceptCurrentRevision(editor: Editor): boolean {
  const r = currentRevision(editor)
  if (!r) return false
  applyRevisions(editor, [r], 'accept')
  return true
}

export function rejectCurrentRevision(editor: Editor): boolean {
  const r = currentRevision(editor)
  if (!r) return false
  applyRevisions(editor, [r], 'reject')
  return true
}

export function nextRevision(editor: Editor, dir: 1 | -1): RevisionRange | null {
  const ranges = collectRevisions(editor.state.doc)
  if (ranges.length === 0) return null

  const anchor = editor.state.selection.from
  return dir === 1
    ? (ranges.find((r) => r.from > anchor) ?? ranges[0])
    : ([...ranges].reverse().find((r) => r.from < anchor) ?? ranges[ranges.length - 1])
}

export function selectRevision(editor: Editor, target: RevisionRange): void {
  const tr = editor.state.tr

  tr.setSelection(TextSelection.between(tr.doc.resolve(target.from), tr.doc.resolve(target.to)))
  tr.scrollIntoView()
  tr.setMeta(TRACK_IGNORE, true)
  editor.view.dispatch(tr)
}

export function gotoRevision(editor: Editor, dir: 1 | -1): RevisionRange | null {
  const target = nextRevision(editor, dir)
  if (target) selectRevision(editor, target)
  return target
}

export interface TrackChangesStorage {
  enabled: boolean
  author: string

  trackMoves: boolean

  trackFormatting: boolean
}

declare module '@tiptap/core' {
  interface Storage {
    trackChanges: TrackChangesStorage
  }
}

export const TrackChangesExtension = Extension.create<object, TrackChangesStorage>({
  name: 'trackChanges',

  addStorage() {
    return { enabled: false, author: authorName(), trackMoves: true, trackFormatting: true }
  },

  addKeyboardShortcuts() {
    const storage = this.storage
    const moveCaret = (pos: number) =>
      this.editor.commands.command(({ tr, dispatch }) => {
        tr.setSelection(TextSelection.create(tr.doc, pos))
        if (dispatch) dispatch(tr)
        return true
      })

    const skipStruckRun = (dir: -1 | 1): boolean => {
      if (!storage.enabled) return false
      const { state, view } = this.editor
      const { selection, schema } = state
      const delType = schema.marks.del
      if (!delType || !selection.empty) return false
      const $pos = selection.$from
      const size = $pos.parent.content.size
      if (dir === -1 ? $pos.parentOffset === 0 : $pos.parentOffset >= size) return false
      const isStruck = (offset: number): boolean => {
        const index = $pos.parent.childAfter(offset).index
        const child = $pos.parent.maybeChild(index)
        return !!child?.marks.some((mark) => mark.type === delType)
      }
      if (!isStruck(dir === -1 ? $pos.parentOffset - 1 : $pos.parentOffset)) return false
      const blockStart = $pos.start()
      let offset = $pos.parentOffset + dir
      if (dir === -1) while (offset > 0 && isStruck(offset - 1)) offset -= 1
      else while (offset < size && isStruck(offset)) offset += 1
      const runEdge = blockStart + offset
      if (offset === 0 || offset === size) {

        view.dispatch(state.tr.setSelection(TextSelection.create(state.doc, runEdge)))
        return true
      }
      moveCaret(runEdge)
      return dir === -1
        ? this.editor.commands.deleteRange({ from: runEdge - 1, to: runEdge })
        : this.editor.commands.deleteRange({ from: runEdge, to: runEdge + 1 })
    }

    const joinParagraphMark = (dir: -1 | 1): boolean => {
      if (!storage.enabled) return false
      const { state, view } = this.editor
      const { selection } = state
      if (!selection.empty) return false
      const $pos = selection.$from
      if (!PARAGRAPH_NODE_TYPES.has($pos.parent.type.name)) return false
      const atEdge =
        dir === -1 ? $pos.parentOffset === 0 : $pos.parentOffset === $pos.parent.content.size
      if (!atEdge) return false
      const boundary = dir === -1 ? $pos.before() : $pos.after()
      const $boundary = state.doc.resolve(boundary)
      const first = dir === -1 ? $boundary.nodeBefore : $pos.parent
      const second = dir === -1 ? $pos.parent : $boundary.nodeAfter
      if (
        !first ||
        !second ||
        !PARAGRAPH_NODE_TYPES.has(first.type.name) ||
        !PARAGRAPH_NODE_TYPES.has(second.type.name)
      )
        return false
      const firstPos = boundary - first.nodeSize
      const firstEnd = boundary - 1
      if (recordAuthor(first.attrs.paraMarkIns) === storage.author) {
        if (!canJoin(state.doc, boundary)) return false
        const tr = state.tr.setMeta(TRACK_IGNORE, true)
        tr.join(boundary)

        tr.setNodeMarkup(firstPos, undefined, {
          ...first.attrs,
          paraMarkIns: second.attrs.paraMarkIns,
          paraMarkDel: second.attrs.paraMarkDel,
          paraMarkRPrChange: second.attrs.paraMarkRPrChange,
        })
        tr.setSelection(TextSelection.create(tr.doc, firstEnd))
        view.dispatch(tr)
        return true
      }
      if (first.attrs.paraMarkDel) {
        if (dir === -1) {
          moveCaret(firstEnd)
          if (first.content.size === 0) return true
          return (
            skipStruckRun(-1) ||
            this.editor.commands.deleteRange({ from: firstEnd - 1, to: firstEnd })
          )
        }
        const secondStart = boundary + 1
        moveCaret(secondStart)
        if (second.content.size === 0) return true
        return (
          skipStruckRun(1) ||
          this.editor.commands.deleteRange({ from: secondStart, to: secondStart + 1 })
        )
      }
      const tr = state.tr.setMeta(TRACK_IGNORE, true)
      tr.setNodeMarkup(firstPos, undefined, {
        ...first.attrs,
        paraMarkDel: markRecord(storage.author, revisionDateNow()),
      })
      tr.setSelection(TextSelection.create(tr.doc, firstEnd))
      view.dispatch(tr)
      return true
    }
    return {
      Backspace: () => joinParagraphMark(-1) || skipStruckRun(-1),
      Delete: () => joinParagraphMark(1) || skipStruckRun(1),
    }
  },

  addProseMirrorPlugins() {
    const storage = this.storage
    const editor = this.editor

    let pendingIme: { from: number; to: number; base: PmNode; mapping: Mapping } | null = null

    let lastCut: {
      key: string
      delMark: PmMark
      ranges: Array<{ from: number; to: number }>

      doc: PmNode
    } | null = null

    let armed: { event: 'cut' | 'paste' | 'drop'; at: number } | null = null
    const arm = (event: 'cut' | 'paste' | 'drop') => () => {
      armed = { event, at: Date.now() }
      return false
    }
    const sliceKey = (fragment: Fragment) =>
      fragment.textBetween(0, fragment.size, '\u2029', '\ufffc')
    const newMoveId = () => `move${Date.now() % 1e9}${Math.floor(Math.random() * 1e3)}`

    const inlineText = (
      doc: PmNode,
      from: number,
      to: number,
    ): { text: string; children: PmNode[] } | null => {
      if (from >= to) return { text: '', children: [] }
      const $from = doc.resolve(from)
      if (!$from.sameParent(doc.resolve(to)) || !$from.parent.isTextblock) return null
      let ok = true
      let text = ''
      const children: PmNode[] = []
      doc.nodesBetween(from, to, (node, pos) => {
        if (!node.isInline) return true
        if (node.isText) {
          const a = Math.max(from - pos, 0)
          const b = Math.min(to - pos, node.text!.length)
          const cut = a > 0 || b < node.text!.length ? node.cut(a, b) : node
          text += cut.text
          children.push(cut)
        } else if (node.isLeaf && node.nodeSize === 1) {
          text += '￼'
          children.push(node)
        } else ok = false
        return false
      })
      return ok ? { text, children } : null
    }
    return [
      new Plugin({
        key: recorderKey,
        storage,
        props: {
          handleDOMEvents: {
            cut: arm('cut'),
            paste: arm('paste'),
            drop: arm('drop'),
            copy: () => {
              lastCut = null
              return false
            },

            compositionend: (view) => {
              setTimeout(() => {
                if (pendingIme && !view.isDestroyed && !view.composing) view.dispatch(view.state.tr)
              }, 0)
              return false
            },
          },
        },
        appendTransaction: (transactions, oldState, newState) => {
          if (!storage.enabled) {
            pendingIme = null
            return null
          }
          if (pendingIme) {
            for (const transaction of transactions) {
              pendingIme.from = transaction.mapping.map(pendingIme.from, -1)
              pendingIme.to = transaction.mapping.map(pendingIme.to, 1)
              pendingIme.mapping.appendMapping(transaction.mapping)
            }
          }
          if (lastCut) {
            for (const transaction of transactions) {
              if (transaction.before !== lastCut.doc) continue
              lastCut.ranges = lastCut.ranges.map((r) => ({
                from: transaction.mapping.map(r.from, -1),
                to: transaction.mapping.map(r.to, 1),
              }))
              lastCut.doc = transaction.doc
            }
          }
          const tracked = transactions.filter(
            (t) => t.docChanged && !t.getMeta(TRACK_IGNORE) && !t.getMeta('history$'),
          )
          let composing = false
          try {
            composing = Boolean(editor.view?.composing)
          } catch {

          }

          if (!composing && tracked.length > 0 && tracked.every((t) => t.getMeta('composition'))) {
            composing = true
          }
          const flush = composing ? null : pendingIme
          if (!composing) pendingIme = null
          if (tracked.length === 0 && !flush) return null

          const insType = newState.schema.marks.ins
          const delType = newState.schema.marks.del
          if (!insType || !delType) return null

          const steps = tracked.flatMap((t) =>
            t.steps.map((step, i) => ({ step, docBefore: t.docs[i] })),
          )
          const mapping = new Mapping(steps.map(({ step }) => step.getMap()))

          let spanFrom = Infinity
          let spanTo = -Infinity
          let unbounded = false
          steps.forEach(({ step }, idx) => {
            const tail = mapping.slice(idx + 1)
            let ranged = false
            step.getMap().forEach((_oldStart, _oldEnd, from, to) => {
              ranged = true
              spanFrom = Math.min(spanFrom, tail.map(from, -1))
              spanTo = Math.max(spanTo, tail.map(to, 1))
            })
            if (ranged) return
            if (step instanceof AddMarkStep || step instanceof RemoveMarkStep) {
              spanFrom = Math.min(spanFrom, tail.map(step.from, -1))
              spanTo = Math.max(spanTo, tail.map(step.to, 1))
            } else {

              const pos = (step as unknown as { pos?: number }).pos
              if (typeof pos === 'number') {
                spanFrom = Math.min(spanFrom, tail.map(pos, -1))
                spanTo = Math.max(spanTo, tail.map(pos, 1) + 1)
              } else unbounded = true
            }
          })

          if (composing) {
            if (spanFrom <= spanTo && !unbounded) {
              const from = Math.max(0, spanFrom)
              const to = Math.min(newState.doc.content.size, spanTo)
              if (pendingIme) {
                pendingIme.from = Math.min(pendingIme.from, from)
                pendingIme.to = Math.max(pendingIme.to, to)
              } else {
                pendingIme = {
                  from,
                  to,
                  base: oldState.doc,
                  mapping: new Mapping(transactions.flatMap((t) => t.mapping.maps)),
                }
              }
            }
            return null
          }

          let newFrom = 0
          let newTo = 0
          let oldFrom = 0
          let oldTo = 0
          if (unbounded) {
            newTo = newState.doc.content.size
            oldTo = oldState.doc.content.size
          } else if (spanFrom <= spanTo) {
            newFrom = Math.max(0, spanFrom - 1)
            newTo = Math.min(newState.doc.content.size, spanTo + 1)

            const inverted = mapping.invert()
            oldFrom = Math.max(0, inverted.map(newFrom, -1))
            oldTo = Math.min(oldState.doc.content.size, inverted.map(newTo, 1))
          }

          const now = revisionDateNow()
          const author =
            tracked.map((t) => t.getMeta(TRACK_AUTHOR) as string | undefined).find(Boolean) ??
            storage.author

          const uiEvent =
            tracked.map((t) => t.getMeta('uiEvent') as string | undefined).find(Boolean) ??
            (armed && Date.now() - armed.at < 1000 ? armed.event : undefined)
          armed = null
          let removedKey = ''
          let insertedKey = ''
          for (const { step, docBefore } of steps) {
            if (!(step instanceof ReplaceStep)) continue
            if (step.to > step.from)
              removedKey += sliceKey(docBefore.slice(step.from, step.to).content)
            insertedKey += sliceKey(step.slice.content)
          }
          let moveId: string | null = null
          if (!storage.trackMoves) { /* Leave document content unchanged in this branch. */ } else if (uiEvent === 'drop' && insertedKey && insertedKey === removedKey)
            moveId = newMoveId()
          else if (uiEvent === 'paste' && lastCut && insertedKey === lastCut.key)
            moveId = newMoveId()
          const pairCut = uiEvent === 'paste' && moveId ? lastCut : null
          if (uiEvent !== 'cut') lastCut = null
          let struck = false

          const insMark = insType.create({ author, date: now, move: moveId })
          const delMark = delType.create({
            author,
            date: now,
            move: uiEvent === 'drop' ? moveId : null,
          })

          const tr = newState.tr
          tr.setMeta(TRACK_IGNORE, true)
          let changed = false
          const recordedFormatRanges = new Set<string>()

          const splitTails = new Set<number>()

          const rebuiltOld = new Set<number>()
          const crossParagraphCut = (step: ReplaceStep, docBefore: PmNode) => {
            if (step.from === step.to) return null
            const $from = docBefore.resolve(step.from)
            const $to = docBefore.resolve(step.to)
            if (
              $from.depth !== $to.depth ||
              $from.sameParent($to) ||
              !PARAGRAPH_NODE_TYPES.has($from.parent.type.name) ||
              !PARAGRAPH_NODE_TYPES.has($to.parent.type.name) ||
              $from.start($from.depth - 1) !== $to.start($to.depth - 1)
            )
              return null
            let inlineInsert = true
            step.slice.content.forEach((child) => {
              if (!child.isInline) inlineInsert = false
            })
            if (
              step.slice.size > 0 &&
              (step.slice.openStart !== 0 || step.slice.openEnd !== 0 || !inlineInsert)
            )
              return null
            const depth = $from.depth
            const parentStart = $from.start(depth - 1)
            const paras: Array<{ node: PmNode; pos: number }> = []
            $from.node(depth - 1).forEach((child, offset) => {
              const pos = parentStart + offset
              if (pos >= $from.before(depth) && pos <= $to.before(depth))
                paras.push({ node: child, pos })
            })
            if (paras.some((p) => !PARAGRAPH_NODE_TYPES.has(p.node.type.name))) return null
            return { $from, $to, paras }
          }
          const isParagraphSplit = (step: ReplaceStep) => {
            const { slice } = step
            const head = slice.content.firstChild
            const second = slice.content.lastChild
            return (
              slice.openStart === 1 &&
              slice.openEnd === 1 &&
              slice.content.childCount === 2 &&
              !!head &&
              !!second &&
              PARAGRAPH_NODE_TYPES.has(head.type.name) &&
              PARAGRAPH_NODE_TYPES.has(second.type.name) &&
              head.content.size === 0 &&
              second.content.size === 0
            )
          }
          steps.forEach(({ step, docBefore }, idx) => {
            if (!(step instanceof ReplaceStep)) return
            const tail = mapping.slice(idx + 1)
            if (isParagraphSplit(step)) {
              if (PARAGRAPH_NODE_TYPES.has(docBefore.resolve(step.from).parent.type.name))
                splitTails.add(tail.map(step.from + 1, -1))
              return
            }
            const cut = crossParagraphCut(step, docBefore)
            if (!cut) return

            const toOld = new Mapping(steps.slice(0, idx).map((s) => s.step.getMap())).invert()
            for (const { pos } of cut.paras.slice(1)) rebuiltOld.add(toOld.map(pos, -1))
          })

          const fullMapping = new Mapping(
            tracked.flatMap((transaction) => transaction.steps.map((step) => step.getMap())),
          )

          const groupAnchors = (doc: PmNode, from: number, to: number) => {
            const groups = new Map<number, Array<{ node: PmNode; pos: number }>>()
            doc.nodesBetween(from, to, (node, pos) => {
              const index = node.attrs?.docxIndex
              if (typeof index === 'number') {
                const group = groups.get(index)
                if (group) group.push({ node, pos })
                else groups.set(index, [{ node, pos }])
              }
              return false
            })
            return groups
          }
          const oldAnchors = groupAnchors(oldState.doc, oldFrom, oldTo)
          const newAnchors = groupAnchors(newState.doc, newFrom, newTo)

          const survivesInsideTextblock = (node: PmNode, oldPos: number): boolean => {
            if (node.content.size === 0) return false
            const from = fullMapping.map(oldPos + 1, 1)
            const to = fullMapping.map(oldPos + 1 + node.content.size, -1)
            if (to - from !== node.content.size) return false
            const $from = newState.doc.resolve(from)
            return (
              $from.parent.isTextblock &&
              $from.sameParent(newState.doc.resolve(to)) &&
              newState.doc.slice(from, to).content.eq(node.content)
            )
          }
          const matchedNewPositions = new Set<number>()
          const movedNewPositions = new Set<number>()
          const deletedBlocks: Array<{ node: PmNode; pos: number }> = []
          const oldOrdinals = new Map<number, number>()
          oldState.doc.nodesBetween(oldFrom, oldTo, (before, oldPos) => {
            if (rebuiltOld.has(oldPos)) return false
            const index = before.attrs?.docxIndex
            if (typeof index === 'number') {
              const group = newAnchors.get(index) ?? []
              const ordinal = oldOrdinals.get(index) ?? 0
              oldOrdinals.set(index, ordinal + 1)
              const match = group[ordinal]
              if (match) {
                matchedNewPositions.add(match.pos)
                const mapped = fullMapping.map(oldPos, -1)
                if (
                  mapped !== match.pos &&

                  (oldAnchors.get(index)?.length ?? 0) === 1 &&
                  group.length === 1 &&
                  (before.attrs?.blockRevision as { kind?: string } | null)?.kind !== 'ins'
                ) {
                  deletedBlocks.push({ node: before, pos: mapped })
                  movedNewPositions.add(match.pos)
                }
              } else if (
                (before.attrs?.blockRevision as { kind?: string } | null)?.kind !== 'ins'
              ) {

                if (!survivesInsideTextblock(before, oldPos))
                  deletedBlocks.push({ node: before, pos: fullMapping.map(oldPos, -1) })
              }
              return false
            }
            const mapped = fullMapping.map(oldPos, -1)
            const after = newState.doc.nodeAt(mapped)
            if (
              after &&
              (after.type === before.type ||
                (PARAGRAPH_NODE_TYPES.has(after.type.name) &&
                  PARAGRAPH_NODE_TYPES.has(before.type.name)))
            )
              matchedNewPositions.add(mapped)
            else if ((before.attrs?.blockRevision as { kind?: string } | null)?.kind !== 'ins') {
              deletedBlocks.push({ node: before, pos: mapped })
            }
            return false
          })
          for (const { node, pos } of deletedBlocks.sort((a, b) => b.pos - a.pos)) {
            tr.insert(
              tr.mapping.map(pos, -1),
              node.type.create(
                {
                  ...node.attrs,
                  blockRevision: { kind: 'del', author: author, date: now },
                },
                node.content,
                node.marks,
              ),
            )
            changed = true
          }
          newState.doc.nodesBetween(newFrom, newTo, (node, pos) => {
            const index = node.attrs?.docxIndex
            const knownAnchor = typeof index === 'number' && oldAnchors.has(index)
            if (
              (!movedNewPositions.has(pos) && (knownAnchor || matchedNewPositions.has(pos))) ||
              node.attrs?.blockRevision ||
              splitTails.has(pos)
            )
              return false
            tr.setNodeMarkup(tr.mapping.map(pos, 1), undefined, {
              ...node.attrs,
              blockRevision: { kind: 'ins', author: author, date: now },
            })
            changed = true
            return false
          })

          for (const [index, oldGroup] of oldAnchors) {

            const oldTable = oldGroup[0]!
            const nextTable = newAnchors.get(index)?.[0]
            if (oldTable.node.type.name !== 'docTable' || nextTable?.node.type.name !== 'docTable')
              continue
            const oldRows = Array.from({ length: oldTable.node.childCount }, (_, i) =>
              oldTable.node.child(i),
            )
            const newRows = Array.from({ length: nextTable.node.childCount }, (_, i) =>
              nextTable.node.child(i),
            )
            let prefix = 0
            while (
              prefix < oldRows.length &&
              prefix < newRows.length &&
              oldRows[prefix].eq(newRows[prefix])
            )
              prefix++
            let suffix = 0
            while (
              suffix < oldRows.length - prefix &&
              suffix < newRows.length - prefix &&
              oldRows[oldRows.length - 1 - suffix].eq(newRows[newRows.length - 1 - suffix])
            )
              suffix++
            const oldMiddle = oldRows.slice(prefix, oldRows.length - suffix)
            const newMiddle = newRows.slice(prefix, newRows.length - suffix)
            const rowPos = (rowIndex: number) => {
              let pos = nextTable.pos + 1
              for (let i = 0; i < rowIndex; i++) pos += newRows[i].nodeSize
              return pos
            }
            if (oldMiddle.length === 0 && newMiddle.length > 0) {
              for (let i = 0; i < newMiddle.length; i++) {
                const pos = tr.mapping.map(rowPos(prefix + i), 1)
                tr.setNodeMarkup(pos, undefined, {
                  ...newMiddle[i].attrs,
                  rowRevision: { kind: 'ins', author: author, date: now },
                  rawTrPr: withRowRecord(newMiddle[i].attrs.rawTrPr, 'ins', author, now),
                })
              }
              changed = true
            } else if (oldMiddle.length > 0 && newMiddle.length === 0) {
              const insertionPos = rowPos(prefix)
              for (const row of [...oldMiddle].reverse()) {
                tr.insert(
                  tr.mapping.map(insertionPos, -1),
                  row.type.create(
                    {
                      ...row.attrs,
                      rowRevision: { kind: 'del', author: author, date: now },
                      rawTrPr: withRowRecord(row.attrs.rawTrPr, 'del', author, now),
                    },
                    row.content,
                    row.marks,
                  ),
                )
              }
              changed = true
            }
          }

          oldState.doc.nodesBetween(oldFrom, oldTo, (before, oldPos) => {
            if (!storage.trackFormatting) return false
            if (!PARAGRAPH_NODE_TYPES.has(before.type.name) || rebuiltOld.has(oldPos)) return
            const newPos = fullMapping.map(oldPos, -1)
            const after = newState.doc.nodeAt(newPos)
            if (
              !after ||
              !PARAGRAPH_NODE_TYPES.has(after.type.name) ||
              !paragraphPropertiesChanged(before, after) ||
              after.attrs.pPrChange
            ) {
              return
            }
            tr.setNodeMarkup(newPos, undefined, {
              ...after.attrs,
              pPrChange: JSON.stringify({
                author: author,
                date: now,
                old: paragraphSnapshot(before),
              }),
            })
            changed = true
          })

          steps.forEach(({ step, docBefore }, idx) => {
            if (
              (step instanceof AddMarkStep || step instanceof RemoveMarkStep) &&
              TRACKED_FORMAT_MARKS.has(step.mark.type.name)
            ) {
              const rprType = newState.schema.marks.rprChange
              if (!rprType || !storage.trackFormatting) return
              const tail = mapping.slice(idx + 1)
              docBefore.nodesBetween(step.from, step.to, (node, pos) => {
                if (!node.isText) return
                const sourceFrom = Math.max(pos, step.from)
                const sourceTo = Math.min(pos + node.nodeSize, step.to)
                const from = tr.mapping.map(tail.map(sourceFrom, 1), 1)
                const to = tr.mapping.map(tail.map(sourceTo, -1), -1)
                if (from >= to) return
                const key = `${from}:${to}`
                if (recordedFormatRanges.has(key)) return
                recordedFormatRanges.add(key)
                const existing = node.marks.find((m) => m.type.name === 'rprChange')
                tr.addMark(
                  from,
                  to,
                  existing ??
                    rprType.create({
                      author: author,
                      date: now,
                      old: formatSnapshot(node),
                    }),
                )
                changed = true
              })
              return
            }

            if (!(step instanceof ReplaceStep) && !(step instanceof ReplaceAroundStep)) return
            if (step instanceof ReplaceAroundStep) {
              const before = docBefore.nodeAt(step.from)
              const tail = mapping.slice(idx + 1)
              const after = newState.doc.nodeAt(tail.map(step.from, -1))
              if (
                before &&
                after &&
                PARAGRAPH_NODE_TYPES.has(before.type.name) &&
                PARAGRAPH_NODE_TYPES.has(after.type.name) &&
                before.content.eq(after.content) &&
                paragraphPropertiesChanged(before, after)
              ) {
                return
              }
            }
            const from = step.from
            const to = step.to
            const slice = step.slice
            const tail = mapping.slice(idx + 1)
            let insertsWholeBlocks = slice.openStart === 0 && slice.content.childCount > 0
            slice.content.forEach((child) => {
              if (!child.isBlock) insertsWholeBlocks = false
            })

            if (step instanceof ReplaceStep && isParagraphSplit(step)) {
              const $split = docBefore.resolve(from)
              if (!PARAGRAPH_NODE_TYPES.has($split.parent.type.name)) return
              const headPos = tr.mapping.map(tail.map($split.before(), -1), -1)
              const head = tr.doc.nodeAt(headPos)
              if (!head || !PARAGRAPH_NODE_TYPES.has(head.type.name) || head.attrs.blockRevision)
                return

              tr.setNodeMarkup(headPos, undefined, {
                ...head.attrs,
                paraMarkIns: markRecord(author, now),
                paraMarkDel: null,
                paraMarkRPrChange: null,
              })
              changed = true
              return
            }

            if (slice.size > 0 && !insertsWholeBlocks) {
              const a = tr.mapping.map(tail.map(from, 1), 1)
              const b = tr.mapping.map(tail.map(from + slice.size, -1), -1)
              if (a < b) {
                tr.removeMark(a, b, delType)
                tr.addMark(a, b, insMark)
                changed = true
              }
            }

            const strike = (fragment: Fragment): PmNode[] => {
              const kept: PmNode[] = []
              fragment.forEach((child) => {
                if (child.marks.some((m) => m.type === insType && m.attrs.author === author)) return
                if (child.marks.some((m) => m.type === delType)) kept.push(child)
                else {
                  struck = true
                  kept.push(child.mark([...child.marks, delMark]))
                }
              })
              return kept
            }
            const cut = step instanceof ReplaceStep ? crossParagraphCut(step, docBefore) : null
            if (cut) {
              const headSize = from - cut.$from.start()
              const liveEnd = headSize + slice.size
              const lastHead = to - cut.$to.start()
              const mergedPos = tr.mapping.map(tail.map(cut.$from.before(), -1), -1)
              const merged = tr.doc.nodeAt(mergedPos)
              const lastNode = cut.paras[cut.paras.length - 1]!.node
              if (
                !merged ||
                !PARAGRAPH_NODE_TYPES.has(merged.type.name) ||
                merged.content.size !== liveEnd + lastNode.content.size - lastHead
              )
                return
              const parts = cut.paras.map(({ node }, i) => {
                const first = i === 0
                const last = i === cut.paras.length - 1
                const content: PmNode[] = []
                if (first) merged.content.cut(0, liveEnd).forEach((n) => content.push(n))
                content.push(
                  ...strike(
                    first
                      ? node.content.cut(headSize)
                      : last
                        ? node.content.cut(0, lastHead)
                        : node.content,
                  ),
                )
                if (last) merged.content.cut(liveEnd).forEach((n) => content.push(n))
                return { type: node.type, attrs: node.attrs, content, markDeleted: !last }
              })

              const folded: typeof parts = []
              for (const part of parts) {
                const prev = folded[folded.length - 1]
                if (prev && recordAuthor(prev.attrs.paraMarkIns) === author) {
                  prev.content.push(...part.content)
                  prev.attrs = {
                    ...prev.attrs,
                    paraMarkIns: part.attrs.paraMarkIns,
                    paraMarkDel: part.attrs.paraMarkDel,
                    paraMarkRPrChange: part.attrs.paraMarkRPrChange,
                  }
                  prev.markDeleted = part.markDeleted
                } else folded.push({ ...part })
              }
              const nodes = folded.map((part) =>
                part.type.create(
                  part.markDeleted && !part.attrs.paraMarkDel
                    ? { ...part.attrs, paraMarkDel: markRecord(author, now) }
                    : part.attrs,
                  Fragment.from(part.content),
                ),
              )
              tr.replaceWith(mergedPos, mergedPos + merged.nodeSize, nodes)
              if (newState.selection.empty)
                tr.setSelection(TextSelection.create(tr.doc, mergedPos + 1 + liveEnd))
              changed = true
              return
            }

            if (to > from) {
              const removed = docBefore.slice(from, to)

              let inlineOnly = removed.content.childCount > 0
              removed.content.forEach((child) => {
                if (!child.isInline) inlineOnly = false
              })
              if (inlineOnly && removed.openStart === 0 && removed.openEnd === 0) {
                const keep: PmNode[] = []
                removed.content.forEach((child) => {
                  const ownIns = child.marks.some(
                    (m) => m.type === insType && m.attrs.author === author,
                  )
                  if (ownIns) return
                  if (child.marks.some((m) => m.type === delType)) keep.push(child)
                  else {
                    struck = true
                    keep.push(child.mark([...child.marks, delMark]))
                  }
                })
                if (keep.length > 0) {
                  const pos = tr.mapping.map(tail.map(from + slice.size, -1), -1)
                  const end = keep.reduce((at, child) => {
                    tr.insert(at, child)
                    return at + child.nodeSize
                  }, pos)

                  if (newState.selection.empty && tr.mapping.map(newState.selection.from) === end) {
                    tr.setSelection(TextSelection.create(tr.doc, pos))
                  }
                  changed = true
                }
              }
            }
          })

          if (pairCut) {

            const source: Array<{ from: number; to: number }> = []
            for (const r of pairCut.ranges) {
              const from = tr.mapping.map(r.from, 1)
              const to = tr.mapping.map(r.to, -1)
              if (from >= to) continue
              tr.doc.nodesBetween(from, to, (node, pos) => {
                if (node.isText && node.marks.some((m) => m.eq(pairCut.delMark)))
                  source.push({ from: Math.max(pos, from), to: Math.min(pos + node.nodeSize, to) })
              })
            }
            for (const { from, to } of source)
              tr.addMark(from, to, delType.create({ ...pairCut.delMark.attrs, move: moveId }))
            if (source.length > 0) changed = true
          }

          if (flush) {
            const max = newState.doc.content.size
            const from = Math.max(0, Math.min(flush.from, max))
            const to = Math.max(from, Math.min(flush.to, max))
            const inv = flush.mapping.invert()
            const baseMax = flush.base.content.size
            const baseFrom = Math.max(0, Math.min(inv.map(from, -1), baseMax))
            const baseTo = Math.max(baseFrom, Math.min(inv.map(to, 1), baseMax))
            const cur = inlineText(newState.doc, from, to)
            const base = inlineText(flush.base, baseFrom, baseTo)

            let prefix = 0
            let suffix = 0
            let removed: PmNode[] = []
            if (cur && base) {
              const limit = Math.min(base.text.length, cur.text.length)
              while (prefix < limit && base.text[prefix] === cur.text[prefix]) prefix++
              while (
                suffix < limit - prefix &&
                base.text[base.text.length - 1 - suffix] === cur.text[cur.text.length - 1 - suffix]
              )
                suffix++
              const midTo = base.text.length - suffix
              let at = 0
              for (const child of base.children) {
                const len = child.isText ? child.text!.length : 1
                const a = Math.max(prefix - at, 0)
                const b = Math.min(midTo - at, len)
                if (a < b)
                  removed.push(child.isText && (a > 0 || b < len) ? child.cut(a, b) : child)
                at += len
              }
              removed = removed.filter(
                (child) =>

                  !child.marks.some((m) => m.type === insType && m.attrs.author === author),
              )
            }
            const insFrom = tr.mapping.map(from + prefix, 1)
            const insTo = tr.mapping.map(to - suffix, -1)
            if (insFrom < insTo) {
              tr.removeMark(insFrom, insTo, delType)
              tr.addMark(insFrom, insTo, insMark)
              changed = true
            }
            if (removed.length > 0) {
              const at = Math.max(insFrom, insTo)
              const end = removed.reduce((acc, child) => {
                const struck = child.marks.some((m) => m.type === delType)
                  ? child
                  : child.mark([...child.marks, delMark])
                tr.insert(acc, struck)
                return acc + struck.nodeSize
              }, at)

              if (newState.selection.empty && tr.mapping.map(newState.selection.from) === end) {
                tr.setSelection(TextSelection.create(tr.doc, at))
              }
              changed = true
            }
          }

          if (uiEvent === 'cut' && struck && removedKey && changed) {

            const ranges: Array<{ from: number; to: number }> = []
            const from = Math.max(0, tr.mapping.map(newFrom, -1))
            const to = Math.min(tr.doc.content.size, tr.mapping.map(newTo, 1))
            tr.doc.nodesBetween(from, to, (node, pos) => {
              if (node.isText && node.marks.some((m) => m.eq(delMark)))
                ranges.push({ from: pos, to: pos + node.nodeSize })
            })
            if (ranges.length > 0) lastCut = { key: removedKey, delMark, ranges, doc: tr.doc }
          }

          return changed ? tr : null
        },
      }),
    ]
  },
})
