import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import { inlineToRuns, pmTableToModel, type PmMark, type PmNode } from '../editor/convert'

const hasDelMark = (node: ProseMirrorNode) => node.marks.some((m) => m.type.name === 'del')

const INHERITED_PARA_ATTRS = [
  'docxIndex',
  'styleId',
  'align',
  'lineSpacing',
  'lineRule',
  'lineRawTwips',
  'snapToGrid',
  'indentLeft',
  'indentRight',
  'indentFirstLine',
  'spaceBefore',
  'spaceAfter',
  'spaceBeforeAuto',
  'spaceAfterAuto',
  'contextualSpacing',
  'pageBreakBefore',
  'bidi',
  'autoSpace',
  'shadingFill',
  'borders',
  'borderLines',
  'tabStops',
  'emptyRunSize',
  'emptyRunFont',
] as const

const INHERITED_TEXT_STYLE_ATTRS = [
  'color',
  'sizeHalfPoints',
  'font',
  'eaSlotEmpty',
  'fontAscii',
  'csFont',
  'highlight',
  'shading',
  'styleId',
  'cs',
] as const

function dominantTextStyle(node: ProseMirrorNode): Record<string, unknown> | null {
  const buckets = new Map<string, { attrs: Record<string, unknown>; chars: number }>()
  node.forEach((child) => {
    if (!child.isText || !child.text) return
    if (hasDelMark(child)) return
    const mark = child.marks.find((m) => m.type.name === 'docTextStyle')
    const picked: Record<string, unknown> = {}
    for (const key of INHERITED_TEXT_STYLE_ATTRS) {
      const value = mark?.attrs[key]
      if (value != null) picked[key] = value
    }
    const id = JSON.stringify(picked)
    const bucket = buckets.get(id) ?? { attrs: picked, chars: 0 }
    bucket.chars += child.text.length
    buckets.set(id, bucket)
  })
  let best: { attrs: Record<string, unknown>; chars: number } | null = null
  for (const bucket of buckets.values()) if (!best || bucket.chars > best.chars) best = bucket
  return best && Object.keys(best.attrs).length > 0 ? best.attrs : null
}

export function sameBlockRole(old: ProseMirrorNode, next: PmNode): boolean {
  if (old.type.name !== next.type) return false
  if (next.type === 'docHeading') return Number(old.attrs.level) === Number(next.attrs?.level)
  return true
}

export function inheritFrom(
  old: ProseMirrorNode,
  next: PmNode,
  opts: { anchor: boolean; first: boolean },
): PmNode {
  const attrs: Record<string, unknown> = {}
  for (const key of INHERITED_PARA_ATTRS) {
    if (key === 'docxIndex' && !opts.anchor) continue
    if (key === 'pageBreakBefore' && !opts.first) continue

    const value = old.attrs[key]
    if (value != null) attrs[key] = value
  }
  const own = next.attrs ?? {}
  for (const [key, value] of Object.entries(own)) {

    if ((key === 'docxIndex' || key === 'styleId') && value === null) continue
    if (key === 'aiChanged') continue
    attrs[key] = value
  }
  if (next.type === 'docListItem' && old.attrs.kind === own.kind && old.attrs.numId) {

    attrs.numId = old.attrs.numId
  }
  attrs.aiChanged = true

  const inherited = dominantTextStyle(old)
  const content = inherited
    ? next.content?.map((child) => {
        if (child.type !== 'text') return child
        const marks = child.marks ?? []
        const ownStyle = marks.find((m) => m.type === 'docTextStyle')?.attrs ?? {}
        const merged: Record<string, unknown> = { ...inherited }
        for (const [key, value] of Object.entries(ownStyle)) if (value != null) merged[key] = value
        return {
          ...child,
          marks: [
            ...marks.filter((m) => m.type !== 'docTextStyle'),
            { type: 'docTextStyle', attrs: merged },
          ],
        }
      })
    : next.content
  return { ...next, attrs, ...(content ? { content } : {}) }
}

const CELL_PARA_TYPES = new Set(['docParagraph', 'docListItem'])

const CELL_STYLE_ATTRS = [
  'fill',
  'color',
  'bold',
  'align',
  'vAlign',
  'borders',
  'cellMar',
  'textDirection',
] as const

const ROW_STYLE_ATTRS = ['heightTwips', 'heightRule', 'repeatHeader', 'repeatHeaderEdited'] as const

const CELL_INHERITED_MARKS = new Set(['bold', 'italic', 'underline', 'docTextStyle'])

function inlineText(content: PmNode[] | undefined): string {
  return inlineToRuns(content ?? [])
    .map((run) => run.text)
    .join('')
    .replace(/\s+/g, ' ')
    .trim()
}

function cellParagraphs(cell: PmNode): PmNode[] {
  return (cell.content ?? []).filter((n) => CELL_PARA_TYPES.has(n.type))
}

function cellText(cell: PmNode): string {
  return cellParagraphs(cell)
    .map((p) => inlineText(p.content))
    .join('\n')
}

function rowText(row: PmNode): string {
  return (row.content ?? []).map(cellText).join('\u0001')
}

function dominantCellMarks(para: ProseMirrorNode): PmMark[] {
  const buckets = new Map<string, { marks: PmMark[]; chars: number }>()
  para.forEach((child) => {
    if (!child.isText || !child.text || hasDelMark(child)) return
    const marks: PmMark[] = child.marks
      .filter((m) => CELL_INHERITED_MARKS.has(m.type.name))
      .map((m) => ({
        type: m.type.name,
        ...(m.type.name === 'docTextStyle' ? { attrs: m.attrs } : {}),
      }))
    const id = JSON.stringify(marks)
    const bucket = buckets.get(id) ?? { marks, chars: 0 }
    bucket.chars += child.text.length
    buckets.set(id, bucket)
  })
  let best: { marks: PmMark[]; chars: number } | null = null
  for (const bucket of buckets.values()) if (!best || bucket.chars > best.chars) best = bucket
  return best?.marks ?? []
}

function inheritCellParagraph(old: ProseMirrorNode, next: PmNode, first: boolean): PmNode {
  const marks = dominantCellMarks(old)
  const list = old.type.name === 'docListItem'
  const plain: PmNode = {
    type: list ? 'docListItem' : 'docParagraph',
    attrs: list ? { kind: old.attrs.kind, numId: old.attrs.numId, ilvl: old.attrs.ilvl } : {},
    content: (next.content ?? []).map((child) =>
      child.type === 'text'
        ? { type: 'text', text: child.text, ...(marks.length > 0 ? { marks } : {}) }
        : child,
    ),
  }

  const styled = inheritFrom(old, plain, { anchor: false, first })
  return { ...styled, content: plain.content }
}

function inheritCellContent(old: ProseMirrorNode, oldJson: PmNode, next: PmNode): PmNode[] {
  if (cellText(oldJson) === cellText(next)) return oldJson.content ?? []
  const templates: ProseMirrorNode[] = []
  old.forEach((child) => {
    if (CELL_PARA_TYPES.has(child.type.name)) templates.push(child)
  })
  const paras = cellParagraphs(next)
  const content: PmNode[] =
    templates.length === 0
      ? paras
      : paras.map((p, i) => {
          const j = Math.min(i, templates.length - 1)
          return inheritCellParagraph(templates[j], p, i < templates.length)
        })

  let paraIndex = 0
  const extras: Array<{ at: number; node: PmNode }> = []
  for (const node of oldJson.content ?? []) {
    if (CELL_PARA_TYPES.has(node.type)) paraIndex++
    else extras.push({ at: Math.min(paraIndex, content.length), node })
  }
  for (let i = extras.length - 1; i >= 0; i--) content.splice(extras[i].at, 0, extras[i].node)
  return content
}

function inheritCell(
  old: ProseMirrorNode,
  oldJson: PmNode,
  next: PmNode,
  mode: 'full' | 'style',
): PmNode {
  const attrs: Record<string, unknown> =
    mode === 'full' ? { ...oldJson.attrs } : { ...(next.attrs ?? {}) }

  if (mode === 'style') {
    for (const key of CELL_STYLE_ATTRS) attrs[key] = oldJson.attrs?.[key] ?? null
  }
  return { type: oldJson.type, attrs, content: inheritCellContent(old, oldJson, next) }
}

function pairRows(oldRows: PmNode[], newRows: PmNode[]): number[] {
  const oldTexts = oldRows.map(rowText)
  const template = newRows.map(() => -1)
  let cursor = 0
  newRows.forEach((row, r) => {
    const text = rowText(row)
    const j = oldTexts.findIndex((t, k) => k >= cursor && t === text)
    if (j !== -1) {
      template[r] = j
      cursor = j + 1
    }
  })
  if (template[0] === -1 && !template.includes(0)) template[0] = 0

  const assign = (news: number[], olds: number[], above: number, below: number) => {
    if (olds.length === 0) {
      for (const r of news) template[r] = above !== -1 ? above : below
    } else if (news.length <= olds.length) {
      news.forEach((r, i) => (template[r] = olds[i]))
    } else {
      const shift = news.length - olds.length
      news.forEach((r, i) => {
        template[r] = i < shift ? (above !== -1 ? above : olds[0]) : olds[i - shift]
      })
    }
  }
  let prevNew = -1
  let prevOld = -1
  for (let r = 0; r <= newRows.length; r++) {
    const anchorOld = r === newRows.length ? oldRows.length : template[r]
    if (anchorOld === -1) continue
    const news: number[] = []
    for (let k = prevNew + 1; k < r; k++) news.push(k)
    const olds: number[] = []
    for (let k = prevOld + 1; k < anchorOld; k++) olds.push(k)
    if (news.length > 0) assign(news, olds, prevOld, anchorOld < oldRows.length ? anchorOld : -1)
    prevNew = r
    prevOld = anchorOld
  }
  return template
}

type CellRef = { node: ProseMirrorNode; json: PmNode }

function entryOwners(old: ProseMirrorNode, oldJson: PmNode): CellRef[][] {
  type Active = { remaining: number; span: number; owner: CellRef }
  let active = new Map<number, Active>()
  const rows: CellRef[][] = []
  ;(oldJson.content ?? []).forEach((rowJson, r) => {
    const rowNode = old.child(r)
    const entries: Array<{ column: number; owner: CellRef }> = []
    const occupied = new Set<number>()
    for (const [column, span] of active) {
      entries.push({ column, owner: span.owner })
      for (let i = 0; i < span.span; i++) occupied.add(column + i)
    }
    const added = new Map<number, Active>()
    let cursor = 0
    ;(rowJson.content ?? []).forEach((json, i) => {
      while (occupied.has(cursor)) cursor++
      const colspan = Math.max(1, Number(json.attrs?.colspan) || 1)
      const rowspan = Math.max(1, Number(json.attrs?.rowspan) || 1)
      const owner = { node: rowNode.child(i), json }
      entries.push({ column: cursor, owner })
      if (rowspan > 1) added.set(cursor, { remaining: rowspan - 1, span: colspan, owner })
      for (let k = 0; k < colspan; k++) occupied.add(cursor + k)
      cursor += colspan
    })
    rows.push(entries.sort((a, b) => a.column - b.column).map((e) => e.owner))
    const next = new Map<number, Active>()
    for (const [column, span] of active) {
      if (span.remaining > 1) next.set(column, { ...span, remaining: span.remaining - 1 })
    }
    for (const [column, span] of added) next.set(column, span)
    active = next
  })
  return rows
}

export function inheritTableFormatting(
  old: ProseMirrorNode,
  next: PmNode,
  opts: { anchor: boolean },
): PmNode {
  const oldJson = old.toJSON() as PmNode
  const oldRows = oldJson.content ?? []
  const newRows = next.content ?? []
  if (oldRows.length === 0 || newRows.length === 0) return next
  const grid = pmTableToModel(oldJson).rows

  const oldCols = Math.max(...grid.map((row) => row.length))
  const newCols = Math.max(...newRows.map((row) => row.content?.length ?? 0))
  const sameGrid = newCols === oldCols

  const rowMerged = (r: number): boolean => grid[r].some((cell) => cell.vMerge != null)
  let owners: CellRef[][] | undefined
  const ownerOf = (r: number, c: number): CellRef => (owners ??= entryOwners(old, oldJson))[r][c]

  const pmExactRow = (r: number, row: PmNode): boolean => {
    const oldCells = oldRows[r]?.content ?? []
    const newCells = row.content ?? []
    if (oldCells.length !== newCells.length) return false
    return newCells.every((cell, i) => {
      const prev = oldCells[i]
      return (
        Math.max(1, Number(cell.attrs?.colspan) || 1) ===
          Math.max(1, Number(prev?.attrs?.colspan) || 1) &&
        Math.max(1, Number(cell.attrs?.rowspan) || 1) ===
          Math.max(1, Number(prev?.attrs?.rowspan) || 1)
      )
    })
  }
  // 当新表格在行结构与 colspan/rowspan 上与旧表完全一致时直接按物理单元格 1:1 继承，避免破坏合并单元格
  const pmExact =
    newRows.length === oldRows.length && newRows.every((row, r) => pmExactRow(r, row))

  const mapPmRow = (r: number, row: PmNode): PmNode => {
    const oldRow = old.child(r)
    const oldRowJson = oldRows[r]
    const cells = (row.content ?? []).map((newCell, i) =>
      inheritCell(oldRow.child(i), oldRowJson.content![i], newCell, 'full'),
    )
    return { ...oldRowJson, content: cells }
  }

  const exactRow = (r: number, row: PmNode): boolean => {
    const cells = row.content ?? []
    const physical = grid[r]
    if (!physical || cells.length < physical.length) return false
    if (!cells.slice(physical.length).every((c) => cellText(c) === '')) return false
    const live = physical.filter((c) => c.vMerge !== 'continue').length
    return live === (oldRows[r].content?.length ?? 0)
  }
  const exact = newRows.length === oldRows.length && newRows.every((row, r) => exactRow(r, row))

  const mapGridRow = (r: number, row: PmNode, dissolve: boolean): PmNode => {
    const oldRow = old.child(r)
    const oldRowJson = oldRows[r]
    const cells: PmNode[] = []
    let pmIndex = 0
    grid[r].forEach((physical, c) => {
      const newCell = row.content![c]
      if (physical.vMerge === 'continue') {
        if (!dissolve) return
        const owner = ownerOf(r, c)
        const cell = inheritCell(owner.node, owner.json, newCell, 'style')
        cell.attrs!.colspan = owner.json.attrs?.colspan ?? 1
        cell.attrs!.colwidth = owner.json.attrs?.colwidth ?? null
        cells.push(cell)
        return
      }
      const cell = inheritCell(oldRow.child(pmIndex), oldRowJson.content![pmIndex], newCell, 'full')
      if (dissolve) cell.attrs!.rowspan = 1
      cells.push(cell)
      pmIndex++
    })
    return { ...oldRowJson, content: cells }
  }

  const rows: PmNode[] = pmExact
    ? newRows.map((row, r) => mapPmRow(r, row))
    : exact
      ? newRows.map((row, r) => mapGridRow(r, row, false))
      : (() => {
          const template = pairRows(oldRows, newRows)
          const rowspanIntact = (newRowIdx: number, oldRowIdx: number): boolean => {
            if (!pmExactRow(oldRowIdx, newRows[newRowIdx]!)) return false
            for (const c of oldRows[oldRowIdx]?.content ?? []) {
              const rs = Math.max(1, Number(c.attrs?.rowspan) || 1)
              for (let k = 1; k < rs; k++) {
                if (
                  newRowIdx + k >= newRows.length ||
                  template[newRowIdx + k] !== oldRowIdx + k ||
                  !pmExactRow(oldRowIdx + k, newRows[newRowIdx + k]!)
                ) {
                  return false
                }
              }
            }
            return true
          }
          return newRows.map((row, r) => {
            const j = template[r]
            if (sameGrid && rowspanIntact(r, j)) return mapPmRow(j, row)
            if (sameGrid && exactRow(j, row)) return mapGridRow(j, row, rowMerged(j))
            const oldRow = old.child(j)
            const oldRowJson = oldRows[j]
            const oldCells = oldRowJson.content ?? []

            const geometry =
              sameGrid && !rowMerged(j) && oldCells.length === (row.content?.length ?? 0)
            const cells = (row.content ?? []).map((newCell, c) => {
              const k = Math.min(c, oldCells.length - 1)
              const cell = inheritCell(oldRow.child(k), oldCells[k], newCell, 'style')
              if (geometry) {
                cell.attrs!.colspan = oldCells[k].attrs?.colspan ?? 1
                cell.attrs!.colwidth = oldCells[k].attrs?.colwidth ?? null
              }
              return cell
            })
            const attrs: Record<string, unknown> = { ...(row.attrs ?? {}) }
            for (const key of ROW_STYLE_ATTRS) {
              const value = oldRowJson.attrs?.[key]
              if (value != null) attrs[key] = value
            }
            return { type: 'docTableRow', attrs, content: cells }
          })
        })()

  const attrs: Record<string, unknown> = {
    ...oldJson.attrs,
    docxIndex: opts.anchor ? (oldJson.attrs?.docxIndex ?? null) : null,
    blockRevision: null,
  }
  if (!exact && !pmExact && !sameGrid) {

    attrs.colWidthsPct = next.attrs?.colWidthsPct ?? null
    attrs.widthPx = next.attrs?.widthPx ?? null
  }
  return { type: 'docTable', attrs, content: rows }
}
