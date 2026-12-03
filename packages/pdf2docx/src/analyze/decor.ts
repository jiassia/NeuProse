import type { Rect } from '../geometry'
import { rectUnion } from '../geometry'
import type { DecorBorder, PageSection, Stroke, TextBlock } from '../ir'

const DECOR_MAX_THICK_PT = 3

const DECOR_MIN_LEN_PT = 30

const DECOR_ATTACH_MAX_PT = 24

const DECOR_ATTACH_FAR_PT = 100

const DECOR_X_OVERLAP_FAR = 0.3

const DECOR_X_OVERLAP_MIN = 0.5

const TABLE_EXCLUDE_TOL = 2

const BORDER_SPACE_MAX_PT = 31

const LEFT_BAR_MAX_GAP_PT = 30

const LEFT_BAR_MIN_BLOCK_COVER = 0.55

const LEFT_BAR_MIN_BAR_COVER = 0.45

const LEFT_BAR_MAX_THICK_PT = 6

const LEFT_BAR_MIN_LEN_PT = 14

const MAX_STANDALONE_BARS = 2

export interface DecorResult {

  ignoredVertical: number

  droppedBars: number
}

const centerInsideAny = (x: number, y: number, boxes: readonly Rect[]): boolean =>
  boxes.some(
    (b) =>
      x >= b.x0 - TABLE_EXCLUDE_TOL &&
      x <= b.x1 + TABLE_EXCLUDE_TOL &&
      y >= b.y0 - TABLE_EXCLUDE_TOL &&
      y <= b.y1 + TABLE_EXCLUDE_TOL,
  )

const xOverlapRatio = (a: Rect, b: Rect): number => {
  const overlap = Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0)
  const narrower = Math.min(a.x1 - a.x0, b.x1 - b.x0)
  return narrower > 0 && overlap > 0 ? overlap / narrower : 0
}

interface HostRef {
  block: TextBlock
  column: { box: Rect; blocks: PageSection['columns'][number]['blocks'] }
}

function attachLeftBar(
  stroke: Stroke,
  len: number,
  columns: ReadonlyArray<{ column: HostRef['column'] }>,
): boolean {
  let best: TextBlock | null = null
  let bestGap = Infinity
  for (const { column } of columns) {
    for (const block of column.blocks) {
      if (block.kind !== 'text' || block.tocEntry || block.border) continue
      const gap = block.box.x0 - stroke.box.x1
      if (gap < -1 || gap > LEFT_BAR_MAX_GAP_PT || gap >= bestGap) continue
      const overlap = Math.min(block.box.y1, stroke.box.y1) - Math.max(block.box.y0, stroke.box.y0)
      const blockH = block.box.y1 - block.box.y0
      if (overlap < LEFT_BAR_MIN_BLOCK_COVER * blockH) continue
      if (overlap < LEFT_BAR_MIN_BAR_COVER * len) continue
      best = block
      bestGap = gap
    }
  }
  if (!best) return false
  best.border = {
    side: 'left',
    color: stroke.color,
    widthPt: stroke.widthPt,
    spacePt: Math.min(BORDER_SPACE_MAX_PT, Math.max(0, bestGap)),
  }
  return true
}

function borderOf(stroke: Stroke, side: DecorBorder['side'], host: HostRef): DecorBorder {
  const y = (stroke.box.y0 + stroke.box.y1) / 2
  const textEdge = side === 'top' ? host.block.box.y1 : host.block.box.y0
  const border: DecorBorder = {
    side,
    color: stroke.color,
    widthPt: stroke.widthPt,
    spacePt: Math.min(BORDER_SPACE_MAX_PT, Math.max(0, Math.abs(y - textEdge))),
  }

  if (stroke.box.x1 >= host.block.box.x1 - 2) {
    const inset = host.column.box.x1 - stroke.box.x1
    if (inset > 1) border.indentRightPt = inset
  }
  return border
}

export function applyDecorBorders(
  sections: PageSection[],
  strokes: readonly Stroke[],
  excludeBoxes: readonly Rect[],
  consumedStrokes: ReadonlySet<Stroke>,
): DecorResult {
  const columns = sections.flatMap((s, si) =>
    s.columns.map((column) => ({ column, sectionIndex: si })),
  )
  let ignoredVertical = 0
  const standalone: Stroke[] = []

  for (const stroke of strokes) {
    if (consumedStrokes.has(stroke)) continue
    const len =
      stroke.orientation === 'h' ? stroke.box.x1 - stroke.box.x0 : stroke.box.y1 - stroke.box.y0
    const cx = (stroke.box.x0 + stroke.box.x1) / 2
    const cy = (stroke.box.y0 + stroke.box.y1) / 2
    if (centerInsideAny(cx, cy, excludeBoxes)) continue
    if (stroke.orientation === 'v') {

      if (
        stroke.widthPt <= LEFT_BAR_MAX_THICK_PT &&
        len >= LEFT_BAR_MIN_LEN_PT &&
        attachLeftBar(stroke, len, columns)
      ) {
        continue
      }
      if (stroke.widthPt <= DECOR_MAX_THICK_PT && len >= DECOR_MIN_LEN_PT) ignoredVertical++
      continue
    }
    if (stroke.widthPt > DECOR_MAX_THICK_PT || len < DECOR_MIN_LEN_PT) continue

    let below: HostRef | null = null
    let above: HostRef | null = null
    let farBelow: HostRef | null = null
    let belowDist = Infinity
    let aboveDist = Infinity
    let farDist = Infinity
    for (const { column } of columns) {
      for (const block of column.blocks) {
        if (block.kind !== 'text' || block.tocEntry) continue
        const overlap = xOverlapRatio(stroke.box, block.box)
        if (overlap < DECOR_X_OVERLAP_FAR) continue
        const dBelow = cy - block.box.y1
        const dAbove = block.box.y0 - cy
        if (overlap >= DECOR_X_OVERLAP_MIN) {
          if (dBelow >= -1 && dBelow <= DECOR_ATTACH_MAX_PT && dBelow < belowDist) {
            belowDist = dBelow
            below = { block, column }
          }
          if (dAbove >= -1 && dAbove <= DECOR_ATTACH_MAX_PT && dAbove < aboveDist) {
            aboveDist = dAbove
            above = { block, column }
          }
        }
        if (dBelow >= -1 && dBelow <= DECOR_ATTACH_FAR_PT && dBelow < farDist) {
          farDist = dBelow
          farBelow = { block, column }
        }
      }
    }

    const host = below ?? above ?? farBelow
    if (host) {
      // first rule wins; a second rule on the same side falls through to a

      const side: DecorBorder['side'] = host === above ? 'bottom' : 'top'
      if (!host.block.border) {
        host.block.border = borderOf(stroke, side, host)
        continue
      }
    }

    standalone.push(stroke)
  }

  standalone.sort((a, b) => b.box.x1 - b.box.x0 - (a.box.x1 - a.box.x0))
  let placed = 0
  for (const stroke of standalone) {
    if (placed >= MAX_STANDALONE_BARS) break
    const cx = (stroke.box.x0 + stroke.box.x1) / 2
    const cy = (stroke.box.y0 + stroke.box.y1) / 2

    let entry: (typeof columns)[number] | null = null
    let entryDy = Infinity
    for (const e of columns) {
      const c = e.column.box
      if (cx < c.x0 - 2 || cx > c.x1 + 2) continue
      const dy = cy > c.y1 ? cy - c.y1 : cy < c.y0 ? c.y0 - cy : 0
      if (dy < entryDy) {
        entryDy = dy
        entry = e
      }
    }
    if (!entry) continue
    const { column, sectionIndex } = entry

    const interleaves = column.blocks.some(
      (b) =>
        !(b.kind === 'image' && b.float) &&
        b.box.y0 < stroke.box.y1 + 1 &&
        b.box.y1 > stroke.box.y0 - 1,
    )
    if (interleaves) continue

    const hasAbove = column.blocks.some(
      (b) => !(b.kind === 'image' && b.float) && b.box.y1 >= stroke.box.y1,
    )
    if (!hasAbove && sectionIndex > 0) continue
    placed++
    const bar: TextBlock = {
      kind: 'text',
      lines: [],
      box: stroke.box,
      align: 'left',
      firstLineIndentPt: 0,
      dir: 'ltr',
      border: {
        side: 'top',
        color: stroke.color,
        widthPt: stroke.widthPt,
        spacePt: 0,
        indentLeftPt: Math.max(0, stroke.box.x0 - column.box.x0),
        indentRightPt: Math.max(0, column.box.x1 - stroke.box.x1),
      },
    }
    const at = column.blocks.findIndex((b) => b.box.y1 < stroke.box.y1)
    if (at === -1) column.blocks.push(bar)
    else column.blocks.splice(at, 0, bar)

    column.box = rectUnion(column.box, bar.box)
    const section = sections[sectionIndex]
    if (section) section.box = rectUnion(section.box, bar.box)
  }
  return { ignoredVertical, droppedBars: standalone.length - placed }
}
