export interface OutlineEntry {
  level: number
  collapsed: boolean

  fileHidden?: boolean
}

export interface OutlineGroup {
  readonly level: number
  readonly start: number
  readonly end: number

  readonly summary: number

  readonly collapsed: boolean

  readonly folded: boolean
}

export interface IndexSpan {
  readonly start: number
  readonly end: number
}

export interface SheetOutlineState {
  readonly rows: Map<number, OutlineEntry>
  readonly cols: Map<number, OutlineEntry>
  summaryBelow: boolean
  summaryRight: boolean

  version: number

  readonly seededRows: Set<number>
}

export const MAX_OUTLINE_LEVEL = 7
export const OUTLINE_LEVEL_STEP = 13
export const OUTLINE_GUTTER_PAD = 3

export function outlineMaxLevel(entries: ReadonlyMap<number, OutlineEntry>): number {
  let max = 0
  for (const entry of entries.values()) if (entry.level > max) max = entry.level
  return Math.min(MAX_OUTLINE_LEVEL, max)
}

export function outlineGutterThickness(maxLevel: number): number {
  return maxLevel === 0 ? 0 : (maxLevel + 1) * OUTLINE_LEVEL_STEP + OUTLINE_GUTTER_PAD * 2
}

export function outlineColumnCenter(level: number): number {
  return OUTLINE_GUTTER_PAD + (level - 1) * OUTLINE_LEVEL_STEP + OUTLINE_LEVEL_STEP / 2
}

function sortedIndices(entries: ReadonlyMap<number, OutlineEntry>): number[] {
  const indices: number[] = []
  for (const [index, entry] of entries) if (entry.level > 0) indices.push(index)
  return indices.sort((left, right) => left - right)
}

export function outlineGroups(
  entries: ReadonlyMap<number, OutlineEntry>,
  summaryAfter: boolean,
  isHidden: (index: number) => boolean,
): OutlineGroup[] {
  const indices = sortedIndices(entries)
  const maxLevel = outlineMaxLevel(entries)
  const groups: OutlineGroup[] = []
  for (let level = 1; level <= maxLevel; level += 1) {
    let runStart = -1
    let runEnd = -1
    const close = (): void => {
      if (runStart < 0) return
      let hidden = true
      for (let index = runStart; index <= runEnd && hidden; index += 1) {
        if (!isHidden(index)) hidden = false
      }
      const summary = summaryAfter ? runEnd + 1 : runStart - 1
      groups.push({
        level,
        start: runStart,
        end: runEnd,
        summary,
        collapsed: hidden,
        folded: entries.get(summary)?.collapsed === true,
      })
      runStart = -1
    }
    for (const index of indices) {
      if ((entries.get(index)?.level ?? 0) < level) continue
      if (runStart >= 0 && index === runEnd + 1) {
        runEnd = index
        continue
      }
      close()
      runStart = index
      runEnd = index
    }
    close()
  }
  return groups
}

export function outlineSpansAtLeast(
  entries: ReadonlyMap<number, OutlineEntry>,
  level: number,
): IndexSpan[] {
  const spans: IndexSpan[] = []
  let current: { start: number; end: number } | null = null
  for (const index of sortedIndices(entries)) {
    if ((entries.get(index)?.level ?? 0) < level) continue
    if (current && index === current.end + 1) {
      current.end = index
      continue
    }
    if (current) spans.push(current)
    current = { start: index, end: index }
  }
  if (current) spans.push(current)
  return spans
}

export interface LevelButtonPlan {
  readonly hide: IndexSpan[]
  readonly show: IndexSpan[]

  readonly summaries: { index: number; collapsed: boolean }[]
}

export function levelButtonPlan(
  entries: ReadonlyMap<number, OutlineEntry>,
  groups: readonly OutlineGroup[],
  level: number,
): LevelButtonPlan {
  const hide = outlineSpansAtLeast(entries, level)
  const show: IndexSpan[] = []
  for (const span of outlineSpansAtLeast(entries, 1)) {
    let cursor = span.start
    for (const hidden of hide) {
      if (hidden.end < span.start || hidden.start > span.end) continue
      if (hidden.start > cursor) show.push({ start: cursor, end: hidden.start - 1 })
      cursor = hidden.end + 1
    }
    if (cursor <= span.end) show.push({ start: cursor, end: span.end })
  }
  const summaries = new Map<number, boolean>()
  for (const group of groups) {
    if (group.summary < 0) continue
    const collapsed = group.level >= level

    if (!summaries.has(group.summary) || !collapsed) summaries.set(group.summary, collapsed)
  }
  return {
    hide,
    show,
    summaries: [...summaries].map(([index, collapsed]) => ({ index, collapsed })),
  }
}

export interface GroupTogglePlan {
  readonly hide: IndexSpan[]
  readonly show: IndexSpan[]
  readonly summaries: { index: number; collapsed: boolean }[]
}

export function groupTogglePlan(
  groups: readonly OutlineGroup[],
  group: OutlineGroup,
  collapsed: boolean,
): GroupTogglePlan {
  const summaries = group.summary < 0 ? [] : [{ index: group.summary, collapsed }]
  if (collapsed) return { hide: [{ start: group.start, end: group.end }], show: [], summaries }
  const nested = groups.filter(
    (other) =>
      other.level > group.level &&
      other.start >= group.start &&
      other.end <= group.end &&

      other.summary !== group.summary &&
      other.folded,
  )
  return {
    hide: nested.map((other) => ({ start: other.start, end: other.end })),
    show: [{ start: group.start, end: group.end }],
    summaries,
  }
}

export function shiftOutlineEntries(
  entries: Map<number, OutlineEntry>,
  index: number,
  count: number,
): number {
  if (count === 0) return 0
  const above = index > 0 ? (entries.get(index - 1)?.level ?? 0) : 0
  const below = entries.get(index)?.level ?? 0
  const moved: [number, OutlineEntry][] = []
  for (const [at, entry] of entries) {
    if (at < index) continue
    entries.delete(at)
    if (count < 0 && at < index - count) continue
    moved.push([at + count, entry])
  }
  for (const [at, entry] of moved) entries.set(at, entry)
  const fill = count > 0 && above > 0 && below > 0 ? Math.min(above, below) : 0
  for (let at = index; fill > 0 && at < index + count; at += 1) {
    entries.set(at, { level: fill, collapsed: false })
  }
  return fill
}

export function moveOutlineEntries(
  entries: Map<number, OutlineEntry>,
  index: number,
  count: number,
  before: number,
): void {
  if (count <= 0 || (before >= index && before <= index + count)) return
  const first =
    before > index ? { start: index, end: index + count - 1 } : { start: before, end: index - 1 }
  const second =
    before > index
      ? { start: index + count, end: before - 1 }
      : { start: index, end: index + count - 1 }
  const moved: [number, OutlineEntry][] = []
  for (const [at, entry] of entries) {
    if (at >= first.start && at <= first.end) {
      entries.delete(at)
      moved.push([at + (second.end - second.start + 1), entry])
    } else if (at >= second.start && at <= second.end) {
      entries.delete(at)
      moved.push([at - (first.end - first.start + 1), entry])
    }
  }
  for (const [at, entry] of moved) entries.set(at, entry)
}

export function groupLevelOps(
  entries: ReadonlyMap<number, OutlineEntry>,
  start: number,
  end: number,
  delta: 1 | -1,
): { start: number; end: number; level: number }[] {
  const ops: { start: number; end: number; level: number }[] = []
  let runStart = start
  let runLevel = entries.get(start)?.level ?? 0
  const closeRun = (runEnd: number): void => {
    const level = Math.min(MAX_OUTLINE_LEVEL, Math.max(0, runLevel + delta))
    if (level !== runLevel) ops.push({ start: runStart, end: runEnd, level })
  }
  for (let index = start + 1; index <= end; index += 1) {
    const level = entries.get(index)?.level ?? 0
    if (level !== runLevel) {
      closeRun(index - 1)
      runStart = index
      runLevel = level
    }
  }
  closeRun(end)
  return ops
}
