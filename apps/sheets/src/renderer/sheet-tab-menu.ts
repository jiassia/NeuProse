export interface SheetTabEntry {
  readonly id: string
  readonly name: string
  readonly hidden: boolean

  readonly veryHidden: boolean
}

export function unhideCandidates<T extends SheetTabEntry>(sheets: readonly T[]): T[] {
  return sheets.filter((sheet) => sheet.hidden && !sheet.veryHidden)
}

export function moveTargets<T extends SheetTabEntry>(sheets: readonly T[]): T[] {
  return sheets.filter((sheet) => !sheet.veryHidden)
}

export function visibleAfterRemoving(
  sheets: readonly SheetTabEntry[],
  ids: ReadonlySet<string>,
): number {
  return sheets.filter((sheet) => !sheet.hidden && !ids.has(sheet.id)).length
}

export function insertIndex(order: readonly string[], activeId: string): number {
  const index = order.indexOf(activeId)
  return index < 0 ? order.length : index
}

export function finalOrder(
  order: readonly string[],
  moving: ReadonlySet<string>,
  beforeId: string | null,
): string[] {
  const moved = order.filter((id) => moving.has(id))
  const rest = order.filter((id) => !moving.has(id))
  if (beforeId === null) return [...rest, ...moved]
  let anchor = order.indexOf(beforeId)
  while (anchor >= 0 && anchor < order.length && moving.has(order[anchor]!)) anchor += 1
  const anchorId = anchor >= 0 && anchor < order.length ? order[anchor]! : null
  const at = anchorId === null ? rest.length : rest.indexOf(anchorId)
  return [...rest.slice(0, at), ...moved, ...rest.slice(at)]
}

export interface ReorderStep {
  readonly id: string

  readonly to: number
}

export function planReorder(
  order: readonly string[],
  target: readonly string[],
  moving: ReadonlySet<string>,
): ReorderStep[] {
  const steps: ReorderStep[] = []
  const current = [...order]
  const rank = new Map(target.map((id, index) => [id, index]))
  const settled = new Set(order.filter((id) => !moving.has(id)))
  for (const id of target) {
    if (!moving.has(id)) continue
    const from = current.indexOf(id)
    if (from < 0) continue
    current.splice(from, 1)
    const mine = rank.get(id) ?? 0
    let to = 0
    current.forEach((other, index) => {
      if (settled.has(other) && (rank.get(other) ?? 0) < mine) to = index + 1
    })
    current.splice(to, 0, id)
    settled.add(id)
    if (from !== to) steps.push({ id, to })
  }
  return steps
}

export function applyReorder(order: readonly string[], steps: readonly ReorderStep[]): string[] {
  const current = [...order]
  for (const step of steps) {
    const from = current.indexOf(step.id)
    if (from < 0) continue
    current.splice(from, 1)
    current.splice(step.to, 0, step.id)
  }
  return current
}

export function tabRange(sheets: readonly SheetTabEntry[], fromId: string, toId: string): string[] {
  const order = sheets.map((sheet) => sheet.id)
  const a = order.indexOf(fromId)
  const b = order.indexOf(toId)
  if (a < 0 || b < 0) return [toId]
  const [start, end] = a <= b ? [a, b] : [b, a]
  return sheets
    .slice(start, end + 1)
    .filter((sheet) => !sheet.hidden)
    .map((sheet) => sheet.id)
}
