export interface PdfReadingItem {
  str: string
  transform: readonly number[]
  width: number
  height: number
  hasEOL?: boolean
  dir?: string
}

interface Fragment<T> {
  item: T
  left: number
  right: number
  baseline: number
  size: number
}

/** Reorder one sustained two-column text block. Ambiguous layouts retain the PDF stream order. */
export function orderPdfTextItems<T extends PdfReadingItem>(items: readonly T[]): readonly T[] {
  const fragments: Fragment<T>[] = []
  for (const item of items) {
    if (!item.str.trim()) continue
    if (!Array.isArray(item.transform)) return items
    const [a = 0, b = 0, c = 0, , left = 0, baseline = 0] = item.transform
    const size = item.height || Math.abs(a)
    if (item.dir === 'rtl' || item.dir === 'ttb' || !(a > 0 && size > 0 && item.width > 0) ||
        ![left, baseline, size, item.width].every(Number.isFinite) || Math.abs(b) > size * 0.15 || Math.abs(c) > size * 0.15)
      return items
    fragments.push({ item, left, right: left + item.width, baseline, size })
  }
  if (fragments.length < 4 || fragments.length > 10000) return items
  fragments.sort((a, b) => b.baseline - a.baseline || a.left - b.left)
  const rows: Fragment<T>[][] = []
  for (const part of fragments) {
    const line = rows.at(-1), first = line?.[0]
    if (first && Math.abs(first.baseline - part.baseline) <= Math.min(first.size, part.size) * 0.35) line!.push(part)
    else rows.push([part])
  }
  for (const line of rows) line.sort((a, b) => a.left - b.left)
  const min = fragments.reduce((left, item) => Math.min(left, item.left), Infinity)
  const max = fragments.reduce((right, item) => Math.max(right, item.right), -Infinity)
  const size = [...fragments].sort((a, b) => a.size - b.size)[Math.floor(fragments.length / 2)]!.size
  const gap = Math.max(15, size * 1.65)
  const minGutter = min + (max - min) * 0.28, maxGutter = min + (max - min) * 0.72
  const candidates = new Set<number>()
  for (const row of rows) {
    let right = row[0]!.right
    for (const part of row.slice(1)) {
      if (part.left - right >= gap) {
        const middle = (part.left + right) / 2
        if (middle >= minGutter && middle <= maxGutter) candidates.add(Math.round(middle / 3) * 3)
      }
      right = Math.max(right, part.right)
    }
  }
  if (!candidates.size || candidates.size > 128) return items
  const splits = [...candidates].flatMap(x => {
    const paired: number[] = []
    for (const [i, row] of rows.entries()) {
      if (row.some(part => part.left < x && part.right > x)) continue
      const left = row.filter(part => part.right <= x), right = row.filter(part => part.left >= x)
      const letters = (parts: Fragment<T>[]) => parts.reduce((n, part) => n + part.item.str.trim().length, 0)
      if (letters(left) >= 12 && letters(right) >= 12 && right[0]!.left - left.at(-1)!.right >= gap) paired.push(i)
    }
    if (paired.length < 2) return []
    const first = paired[0]!, last = paired.at(-1)!
    const body = rows.slice(first, last + 1)
    if (body.some(row => row.some(part => part.left < x && part.right > x))) return []
    return [{ x, first, last, score: paired.length }]
  }).sort((a, b) => b.score - a.score || Math.abs(a.x - (min + max) / 2) - Math.abs(b.x - (min + max) / 2))
  const choice = splits[0]
  if (!choice || splits.some(other => other.score === choice.score && Math.abs(other.x - choice.x) > gap * 3 &&
      (other.first !== choice.first || other.last !== choice.last))) return items
  let { first, last } = choice
  const { x } = choice
  const leftStart = Math.min(...rows[first]!.filter(part => part.right <= x).map(part => part.left))
  const rightStart = Math.min(...rows[first]!.filter(part => part.left >= x).map(part => part.left))
  const extension = (line: Fragment<T>[], adjacent: Fragment<T>[]) => {
    const initial = line[0]!, end = line.at(-1)!
    return Math.abs(initial.baseline - adjacent[0]!.baseline) <= size * 2 &&
      ((end.right <= x && Math.abs(initial.left - leftStart) <= size) ||
       (initial.left >= x && Math.abs(initial.left - rightStart) <= size))
  }
  while (first > 0 && extension(rows[first - 1]!, rows[first]!)) first--
  while (last + 1 < rows.length && extension(rows[last + 1]!, rows[last]!)) last++
  const body = rows.slice(first, last + 1)
  const ordered = [...rows.slice(0, first), ...body.map(row => row.filter(part => part.right <= x)),
    ...body.map(row => row.filter(part => part.left >= x)), ...rows.slice(last + 1)]
  return ordered.flatMap(row => row.map((part, index) => {
    const next = row[index + 1]
    const space = next && next.left - part.right > part.size * 0.16 && !/\s$/.test(part.item.str) && !/^\s/.test(next.item.str)
    return { ...part.item, str: part.item.str + (space ? ' ' : ''), hasEOL: !next }
  }))
}

export function pdfReadingText(items: readonly PdfReadingItem[]): string {
  let text = ''
  let previous: { right: number; y: number; size: number } | undefined
  for (const item of orderPdfTextItems(items)) {
    if (!Array.isArray(item.transform) || item.transform.length < 6) {
      if (text && item.str && !/\s$/.test(text) && !/^\s/.test(item.str)) text += ' '
      text += item.str + (item.hasEOL ? '\n' : '')
      previous = undefined
      continue
    }
    const [a = 0, b = 0, , , x = 0, y = 0] = item.transform
    const size = item.height || Math.hypot(a, b) || 1
    if (previous && item.str.trim()) {
      if (Math.abs(y - previous.y) > Math.min(size, previous.size) * 0.5) {
        if (!text.endsWith('\n')) text += '\n'
      } else if (Math.abs(x - previous.right) > size * 0.25 && !/\s$/.test(text) && !/^\s/.test(item.str)) text += ' '
    }
    text += item.str
    if (item.hasEOL) text += '\n'
    if (item.str.trim()) previous = { right: x + item.width, y, size }
  }
  return text.trim()
}
