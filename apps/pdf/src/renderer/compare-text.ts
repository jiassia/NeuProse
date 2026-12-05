export interface PageText {
  pageIndex: number
  text: string
}

export interface DiffLine {
  line: string

  index: number
}

export type PageChange = 'same' | 'changed' | 'added' | 'removed' | 'moved' | 'unreadable'

export interface PageDiff {
  originalPage: number | null
  revisedPage: number | null
  change: PageChange
  needsVisualReview: boolean
  added: DiffLine[]
  removed: DiffLine[]
  addedCount: number
  removedCount: number

  truncated?: boolean
}

export interface CompareResult {
  pages: PageDiff[]
  equal: boolean
}

const MAX_DIFF_LINES = 4000

export function normalizePageText(text: string): string[] {
  return text
    .split('\n')
    .map((line) => line.replace(/\s+/g, ' ').trim())
    .filter((line) => line !== '')
}

interface Keep {
  text: string
  aIndex: number
  bIndex: number
}

function lcs(a: string[], b: string[]): Keep[] {
  const rows = a.length
  const cols = b.length
  const width = cols + 1
  const table = new Int32Array((rows + 1) * width)
  for (let i = rows - 1; i >= 0; i--) {
    for (let j = cols - 1; j >= 0; j--) {
      table[i * width + j] =
        a[i] === b[j]
          ? table[(i + 1) * width + j + 1]! + 1
          : Math.max(table[(i + 1) * width + j]!, table[i * width + j + 1]!)
    }
  }
  const out: Keep[] = []
  let i = 0
  let j = 0
  while (i < rows && j < cols) {
    if (a[i] === b[j]) {
      out.push({ text: a[i]!, aIndex: i, bIndex: j })
      i++
      j++
    } else if (table[(i + 1) * width + j]! >= table[i * width + j + 1]!) {
      i++
    } else {
      j++
    }
  }
  return out
}

export function diffLines(a: string[], b: string[]): { added: DiffLine[]; removed: DiffLine[] } {
  const kept = lcs(a, b)
  const added: DiffLine[] = []
  const removed: DiffLine[] = []
  let ai = 0
  let bi = 0
  for (const keep of kept) {
    while (ai < keep.aIndex) removed.push({ line: a[ai++]!, index: ai - 1 })
    while (bi < keep.bIndex) added.push({ line: b[bi++]!, index: bi - 1 })
    ai++
    bi++
  }
  while (ai < a.length) removed.push({ line: a[ai++]!, index: ai - 1 })
  while (bi < b.length) added.push({ line: b[bi++]!, index: bi - 1 })
  return { added, removed }
}

// Match identical extracted text independently of line wraps and page numbers.
// The longest increasing subsequence supplies stable anchors around insertions
// and deletions. Exact pairs outside that order represent reordered content.
function orderedAnchors(matches: readonly number[]): number[] {
  const tails: number[] = [], previous = new Int32Array(matches.length).fill(-1)
  for (let index = 0; index < matches.length; index++) {
    const value = matches[index]!
    if (value < 0) continue
    let lo = 0, hi = tails.length
    while (lo < hi) {
      const mid = (lo + hi) >>> 1
      if (matches[tails[mid]!]! < value) lo = mid + 1
      else hi = mid
    }
    if (lo) previous[index] = tails[lo - 1]!
    tails[lo] = index
  }
  const result: number[] = []
  for (let i = tails.at(-1) ?? -1; i >= 0; i = previous[i]!) result.push(i)
  return result.reverse()
}

export function compareDocuments(left: PageText[], right: PageText[]): CompareResult {
  const before = left.map(page => normalizePageText(page.text))
  const after = right.map(page => normalizePageText(page.text))
  const available = new Map<string, number[]>()
  for (let j = after.length - 1; j >= 0; j--) {
    const key = after[j]!.join(' ')
    if (!key) continue
    const bucket = available.get(key) ?? []
    bucket.push(j)
    available.set(key, bucket)
  }
  const matches = before.map(lines => available.get(lines.join(' '))?.pop() ?? -1)
  const claimed = new Set(matches.filter(index => index >= 0))
  const anchors = orderedAnchors(matches)
  const stable = new Set(anchors)
  const pages: PageDiff[] = []
  function compare(i: number | null, j: number | null, exact = false) {
    const a = i !== null ? before[i]! : [], b = j !== null ? after[j]! : []
    const needsVisualReview = (i !== null && !a.length) || (j !== null && !b.length)
    const change: PageChange = i === null ? 'added' : j === null ? 'removed' : needsVisualReview ? 'unreadable'
      : exact ? (stable.has(i) ? 'same' : 'moved') : 'changed'
    const diff: PageDiff = { originalPage: i !== null ? left[i]!.pageIndex + 1 : null,
      revisedPage: j !== null ? right[j]!.pageIndex + 1 : null, change, needsVisualReview,
      added: [], removed: [], addedCount: 0, removedCount: 0 }
    if (!exact && !needsVisualReview) {
      if (a.length > MAX_DIFF_LINES || b.length > MAX_DIFF_LINES) {
        diff.truncated = true
        diff.removedCount = a.length
        diff.addedCount = b.length
      } else {
        const { added, removed } = diffLines(a, b)
        Object.assign(diff, { added, removed, addedCount: added.length, removedCount: removed.length })
      }
    }
    pages.push(diff)
  }
  for (let i = 0; i < matches.length; i++) {
    if (matches[i]! >= 0) compare(i, matches[i]!, true)
  }
  let oldStart = 0, newStart = 0
  for (const oldEnd of [...anchors, left.length]) {
    const newEnd = matches[oldEnd] ?? right.length
    const oldGap: number[] = [], newGap: number[] = []
    for (let i = oldStart; i < oldEnd; i++) if (matches[i] === -1) oldGap.push(i)
    for (let j = newStart; j < newEnd; j++) if (!claimed.has(j)) newGap.push(j)
    for (let k = 0; k < Math.max(oldGap.length, newGap.length); k++) compare(oldGap[k] ?? null, newGap[k] ?? null)
    oldStart = oldEnd + 1
    newStart = newEnd + 1
  }
  pages.sort((a, b) => (a.revisedPage ?? a.originalPage!) - (b.revisedPage ?? b.originalPage!))
  return { pages, equal: pages.length > 0 && pages.every(page => page.change === 'same') }
}
