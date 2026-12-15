import type { PageEntry } from './search'

export interface BlockLine {

  rect: [number, number, number, number]
  text: string

  y: number
  fontSize: number

  font?: string
}

export interface TextBlock {
  rect: [number, number, number, number]

  fontSize: number

  lineHeight: number

  align: 'left' | 'center' | 'right'
  lines: BlockLine[]
}

interface Frag {
  x: number
  y: number
  w: number
  h: number
  text: string
  font?: string
}

const EDGE_TOL_EM = 0.6

const MAX_INDENT_EM = 2.5

const LIST_MARKER = /^(?:[•◦▪▫‣⁃●○■□◆◇►▶➢✓✔]|[(（]?\d{1,2}(?:[.)]\s|[）、]))/

const median = (nums: number[]): number => {
  const s = [...nums].sort((a, b) => a - b)
  return s[Math.floor(s.length / 2)]!
}

const lowMedian = (nums: number[]): number => {
  const s = [...nums].sort((a, b) => a - b)
  return s[Math.ceil(s.length / 2) - 1]!
}

const dominant = (pairs: [size: number, weight: number][]): number => {
  const byBucket = new Map<number, number>()
  for (const [size, weight] of pairs) {
    const b = Math.round(size * 2) / 2
    byBucket.set(b, (byBucket.get(b) ?? 0) + weight)
  }
  let best = pairs[0]![0]
  let bestW = -1
  for (const [b, w] of byBucket)
    if (w > bestW) {
      bestW = w
      best = b
    }
  return best
}

function firstTokenWidth(text: string, fs: number): number {
  const t = text.trimStart()
  if (!t) return 0
  if (/^[\u2e80-\u9fff\uf900-\ufaff]/.test(t)) return fs * 2
  const token = /^\S+/.exec(t)![0]
  return token.length * fs * 0.6
}

const buildLine = (seg: Frag[]): BlockLine => {
  let text = ''
  let x1 = Infinity
  let y1 = Infinity
  let x2 = -Infinity
  let y2 = -Infinity
  let prev: Frag | null = null
  for (const f of seg) {
    if (prev && f.x - (prev.x + prev.w) > f.h * 0.15 && !/\s$/.test(text) && !/^\s/.test(f.text))
      text += ' '
    text += f.text
    prev = f
    x1 = Math.min(x1, f.x)

    y1 = Math.min(y1, f.y - f.h * 0.2)
    x2 = Math.max(x2, f.x + f.w)
    y2 = Math.max(y2, f.y + f.h)
  }
  const fontW = new Map<string, number>()
  for (const f of seg) if (f.font) fontW.set(f.font, (fontW.get(f.font) ?? 0) + f.w)
  let font: string | undefined
  let fontBest = 0
  for (const [name, w] of fontW)
    if (w > fontBest) {
      fontBest = w
      font = name
    }
  return {
    rect: [x1, y1, x2, y2],
    text,
    y: seg[0]!.y,
    fontSize: dominant(seg.map((f) => [f.h, f.w])),
    ...(font ? { font } : {}),
  }
}

interface Para {
  lines: BlockLine[]

  leads: number[]
}

export function reflowOverflows(
  blk: { leftPt: number; firstBaseline: number; widthPt: number; bottomPt: number },
  lineCount: number,
  lineLeading: number,
  fontSizePt: number,
  others: { rect: [number, number, number, number] }[] | undefined,
  selfRect: [number, number, number, number],
): boolean {
  const lastBaseline = blk.firstBaseline - (lineCount - 1) * lineLeading

  if (lastBaseline >= blk.bottomPt - fontSizePt * 0.1) return false
  if (!others) return true
  const band = [
    blk.leftPt,
    lastBaseline - fontSizePt * 0.3,
    blk.leftPt + blk.widthPt,
    blk.bottomPt,
  ] as const
  return others.some((b) => {
    const r = b.rect
    if (
      r[0] === selfRect[0] &&
      r[1] === selfRect[1] &&
      r[2] === selfRect[2] &&
      r[3] === selfRect[3]
    )
      return false
    return (
      Math.min(r[2], band[2]) - Math.max(r[0], band[0]) > 1 &&
      Math.min(r[3], band[3]) - Math.max(r[1], band[1]) > 1
    )
  })
}

export function groupPageBlocks(entry: PageEntry): TextBlock[] {
  const frags: Frag[] = []
  for (const it of entry.items) {
    if (it.direction || !(it.w > 0) || !(it.h > 0)) continue
    const text = entry.text.slice(it.start, it.end)
    if (!text.trim()) continue
    frags.push({ x: it.x, y: it.y, w: it.w, h: it.h, text, font: it.font })
  }
  if (frags.length === 0) return []

  frags.sort((a, b) => b.y - a.y || a.x - b.x)
  const rows: Frag[][] = []
  for (const f of frags) {
    const row = rows[rows.length - 1]
    const anchor = row?.[0]
    if (row && anchor && Math.abs(f.y - anchor.y) <= Math.max(f.h, anchor.h) * 0.3) row.push(f)
    else rows.push([f])
  }

  const lines: BlockLine[] = []
  for (const row of rows) {
    row.sort((a, b) => a.x - b.x)
    let seg: Frag[] = [row[0]!]
    for (let i = 1; i < row.length; i++) {
      const f = row[i]!
      const last = seg[seg.length - 1]!
      if (f.x - (last.x + last.w) > Math.max(f.h, last.h) * 1.2) {
        lines.push(buildLine(seg))
        seg = [f]
      } else seg.push(f)
    }
    lines.push(buildLine(seg))
  }

  lines.sort((a, b) => b.y - a.y || a.rect[0] - b.rect[0])
  const open: Para[] = []
  for (const ln of lines) {
    let best: Para | null = null
    let bestOv = 0
    for (const p of open) {
      const last = p.lines[p.lines.length - 1]!
      const gap = last.y - ln.y
      if (gap <= 0) continue
      const fs = Math.max(last.fontSize, ln.fontSize)
      if (Math.abs(last.fontSize - ln.fontSize) > fs * 0.1) continue

      const maxGap = p.leads.length ? median(p.leads) * 1.5 : fs * 2.5
      if (gap > maxGap) continue
      let x1 = Infinity
      let x2 = -Infinity
      for (const l of p.lines) {
        x1 = Math.min(x1, l.rect[0])
        x2 = Math.max(x2, l.rect[2])
      }
      const ov = Math.min(x2, ln.rect[2]) - Math.max(x1, ln.rect[0])
      const narrow = Math.min(x2 - x1, ln.rect[2] - ln.rect[0])
      if (!(narrow > 0) || ov < narrow * 0.6) continue
      if (ov > bestOv) {
        bestOv = ov
        best = p
      }
    }
    if (best) {
      best.leads.push(best.lines[best.lines.length - 1]!.y - ln.y)
      best.lines.push(ln)
    } else open.push({ lines: [ln], leads: [] })
  }

  for (let i = open.length - 1; i >= 0; i--) {
    const p = open[i]!
    if (p.lines.length < 2) continue
    let x1 = Infinity
    let x2 = -Infinity
    for (const l of p.lines) {
      x1 = Math.min(x1, l.rect[0])
      x2 = Math.max(x2, l.rect[2])
    }
    const fs = dominant(p.lines.map((l) => [l.fontSize, l.rect[2] - l.rect[0]]))
    const leftSet = inferAlign(p.lines, x1, x2, fs) === 'left'
    const parts: Para[] = []
    let cur: Para = { lines: [p.lines[0]!], leads: [] }
    for (let j = 1; j < p.lines.length; j++) {
      const prev = p.lines[j - 1]!
      const ln = p.lines[j]!
      const shortfall = x2 - prev.rect[2]
      if (
        (leftSet && shortfall > firstTokenWidth(ln.text, ln.fontSize) + ln.fontSize * 1.5) ||
        startsNewParagraph(cur.lines, ln, fs, leftSet, x2)
      ) {
        parts.push(cur)
        cur = { lines: [ln], leads: [] }
      } else {
        cur.leads.push(p.leads[j - 1]!)
        cur.lines.push(ln)
      }
    }
    parts.push(cur)
    if (parts.length > 1) open.splice(i, 1, ...parts)
  }

  const split: Para[] = []
  for (const p of open) {
    if (p.leads.length === 0) {
      split.push(p)
      continue
    }
    if (p.leads.length === 1) {

      const fs = Math.max(p.lines[0]!.fontSize, p.lines[1]!.fontSize)
      if (p.leads[0]! > fs * 2.1) {
        split.push({ lines: [p.lines[0]!], leads: [] }, { lines: [p.lines[1]!], leads: [] })
      } else split.push(p)
      continue
    }
    const med = lowMedian(p.leads)
    let cur: Para = { lines: [p.lines[0]!], leads: [] }
    for (let i = 1; i < p.lines.length; i++) {
      const lead = p.leads[i - 1]!

      if (lead > med * 1.25) {
        split.push(cur)
        cur = { lines: [p.lines[i]!], leads: [] }
      } else {
        cur.leads.push(lead)
        cur.lines.push(p.lines[i]!)
      }
    }
    split.push(cur)
  }

  return split.map((p) => {
    let x1 = Infinity
    let y1 = Infinity
    let x2 = -Infinity
    let y2 = -Infinity
    for (const l of p.lines) {
      x1 = Math.min(x1, l.rect[0])
      y1 = Math.min(y1, l.rect[1])
      x2 = Math.max(x2, l.rect[2])
      y2 = Math.max(y2, l.rect[3])
    }
    const fontSize = dominant(p.lines.map((l) => [l.fontSize, l.rect[2] - l.rect[0]]))
    return {
      rect: [x1, y1, x2, y2],
      fontSize,
      lineHeight: p.leads.length ? median(p.leads) : fontSize * 1.2,
      align: inferAlign(p.lines, x1, x2, fontSize),
      lines: p.lines,
    }
  })
}

function startsNewParagraph(
  lines: BlockLine[],
  ln: BlockLine,
  fontSize: number,
  leftSet: boolean,
  x2: number,
): boolean {
  if (LIST_MARKER.test(ln.text.trimStart())) return true
  const first = lines[0]!
  const headingShortfall = x2 - first.rect[2] > firstTokenWidth(ln.text, ln.fontSize)
  if (lines.length === 1 && first.font && ln.font && first.font !== ln.font && headingShortfall) {
    return true
  }
  if (!leftSet) return false
  if (lines.length === 1) return Math.abs(ln.rect[0] - first.rect[0]) > fontSize * MAX_INDENT_EM
  return Math.abs(ln.rect[0] - lines[1]!.rect[0]) > fontSize * EDGE_TOL_EM
}

function inferAlign(
  lines: BlockLine[],
  x1: number,
  x2: number,
  fontSize: number,
): 'left' | 'center' | 'right' {
  if (lines.length < 2) return 'left'
  const tol = fontSize * EDGE_TOL_EM
  const mid = (x1 + x2) / 2

  const two = lines.length === 2
  const dev = (sel: (l: BlockLine) => number, skip: (i: number) => boolean) =>
    Math.max(...lines.map((l, i) => (!two && skip(i) ? 0 : Math.abs(sel(l)))))
  const leftDev = dev(
    (l) => l.rect[0] - x1,
    (i) => i === 0,
  )
  const rightDev = dev(
    (l) => x2 - l.rect[2],
    (i) => i === lines.length - 1,
  )
  const centerDev = dev(
    (l) => (l.rect[0] + l.rect[2]) / 2 - mid,
    () => false,
  )
  if (leftDev <= tol && leftDev <= centerDev && leftDev <= rightDev) return 'left'
  if (two && rightDev <= tol) {

    const shift = Math.abs(lines[0]!.rect[0] - lines[1]!.rect[0])
    if (shift > tol && shift <= fontSize * MAX_INDENT_EM) return 'left'
  }
  if (centerDev <= tol && centerDev <= rightDev) return 'center'
  if (!two) {

    const rest = lines.slice(1)
    const restX1 = Math.min(...rest.map((l) => l.rect[0]))
    const restDev = Math.max(...rest.map((l) => l.rect[0] - restX1))
    const inset = restX1 - x1
    if (
      lines[0]!.rect[0] - x1 <= tol &&
      restDev <= tol &&
      inset > tol &&
      inset <= fontSize * MAX_INDENT_EM
    ) {
      return 'left'
    }
  }
  if (rightDev <= tol) return 'right'
  return 'left'
}
