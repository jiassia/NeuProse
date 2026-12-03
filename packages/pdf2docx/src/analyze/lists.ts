import { median, rectUnionAll } from '../geometry'
import type { Line, ListInfo, Span, TextBlock } from '../ir'
import { firstStrongDir } from './rtl'
import { isEastAsianScript, scriptOf } from '../script'

const LEVEL_X_TOL_EMS = 0.6

const HANGING_MIN_EMS = 0.8

const HANGING_MAX_EMS = 6

const MAX_LIST_LEVELS = 3

const WEAK_INDENT_MIN_EMS = 1.2

const STRONG_BULLETS = /^([•◦▪▫‣∙·●○■□◆◇])(\s*)/u

const WEAK_BULLETS = /^([–—−-])(\s+)/u

const ORDERED_DOT_PAREN = /^(\d{1,3})([.)])(\s*)/u

const ORDERED_PARENS = /^\((\d{1,3})\)(\s*)/u

const ORDERED_MULTI = /^(\d{1,3}(?:\.\d{1,3}){1,2})\.(\s*)/u

interface ParsedMarker {
  kind: 'bullet' | 'ordered'

  weak: boolean
  value?: number

  values?: number[]
  style?: ListInfo['style']

  text: string
}

const lineText = (line: Line): string => line.spans.map((s) => s.text).join('')

const lineFontSize = (line: Line): number => median(line.spans.map((s) => s.fontSize)) || 12

export function parseListMarker(line: Line): ParsedMarker | null {
  const text = lineText(line)
  const bodyOk = (matched: string, space: string): boolean => {
    if (space.length > 0) return true
    const rest = text.slice(matched.length)
    if (rest.length === 0) return false
    return isEastAsianScript(scriptOf(rest.codePointAt(0) ?? 0))
  }

  let m = STRONG_BULLETS.exec(text)
  if (m) {
    if (!bodyOk(m[0], m[2]!)) return null
    return { kind: 'bullet', weak: false, text: m[0] }
  }
  m = WEAK_BULLETS.exec(text)
  if (m && text.length > m[0].length) {
    return { kind: 'bullet', weak: true, text: m[0] }
  }
  m = ORDERED_MULTI.exec(text)
  if (m) {
    if (!bodyOk(m[0], m[2]!)) return null
    const values = m[1]!.split('.').map(Number)
    return {
      kind: 'ordered',
      weak: false,
      value: values[values.length - 1],
      values,
      style: 'multi',
      text: m[0],
    }
  }
  m = ORDERED_DOT_PAREN.exec(text)
  if (m) {
    if (!bodyOk(m[0], m[3]!)) return null
    return {
      kind: 'ordered',
      weak: false,
      value: Number(m[1]),
      style: m[2] === '.' ? 'dot' : 'paren',
      text: m[0],
    }
  }
  m = ORDERED_PARENS.exec(text)
  if (m) {
    if (!bodyOk(m[0], m[2]!)) return null
    return { kind: 'ordered', weak: false, value: Number(m[1]), style: 'parens', text: m[0] }
  }
  return null
}

function stripMarker(line: Line, count: number): Line {
  const spans: Span[] = []
  let remaining = count
  let atBoundary = true
  for (const span of line.spans) {
    let text = span.text
    if (remaining > 0) {
      const take = Math.min(remaining, text.length)
      text = text.slice(take)
      remaining -= take
    }
    if (remaining === 0 && atBoundary && text.length > 0) {
      text = text.replace(/^\s+/u, '')
      if (text.length > 0) atBoundary = false
    }
    if (text.length > 0) spans.push({ ...span, text })
  }
  return { ...line, spans }
}

interface ItemCand {

  srcIndex: number
  lines: Line[]
  marker: ParsedMarker

  x0: number
  fontSize: number

  hanging: boolean
}

interface Exploded {
  srcIndex: number
  block: TextBlock
  prefixLines: Line[]
  items: ItemCand[]
}

function explodeBlock(block: TextBlock, srcIndex: number): Exploded {
  const out: Exploded = { srcIndex, block, prefixLines: [], items: [] }
  const rtl = block.dir === 'rtl'
  let current: ItemCand | null = null
  for (const line of block.lines) {
    const marker = parseListMarker(line)
    if (marker) {
      current = {
        srcIndex,
        lines: [line],
        marker,
        x0: rtl ? line.box.x1 : line.box.x0,
        fontSize: lineFontSize(line),
        hanging: false,
      }
      out.items.push(current)
    } else if (current) {
      const indent = rtl
        ? (current.x0 - line.box.x1) / current.fontSize
        : (line.box.x0 - current.x0) / current.fontSize
      if (indent >= HANGING_MIN_EMS && indent <= HANGING_MAX_EMS) current.hanging = true
      current.lines.push(line)
    } else {
      out.prefixLines.push(line)
    }
  }
  return out
}

function levelOf(x0: number, levels: number[], tolPt: number): number {
  for (const [i, lx] of levels.entries()) if (Math.abs(x0 - lx) <= tolPt) return i
  return levels.length
}

export interface ListSeq {
  next: number

  lastOrdered?: {
    value: number
    style: NonNullable<ListInfo['style']>
    level: number
    seqId: number
    start: number
  }
}

function validateRegion(
  items: ItemCand[],
  seq: ListSeq,
  bodyLeftX0?: number,
  rtl = false,
): Map<ItemCand, ListInfo> {
  const accepted = new Map<ItemCand, ListInfo>()
  const em = median(items.map((i) => i.fontSize)) || 12
  const tolPt = LEVEL_X_TOL_EMS * em

  let ending: { y: number; run: NonNullable<ListSeq['lastOrdered']> } | undefined
  const endRun = (item: ItemCand, run: NonNullable<ListSeq['lastOrdered']>): void => {
    const y = item.lines[item.lines.length - 1]!.box.y0
    if (ending === undefined || y < ending.y) ending = { y, run }
  }

  const levelXs: number[] = []
  for (const item of items) {
    const lvl = levelOf(item.x0, levelXs, tolPt)
    if (lvl === levelXs.length) levelXs.push(item.x0)
  }
  const sortedXs = [...levelXs].sort((a, b) => (rtl ? b - a : a - b))
  const levelFor = (item: ItemCand): number => levelOf(item.x0, sortedXs, tolPt)

  {
    let run: ItemCand[] = []
    const flushMulti = (): void => {
      if (run.length >= 2) {
        const seqId = seq.next++
        const first = run[0]!.marker.values!
        for (const item of run) {
          accepted.set(item, {
            kind: 'ordered',
            level: first.length - 1,
            seqId,
            start: first[first.length - 1]!,
            style: 'multi',
            startValues: first,
            marker: item.marker.text,
          })
        }
      }
      run = []
    }
    for (const item of items.filter((i) => i.marker.style === 'multi')) {
      const v = item.marker.values!
      const pv = run[run.length - 1]?.marker.values
      const follows =
        pv !== undefined &&
        v.length === pv.length &&
        v.slice(0, -1).every((x, k) => x === pv[k]) &&
        v[v.length - 1] === pv[pv.length - 1]! + 1
      if (follows) {
        run.push(item)
      } else {
        flushMulti()
        run = [item]
      }
    }
    flushMulti()
  }

  for (const [level] of sortedXs.entries()) {
    if (level >= MAX_LIST_LEVELS) continue
    const atLevel = items.filter((i) => levelFor(i) === level && i.marker.style !== 'multi')

    const bullets = atLevel.filter((i) => i.marker.kind === 'bullet')
    const strongCount = bullets.filter((i) => !i.marker.weak).length
    const anyHanging = bullets.some((i) => i.hanging)

    const indented = (i: ItemCand): boolean => {

      if (rtl) return false
      return (
        bodyLeftX0 !== undefined &&
        i.x0 - bodyLeftX0 >= WEAK_INDENT_MIN_EMS * Math.max(i.fontSize, 1)
      )
    }
    const indentedWeakCount = bullets.filter((i) => i.marker.weak && indented(i)).length
    for (const item of bullets) {
      const ok = item.marker.weak
        ? anyHanging || (indentedWeakCount >= 2 && indented(item))
        : strongCount >= 2 || item.hanging
      if (ok) {
        accepted.set(item, { kind: 'bullet', level, marker: item.marker.text })
      }
    }

    const ordered = atLevel.filter(
      (i) => i.marker.kind === 'ordered' && (i.lines.length < 2 || i.hanging),
    )
    let run: ItemCand[] = []
    const flushRun = (): void => {
      if (run.length >= 2) {
        const seqId = seq.next++
        const start = run[0]!.marker.value!
        const style = run[0]!.marker.style!
        for (const item of run) {
          accepted.set(item, {
            kind: 'ordered',
            level,
            seqId,
            start,
            style: item.marker.style,
            marker: item.marker.text,
          })
        }
        const tail = run[run.length - 1]!
        endRun(tail, { value: tail.marker.value!, style, level, seqId, start })
      } else if (run.length === 1) {

        const item = run[0]!
        const prev = seq.lastOrdered
        if (
          prev !== undefined &&
          prev.style === item.marker.style &&
          prev.level === level &&
          prev.value + 1 === item.marker.value
        ) {
          accepted.set(item, {
            kind: 'ordered',
            level,
            seqId: prev.seqId,
            start: prev.start,
            style: item.marker.style,
            marker: item.marker.text,
          })
          endRun(item, { ...prev, value: item.marker.value! })
        }
      }
      run = []
    }
    for (const item of ordered) {
      const prev = run[run.length - 1]
      if (
        prev &&
        item.marker.value === prev.marker.value! + 1 &&
        item.marker.style === prev.marker.style
      ) {
        run.push(item)
      } else {
        flushRun()
        run = [item]
      }
    }
    flushRun()
  }
  if (ending !== undefined) seq.lastOrdered = ending.run
  return accepted
}

function itemToBlock(cand: ItemCand, info: ListInfo): TextBlock {
  const lines = [stripMarker(cand.lines[0]!, cand.marker.text.length), ...cand.lines.slice(1)]
  const kept = lines.filter((l) => l.spans.length > 0)
  const finalLines = kept.length > 0 ? kept : cand.lines
  return {
    kind: 'text',
    lines: finalLines,
    box: rectUnionAll(cand.lines.map((l) => l.box)),
    align: 'left',
    firstLineIndentPt: 0,
    dir: firstStrongDir(finalLines),
    list: info,
  }
}

function plainBlock(lines: Line[], src: TextBlock, isPrefix: boolean): TextBlock {
  return {
    kind: 'text',
    lines,
    box: rectUnionAll(lines.map((l) => l.box)),
    align: src.align,
    firstLineIndentPt: isPrefix ? src.firstLineIndentPt : 0,
    dir: firstStrongDir(lines),
  }
}

export function detectListBlocks(
  blocks: TextBlock[],
  seq: ListSeq,
  fallbackBodyLeftX0?: number,
): TextBlock[] {
  if (blocks.length === 0) return blocks
  const exploded = blocks.map((b, i) => explodeBlock(b, i))
  if (exploded.every((e) => e.items.length === 0)) return blocks

  const plainX0s = exploded
    .filter((e) => e.items.length === 0 && e.block.lines.length > 0)
    .map((e) => (e.block.dir === 'rtl' ? e.block.box.x1 : e.block.box.x0))
  const bodyLeftX0 = plainX0s.length > 0 ? median(plainX0s) : fallbackBodyLeftX0

  const regions: ItemCand[][] = []
  let region: ItemCand[] = []
  for (const e of exploded) {
    if ((e.items.length === 0 || e.prefixLines.length > 0) && region.length > 0) {
      regions.push(region)
      region = []
    }
    region.push(...e.items)
  }
  if (region.length > 0) regions.push(region)

  const accepted = new Map<ItemCand, ListInfo>()
  for (const r of regions) {
    const rtl = blocks[r[0]!.srcIndex]?.dir === 'rtl'
    for (const [cand, info] of validateRegion(r, seq, bodyLeftX0, rtl)) accepted.set(cand, info)
  }
  if (accepted.size === 0) return blocks

  const out: TextBlock[] = []
  for (const e of exploded) {
    if (e.items.length === 0 || !e.items.some((i) => accepted.has(i))) {
      out.push(e.block)
      continue
    }
    if (e.prefixLines.length > 0) out.push(plainBlock(e.prefixLines, e.block, true))
    let plainRun: Line[] = []
    const flushPlain = (): void => {
      if (plainRun.length > 0) out.push(plainBlock(plainRun, e.block, false))
      plainRun = []
    }
    for (const item of e.items) {
      const info = accepted.get(item)
      if (info) {
        flushPlain()
        out.push(itemToBlock(item, info))
      } else {
        plainRun.push(...item.lines)
      }
    }
    flushPlain()
  }
  return out
}
