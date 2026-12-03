import { median, overlapRatio, rectCenterX, rectCenterY } from '../geometry'
import type { Line } from '../ir'
import type { ExtractedPage } from '../extract'
import { clusterCombiningMarks, groupIntoLines } from './lines'
import { lineHasRtl, normalizeArabicForms, reorderVisualToLogical } from './rtl'
import { buildSpans } from './spans'
import { groupIntoWords } from './words'

const CALIBRATE_MIN_RATIO = 0.3
const CALIBRATE_MAX_RATIO = 0.9

export function calibrateFontSizes(chars: ExtractedPage['chars']): void {
  const groups = new Map<string, number[]>()
  const keyOf = (c: ExtractedPage['chars'][number]): string =>
    `${c.fontFamily}|${c.fontSize.toFixed(1)}`
  for (const c of chars) {
    if (c.fontSize <= 0 || c.text.trim() === '') continue
    const looseH = c.looseBox.y1 - c.looseBox.y0
    if (looseH <= 0) continue
    let group = groups.get(keyOf(c))
    if (!group) groups.set(keyOf(c), (group = []))
    group.push(looseH)
  }
  const corrected = new Map<string, number>()
  for (const [key, heights] of groups) {
    const declared = Number(key.slice(key.lastIndexOf('|') + 1))
    const effective = median(heights)
    const ratio = effective / declared
    if (ratio >= CALIBRATE_MIN_RATIO && ratio <= CALIBRATE_MAX_RATIO) {
      corrected.set(key, effective)
    }
  }
  if (corrected.size === 0) return
  for (const c of chars) {
    const size = corrected.get(keyOf(c))
    if (size !== undefined) c.fontSize = size
  }
}

const DOUBLE_DRAW_MAX_DIST_RATIO = 0.3

const DOUBLE_DRAW_MIN_SIZE_RATIO = 0.8
const DOUBLE_DRAW_MAX_SIZE_RATIO = 1.25

const DOUBLE_DRAW_MIN_BOX_OVERLAP = 0.5

const LIGATURE_BOX_EPSILON = 0.05

function isLigatureExpansionPair(
  ia: number,
  ib: number,
  a: ExtractedPage['chars'][number],
  b: ExtractedPage['chars'][number],
): boolean {
  if (Math.abs(ia - ib) !== 1) return false
  if (a.textObjId !== undefined && b.textObjId !== undefined && a.textObjId !== b.textObjId)
    return false
  return (
    Math.abs(a.box.x0 - b.box.x0) <= LIGATURE_BOX_EPSILON &&
    Math.abs(a.box.x1 - b.box.x1) <= LIGATURE_BOX_EPSILON &&
    Math.abs(a.box.y0 - b.box.y0) <= LIGATURE_BOX_EPSILON &&
    Math.abs(a.box.y1 - b.box.y1) <= LIGATURE_BOX_EPSILON
  )
}

export function dedupeDoubleDrawnChars(chars: ExtractedPage['chars']): void {
  const byCode = new Map<number, number[]>()
  for (let i = 0; i < chars.length; i++) {
    const c = chars[i]!
    if (c.isGenerated || c.text.trim() === '') continue
    let list = byCode.get(c.code)
    if (!list) byCode.set(c.code, (list = []))
    list.push(i)
  }
  const dropped = new Set<number>()
  for (const list of byCode.values()) {
    if (list.length < 2) continue
    let maxSize = 1
    for (const index of list) maxSize = Math.max(maxSize, Math.max(chars[index]!.fontSize, 1))
    const cellSize = DOUBLE_DRAW_MAX_DIST_RATIO * maxSize
    const buckets = new Map<string, number[]>()
    const addToBucket = (position: number, x: number, y: number): void => {
      const key = `${Math.floor(x / cellSize)},${Math.floor(y / cellSize)}`
      const bucket = buckets.get(key)
      if (bucket) bucket.push(position)
      else buckets.set(key, [position])
    }
    const centers = list.map((index, position) => {
      const centerX = rectCenterX(chars[index]!.box)
      const centerY = rectCenterY(chars[index]!.box)
      addToBucket(position, centerX, centerY)
      return { centerX, centerY }
    })
    for (let a = 0; a < list.length; a++) {
      const ia = list[a]!
      if (dropped.has(ia)) continue
      const ca = chars[ia]!
      const centerA = centers[a]!
      const cellX = Math.floor(centerA.centerX / cellSize)
      const cellY = Math.floor(centerA.centerY / cellSize)
      const candidatePositions = new Set<number>()
      for (let dx = -1; dx <= 1; dx++) {
        for (let dy = -1; dy <= 1; dy++) {
          for (const position of buckets.get(`${cellX + dx},${cellY + dy}`) ?? []) {
            if (position > a) candidatePositions.add(position)
          }
        }
      }
      const candidates = [...candidatePositions].sort((x, y) => x - y)
      for (const b of candidates) {
        const ib = list[b]!
        if (dropped.has(ib)) continue
        const cb = chars[ib]!
        const sizeA = Math.max(ca.fontSize, 1)
        const sizeB = Math.max(cb.fontSize, 1)
        const ratio = sizeB / sizeA
        if (ratio < DOUBLE_DRAW_MIN_SIZE_RATIO || ratio > DOUBLE_DRAW_MAX_SIZE_RATIO) continue
        const dx = centerA.centerX - centers[b].centerX
        const dy = centerA.centerY - centers[b].centerY
        if (Math.hypot(dx, dy) >= DOUBLE_DRAW_MAX_DIST_RATIO * Math.max(sizeA, sizeB)) continue
        if (overlapRatio(ca.box, cb.box) < DOUBLE_DRAW_MIN_BOX_OVERLAP) continue
        if (isLigatureExpansionPair(ia, ib, ca, cb)) continue
        dropped.add(sizeA > sizeB * 1.01 ? ib : ia)
        if (dropped.has(ia)) break
      }
    }
  }
  if (dropped.size === 0) return
  let w = 0
  for (let i = 0; i < chars.length; i++) {
    if (!dropped.has(i)) chars[w++] = chars[i]!
  }
  chars.length = w
}

const SC_INDICATORS = '为对说这读们还进关问间门业务经条现发见车书长风华万与从众体单声义写办产乐让论'
const TC_INDICATORS = '為對說這讀們還進關問間門業務經條現發見車書長風華萬與從眾體單聲義寫辦產樂讓論'

const REGIONAL_MIN_SC_CHARS = 10

const TC_ARTIFACT_FAMILIES: Array<[RegExp, string]> = [
  [/hei|pingfang/i, 'SimHei'],
  [/kai/i, 'KaiTi'],
  [/song|sung|ming/i, 'SimSun'],
]

export function normalizeRegionalFontArtifacts(chars: ExtractedPage['chars']): void {
  let sc = 0
  let tc = 0
  for (const c of chars) {
    const ch = String.fromCodePoint(c.code)
    if (SC_INDICATORS.includes(ch)) sc++
    else if (TC_INDICATORS.includes(ch)) tc++
  }
  if (sc < REGIONAL_MIN_SC_CHARS || tc > 0) return
  for (const c of chars) {
    if (!/\sTC$/.test(c.fontFamily)) continue
    const mapped = TC_ARTIFACT_FAMILIES.find(([re]) => re.test(c.fontFamily))
    c.fontFamily = mapped ? mapped[1] : 'FangSong'
  }
}

export function analyzeChars(chars: ExtractedPage['chars']): Line[] {
  const clustered = clusterCombiningMarks(normalizeArabicForms(chars))
  const lines: Line[] = []
  for (const raw of groupIntoLines(clustered)) {
    const rtl = lineHasRtl(raw.chars)
    const ordered = rtl ? reorderVisualToLogical(raw.chars) : raw.chars
    const spans = buildSpans(groupIntoWords(ordered, { inferSpaces: !rtl }))
    if (spans.length === 0) continue
    lines.push({
      spans,
      box: raw.box,
      baseline: raw.baseline,
      endsWithHyphen: raw.endsWithHyphen,
    })
  }
  return lines
}

const isCjkDashNeighbor = (code: number): boolean =>
  (code >= 0x1100 && code <= 0x115f) ||
  (code >= 0x2e80 && code <= 0x9fff) ||
  (code >= 0x3000 && code <= 0x303f) ||
  (code >= 0xac00 && code <= 0xd7a3) ||
  (code >= 0xf900 && code <= 0xfaff) ||
  (code >= 0xff00 && code <= 0xff60)

export function normalizeCjkDashes(chars: ExtractedPage['chars']): void {
  for (let i = 0; i < chars.length; i++) {
    if (chars[i]!.code !== 0x2014) continue
    let end = i
    while (end + 1 < chars.length && chars[end + 1]!.code === 0x2014) end++
    const prev = chars[i - 1]
    const next = chars[end + 1]
    if (
      (prev !== undefined && isCjkDashNeighbor(prev.code)) ||
      (next !== undefined && isCjkDashNeighbor(next.code))
    ) {
      for (let k = i; k <= end; k++) {
        chars[k]!.code = 0x2015
        chars[k]!.text = '―'
      }
    }
    i = end
  }
}
