import { createHash } from 'node:crypto'
import { promisify } from 'node:util'
import { gunzip } from 'node:zlib'
import type { LatexSynctexBox, LatexSynctexForwardRequest, LatexSynctexInverseRequest } from '../../shared/ipc'
import type { SnapshotFile } from '../project-authority'
import { plainMacroCandidates } from './synctex-macros'

const unzip = promisify(gunzip)
export const MAX_SYNCTEX_BYTES = 8 * 1024 * 1024
const MAX_EXPANDED_BYTES = 32 * 1024 * 1024
const MAX_HEADER_BYTES = 2 * 1024 * 1024
const MAX_RECORD_BYTES = 8192
const MAX_RECORDS = 1_000_000
const MAX_INPUTS = 16_384
const MAX_ANCHORS = 150_000
const MAX_PAGE_ANCHORS = 30_000
const MAX_DEPTH = 256
const MAX_LINE_GAP = 2
const MAX_INVERSE_DISTANCE = 18
// 上游 SyncTeX 将 65,536 个 TeX sp 定义为 1 pt；PDF 和 PDF.js 使用 bp。
const SP_PER_BP = 65_536 * 72.27 / 72
const CODE_PAGES: Readonly<Record<number, string>> = {
  65001: 'utf-8', 874: 'windows-874', 932: 'shift_jis', 936: 'gb18030', 949: 'euc-kr', 950: 'big5',
}

export interface SynctexEnvironment {
  drive: string
  codePage: number
}

interface Source {
  fileId: string
  relativePath: string
  revision: string
  lines: number
}

// One bit per source line is sufficient to recognize an empty paragraph
// terminator without retaining another copy of the source text.
const sourceBlankLines = new WeakMap<Source, Uint8Array>()

function sourceLineIsBlank(source: Source | undefined, line: number): boolean {
  if (!source || line < 1 || line > source.lines) return false
  const bits = sourceBlankLines.get(source)
  return !!bits && (bits[line >>> 3] & (1 << (line & 7))) !== 0
}

interface Anchor {
  tag: number
  line: number
  column: number
  page: number
  x: number
  y: number
  left: number
  right: number
  top: number
  bottom: number
  strength: number
  boxId: number
  completeBoxEnd?: boolean
}

interface MacroMapping {
  fileId: string
  line: number
  column: number
  endColumn: number
  callLine: number
  page: number
  x: number
  y: number
  box: LatexSynctexBox
}

export interface SynctexIndex {
  byFileId: ReadonlyMap<string, Source>
  byTag: ReadonlyMap<number, Source>
  bySource: ReadonlyMap<string, readonly Anchor[]>
  byPage: ReadonlyMap<number, readonly Anchor[]>
  macroDefinitions: ReadonlyMap<string, ReadonlyMap<number, MacroMapping>>
  macroPages: ReadonlyMap<number, readonly MacroMapping[]>
}

export function parseSynctexEnvironment(firstStderrLine: string): SynctexEnvironment | null {
  const match = /^NEUPROSE_SYNCTEX ([A-Z]): (\d{1,5})$/.exec(firstStderrLine.trimEnd())
  return match ? { drive: match[1].toLowerCase(), codePage: Number(match[2]) } : null
}

function pathKey(input: string, drive: string, buildId: string): string | null {
  // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
  if (!input || input.length > 1024 || /[\x00-\x1f\x7f]/.test(input)) return null
  let path = input.replace(/\\/g, '/')
  const prefix = /^([a-z]):\/+/i.exec(path)
  if (prefix) {
    if (prefix[1].toLowerCase() !== drive) return null
    path = path.slice(prefix[0].length)
  }
  if (path.startsWith('/') || path.includes(':')) return null
  const parts = path.split('/').filter((part) => part && part !== '.')
  // 不接受回退、设备路径或 Windows 可能另作解释的尾随点与空格。
  if (parts.some((part) => part === '..' || /[. ]$/.test(part))) return null
  if (prefix && parts[0]?.toLowerCase() === 'builds' && parts[1]?.toLowerCase() === buildId.toLowerCase()) {
    parts.splice(0, 2)
  }
  return parts.length ? parts.join('/').toLowerCase() : null
}

function inputDecoders(codePage: number): TextDecoder[] {
  const encoding = CODE_PAGES[codePage] ?? (codePage >= 1250 && codePage <= 1258 ? 'windows-' + codePage : null)
  return (encoding && encoding !== 'utf-8' ? ['utf-8', encoding] : ['utf-8']).flatMap((label) => {
    try { return [new TextDecoder(label, { fatal: true, ignoreBOM: true })] } catch { return [] }
  })
}

function sourceInfo(file: SnapshotFile): Source | undefined {
  try {
    const decoded = new TextDecoder('utf-8', { fatal: true }).decode(file.bytes)
    if (decoded.includes('\0')) return
    const normalized = decoded.replace(/\r\n?/g, '\n')
    let lines = 1
    for (let offset = normalized.indexOf('\n'); offset >= 0; offset = normalized.indexOf('\n', offset + 1)) lines++
    const source: Source = {
      fileId: file.fileId, relativePath: file.relativePath, lines,
      revision: createHash('sha256').update(normalized).digest('hex'),
    }
    const blankLines = new Uint8Array((lines >>> 3) + 1)
    let start = 0
    for (let line = 1; line <= lines; line++) {
      const next = normalized.indexOf('\n', start)
      const end = next < 0 ? normalized.length : next
      if (!normalized.slice(start, end).trim()) blankLines[line >>> 3] |= 1 << (line & 7)
      start = end + 1
    }
    sourceBlankLines.set(source, blankLines)
    return source
  } catch { return undefined }
}

interface Box {
  id: number
  type: string
  tag: number
  line: number
  h: number
  v: number
  width: number
  height: number
  depth: number
  cursor: number
  text: boolean
  pending: Anchor[]
  firstVisible?: Anchor
  lastVisible?: Anchor
  uniformSource: boolean
  terminalText: boolean
  mixedText: boolean
  leadingMarker: boolean
  leadingLine?: number
  leadingColumn?: number
  leadingEnd?: number
  inferredText: boolean
}

const NODE = /^([([hvxgkr$bc])(-?\d+),(-?\d+)(?:,(-?\d+))?:(-?\d+),(=|-?\d+)(?::(-?\d+)(?:,(-?\d+),(-?\d+))?)?$/
const inInt32 = (n: number): boolean => Number.isInteger(n) && n >= -2147483648 && n <= 2147483647

export async function indexSynctex(
  bytes: Buffer, environment: SynctexEnvironment, files: readonly SnapshotFile[], buildId: string,
): Promise<SynctexIndex | null> {
  if (bytes.length > MAX_SYNCTEX_BYTES) return null
  try {
    const contents = await unzip(bytes, { maxOutputLength: MAX_EXPANDED_BYTES })
    const filesByPath = new Map<string, SnapshotFile | null>()
    for (const file of files) {
      if (file.kind !== 'text') continue
      const key = pathKey(file.relativePath, environment.drive, buildId)
      if (key) filesByPath.set(key, filesByPath.has(key) ? null : file)
    }
    const decoders = inputDecoders(environment.codePage)
    const byFileId = new Map<string, Source>()
    const inputs = new Map<number, Source | undefined>()
    const pages = new Map<number, Anchor[]>()
    const stack: Box[] = []
    const header = new Map<string, number>()
    let section: 'header' | 'body' | 'postamble' | 'postscript' = 'header'
    let output = false
    let count = false
    let page = 0
    let lastV: number | undefined
    let unit = 0
    let originX = 0
    let originY = 0
    let postMagnification = 1
    let postX: number | undefined
    let postY: number | undefined
    let anchors = 0
    let pending = 0
    let boxId = 0
    const postFields = new Set<string>()
    const save = (anchor: Anchor) => {
      const entries = pages.get(page)!
      if (++anchors > MAX_ANCHORS || entries.length >= MAX_PAGE_ANCHORS) throw new Error('SyncTeX index limit')
      entries.push(anchor)
    }

    for (let offset = 0, records = 0; offset < contents.length; records++) {
      const end = contents.indexOf(10, offset)
      const next = end < 0 ? contents.length : end
      if (records >= MAX_RECORDS || next - offset > MAX_RECORD_BYTES ||
          (section === 'header' && offset > MAX_HEADER_BYTES)) return null
      const lineBytes = contents.subarray(offset, contents[next - 1] === 13 ? next - 1 : next)
      offset = next + 1
      const line = lineBytes.toString('latin1')
      if (records === 0) {
        if (line !== 'SyncTeX Version:1') return null
        continue
      }
      if (/^(?:!\d+)?$/.test(line)) continue
      const input = /^Input:(\d{1,9}):/.exec(line)
      if (input && (section === 'header' || (section === 'body' && !stack.length))) {
        const tag = Number(input[1])
        if (!positiveInteger(tag) || inputs.size >= MAX_INPUTS || inputs.has(tag)) return null
        const pathBytes = lineBytes.subarray(input[0].length)
        const matches = new Set<SnapshotFile>()
        for (const decoder of decoders) {
          try {
            const key = pathKey(decoder.decode(pathBytes), environment.drive, buildId)
            const file = key && filesByPath.get(key)
            if (file) matches.add(file)
          } catch { /* 无法解码时不把路径猜测为项目文件。 */ }
        }
        const file = matches.size === 1 ? matches.values().next().value : undefined
        const source = file && (byFileId.get(file.fileId) ?? sourceInfo(file))
        if (source) byFileId.set(source.fileId, source)
        inputs.set(tag, source)
        continue
      }
      if (section === 'header') {
        if (/^Output:(?:xdv|pdf|dvi)$/.test(line) && !output) { output = true; continue }
        const field = /^(Magnification|Unit|X Offset|Y Offset):(-?\d+)$/.exec(line)
        if (field && !header.has(field[1]) && inInt32(Number(field[2]))) {
          header.set(field[1], Number(field[2])); continue
        }
        if (line !== 'Content:' || !output || header.size !== 4) return null
        const base = header.get('Unit')! / SP_PER_BP
        const mag = header.get('Magnification')!
        if (base <= 0 || mag <= 0) return null
        unit = base * mag / 1000
        originX = header.get('X Offset')! * base
        originY = header.get('Y Offset')! * base
        section = 'body'
        continue
      }
      if (section === 'postamble') {
        if (/^Count:\d+$/.test(line) && !count) { count = true; continue }
        if (line !== 'Post scriptum:' || !count) return null
        section = 'postscript'
        continue
      }
      if (section === 'postscript') {
        const correction = /^(Magnification|X Offset|Y Offset):(-?(?:\d+(?:\.\d*)?|\.\d+))(bp|pt|sp|in|cm|mm|pc|dd|cc|nd|nc)?$/.exec(line)
        if (!correction || postFields.has(correction[1])) return null
        postFields.add(correction[1])
        const value = Number(correction[2])
        if (correction[1] === 'Magnification') {
          if (correction[3] || !Number.isFinite(value) || value <= 0) return null
          postMagnification = value
        } else {
          const factors: Readonly<Record<string, number>> = {
            sp: 1 / SP_PER_BP, pt: 72 / 72.27, bp: 1, in: 72, cm: 72 / 2.54, mm: 72 / 25.4,
            pc: 12 * 72 / 72.27, dd: 1238 / 1157 * 72 / 72.27, cc: 12 * 1238 / 1157 * 72 / 72.27,
            nd: 685 / 642 * 72 / 72.27, nc: 12 * 685 / 642 * 72 / 72.27,
          }
          const point = value * factors[correction[3] ?? 'sp']
          if (!finitePoint(point)) return null
          if (correction[1] === 'X Offset') postX = point
          else postY = point
        }
        continue
      }
      if (line === 'Postamble:' && !page) { section = 'postamble'; continue }
      const sheet = /^([{}])(\d{1,9})$/.exec(line)
      if (sheet) {
        const number = Number(sheet[2])
        if (stack.length || !positiveInteger(number)) return null
        if (sheet[1] === '{') {
          if (page || pages.has(number) || pages.size >= 10_000) return null
          page = number
          pages.set(page, [])
          lastV = undefined
        } else {
          if (page !== number) return null
          page = 0
        }
        continue
      }
      if (!page) return null
      if (line === ')' || line === ']') {
        const box = stack.pop()
        if (!box || (box.type === '(' ? ')' : ']') !== line) return null
        if (box.lastVisible && box.terminalText && !box.mixedText && box.uniformSource)
          box.lastVisible.completeBoxEnd = true
        if (!box.text) for (const anchor of box.pending) {
          // A trailing glue point marks the end of the line box, not the end
          // of the text reconstructed from the preceding terminal kern.
          if (!box.inferredText || anchor.strength >= 2 || anchor.tag !== box.tag || anchor.line !== box.line) save(anchor)
        }
        pending -= box.pending.length
        const parent = stack.at(-1)
        if (parent?.type === '(' && box.type === '(') {
          parent.cursor = Math.max(parent.cursor, box.h + Math.abs(box.width))
          if (box.text) parent.text = true
        }
        continue
      }
      // 独立表单需要应用引用变换；不猜测未支持的记录坐标。
      const node = NODE.exec(line)
      if (!node) return null
      const [, type, inputTag, sourceLine, sourceColumn, hor, vert, width, height, depth] = node
      const [tag, lineno, column, h, w, a, d] = [inputTag, sourceLine, sourceColumn ?? '0', hor, width ?? '0', height ?? '0', depth ?? '0'].map(Number)
      const v = vert === '=' ? lastV : Number(vert)
      if (v === undefined || ![tag, lineno, column, h, v, w, a, d].every(inInt32)) return null
      lastV = v
      if (type === '(' || type === '[') {
        if (height === undefined || stack.length >= MAX_DEPTH) return null
        stack.push({ id: ++boxId, type, tag, line: lineno, h, v, width: w, height: a, depth: d, cursor: h, text: false,
          pending: [], uniformSource: true, terminalText: false, mixedText: false, leadingMarker: false, inferredText: false })
        continue
      }
      const box = stack.at(-1)
      if (!box) return null
      if (box.type !== '(') continue
      const sameBaseline = Math.abs(v - box.v) * unit <= 2
      const previous = sameBaseline ? box.cursor : h
      if (type === 'h' && sameBaseline && w >= 0 && w <= box.width && tag === box.tag &&
          positiveInteger(tag) && positiveInteger(lineno) &&
          (lineno === box.line || (lineno + 1 === box.line && sourceLineIsBlank(inputs.get(tag), box.line))) &&
          Math.abs(h - box.h) * unit <= 0.2 && Math.abs(previous - box.h) * unit <= 0.2 &&
          !box.text && !box.pending.length) {
        box.leadingMarker = true
        box.leadingLine = lineno
        box.leadingColumn = positiveInteger(column) ? column : 1
        box.leadingEnd = h + w
      }
      // XeTeX can record a leading indentation, terminal kern and trailing
      // glue for a whole Latin paragraph without a text node.  When the box is
      // attributed to the next empty line, use the leading marker's source.
      if (type === 'k' && sameBaseline && box.leadingMarker && !box.text && !box.pending.length &&
          positiveInteger(tag) && positiveInteger(lineno) && tag === box.tag && lineno === box.line &&
          box.leadingLine !== undefined && box.leadingEnd !== undefined &&
          box.width > 0 && w > 0 && Math.abs(previous - box.leadingEnd) * unit <= 0.2 &&
          Math.abs(h - box.h - box.width) * unit <= 0.2 &&
          (h - w - previous) * unit > 0.2 && (h - w - previous) * unit <= MAX_BOX_WIDTH) {
        if (++pending > MAX_PAGE_ANCHORS) return null
        box.inferredText = true
        box.pending.push({ tag, line: box.leadingLine, column: box.leadingColumn ?? 1, page,
          x: h - w, y: v, left: previous, right: h - w,
          top: v - Math.min(24 / unit, Math.max(5 / unit, box.height)),
          bottom: v + Math.min(10 / unit, Math.max(2 / unit, box.depth)), strength: 2, boxId: box.id })
      }
      // The kern's starting position identifies the end of the preceding text.
      // If a visible gap remains, SyncTeX has not recorded the entire output.
      if (type === 'k' && sameBaseline && box.lastVisible && w > 0 && box.width > 0 &&
          Math.abs(h - box.h - box.width) * unit <= 0.2 &&
          Math.abs(box.lastVisible.right - previous) * unit <= 0.2) {
        box.terminalText = Math.abs(h - w - previous) * unit <= 0.2
      }
      if (sameBaseline) box.cursor = h + (type === 'h' ? Math.abs(w) : 0)
      if (!positiveInteger(tag) || !positiveInteger(lineno)) continue
      // x 记录是文本段终点；胶水和数学边界仅在没有正文记录时作为后备。
      const strength = type === 'x' ? 3 : type === 'g' || type === '$' || type === 'b' ? 1 : 0
      if (!strength) continue
      const top = v - Math.min(24 / unit, Math.max(5 / unit, sameBaseline ? box.height : 0))
      const bottom = v + Math.min(10 / unit, Math.max(2 / unit, sameBaseline ? box.depth : 0))
      const coversText = type === 'x' || type === 'g'
      const left = coversText && Math.abs(h - previous) * unit < 800 ? Math.min(previous, h) : h
      const right = coversText && Math.abs(h - previous) * unit < 800 ? Math.max(previous, h) : h
      const anchor: Anchor = { tag, line: lineno, column: positiveInteger(column) ? column : 1, page,
        x: h, y: v, left, right, top, bottom, strength, boxId: box.id }
      if ((right - left) * unit > 0.2) {
        if (!box.firstVisible) box.firstVisible = anchor
        else {
          if (anchor.strength !== box.firstVisible.strength) box.mixedText = true
          if (anchor.tag !== box.firstVisible.tag || anchor.line !== box.firstVisible.line) box.uniformSource = false
        }
        box.lastVisible = anchor
        box.terminalText = false
      }
      if (strength === 3) {
        box.text = true
        save(anchor)
      } else if (!box.text) {
        if (++pending > MAX_PAGE_ANCHORS) return null
        box.pending.push(anchor)
      }
    }
    if (section !== 'postscript' || page || stack.length || !byFileId.size) return null
    const bySource = new Map<string, Anchor[]>()
    const byPage = new Map<number, Anchor[]>()
    const scale = unit * postMagnification
    const xOffset = postX ?? originX
    const yOffset = postY ?? originY
    for (const [number, nodes] of pages) {
      for (const node of nodes) {
        node.x = node.x * scale + xOffset
        node.y = node.y * scale + yOffset
        node.left = node.left * scale + xOffset
        node.right = node.right * scale + xOffset
        node.top = node.top * scale + yOffset
        node.bottom = node.bottom * scale + yOffset
        if (![node.x, node.y, node.left, node.right, node.top, node.bottom].every(finitePoint)) return null
        const source = inputs.get(node.tag)
        if (!source || node.line > source.lines || node.right < 0 || node.bottom < 0) continue
        const entries = bySource.get(source.fileId)
        if (entries) entries.push(node)
        else bySource.set(source.fileId, [node])
      }
      if (nodes.length) byPage.set(number, nodes)
    }
    for (const items of bySource.values()) items.sort((a, b) => a.line - b.line || b.strength - a.strength || a.page - b.page)
    const byTag = new Map<number, Source>()
    for (const [tag, source] of inputs) if (source) byTag.set(tag, source)
    if (!bySource.size) return null
    const macroDefinitions = new Map<string, Map<number, MacroMapping>>()
    const macroPages = new Map<number, MacroMapping[]>()
    const index: SynctexIndex = { byFileId, byTag, bySource, byPage, macroDefinitions, macroPages }
    let macroCandidates: ReturnType<typeof plainMacroCandidates> = []
    try { macroCandidates = plainMacroCandidates(files, new Set(byFileId.keys())) } catch { /* Keep the ordinary SyncTeX index. */ }
    for (const candidate of macroCandidates) {
      const source = byFileId.get(candidate.fileId)
      const anchors = bySource.get(candidate.fileId) ?? []
      let low = 0
      let high = anchors.length
      while (low < high) {
        const mid = (low + high) >>> 1
        if (anchors[mid].line < candidate.callLine) low = mid + 1
        else high = mid
      }
      const nodes: Anchor[] = []
      for (let i = low; i < anchors.length && anchors[i].line === candidate.callLine; i++) {
        const node = anchors[i]
        if (node.x >= 0 && node.y >= 0 && node.right - node.left > 0.2) nodes.push(node)
      }
      const first = nodes[0]
      if (!source || !first || !nodes.some((node) => node.completeBoxEnd) ||
          nodes.some((node) => node.page !== first.page || node.boxId !== first.boxId ||
            Math.abs(node.y - first.y) > SAME_BASELINE_TOLERANCE)) continue
      const target = forwardSynctex(index, source, candidate.callLine, 1)
      if (!target || target.page !== first.page) continue
      let left = Infinity
      let right = -Infinity
      for (const node of nodes) { left = Math.min(left, node.left); right = Math.max(right, node.right) }
      // Reject fallbacks and additional non-text points that enlarge the regular box.
      if (right - left <= 0.2 || right - left > MAX_BOX_WIDTH ||
          Math.abs(target.box.left - Math.max(0, left)) > 0.2 || Math.abs(target.box.right - right) > 0.2) continue
      const mapping: MacroMapping = { fileId: candidate.fileId, line: candidate.definitionLine,
        column: candidate.valueColumn, endColumn: candidate.valueEndColumn, callLine: candidate.callLine, ...target }
      const byLine = macroDefinitions.get(mapping.fileId) ?? new Map<number, MacroMapping>()
      byLine.set(mapping.line, mapping)
      macroDefinitions.set(mapping.fileId, byLine)
      const onPage = macroPages.get(mapping.page) ?? []
      onPage.push(mapping)
      macroPages.set(mapping.page, onPage)
    }
    return index
  } catch {
    return null
  }
}

function positiveInteger(value: unknown): value is number {
  return typeof value === 'number' && Number.isSafeInteger(value) && value >= 1 && value <= 10_000_000
}

function finitePoint(value: unknown): value is number {
  return typeof value === 'number' && Number.isFinite(value) && Math.abs(value) <= 1_000_000
}

const identifier = (value: unknown): value is string =>
  typeof value === 'string' && /^[0-9a-f-]{1,128}$/i.test(value)

export function validSynctexForward(request: unknown): request is LatexSynctexForwardRequest {
  if (!request || typeof request !== 'object') return false
  const value = request as Partial<LatexSynctexForwardRequest>
  return identifier(value.buildId) && identifier(value.fileId) && positiveInteger(value.line) &&
    positiveInteger(value.column) && typeof value.revision === 'string' && /^[0-9a-f]{64}$/.test(value.revision)
}

export function validSynctexInverse(request: unknown): request is LatexSynctexInverseRequest {
  if (!request || typeof request !== 'object') return false
  const value = request as Partial<LatexSynctexInverseRequest>
  return identifier(value.buildId) && positiveInteger(value.page) && finitePoint(value.x) &&
    finitePoint(value.y) && value.x >= 0 && value.y >= 0
}

const MAX_BOX_WIDTH = 700
const MAX_BOX_HEIGHT = 120
const SAME_BASELINE_TOLERANCE = 8

/** 提取单个锚点的非负矩形边界。 */
function anchorBox(anchor: Anchor): LatexSynctexBox {
  const left = Math.max(0, anchor.left)
  const top = Math.max(0, anchor.top)
  return {
    left,
    top,
    right: Math.max(left, anchor.right),
    bottom: Math.max(top, anchor.bottom),
  }
}

/** 合并同页、同源行且在同一视觉基线内的锚点包络；超出合理行尺寸时回退到最佳单点矩形。 */
function mergeSynctexBox(anchors: readonly Anchor[], best: Anchor, low: number): LatexSynctexBox {
  const sameLine: Anchor[] = []
  const textNodes: Anchor[] = []
  const inferredNodes: Anchor[] = []
  for (let i = low; i < anchors.length && anchors[i].line <= best.line; i++) {
    const candidate = anchors[i]
    if (
      candidate.line === best.line &&
      candidate.page === best.page &&
      candidate.x >= 0 &&
      candidate.y >= 0 &&
      Math.abs(candidate.y - best.y) <= SAME_BASELINE_TOLERANCE
    ) {
      sameLine.push(candidate)
      if (candidate.strength === 3) textNodes.push(candidate)
      else if (candidate.strength === 2) inferredNodes.push(candidate)
    }
  }
  const group = textNodes.length > 0 ? textNodes : inferredNodes.length > 0 ? inferredNodes : sameLine
  if (!group.length) return anchorBox(best)
  let minLeft = Infinity
  let maxRight = -Infinity
  let minTop = Infinity
  let maxBottom = -Infinity
  for (const node of group) {
    if (node.left < minLeft) minLeft = node.left
    if (node.right > maxRight) maxRight = node.right
    if (node.top < minTop) minTop = node.top
    if (node.bottom > maxBottom) maxBottom = node.bottom
  }
  const left = Math.max(0, minLeft)
  const top = Math.max(0, minTop)
  const right = Math.max(left, maxRight)
  const bottom = Math.max(top, maxBottom)
  if (right - left > MAX_BOX_WIDTH || bottom - top > MAX_BOX_HEIGHT) return anchorBox(best)
  return { left, top, right, bottom }
}

export function forwardSynctex(index: SynctexIndex, source: Source, line: number, column: number):
  { page: number; x: number; y: number; box: LatexSynctexBox } | null {
  const macro = index.macroDefinitions.get(source.fileId)?.get(line)
  if (macro) return { page: macro.page, x: macro.x, y: macro.y, box: macro.box }
  const anchors = index.bySource.get(source.fileId)
  if (!anchors || line > source.lines) return null
  let low = 0
  let high = anchors.length
  while (low < high) {
    const mid = (low + high) >>> 1
    if (anchors[mid].line < line - MAX_LINE_GAP) low = mid + 1
    else high = mid
  }
  let best: Anchor | undefined
  for (let i = low; i < anchors.length && anchors[i].line <= line + MAX_LINE_GAP; i++) {
    const candidate = anchors[i]
    if (candidate.x < 0 || candidate.y < 0) continue
    const gap = Math.abs(candidate.line - line)
    if (!best || gap < Math.abs(best.line - line) || (gap === Math.abs(best.line - line) && (
      candidate.strength > best.strength || (candidate.strength === best.strength &&
        Math.abs(candidate.column - column) < Math.abs(best.column - column))))) best = candidate
  }
  return best ? { page: best.page, x: Math.max(0, best.left), y: best.y, box: mergeSynctexBox(anchors, best, low) } : null
}

export function inverseSynctex(index: SynctexIndex, page: number, x: number, y: number):
  (Source & { line: number; column: number; endColumn?: number }) | null {
  let best: Anchor | undefined
  let bestScore = Infinity
  let ambiguous = false
  for (const node of index.byPage.get(page) ?? []) {
    const dx = Math.max(node.left - x, x - node.right, 0)
    const dy = Math.max(node.top - y, y - node.bottom, 0)
    // Inferred single-line boxes must not capture clicks on adjacent lines.
    if (node.strength === 2 && dy > 4) continue
    if (dx > MAX_INVERSE_DISTANCE || dy > MAX_INVERSE_DISTANCE) continue
    const score = dx * dx + dy * dy * 4 + Math.abs(node.y - y) / 5 + (3 - node.strength)
    if (score < bestScore) {
      bestScore = score
      best = node
      ambiguous = false
    } else if (score === bestScore && best && index.byTag.get(best.tag) !== index.byTag.get(node.tag)) {
      ambiguous = true
    }
  }
  if (!best || ambiguous) return null
  const source = index.byTag.get(best.tag)
  if (!source || best.line > source.lines) return null
  const matching = (index.macroPages.get(page) ?? []).filter((macro) =>
    x >= macro.box.left && x <= macro.box.right && y >= macro.box.top && y <= macro.box.bottom)
  const macro = matching.length === 1 ? matching[0] : undefined
  return macro && macro.fileId === source.fileId && macro.callLine === best.line
    ? { ...source, line: macro.line, column: macro.column, endColumn: macro.endColumn }
    : { ...source, line: best.line, column: best.column }
}
