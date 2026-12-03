import type { Block, Run, SectionSettings, TableModel, TextboxDisplay } from './types'
import { charClass, isDoubleByteChar } from './char-class'
import { EMU_PER_PX } from './parse-xml-text'
import { stripTextboxes } from './parse-props'

const PPR_HEAD_RE = /^<w:p(?:\s[^>]*)?>\s*<w:pPr>((?:(?!<\/w:pPr>)[\s\S])*)<\/w:pPr>/
const PAGE_BREAK_BEFORE_RE = /<w:pageBreakBefore(?:\s+w:val="(?:1|true|on)")?\s*\/>/
const PAGE_BR_RE = /<w:br\s[^>]*w:type=(["'])page\1/

function hostParagraphBreaksBefore(xml: string): boolean {

  const live = xml.replace(/<w:pPrChange[\s>][\s\S]*?<\/w:pPrChange>/g, '')
  const pPr = PPR_HEAD_RE.exec(live)?.[1]
  return pPr !== undefined && PAGE_BREAK_BEFORE_RE.test(pPr)
}

function leadsWithPageBreak(xml: string): boolean {
  const body = stripTextboxes(xml)
  const br = body.search(PAGE_BR_RE)
  if (br === -1) return false
  const textBefore = [...body.slice(0, br).matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)]
    .map((m) => m[1])
    .join('')
  return textBefore.trim() === ''
}

export function applyProtectedLeadingBreaks(blocks: Block[]): void {
  for (const b of blocks) {
    if ((b.type !== 'image' && b.type !== 'passthrough') || b.format?.pageBreakBefore) continue
    const xml = b.originalXml
    if (!xml || b.hidden || b.label === 'Section break paragraph') continue

    if (hostParagraphBreaksBefore(xml)) {
      b.format = { ...b.format, pageBreakBefore: true }
      continue
    }

    if (b.type === 'passthrough') {
      if (b.fieldDisplay?.kind === 'text' && !b.fieldDisplay.emptyLine && leadsWithPageBreak(xml))
        b.format = { ...b.format, pageBreakBefore: true }
      continue
    }
    const drawing = xml.search(/<w:drawing[\s>]|<w:pict[\s>]|<w:object[\s>]/)
    const head = xml.slice(0, drawing === -1 ? xml.length : drawing)
    const br = head.search(PAGE_BR_RE)
    if (br !== -1) {
      const textBefore = [...head.slice(0, br).matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)]
        .map((m) => m[1])
        .join('')
      if (textBefore.trim() === '') b.format = { ...b.format, pageBreakBefore: true }
      continue
    }

    if (drawing !== -1 && !b.fieldDisplay && PAGE_BR_RE.test(stripTextboxes(xml.slice(drawing))))
      b.fieldDisplay = { kind: 'pageBreak' }
  }
}

const SINGLE_SPACING_HANGUL_KANA_FONTS = new Set([
  'malgungothic',
  'malgungothicsemilight',
  '맑은고딕',
  'nanumgothic',
  '나눔고딕',
  'applesdgothicneo',
  'mspgothic',
  'ｍｓｐゴシック',
])

export function keepsHangulKanaSingle(font: string | undefined): boolean {
  return (
    !!font && SINGLE_SPACING_HANGUL_KANA_FONTS.has(font.toLowerCase().replace(/[\s\u3000]+/g, ''))
  )
}

function isHangulOrKana(cp: number): boolean {
  const c = charClass(cp)
  return c === 'hangul' || c === 'kana'
}

function doubledGlyphFraction(text: string, hangulKanaSingle: boolean): number {
  let wide = 0
  let n = 0
  for (const ch of text) {
    const cp = ch.codePointAt(0)!
    if (isDoubleByteChar(cp) && !(hangulKanaSingle && isHangulOrKana(cp))) wide++
    n++
  }
  return n > 0 ? wide / n : 0
}

export function applyBalancedDbcsSpacing(
  runGroups: Array<Run[] | undefined>,
  defaultFont?: string,
): void {
  for (const runs of runGroups) {
    if (!runs) continue
    for (const r of runs) {
      if (!r.charSpacingTwips || !r.text) continue

      const frac = doubledGlyphFraction(
        r.text,
        keepsHangulKanaSingle(r.eastAsiaFont ?? r.effective?.fonts.eastAsia ?? defaultFont),
      )
      if (frac > 0) r.charSpacingTwips = Math.round(r.charSpacingTwips * (1 + frac) * 10) / 10
    }
  }
}

export function blockRunGroups(blocks: Block[]): Array<Run[] | undefined> {
  const groups: Array<Run[] | undefined> = []
  const fromBoxes = (boxes?: TextboxDisplay[]) => {
    for (const box of boxes ?? []) for (const para of box.paras) groups.push(para.runs)
  }
  const fromTable = (table?: TableModel) => {
    if (!table) return
    for (const row of table.rows) {
      for (const cell of row) {
        for (const para of cell.richParas ?? []) groups.push(para.runs)
        fromBoxes(cell.anchoredBoxes)
        for (const nested of cell.nestedTables ?? []) fromTable(nested)
      }
    }
  }
  for (const b of blocks) {
    groups.push(b.runs)
    groups.push(b.strayRuns)
    fromTable(b.table ?? undefined)
    fromBoxes(b.textboxes)
  }
  return groups
}

export function normalizeImageZOrders(blocks: Block[]): void {

  const anchored: Array<{ get: () => number; set: (rank: number) => void }> = []
  for (const b of blocks) {
    if (b.imageZOrder !== undefined) {
      anchored.push({
        get: () => b.imageZOrder!,
        set: (rank) => {
          if (rank === 0) delete b.imageZOrder
          else b.imageZOrder = rank

          b.imageZOrderNormalized = true
        },
      })
    }
    for (const box of b.textboxes ?? []) {
      if (box.z !== undefined) {
        anchored.push({
          get: () => box.z!,

          set: (rank) => (box.z = rank),
        })
      }
    }
  }
  if (!anchored.some((e) => Math.abs(e.get()) > 10000)) return
  anchored
    .map((e, i) => ({ e, i }))
    .sort((x, y) => x.e.get() - y.e.get() || x.i - y.i)
    .forEach(({ e }, rank) => e.set(rank))
}

export function floatTableColumnSpan(
  block: Block,
  sect: SectionSettings,
): { leftTwips: number; rightTwips: number } | undefined {
  const model = block.type === 'table' ? block.table : undefined
  const pos = model?.floatPos
  if (!pos || !model?.colWidthsTwips?.length) return undefined

  if (/\bw:tblpXSpec=/.test(block.originalXml ?? '')) return undefined
  const width = model.colWidthsTwips.reduce((sum, w) => sum + w, 0)
  const gap = pos.distanceTwips ?? {}

  const x = pos.horzAnchor === 'page' || !pos.horzAnchor ? pos.xTwips - sect.marginLeft : pos.xTwips
  return { leftTwips: x - (gap.left ?? 0), rightTwips: x + width + (gap.right ?? 0) }
}

const isEmptyParagraph = (b: Block): boolean =>
  b.type === 'paragraph' && (b.runs ?? []).every((r) => r.text.trim() === '' && !r.image)

export function bandWrappedBoxesBeforeTables(blocks: Block[]): void {
  for (let i = 0; i < blocks.length; i++) {
    const boxes = blocks[i].textboxes
    if (!boxes?.length || !boxes.every((b) => b.floating)) continue
    let j = i + 1
    while (j < blocks.length && isEmptyParagraph(blocks[j])) j++
    if (blocks[j]?.type !== 'table') continue
    for (const b of boxes) {
      if (!b.wrapSides || b.bandBottomPx !== undefined || b.pagePinned || b.pageRelV) continue
      if (b.heightPx === undefined) continue
      const top = Math.round((b.offsetYEmu ?? 0) / EMU_PER_PX)
      if (top + b.heightPx <= 0) continue
      b.bandTopPx = top
      b.bandBottomPx = top + b.heightPx
      b.bandBeside = true
    }
  }
}
