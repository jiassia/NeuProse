import { Extension } from '@tiptap/core'
import { isEastAsianChar, isEastAsianLangTag, isHangulChar } from '@neuprose/docx-engine'
import { Plugin, PluginKey, type EditorState } from '@tiptap/pm/state'
import { Decoration, DecorationSet, type EditorView } from '@tiptap/pm/view'
import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import { SettledParagraphCache, noteFloatTransaction } from './settled-measure'
import { sameLine } from './justify-shrink'
import { rangeSlot } from '../dom-range'
import { PHASED_CONTENT_SETTLED_EVENT, isPhasedContentPending } from '../phased-content'

const COMPRESSIBLE_CLOSE = new Set('、。，．」）』】｝〕》〉〗〙')

const COMPRESSIBLE_OPEN = new Set('「（『【｛〔《〈〖〘')
const COMPRESSIBLE = new Set([...COMPRESSIBLE_CLOSE, ...COMPRESSIBLE_OPEN])

const KINSOKU_CLOSE = new Set([
  ...COMPRESSIBLE_CLOSE,
  ...'！？：；ー々',
  ...'!%),.:;?]}\u2019\u201d',
])
const OPENERS = new Set([...COMPRESSIBLE_OPEN, ...'([{\u2018\u201c'])

export function forbidsLineStart(ch: string): boolean {
  return KINSOKU_CLOSE.has(ch)
}
export function forbidsLineEnd(ch: string): boolean {
  return OPENERS.has(ch)
}

export function isCompressible(ch: string): boolean {
  return COMPRESSIBLE.has(ch)
}

export function usesEastAsianRules(eastAsiaLang: string | null | undefined): boolean {
  return !eastAsiaLang || isEastAsianLangTag(eastAsiaLang, false)
}

export function spacingHost(el: Element | null): Element | null {
  while (el && el.classList.contains('doc-cjkshrink')) el = el.parentElement
  return el
}

export function shrinkStyle(ch: string, perChar: number, baseLs: number): string {
  const px = (v: number) => Math.round(v * 100) / 100
  return COMPRESSIBLE_OPEN.has(ch)
    ? `margin-left:${px(-perChar)}px`
    : `letter-spacing:${px(baseLs - perChar)}px`
}

function textHasCjkNoHangul(text: string): boolean {
  for (const ch of text) {
    const cp = ch.codePointAt(0)!
    if (isEastAsianChar(cp) && !isHangulChar(cp)) return true
  }
  return false
}

const VOLUNTARY_CAP = 0.27

const FORCED_CAP = 0.5

const SHRINK_EPS = 0.5

const NOISE = 0.25

const PARA_CHAR_BUDGET = 4000

const MEASURE_RETRY_MAX = 10
const MEASURE_SIGS_MAX = 12

export interface CjkPunctShrinkStorage {

  enabled: boolean

  hangPunct: boolean

  legacyLayout: boolean

  docEastAsiaLang: string | null
}

export const DOC_CSS_COMMITTED_EVENT = 'neuprose:doc-css'

export const WRAP_WIDTHS_COMMITTED_EVENT = 'neuprose:wrap-widths'

export function measuresAlignment(textAlign: string, legacyLayout: boolean): boolean {
  return textAlign === 'justify' || legacyLayout
}

declare module '@tiptap/core' {
  interface Storage {
    cjkPunctShrink: CjkPunctShrinkStorage
  }
}

export const cjkPunctShrinkPluginKey = new PluginKey<DecorationSet>('cjkPunctShrink')

interface CharBox {
  ch: string
  from: number

  ea: boolean

  width: number

  ls: number
  top: number
  bottom: number
  left: number
  right: number

  rendRight?: number
}

const shiftShrinks = (r: MeasuredShrink[], d: number) => r.map((s) => ({ ...s, from: s.from + d }))

const isPunct = (c: CharBox) => c.ea && COMPRESSIBLE.has(c.ch)
const isClose = (c: CharBox) => c.ea && COMPRESSIBLE_CLOSE.has(c.ch)
const isKinsokuClose = (c: CharBox) => c.ea && KINSOKU_CLOSE.has(c.ch)

interface MeasuredShrink {
  from: number
  ch: string
  perChar: number

  baseLs: number

  hang?: boolean
}

export interface ShrinkLineChars {

  natural: number

  avail: number

  punctCount: number

  openCount?: number

  avgPunctW: number

  candWidths: number[]

  candPunctCount: number

  forced: boolean

  hungWidth?: number | null

  candEndsWithStop?: boolean
}

export interface HangLineChars {
  natural: number
  avail: number

  hungWidth: number | null

  candWidths: number[]

  candEndsWithStop: boolean
}

export function decideCjkHang(line: HangLineChars): 'keep' | 'pull' | null {
  if (line.hungWidth !== null) {
    return line.natural - line.hungWidth <= line.avail + NOISE ? 'keep' : null
  }
  if (!line.candEndsWithStop || line.candWidths.length === 0) return null
  const body = line.candWidths.slice(0, -1).reduce((s, w) => s + w, 0)
  return line.natural + body <= line.avail + NOISE ? 'pull' : null
}

export function decideCjkHangUnderCompression(line: ShrinkLineChars): number | null {
  const hung = line.hungWidth != null
  const body = hung
    ? line.natural - line.hungWidth!
    : line.natural + line.candWidths.slice(0, -1).reduce((s, w) => s + w, 0)
  if (!hung && (!line.candEndsWithStop || line.candWidths.length === 0)) return null
  const deficit = body - line.avail
  if (deficit <= NOISE) return 0
  const pool = line.punctCount - (hung ? 1 : 0)
  if (pool <= 0 || line.avgPunctW <= 0 || deficit > FORCED_CAP * line.avgPunctW) return null
  return (deficit + SHRINK_EPS) / pool
}

export function shrinkTargets<T>(line: ShrinkLineChars, own: T[], cand: T[]): T[] {
  return line.punctCount === 0 ? cand : own
}

export function decideCjkShrinks(lines: ShrinkLineChars[]): Array<number | null> {
  return lines.map((line) => {

    if (line.hungWidth != null) return null
    if (line.avgPunctW <= 0) return null
    const overflow = line.natural - line.avail
    if (line.punctCount === 0) {

      if (overflow > NOISE || !line.forced || line.candPunctCount === 0) return null
      const deficit = overflow + line.candWidths.reduce((s, w) => s + w, 0)
      if (deficit <= NOISE) return null
      const perGlyph = (deficit + SHRINK_EPS) / line.candPunctCount
      return perGlyph <= FORCED_CAP * line.avgPunctW ? perGlyph : null
    }
    const spread = line.punctCount + (line.openCount ?? 0)
    if (overflow > NOISE) {

      const total = overflow + SHRINK_EPS
      return total / line.punctCount <= FORCED_CAP * line.avgPunctW ? total / spread : null
    }
    if (line.candWidths.length === 0) return null
    const deficit = overflow + line.candWidths.reduce((s, w) => s + w, 0)
    if (deficit <= NOISE) return null
    const pool = line.punctCount + line.candPunctCount
    const capFrac = line.forced ? FORCED_CAP : VOLUNTARY_CAP
    if ((deficit + SHRINK_EPS) / pool > capFrac * line.avgPunctW) return null
    return (deficit + SHRINK_EPS) / spread
  })
}

interface TextSlot {
  dom: Text
  from: number
  ea: boolean
}

export function mapTextNodes(
  el: HTMLElement,
  node: ProseMirrorNode,
  pos: number,
  eaOf: (child: ProseMirrorNode) => boolean,
): { slots: TextSlot[]; breaks: number[] } | null {
  const pieces: Array<{ text: string; from: number; ea: boolean }> = []
  const breaks: number[] = []
  let atom = false
  node.forEach((child, offset) => {
    if (child.isText && child.text)
      pieces.push({ text: child.text, from: pos + 1 + offset, ea: eaOf(child) })
    else if (child.type.name === 'hardBreak') breaks.push(pos + 1 + offset)
    else atom = true
  })
  if (atom) return null
  const slots: TextSlot[] = []
  let pi = 0
  let off = 0
  const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT)
  for (let tn = walker.nextNode() as Text | null; tn; tn = walker.nextNode() as Text | null) {
    const data = tn.data
    if (!data) continue
    const piece = pieces[pi]
    if (!piece || off + data.length > piece.text.length) return null
    if (piece.text.substr(off, data.length) !== data) return null
    slots.push({ dom: tn, from: piece.from + off, ea: piece.ea })
    off += data.length
    if (off === piece.text.length) {
      pi++
      off = 0
    }
  }
  return pi === pieces.length ? { slots, breaks } : null
}

const charRange = rangeSlot()

const candidateCache = new WeakMap<ProseMirrorNode, boolean>()

function isCandidate(node: ProseMirrorNode): boolean {
  let is = candidateCache.get(node)
  if (is === undefined) {
    const text = node.textContent
    is = text.length <= PARA_CHAR_BUDGET && textHasCjkNoHangul(text)
    if (is) {
      is = false
      for (const ch of text) {
        if (COMPRESSIBLE.has(ch)) {
          is = true
          break
        }
      }
    }
    candidateCache.set(node, is)
  }
  return is
}

let measureCtx: CanvasRenderingContext2D | null | undefined
const advanceCache = new Map<string, Map<string, number>>()

function fontOf(cs: CSSStyleDeclaration): string {
  return `${cs.fontStyle} ${cs.fontWeight} ${cs.fontSize} ${cs.fontFamily}`
}

function charAdvancePx(font: string, ch: string): number {
  if (measureCtx === undefined) measureCtx = document.createElement('canvas').getContext('2d')
  if (!measureCtx) return 0
  let perFont = advanceCache.get(font)
  if (!perFont) advanceCache.set(font, (perFont = new Map()))
  let w = perFont.get(ch)
  if (w === undefined) {
    measureCtx.font = font

    w = Math.ceil(measureCtx.measureText(ch).width * 64) / 64
    perFont.set(ch, w)
  }
  return w
}

class CjkPunctShrinkView {
  private lastSig = ''
  private results = new SettledParagraphCache<MeasuredShrink[]>(shiftShrinks, (r) => r.length === 0)
  private seenSigs = new Set<string>()
  private frozen = false
  private retryRaf = 0
  private retries = 0
  private resizeObserver?: ResizeObserver
  private lastDomWidth = -1
  private onFontsLoaded = () => {

    advanceCache.clear()
    this.invalidate()
    this.measure()
  }

  private onDocCss = () => {
    this.invalidate()
    this.measure()
  }
  private onPhasedSettled = () => {
    this.invalidate()
    this.measure()
  }

  constructor(
    private view: EditorView,
    private storage: CjkPunctShrinkStorage,
  ) {
    this.measure()
    document.fonts?.addEventListener('loadingdone', this.onFontsLoaded)
    document.addEventListener(DOC_CSS_COMMITTED_EVENT, this.onDocCss)
    document.addEventListener(WRAP_WIDTHS_COMMITTED_EVENT, this.onDocCss)
    document.addEventListener(PHASED_CONTENT_SETTLED_EVENT, this.onPhasedSettled)
    if (typeof ResizeObserver !== 'undefined') {
      this.resizeObserver = new ResizeObserver(() => {
        const w = this.view.dom.offsetWidth
        if (w === this.lastDomWidth) return
        this.lastDomWidth = w
        this.invalidate()
        this.measure()
      })
      this.resizeObserver.observe(view.dom)
    }
  }

  private invalidate() {
    this.results.clear()
    this.restartConvergence()
  }

  private restartConvergence() {
    this.seenSigs.clear()
    this.frozen = false
    this.lastSig = ''
  }

  update(view: EditorView, prevState: EditorState) {
    if (view.state.doc !== prevState.doc) {

      this.restartConvergence()
    } else if (
      cjkPunctShrinkPluginKey.getState(view.state) === cjkPunctShrinkPluginKey.getState(prevState)
    ) {
      return
    }
    this.measure()
  }

  destroy() {
    document.fonts?.removeEventListener('loadingdone', this.onFontsLoaded)
    document.removeEventListener(DOC_CSS_COMMITTED_EVENT, this.onDocCss)
    document.removeEventListener(WRAP_WIDTHS_COMMITTED_EVENT, this.onDocCss)
    document.removeEventListener(PHASED_CONTENT_SETTLED_EVENT, this.onPhasedSettled)
    this.resizeObserver?.disconnect()
    if (this.retryRaf) cancelAnimationFrame(this.retryRaf)
  }

  private scheduleRetry() {
    if (this.retryRaf || this.retries >= MEASURE_RETRY_MAX) return
    this.retries++
    this.retryRaf = requestAnimationFrame(() => {
      this.retryRaf = 0
      this.measure()
    })
  }

  private measure() {
    if (this.retryRaf) {
      cancelAnimationFrame(this.retryRaf)
      this.retryRaf = 0
    }
    const { view } = this

    if (isPhasedContentPending()) return

    if (view.dom.closest('.app.pv-exporting')) {
      this.retries = 0
      this.scheduleRetry()
      return
    }
    const old = cjkPunctShrinkPluginKey.getState(view.state)
    if (!this.storage.enabled && !this.storage.hangPunct) {
      if (old && old !== DecorationSet.empty)
        view.dispatch(
          view.state.tr.setMeta(cjkPunctShrinkPluginKey, []).setMeta('addToHistory', false),
        )
      return
    }
    if (!view.dom.isConnected) {
      this.scheduleRetry()
      return
    }

    const paras: Array<{ node: ProseMirrorNode; pos: number }> = []
    view.state.doc.descendants((node, pos) => {
      if (!node.isTextblock) return true

      if (isCandidate(node)) paras.push({ node, pos })
      return false
    })

    const shrinks: MeasuredShrink[] = []
    let measurable = paras.length === 0
    this.results.beginPass(view)
    const topLevel = SettledParagraphCache.topLevelDom(view)
    for (const para of paras) {
      const measured = this.results.measure(
        view,
        para.node,
        para.pos,
        (el) => this.measureParagraph(para.node, para.pos, el),
        topLevel.get(para.node),
      )
      if (!measured) continue
      measurable = true
      shrinks.push(...measured)
    }
    if (!measurable) {
      this.scheduleRetry()
      return
    }
    this.retries = 0

    const sig = JSON.stringify(shrinks.map((s) => [s.from, s.perChar, s.baseLs]))
    if (sig === this.lastSig) return
    if (this.frozen) return
    if (this.seenSigs.has(sig) || this.seenSigs.size >= MEASURE_SIGS_MAX) {
      this.frozen = true
      console.warn('[docs] cjk-punct-shrink layout did not converge; keeping current decorations')
      return
    }
    this.seenSigs.add(sig)
    this.lastSig = sig

    if (shrinks.length === 0 && (!old || old === DecorationSet.empty)) return
    const decos = shrinks.map((s) =>
      Decoration.inline(
        s.from,
        s.from + 1,
        { class: 'doc-cjkshrink', style: shrinkStyle(s.ch, s.perChar, s.baseLs) },
        { hang: s.hang === true },
      ),
    )
    view.dispatch(
      view.state.tr.setMeta(cjkPunctShrinkPluginKey, decos).setMeta('addToHistory', false),
    )
  }

  private measureParagraph(
    node: ProseMirrorNode,
    pos: number,
    el: HTMLElement,
  ): MeasuredShrink[] | null {
    const { view } = this
    if (el.offsetWidth === 0) return null
    const rect = el.getBoundingClientRect()
    if (rect.width === 0) return null
    const zoom = rect.width / el.offsetWidth
    const cs = window.getComputedStyle(el)
    if (cs.direction === 'rtl') return []
    if (!measuresAlignment(cs.textAlign, this.storage.legacyLayout)) return []
    if (!this.storage.enabled && node.attrs.overflowPunct === false) return []
    const justified = cs.textAlign === 'justify'

    const baseLs = parseFloat(cs.letterSpacing) || 0

    const contentW =
      el.clientWidth - (parseFloat(cs.paddingLeft) || 0) - (parseFloat(cs.paddingRight) || 0)
    const textIndent = parseFloat(cs.textIndent) || 0
    const paraLang = (node.attrs.eaLang as string | null) ?? this.storage.docEastAsiaLang

    const chars: CharBox[] = []
    let breakPositions: number[] = []
    const paraFont = fontOf(cs)

    const styleCache = new Map<Element, { font: string; ls: number }>()
    const styleAt = (el: Element | null): { font: string; ls: number } => {
      const parent = spacingHost(el)
      if (!parent) return { font: paraFont, ls: baseLs }
      let st = styleCache.get(parent)
      if (!st) {
        const pcs = window.getComputedStyle(parent)
        st = { font: fontOf(pcs), ls: parseFloat(pcs.letterSpacing) || 0 }
        styleCache.set(parent, st)
      }
      return st
    }
    const eaOf = (child: ProseMirrorNode): boolean => {
      const runLang = child.marks.find((m) => m.type.name === 'docTextStyle')?.attrs.eaLang as
        string | null | undefined
      return usesEastAsianRules(runLang ?? paraLang)
    }
    let bail = false
    const mapped = mapTextNodes(el, node, pos, eaOf)
    if (mapped) {
      breakPositions = mapped.breaks
      const range = charRange()
      for (const slot of mapped.slots) {
        const { font, ls } = styleAt(slot.dom.parentElement)
        const data = slot.dom.data
        for (let i = 0; i < data.length; i++) {
          range.setStart(slot.dom, i)
          range.setEnd(slot.dom, i + 1)
          const r = range.getBoundingClientRect()
          const width = charAdvancePx(font, data[i]) + ls
          chars.push({
            ch: data[i],
            from: slot.from + i,
            ea: slot.ea,
            width,
            ls,
            top: r.top,
            bottom: r.bottom,
            left: r.left,
            right: r.left + width * zoom,
            rendRight: r.right,
          })
        }
      }
    }

    let dp: { node: Node; offset: number; pos: number } | null = null
    if (!mapped)
      node.forEach((child, offset) => {
        if (bail || !child.isText || !child.text) {

          if (!child.isText && child.type.name !== 'hardBreak') bail = true
          else if (!child.isText) breakPositions.push(pos + 1 + offset)
          return
        }
        const base = pos + 1 + offset
        const ea = eaOf(child)
        for (let i = 0; i < child.text.length; i++) {
          const from = base + i
          let a: { top: number; bottom: number; left: number; right: number }
          try {
            a = view.coordsAtPos(from, 1)
          } catch {
            bail = true
            return
          }
          dp =
            dp &&
            dp.pos + 1 === from &&
            dp.node.nodeType === Node.TEXT_NODE &&
            dp.offset + 1 < (dp.node as Text).length
              ? { node: dp.node, offset: dp.offset + 1, pos: from }
              : { ...view.domAtPos(from, 1), pos: from }
          const parent =
            dp.node.nodeType === Node.TEXT_NODE
              ? dp.node.parentElement
              : (dp.node as Element | null)
          const st = styleAt(parent)
          const width = charAdvancePx(st.font, child.text[i]) + st.ls
          chars.push({
            ch: child.text[i],
            from,
            ea,
            width,
            ls: st.ls,
            top: a.top,
            bottom: a.bottom,
            left: a.left,
            right: a.left + width * zoom,
          })
        }
      })
    if (bail || chars.length === 0) return []

    const lines: CharBox[][] = []
    let cur: CharBox[] | null = null
    for (const c of chars) {
      if (cur && sameLine(cur[cur.length - 1], c) && c.left >= cur[0].left - 1) {
        cur.push(c)
      } else {
        cur = [c]
        lines.push(cur)
      }
    }

    if (lines.length === 0) return []

    const active = cjkPunctShrinkPluginKey.getState(view.state)
    const decorated = (c: CharBox) => (active?.find(c.from, c.from + 1).length ?? 0) > 0
    const hungDecorated = (c: CharBox) =>
      (active?.find(c.from, c.from + 1) ?? []).some((d) => d.spec.hang === true)
    const punctBoxesPerLine: CharBox[][] = []
    const candPunctBoxesPerLine: CharBox[][] = []
    const hangModels: HangLineChars[] = []
    const lineModels: ShrinkLineChars[] = lines.map((line, k) => {
      const natural = line.reduce((s, c) => s + c.width, 0)
      const left = Math.min(...line.map((c) => c.left))

      const lastChar = line[line.length - 1]
      let right = lastChar.rendRight ?? Math.max(...line.map((c) => c.right))
      if (lastChar.rendRight === undefined) {
        try {
          right = view.coordsAtPos(lastChar.from + 1, -1).left
        } catch {

        }
      }
      const punctBoxes = line.filter(isPunct)
      const closeBoxes = punctBoxes.filter(isClose)
      punctBoxesPerLine.push(punctBoxes)

      const next = lines[k + 1]
      const lastFrom = line[line.length - 1].from
      const brBetween = next && breakPositions.some((p) => p > lastFrom && p < next[0].from)
      const candWidths: number[] = []
      const candPunctBoxes: CharBox[] = []
      let forced = false
      let candLast: CharBox | null = null
      if (k < lines.length - 1 && next && next.length > 0 && !brBetween) {
        candWidths.push(next[0].width)
        candLast = next[0]
        let j = 1
        while (
          j < next.length &&
          (forbidsLineStart(next[j].ch) || forbidsLineEnd(next[j - 1].ch))
        ) {
          candWidths.push(next[j].width)
          candLast = next[j]
          if (isClose(next[j])) candPunctBoxes.push(next[j])
          if (isKinsokuClose(next[j])) forced = true
          j++
        }
      }
      candPunctBoxesPerLine.push(candPunctBoxes)
      const capBoxes = closeBoxes.length > 0 ? closeBoxes : candPunctBoxes

      const ragged = !justified || k === lines.length - 1 || brBetween
      const avail = ragged ? contentW - (k === 0 ? textIndent : 0) : (right - left) / zoom

      let lastIx = line.length - 1
      while (lastIx > 0 && line[lastIx].ch === ' ') lastIx--
      const last = line[lastIx]
      hangModels.push({
        natural,
        avail,
        hungWidth: isClose(last) && decorated(last) ? last.width : null,
        candWidths: k === lines.length - 1 ? [] : candWidths,
        candEndsWithStop: candLast !== null && isClose(candLast),
      })
      return {
        natural,
        avail,
        punctCount: closeBoxes.length,
        openCount: punctBoxes.length - closeBoxes.length,
        avgPunctW:
          capBoxes.length > 0 ? capBoxes.reduce((s, c) => s + c.width, 0) / capBoxes.length : 0,
        candWidths: k === lines.length - 1 ? [] : candWidths,
        candPunctCount: candPunctBoxes.length,
        forced,
        hungWidth: isClose(last) && hungDecorated(last) ? last.width : null,
        candEndsWithStop: candLast !== null && isClose(candLast),
      }
    })

    const out: MeasuredShrink[] = []
    if (!this.storage.enabled) {
      lines.forEach((line, k) => {
        const decision = decideCjkHang(hangModels[k])
        if (decision === null) return
        let lastIx = line.length - 1
        while (lastIx > 0 && line[lastIx].ch === ' ') lastIx--
        const stop =
          decision === 'keep' ? line[lastIx] : lines[k + 1][hangModels[k].candWidths.length - 1]
        out.push({ from: stop.from, ch: stop.ch, perChar: stop.width, baseLs: stop.ls, hang: true })
      })
      return out
    }
    const decisions = decideCjkShrinks(lineModels)

    const hungFrom = new Set<number>()
    for (let k = 0; k < decisions.length; k++) {
      const perGlyph = decisions[k]
      const lm = lineModels[k]

      const pullFailed =
        lm.natural - lm.avail <= NOISE &&
        lm.candWidths.length > 0 &&
        punctBoxesPerLine[k].some((c) => isClose(c) && decorated(c))
      const own = perGlyph === null || pullFailed ? decideCjkHangUnderCompression(lm) : null
      if (own !== null || perGlyph === null) {
        if (own === null) continue
        const line = lines[k]
        const hung = lineModels[k].hungWidth != null
        let lastIx = line.length - 1
        while (lastIx > 0 && line[lastIx].ch === ' ') lastIx--
        const stop = hung ? line[lastIx] : lines[k + 1][lineModels[k].candWidths.length - 1]
        if (!hungFrom.has(stop.from)) {
          hungFrom.add(stop.from)
          out.push({
            from: stop.from,
            ch: stop.ch,
            perChar: stop.width,
            baseLs: stop.ls,
            hang: true,
          })
        }
        const perChar = Math.round(own * 100) / 100
        if (perChar > 0) {
          for (const c of punctBoxesPerLine[k]) {
            if (isClose(c) && !hungFrom.has(c.from))
              out.push({ from: c.from, ch: c.ch, perChar, baseLs: c.ls })
          }
        }
        continue
      }
      const perChar = Math.round(perGlyph * 100) / 100
      if (perChar <= 0) continue
      const boxes = shrinkTargets(lineModels[k], punctBoxesPerLine[k], candPunctBoxesPerLine[k])
      for (const c of boxes) {
        if (!hungFrom.has(c.from)) out.push({ from: c.from, ch: c.ch, perChar, baseLs: c.ls })
      }
    }
    return out
  }
}

export const CjkPunctShrinkExtension = Extension.create({
  name: 'cjkPunctShrink',
  addStorage(): CjkPunctShrinkStorage {
    return { enabled: false, hangPunct: false, legacyLayout: false, docEastAsiaLang: null }
  },
  addProseMirrorPlugins() {
    const storage = this.storage as CjkPunctShrinkStorage
    return [
      new Plugin({
        key: cjkPunctShrinkPluginKey,
        state: {
          init: () => DecorationSet.empty,
          apply(tr, old) {
            noteFloatTransaction(tr)
            const meta = tr.getMeta(cjkPunctShrinkPluginKey) as readonly Decoration[] | undefined
            // DecorationSet.create consumes its array. Selection validation can replay this transaction.
            if (meta) return DecorationSet.create(tr.doc, [...meta])
            return old.map(tr.mapping, tr.doc)
          },
        },
        props: {
          decorations(state) {
            return this.getState(state)
          },
        },
        view: (editorView) => new CjkPunctShrinkView(editorView, storage),
      }),
    ]
  },
})
