import React, { useEffect, useRef } from 'react'
import type { EditCaret } from './action-context'
import { formatAutoNum, DEFAULT_INSETS_EMU, emuToPx, isWideChar } from '@neuprose/pptx-render'
import type { GlyphRun, ShapeRenderNode, TextLine } from '@neuprose/pptx-render'
import type { EditParagraph, EditRun, LinkTargetOp } from '../shared/ipc'
import { decodeLinkTarget, encodeLinkTarget } from '../shared/run-link'
import { displayFontFamily, konvaBaselineDrop } from './konva-adapter'
import { ZOOM_PREVIEW_EVENT } from './zoom-preview'
import { CANVAS_COLORS } from './canvas-colors'
import {
  applyFontSizeStep,
  DEFAULT_FONT_SIZE_PT,
  type FontSizeStep,
} from '@neuprose/pptx-ops/font-size'
import { bulletRunText } from './bullet-presets'
import { observeSlideEditorChanges } from './ai/editor-change-observer'

interface Props {
  node: ShapeRenderNode

  scale: number
  onCommit: (paragraphs: EditParagraph[]) => void
  onCancel: () => void

  onDirtyChange?: (changed: boolean) => void

  onTabNav?: (paragraphs: EditParagraph[] | null, dir: 1 | -1) => void

  onNextPlaceholder?: (paragraphs: EditParagraph[] | null) => void

  caretPoint?: EditCaret

  replaceWith?: string

  selectAll?: boolean

  onFollowLink?: (target: LinkTargetOp) => void

  frameColor?: string

  zoom?: number

  onContextMenu?: (x: number, y: number, collapsed: boolean) => void

  onFrameDrag?: (ev: MouseEvent) => void
}

export function pressOnEditFrame(
  editor: HTMLElement,
  target: EventTarget | null,
  x: number,
  y: number,
  padPx = 4,
): boolean {
  if (!editor.textContent?.trim()) return false
  if (!(target instanceof Node) || target === editor || !editor.contains(target)) return true
  let para: Node = target
  while (para.parentNode && para.parentNode !== editor) para = para.parentNode

  if (!para.textContent?.trim()) return false
  const range = document.createRange()
  range.selectNodeContents(para)
  const rects = Array.from(range.getClientRects()).filter((r) => r.width > 0)
  if (!rects.length) return false
  return !rects.some(
    (r) =>
      x >= r.left - padPx && x <= r.right + padPx && y >= r.top - padPx && y <= r.bottom + padPx,
  )
}

function inferParaRtl(paraLines: TextLine[]): boolean {
  const runs = paraLines
    .flatMap((l) => l.runs)
    .filter((r) => !r.isBullet)
    .sort((a, b) => (a.logicalOrder ?? 0) - (b.logicalOrder ?? 0))
  for (const r of runs) {
    for (const ch of r.text) {
      if (/[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufeff]/.test(ch)) return true
      // eslint-disable-next-line no-misleading-character-class -- broad strong-LTR ranges; combining marks inside are irrelevant for a per-char strong-direction probe
      if (/[A-Za-z\u00c0-\u058f\u0900-\ud7ff\uf900-\ufdcf]/.test(ch)) return false
    }
  }
  return false
}

function groupLinesToParagraphs(lines: TextLine[]): TextLine[][] {
  const paras: TextLine[][] = []
  for (const line of lines) {
    if (line.paraStart === false && paras.length) paras[paras.length - 1]!.push(line)
    else paras.push([line])
  }
  return paras
}

interface EditorSeg {
  run?: GlyphRun
  srcRun?: number
  text: string

  stackAdvPx?: number

  natural?: boolean
}

function editorParaRuns(paraLines: TextLine[], vertical = false): EditorSeg[] {
  const segs: EditorSeg[] = []
  paraLines.forEach((line, li) => {
    if (li > 0 && paraLines[li - 1]!.trailingSpace && segs.length) {
      const prev = segs[segs.length - 1]!
      const restored = paraLines[li - 1]!.trailingText ?? ' '
      if (!vertical && prev.run && !prev.run.rtl) {
        segs.push({ run: prev.run, srcRun: prev.srcRun, text: restored, natural: true })
      } else {
        prev.text += restored
      }
    }

    const logicalRuns = [...line.runs].sort(
      (a, b) =>
        (a.logicalOrder ?? Number.MAX_SAFE_INTEGER) - (b.logicalOrder ?? Number.MAX_SAFE_INTEGER),
    )
    for (const run of logicalRuns) {
      if (run.isBullet || run.text === '') continue
      const seg: EditorSeg = { run, srcRun: run.srcRunIdx, text: run.text }

      if (vertical && !run.rotate90 && !run.rotate270) {
        const cellTop = (r: GlyphRun) => r.baselineY - (r.ascentPx ?? r.fontSizePx * 0.8)
        const next = line.runs[line.runs.indexOf(run) + 1]
        seg.stackAdvPx = (next ? cellTop(next) : line.top + line.height) - cellTop(run)
      }
      segs.push(seg)
    }
    if (line.softBreakAfter != null) {
      segs.push({ srcRun: line.softBreakAfter, text: '\n' })
    }
  })
  return segs
}

const fontBoxCache = new Map<string, { height: number; ascent: number }>()
function browserFontBox(
  family: string,
  sizePx: number,
  bold?: boolean,
  italic?: boolean,
): { height: number; ascent: number } {
  const key = `${family}|${Math.round(sizePx * 10)}|${bold ? 'b' : ''}${italic ? 'i' : ''}`
  const hit = fontBoxCache.get(key)
  if (hit) return hit
  const host = document.createElement('div')
  host.style.cssText =
    'position:absolute;left:-9999px;top:0;visibility:hidden;line-height:normal;white-space:pre'
  host.style.fontFamily = family
  host.style.fontSize = `${sizePx}px`
  host.style.fontWeight = bold ? 'bold' : 'normal'
  host.style.fontStyle = italic ? 'italic' : 'normal'
  const text = document.createElement('span')
  text.textContent = 'Hg'
  const probe = document.createElement('span')
  probe.style.cssText = 'display:inline-block;width:0;height:0'
  host.append(text, probe)
  document.body.appendChild(host)
  const hostTop = host.getBoundingClientRect().top
  const m = {
    height: text.getBoundingClientRect().height,

    ascent: probe.getBoundingClientRect().top - hostTop,
  }
  host.remove()
  fontBoxCache.set(key, m)
  return m
}

function setEditorBullet(
  p: HTMLElement,
  b: {
    text: string
    image?: string
    font: string
    sizePx: number
    color: string
    bold?: boolean
    widthPx: number

    hangPx: number

    imageBox?: { x: number; y: number; w: number; h: number }
  },
): void {
  p.style.setProperty('--bullet-w', `${b.widthPx}px`)
  p.style.setProperty('--bullet-hang', `${b.hangPx}px`)
  p.style.setProperty('--bullet-font', displayFontFamily(b.font))
  p.style.setProperty('--bullet-size', `${b.sizePx}px`)
  p.style.setProperty('--bullet-weight', b.bold ? 'bold' : 'normal')
  if (b.image && b.imageBox) {

    p.dataset.bulletText = '\u00a0'
    p.dataset.bulletImg = '1'
    p.style.setProperty('--bullet-color', 'transparent')
    p.style.setProperty('--bullet-img', `url("${b.image}")`)
    p.style.setProperty('--bullet-x', `${b.imageBox.x}px`)
    p.style.setProperty('--bullet-y', `${b.imageBox.y}px`)
    p.style.setProperty('--bullet-img-w', `${b.imageBox.w}px`)
    p.style.setProperty('--bullet-h', `${b.imageBox.h}px`)
  } else {
    p.dataset.bulletText = b.text
    delete p.dataset.bulletImg
    p.style.setProperty('--bullet-color', b.color)
  }
}

function refreshEditorBullet(b: HTMLElement, root: HTMLElement): void {
  const kind = b.dataset.bullet ?? b.dataset.hadBullet
  if (!kind || kind === 'none') {
    delete b.dataset.bulletText
    delete b.dataset.bulletImg
    return
  }

  if (kind === 'char' && !b.dataset.bulletChar && b.dataset.bulletText && !b.dataset.bulletImg)
    return
  if (kind === 'blip' && !b.dataset.bulletImgSrc && b.dataset.bulletImg) return
  const sample = (b.querySelector('span, a') as HTMLElement | null) ?? b
  const cs = window.getComputedStyle(sample)
  const sizePx = parseFloat(b.style.getPropertyValue('--bullet-size')) || parseFloat(cs.fontSize)
  let widthPx = parseFloat(b.style.getPropertyValue('--bullet-w'))
  if (!widthPx) {

    widthPx = 22.5 * (parseFloat(root.dataset.norm ?? '') || 1)
    b.style.marginLeft = `${widthPx}px`
  }
  const hangPx = parseFloat(b.style.getPropertyValue('--bullet-hang')) || widthPx
  let text = '•'
  let font = cs.fontFamily
  if (kind === 'number') {

    const schemeOf = (el: HTMLElement) =>
      el.dataset.numType ?? el.dataset.hadNumType ?? 'arabicPeriod'
    const scheme = schemeOf(b)
    let n = 0
    let first = b
    for (
      let prev = b.previousElementSibling as HTMLElement | null;
      prev &&
      (prev.dataset.bullet ?? prev.dataset.hadBullet) === 'number' &&
      schemeOf(prev) === scheme;
      prev = prev.previousElementSibling as HTMLElement | null
    ) {
      n++
      first = prev
    }
    const start = parseInt(first.dataset.startAt ?? first.dataset.hadStartAt ?? '', 10) || 1
    text = formatAutoNum(start + n, scheme)
  } else if (kind === 'blip' && b.dataset.bulletImgSrc) {

    const h = sizePx * 0.75
    setEditorBullet(b, {
      text: '',
      image: b.dataset.bulletImgSrc,
      font,
      sizePx,
      color: cs.color,
      widthPx,
      hangPx,
      imageBox: { x: -hangPx, y: sizePx * 0.3, w: h, h },
    })
    return
  } else if (b.dataset.bulletChar) {
    text = bulletRunText(b.dataset.bulletChar, b.dataset.bulletFont)
    if (b.dataset.bulletFont) font = b.dataset.bulletFont
  }
  setEditorBullet(b, { text, font, sizePx, color: cs.color, widthPx, hangPx })
}

const IMAGE_MIME: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp',
  tif: 'image/tiff',
  tiff: 'image/tiff',
}

export function populateEditorDom(
  div: HTMLElement,
  lines: TextLine[],
  anchorDy = 0,
  innerW?: number,
  vertical = false,
): void {
  div.innerHTML = ''
  delete div.dataset.layoutReleased

  const rootCs = div.isConnected ? window.getComputedStyle(div) : null
  const strutFont = rootCs ? { family: rootCs.fontFamily, size: parseFloat(rootCs.fontSize) } : null

  const maxLineW = Math.max(
    0,
    ...lines.map((ln) => ln.runs.reduce((acc, r) => acc + (r.isBullet ? 0 : r.widthPx), 0)),
  )
  let prevEnd = anchorDy
  groupLinesToParagraphs(lines).forEach((paraLines, pi) => {
    const p = document.createElement('div')
    p.dataset.srcPara = String(pi)
    const first = paraLines[0]!
    const last = paraLines[paraLines.length - 1]!
    if (!vertical) {
      p.style.lineHeight = `${first.advance ?? first.height}px`
      const gap = first.top - prevEnd
      if (Math.abs(gap) > 0.01) p.style.marginTop = `${gap}px`
    }

    prevEnd = last.top + (last.advance ?? last.height)

    const effRtl = first.rtl === true
    p.dir = effRtl === inferParaRtl(paraLines) ? 'auto' : effRtl ? 'rtl' : 'ltr'
    const align = paraLines[0]?.align
    if (align) p.style.textAlign = align

    const marL = (!vertical && first.marLPx) || 0
    if (marL) p.style.marginLeft = `${marL}px`
    const indentPx = (!vertical && first.indentPx) || 0
    if (indentPx && !first.runs.some((r) => r.isBullet)) p.style.textIndent = `${indentPx}px`

    let engineAscent = 0
    let domBaseline = 0
    let dominant: GlyphRun | null = null
    for (const r of first.runs) {
      if (r.isBullet) continue
      const a = r.ascentPx ?? r.fontSizePx * 0.8
      if (a > engineAscent) {
        engineAscent = a
        dominant = r
      }
    }
    const drop = dominant
      ? konvaBaselineDrop(
          displayFontFamily(dominant.fontFamily ?? ''),
          dominant.fontSizePx,
          dominant.bold,
          dominant.italic,
        )
      : 0

    const canvasBaseline = (first.leadAbove ?? 0) + engineAscent + drop
    const participants: Array<{ family: string; size: number; bold?: boolean; italic?: boolean }> =
      first.runs
        .filter((r) => !r.isBullet)
        .map((r) => ({
          family: displayFontFamily(r.fontFamily ?? ''),
          size: r.fontSizePx,
          bold: r.bold,
          italic: r.italic,
        }))
    if (strutFont) participants.push({ family: strutFont.family, size: strutFont.size })

    const cssLineH = first.advance ?? first.height
    for (const f of participants) {
      if (!f.family || !f.size) continue
      const m = browserFontBox(f.family, f.size, f.bold, f.italic)
      if (!m.height) continue
      domBaseline = Math.max(domBaseline, (cssLineH - m.height) / 2 + m.ascent)
    }
    const dyFix =
      !vertical && canvasBaseline > 0 && domBaseline > 0 ? canvasBaseline - domBaseline : 0

    let dxFix = 0
    if (innerW != null && innerW > 0 && (align === 'center' || align === 'right')) {
      const over = Math.max(0, maxLineW - innerW)
      dxFix = align === 'center' ? -over / 2 : -over
    }
    if (Math.abs(dyFix) > 0.1 || Math.abs(dxFix) > 0.1) {
      p.style.position = 'relative'
      if (Math.abs(dyFix) > 0.1) p.style.top = `${dyFix}px`
      if (Math.abs(dxFix) > 0.1) p.style.left = `${dxFix}px`
    }
    const level = paraLines[0]?.level ?? 0
    if (level) {
      p.dataset.level = String(level)

      if (!marL && !vertical) p.style.marginLeft = `${level * 24}px`
    }

    const bulletRun = first.runs.find((r) => r.isBullet)
    if (bulletRun) {
      p.dataset.hadBullet = bulletRun.numType ? 'number' : bulletRun.image ? 'blip' : 'char'
      if (bulletRun.numType) p.dataset.hadNumType = bulletRun.numType
      if (bulletRun.startAt != null) p.dataset.hadStartAt = String(bulletRun.startAt)
      const textRun = first.runs.find((r) => !r.isBullet)
      const textX = textRun ? textRun.x : bulletRun.x + bulletRun.widthPx

      if (!vertical && textX > bulletRun.x) {
        setEditorBullet(p, {
          text: bulletRun.text,
          image: bulletRun.image,
          font: bulletRun.fontFamily,
          sizePx: bulletRun.fontSizePx,
          color: normalizeCss(bulletRun.color),
          bold: bulletRun.bold,
          widthPx: textX - bulletRun.x,
          hangPx: marL - bulletRun.x,
          ...(bulletRun.image
            ? {
                imageBox: {
                  x: bulletRun.x - marL,
                  y: bulletRun.baselineY - first.top - (bulletRun.ascentPx ?? bulletRun.fontSizePx),
                  w: bulletRun.widthPx,
                  h: bulletRun.ascentPx ?? bulletRun.fontSizePx,
                },
              }
            : {}),
        })
      }
    }
    for (const { run, srcRun, text, stackAdvPx, natural } of editorParaRuns(paraLines, vertical)) {
      if (run) {
        const prev = p.lastElementChild as HTMLElement | null
        const src = srcRun != null ? String(srcRun) : undefined
        const reuse = prev?.dataset.runContainer === 'true' && prev.dataset.srcRun === src

        const span = reuse ? prev! : document.createElement(run.link ? 'a' : 'span')
        if (!reuse) {
          span.dataset.runContainer = 'true'
          if (src) span.dataset.srcRun = src
          if (run.link) span.setAttribute('href', run.link)
          if (run.bold) span.style.fontWeight = 'bold'
          if (run.italic) span.style.fontStyle = 'italic'

          if (run.redact) span.dataset.redact = run.redact
          const deco = [
            run.underline || run.redact ? 'underline' : '',
            run.strike ? 'line-through' : '',
          ].filter(Boolean)
          if (deco.length) span.style.textDecoration = deco.join(' ')
          else if (run.link) span.style.textDecoration = 'none'

          if (run.baselinePct) span.style.verticalAlign = run.baselinePct > 0 ? 'super' : 'sub'
          span.style.fontSize = `${run.fontSizePx}px`
          if (run.fontFamily) {
            const display = displayFontFamily(run.fontFamily)
            span.style.fontFamily = display

            span.dataset.displayFont = firstFontFamily(display)
            if (run.srcFontFamily) span.dataset.font = run.srcFontFamily
          }
          span.style.color = normalizeCss(run.color)

          if (run.highlight) span.style.backgroundColor = normalizeCss(run.highlight)
          p.appendChild(span)
        }
        const fragment = document.createElement('span')
        fragment.dataset.layoutFragment = 'true'
        fragment.textContent = text

        if (!run.rtl && !vertical && !natural) {
          fragment.style.display = 'inline-block'
          fragment.style.width = `${run.widthPx}px`

          fragment.style.whiteSpace = 'pre'
        }

        const ls = stackAdvPx != null ? stackAdvPx - run.fontSizePx : run.letterSpacingPx
        if (ls && Math.abs(ls) > 0.05) fragment.style.letterSpacing = `${ls}px`

        if (stackAdvPx != null && isWideChar(text.codePointAt(0) ?? 0)) {
          const drop = (run.ascentPx ?? run.fontSizePx * 0.8) - run.fontSizePx * 0.88
          if (Math.abs(drop) > 0.05) {
            fragment.style.position = 'relative'
            fragment.style.top = `${drop}px`
          }
        }
        span.appendChild(fragment)
      } else {
        const span = document.createElement('span')
        span.textContent = text
        if (srcRun != null) span.dataset.srcRun = String(srcRun)
        p.appendChild(span)
      }
    }
    if (!p.childNodes.length) p.appendChild(document.createElement('br'))
    div.appendChild(p)
  })
}

export function releaseEditorLayoutConstraints(root: HTMLElement): void {
  if (root.dataset.layoutReleased === 'true') return
  root.dataset.layoutReleased = 'true'
  root.querySelectorAll<HTMLElement>('[data-layout-fragment]').forEach((fragment) => {
    fragment.style.display = ''
    fragment.style.width = ''
    fragment.style.whiteSpace = ''
  })
}

function releaseFragment(el: Element | null | undefined): void {
  if (!(el instanceof HTMLElement) || el.dataset.layoutFragment !== 'true') return
  el.style.display = ''
  el.style.width = ''
  el.style.whiteSpace = ''
}

function fragmentAround(node: Node | null | undefined, root: HTMLElement): HTMLElement | null {
  let el = node instanceof HTMLElement ? node : (node?.parentElement ?? null)
  while (el && el !== root) {
    if (el.dataset.layoutFragment === 'true') return el
    el = el.parentElement
  }
  return null
}

export function releaseFragmentsAtEdit(
  root: HTMLElement,
  targetRanges: readonly AbstractRange[] = [],
): void {
  const ranges: AbstractRange[] = [...targetRanges]
  const sel = window.getSelection()
  if (sel?.rangeCount && root.contains(sel.anchorNode)) ranges.push(sel.getRangeAt(0))
  if (!ranges.length) return
  const frags = [...root.querySelectorAll<HTMLElement>('[data-layout-fragment]')]
  for (const r of ranges) {
    if (r.collapsed) {
      const f = fragmentAround(r.startContainer, root)
      if (!f) continue
      const i = frags.indexOf(f)
      releaseFragment(f)
      releaseFragment(frags[i - 1])
      releaseFragment(frags[i + 1])
      continue
    }

    const live =
      r instanceof Range
        ? r
        : (() => {
            const x = document.createRange()
            x.setStart(r.startContainer, r.startOffset)
            x.setEnd(r.endContainer, r.endOffset)
            return x
          })()
    for (const f of frags) if (live.intersectsNode(f)) releaseFragment(f)
  }
}

export function TextEditOverlay({
  node,
  scale,
  onCommit,
  onCancel,
  onDirtyChange,
  onTabNav,
  onNextPlaceholder,
  caretPoint,
  replaceWith,
  selectAll,
  onFollowLink,
  frameColor = CANVAS_COLORS.selection.lightBg,
  zoom = 1,
  onFrameDrag,
  onContextMenu,
}: Props) {
  const ref = useRef<HTMLDivElement>(null)
  const frameRef = useRef<HTMLDivElement>(null)

  useEffect(() => {
    const onPreview = (e: Event) => {
      const z = (e as CustomEvent<number>).detail
      const el = frameRef.current
      if (typeof z !== 'number' || !el) return
      el.style.outlineWidth = `${2 / (globalThis.devicePixelRatio || 1) / Math.max(z, 0.1)}px`
    }
    window.addEventListener(ZOOM_PREVIEW_EVENT, onPreview)
    return () => window.removeEventListener(ZOOM_PREVIEW_EVENT, onPreview)
  }, [])

  const box = node.box

  const freshBody = !node.text && node.type === 'shape'
  const fresh = freshBody && !node.placeholder && !node.txBox
  const insets =
    node.text?.insets ??
    (freshBody
      ? {
          l: emuToPx(DEFAULT_INSETS_EMU.l, scale),
          t: emuToPx(DEFAULT_INSETS_EMU.t, scale),
          r: emuToPx(DEFAULT_INSETS_EMU.r, scale),
          b: emuToPx(DEFAULT_INSETS_EMU.b, scale),
        }
      : { l: 0, t: 0, r: 0, b: 0 })
  const anchor = node.text?.anchor ?? (fresh ? 'middle' : 'top')

  const norm = scale * (node.text?.fontScale ?? 1) || 1
  const wrap = node.text?.wrap !== false

  const growH = node.text?.autofit === 'resize'
  const growW = growH && !wrap

  const vertMode = node.text?.vert
  const vertText = !!vertMode

  const vertLtr = vertMode === 'vert270' || vertMode === 'wordArtVert'
  const firstRun =
    node.text?.lines[0]?.runs.find((r) => !r.isBullet) ?? node.text?.lines[0]?.runs[0]

  const baseFontSize = firstRun?.fontSizePx ?? ((18 * 96) / 72) * norm
  const baseColor = normalizeCss(firstRun?.color ?? '#000')
  const baseFont = displayFontFamily(firstRun?.fontFamily ?? 'Calibri')

  const initialRef = useRef<string>('')
  useEffect(() => {
    const div = ref.current
    if (!div) return
    div.dataset.norm = String(norm)

    const extraH =
      Math.max(box.h - insets.t - insets.b, 1) -
      (node.text?.inkBottom ?? node.text?.contentHeight ?? 0)
    const anchorDy = anchor === 'middle' ? extraH / 2 : anchor === 'bottom' ? extraH : 0

    populateEditorDom(
      div,
      node.text?.lines ?? [],
      vertText ? 0 : anchorDy,
      vertText ? undefined : box.w - insets.l - insets.r,
      vertText,
    )
    initialRef.current = JSON.stringify(extractParagraphs(div, norm))
    div.focus()
    const sel = window.getSelection()
    if (sel && (replaceWith || selectAll)) {

      const range = document.createRange()
      range.selectNodeContents(div)
      sel.removeAllRanges()
      sel.addRange(range)
      if (replaceWith) document.execCommand('insertText', false, replaceWith)
      return
    }
    if (sel) {

      const hit = caretPoint ? document.caretRangeFromPoint(caretPoint.x, caretPoint.y) : null
      if (hit && div.contains(hit.startContainer)) {
        sel.removeAllRanges()
        sel.addRange(hit)
        if (caretPoint?.select === 'word') {
          const s = sel as Selection & {
            modify?: (alter: string, dir: string, granularity: string) => void
          }
          s.modify?.('move', 'backward', 'word')
          s.modify?.('extend', 'forward', 'word')
        }
      } else {
        const range = document.createRange()
        range.selectNodeContents(div)
        range.collapse(false)
        sel.removeAllRanges()
        sel.addRange(range)
      }
    }
  }, [node, norm, caretPoint, replaceWith, selectAll])

  const commit = () => {
    savedSel = null
    const div = ref.current
    if (!div) return onCancel()
    const paras = extractParagraphs(div, norm)
    if (JSON.stringify(paras) === initialRef.current) return onCancel()
    onCommit(paras)
  }

  const changedParagraphs = (): EditParagraph[] | null | undefined => {
    const div = ref.current
    if (!div) return undefined
    const paras = extractParagraphs(div, norm)
    return JSON.stringify(paras) === initialRef.current ? null : paras
  }

  const dirtyChangeRef = useRef(onDirtyChange)
  dirtyChangeRef.current = onDirtyChange
  useEffect(() => {
    const div = ref.current
    if (!div || !dirtyChangeRef.current) return
    return observeSlideEditorChanges(
      div,
      () => !initialRef.current || JSON.stringify(extractParagraphs(div, norm)) !== initialRef.current,
      (changed) => dirtyChangeRef.current?.(changed),
    )
  }, [node, norm, caretPoint, replaceWith, selectAll])

  useEffect(() => {
    const div = ref.current
    if (!div) return
    const onBeforeInput = (ev: InputEvent) =>
      releaseFragmentsAtEdit(div, ev.getTargetRanges?.() ?? [])
    const onInput = () => releaseFragmentsAtEdit(div)
    div.addEventListener('beforeinput', onBeforeInput)
    div.addEventListener('input', onInput)
    return () => {
      div.removeEventListener('beforeinput', onBeforeInput)
      div.removeEventListener('input', onInput)
    }
  }, [])

  const commitRef = useRef(commit)
  commitRef.current = commit
  useEffect(() => {
    const onDown = (ev: MouseEvent) => {
      const div = ref.current
      if (!div || div.contains(document.activeElement)) return
      const t = ev.target instanceof HTMLElement ? ev.target : null
      if (t && (div.parentElement?.contains(t) || t.closest('[data-keep-edit]'))) return
      commitRef.current()
    }
    document.addEventListener('mousedown', onDown, true)
    return () => {
      document.removeEventListener('mousedown', onDown, true)
      savedSel = null
    }
  }, [])

  return (

    <div
      ref={frameRef}
      className="slide-edit-frame"
      style={{
        position: 'absolute',
        left: box.x,
        top: box.y,
        width: growW && !vertText ? 'max-content' : box.w,
        minWidth: growW && !vertText ? box.w : undefined,
        height: growH && !vertText ? 'auto' : box.h,
        minHeight: growH && !vertText ? box.h : undefined,

        transform: `rotate(${box.rotationDeg ?? 0}deg)`,
        transformOrigin: 'center center',
        zIndex: 20,
        display: 'flex',

        flexDirection: vertText ? (vertLtr ? 'row' : 'row-reverse') : 'column',
        justifyContent:
          anchor === 'middle' ? 'center' : anchor === 'bottom' ? 'flex-end' : 'flex-start',

        outline: `${2 / (globalThis.devicePixelRatio || 1) / Math.max(zoom, 0.1)}px solid ${frameColor}`,
      }}
      onMouseMove={(e) => {
        const frame = frameRef.current
        const div = ref.current
        if (!frame || !div || !onFrameDrag) return
        frame.style.cursor = pressOnEditFrame(div, e.target, e.clientX, e.clientY) ? 'move' : ''
      }}
      onMouseDown={(e) => {
        if (!onFrameDrag || e.button !== 0 || e.shiftKey || e.metaKey || e.ctrlKey) return
        const div = ref.current
        if (!div || !pressOnEditFrame(div, e.target, e.clientX, e.clientY)) return
        e.preventDefault()
        commit()
        onFrameDrag(e.nativeEvent)
      }}
    >
      <div
        ref={ref}
        className="slide-text-editor"
        contentEditable
        spellCheck
        suppressContentEditableWarning
        onBlur={(e) => {

          const to = e.relatedTarget instanceof HTMLElement ? e.relatedTarget : null
          if (to?.closest('[data-keep-edit]')) return
          commit()
        }}
        onContextMenu={(e) => {
          if (!onContextMenu) return
          e.preventDefault()
          e.stopPropagation()
          saveEditSelection()
          onContextMenu(e.clientX, e.clientY, window.getSelection()?.isCollapsed ?? true)
        }}
        onClick={(e) => {

          if (!(e.metaKey || e.ctrlKey) || !onFollowLink) return
          const a = e.target instanceof Node ? linkAround(e.target) : null
          const target = a && decodeLinkTarget(a.getAttribute('href'))
          if (target) {
            e.preventDefault()
            onFollowLink(target)
          }
        }}
        onKeyDown={(e) => {
          if (e.nativeEvent.isComposing || e.keyCode === 229) return
          if (e.key === 'Escape' || e.key === 'F2') {

            e.preventDefault()
            commit()
          } else if (e.key === 'Enter' && e.ctrlKey && onNextPlaceholder) {
            e.preventDefault()
            const paras = changedParagraphs()
            if (paras !== undefined) onNextPlaceholder(paras)
          } else if (e.key === 'Enter' && (e.metaKey || e.ctrlKey)) {
            e.preventDefault()
            commit()
          } else if (e.key === 'Tab' && onTabNav) {

            e.preventDefault()
            const paras = changedParagraphs()
            if (paras !== undefined) onTabNav(paras, e.shiftKey ? -1 : 1)
          } else if (e.key === 'Tab') {

            e.preventDefault()
            const selNow = window.getSelection()
            let blk: HTMLElement | null =
              selNow?.anchorNode instanceof HTMLElement
                ? selNow.anchorNode
                : (selNow?.anchorNode?.parentElement ?? null)
            while (blk && blk !== ref.current && blk.tagName !== 'DIV') blk = blk.parentElement
            if (blk && blk !== ref.current) {
              const cur = parseInt(blk.dataset.level ?? '0', 10) || 0
              const next = Math.max(0, Math.min(8, cur + (e.shiftKey ? -1 : 1)))
              if (next) {
                blk.dataset.level = String(next)
                blk.style.marginLeft = `${next * 24}px`
              } else {
                delete blk.dataset.level
                blk.style.marginLeft = ''
              }
            }
          } else if (e.key === 'Enter' && e.shiftKey) {

            e.preventDefault()
            const sel = window.getSelection()
            if (sel && sel.rangeCount) {
              const range = sel.getRangeAt(0)
              range.deleteContents()
              const tn = document.createTextNode('\n')
              range.insertNode(tn)
              range.setStartAfter(tn)
              range.collapse(true)
              sel.removeAllRanges()
              sel.addRange(range)
            }
          }
        }}
        style={{

          width: wrap ? Math.max(box.w, 40 + insets.l + insets.r) : 'max-content',

          minWidth: wrap ? undefined : growW ? box.w : Math.max(box.w, 40 + insets.l + insets.r),

          minHeight: node.text?.lines.length ? undefined : baseFontSize * 1.2 + insets.t + insets.b,

          ...(fresh ? { textAlign: 'center' as const } : {}),
          padding: `${insets.t}px ${insets.r}px ${insets.b}px ${insets.l}px`,
          fontSize: baseFontSize,
          fontFamily: baseFont,
          color: baseColor,
          lineHeight: 1.2,
          outline: 'none',
          background: 'transparent',
          caretColor: baseColor,
          boxSizing: 'border-box',
          whiteSpace: wrap ? 'pre-wrap' : 'pre',

          ...(vertText
            ? {
                writingMode:
                  vertMode === 'vert270'
                    ? ('sideways-lr' as const)
                    : vertMode === 'wordArtVert'
                      ? ('vertical-lr' as const)
                      : ('vertical-rl' as const),
                textOrientation:
                  vertMode === 'vert'
                    ? ('sideways' as const)
                    : vertMode === 'wordArtVert'
                      ? ('upright' as const)
                      : ('mixed' as const),
                width: 'max-content',
                minWidth: undefined,
                minHeight: undefined,

                flexShrink: 0,
              }
            : {}),
        }}
      />
    </div>
  )
}

function cssAlign(v: string): EditParagraph['align'] | undefined {
  if (v === 'left' || v === 'center' || v === 'right' || v === 'justify') return v
  return undefined
}

function sameRunFormat(a: EditRun, b: EditRun): boolean {
  return (
    a.srcRun === b.srcRun &&
    a.bold === b.bold &&
    a.italic === b.italic &&
    a.underline === b.underline &&
    a.strike === b.strike &&
    a.baseline === b.baseline &&
    a.fontSize === b.fontSize &&
    a.fontFamily === b.fontFamily &&
    a.color === b.color &&
    (a.redact ?? null) === (b.redact ?? null) &&
    (a.link ? encodeLinkTarget(a.link) : '') === (b.link ? encodeLinkTarget(b.link) : '')
  )
}

function mergeAdjacentRuns(runs: EditRun[]): EditRun[] {
  const out: EditRun[] = []
  for (const r of runs) {
    const last = out[out.length - 1]
    if (last && sameRunFormat(last, r)) last.text += r.text
    else out.push({ ...r })
  }
  return out
}

function splitSoftBreaks(runs: EditRun[]): EditRun[] {
  const out: EditRun[] = []
  for (const r of runs) {
    if (r.text === '\n' || !r.text.includes('\n')) {
      out.push(r)
      continue
    }
    r.text.split('\n').forEach((part, i) => {
      if (i > 0)
        out.push({
          text: '\n',
          bold: false,
          italic: false,
          underline: false,
          strike: false,
          baseline: 0,
        })
      if (part) out.push({ ...r, text: part })
    })
  }
  return out
}

export function extractParagraphs(root: HTMLElement, norm: number): EditParagraph[] {
  const paragraphs: EditParagraph[] = []
  let cur: EditRun[] = []
  const strippedCaretMarkers = new Set<Element>()
  const rootAlign = cssAlign(root.style.textAlign)
  let curAlign = rootAlign
  let curSrcPara: number | undefined
  let curLevel = 0
  let curFmt: Partial<EditParagraph> = {}
  const pushPara = () => {
    paragraphs.push({
      runs: cur.length
        ? splitSoftBreaks(mergeAdjacentRuns(cur))
        : [{ text: '', bold: false, italic: false, underline: false, strike: false, baseline: 0 }],
      ...(curAlign ? { align: curAlign } : {}),
      level: curLevel,
      ...(curSrcPara != null ? { srcPara: curSrcPara } : {}),
      ...curFmt,
    })
    cur = []
  }

  const walk = (node: Node, inherited: Partial<EditRun>) => {
    if (node.nodeType === Node.TEXT_NODE) {
      let text = node.textContent ?? ''

      const caretMarker = node.parentElement?.closest('[data-caret-font-size]')
      if (caretMarker && root.contains(caretMarker) && !strippedCaretMarkers.has(caretMarker)) {
        const index = text.indexOf('\u200b')
        if (index !== -1) {
          text = text.slice(0, index) + text.slice(index + 1)
          strippedCaretMarkers.add(caretMarker)
        }
      }
      if (text) {
        cur.push({
          text,
          bold: !!inherited.bold,
          italic: !!inherited.italic,
          underline: !!inherited.underline,
          strike: !!inherited.strike,
          baseline: inherited.baseline ?? 0,
          ...(inherited.fontSize != null ? { fontSize: inherited.fontSize } : {}),
          ...(inherited.fontFamily ? { fontFamily: inherited.fontFamily } : {}),
          ...(inherited.color ? { color: inherited.color } : {}),
          ...(inherited.srcRun != null ? { srcRun: inherited.srcRun } : {}),

          redact: inherited.redact ?? null,
          link: inherited.link ?? null,
        })
      }
      return
    }
    if (node.nodeType !== Node.ELEMENT_NODE) return
    const el = node as HTMLElement
    if (el.tagName === 'BR') {
      pushPara()
      return
    }
    const isBlock = el.tagName === 'DIV' || el.tagName === 'P'
    if (isBlock && cur.length) {

      pushPara()
    }
    if (isBlock) {
      curAlign = cssAlign(el.style.textAlign) ?? rootAlign
      const sp = el.dataset ? parseInt(el.dataset.srcPara ?? '', 10) : NaN
      curSrcPara = Number.isNaN(sp) ? undefined : sp
      const lv = el.dataset ? parseInt(el.dataset.level ?? '0', 10) : 0
      curLevel = Number.isNaN(lv) ? 0 : lv
      curFmt = {}
      const ds = el.dataset
      if (
        ds?.bullet === 'char' ||
        ds?.bullet === 'number' ||
        ds?.bullet === 'blip' ||
        ds?.bullet === 'none'
      ) {
        curFmt.bullet = ds.bullet
        if (ds.bullet === 'char' && ds.bulletChar) {
          curFmt.bulletChar = ds.bulletChar
          if (ds.bulletFont) curFmt.bulletFont = ds.bulletFont
        }
        if (ds.bullet === 'number') {
          if (ds.numType) curFmt.numType = ds.numType
          const sa = parseInt(ds.startAt ?? '', 10)
          if (!Number.isNaN(sa)) curFmt.startAt = sa
        }
        if (ds.bullet === 'blip' && ds.bulletImgSrc && ds.bulletImgExt) {
          const comma = ds.bulletImgSrc.indexOf(',')
          curFmt.bulletImage = { base64: ds.bulletImgSrc.slice(comma + 1), ext: ds.bulletImgExt }
        }
      }
      const num = (v: string | undefined) => {
        const n = parseFloat(v ?? '')
        return Number.isNaN(n) ? undefined : n
      }
      const ls = num(ds?.lineSpacingPct)
      if (ls != null) curFmt.lineSpacingPct = ls
      const sb = num(ds?.spaceBeforePt)
      if (sb != null) curFmt.spaceBeforePt = sb
      const sa = num(ds?.spaceAfterPt)
      if (sa != null) curFmt.spaceAfterPt = sa
      if (ds?.rtl === '1' || ds?.rtl === '0') curFmt.rtl = ds.rtl === '1'
    }
    const style = el.style
    const cs = window.getComputedStyle(el)
    const next: Partial<EditRun> = { ...inherited }
    const sr = el.dataset ? parseInt(el.dataset.srcRun ?? '', 10) : NaN
    if (!Number.isNaN(sr)) next.srcRun = sr

    const redactLabel = el.dataset?.redact
    if (redactLabel) next.redact = redactLabel
    if (el.tagName === 'A') {
      const link = decodeLinkTarget(el.getAttribute('href'))
      if (link) next.link = link
    }
    if (
      style.fontWeight === 'bold' ||
      cs.fontWeight === '700' ||
      el.tagName === 'B' ||
      el.tagName === 'STRONG'
    )
      next.bold = true
    if (style.fontStyle === 'italic' || el.tagName === 'I' || el.tagName === 'EM')
      next.italic = true
    if ((style.textDecoration || cs.textDecorationLine).includes('underline') || el.tagName === 'U')
      next.underline = true
    if (
      (style.textDecoration || cs.textDecorationLine).includes('line-through') ||
      el.tagName === 'S' ||
      el.tagName === 'STRIKE' ||
      el.tagName === 'DEL'
    )
      next.strike = true

    if (el.tagName === 'SUP' || style.verticalAlign === 'super') next.baseline = 30
    else if (el.tagName === 'SUB' || style.verticalAlign === 'sub') next.baseline = -25
    if (style.color) next.color = rgbToHex(style.color)
    if (style.fontSize) {
      const px = parseFloat(style.fontSize)
      if (!Number.isNaN(px)) next.fontSize = pxToPt(px, norm)
    }
    if (style.fontFamily) {
      const fam = firstFontFamily(style.fontFamily)
      if (fam) {
        const orig = el.dataset?.font
        const baked = el.dataset?.displayFont
        if (baked && baked.toLowerCase() === fam.toLowerCase()) {

          if (orig) next.fontFamily = orig
          else delete next.fontFamily
        } else {
          next.fontFamily =
            orig && firstFontFamily(displayFontFamily(orig)).toLowerCase() === fam.toLowerCase()
              ? orig
              : fam
        }
      }
    }
    for (const child of Array.from(el.childNodes)) walk(child, next)
    if (isBlock) {

      if (cur.length) pushPara()
      curAlign = rootAlign
      curLevel = 0
      curSrcPara = undefined
      curFmt = {}
    }
  }

  for (const child of Array.from(root.childNodes)) walk(child, {})
  pushPara()

  while (paragraphs.length > 1 && paragraphs[paragraphs.length - 1]!.runs.every((r) => !r.text)) {
    paragraphs.pop()
  }
  return paragraphs
}

let savedSel: { root: HTMLElement; range: Range } | null = null

export function saveEditSelection(): void {
  const root = document.activeElement
  const sel = window.getSelection()
  if (!(root instanceof HTMLElement) || !root.isContentEditable || !sel?.rangeCount) return
  savedSel = { root, range: sel.getRangeAt(0).cloneRange() }
}

export function restoreEditSelection(): boolean {
  if (!savedSel?.root.isConnected) return false
  savedSel.root.focus()
  const sel = window.getSelection()
  if (!sel) return false
  sel.removeAllRanges()
  sel.addRange(savedSel.range)
  return true
}

function linkAround(node: Node | null): HTMLAnchorElement | null {
  const el = node instanceof HTMLElement ? node : node?.parentElement
  const a = el?.closest('a[href]')
  return a instanceof HTMLAnchorElement && el?.closest('[contenteditable="true"]') ? a : null
}

export function selectionLink(): LinkTargetOp | null {
  const sel = window.getSelection()
  const node = sel?.rangeCount ? sel.getRangeAt(0).startContainer : savedSel?.range.startContainer
  const a = linkAround(node ?? null)
  return a ? decodeLinkTarget(a.getAttribute('href')) : null
}

export function applySelectionLink(target: LinkTargetOp | null): boolean {
  if (!restoreEditSelection()) return false
  const sel = window.getSelection()
  if (!sel?.rangeCount) return false
  const range = sel.getRangeAt(0)
  if (range.collapsed) {
    const a = linkAround(range.startContainer)
    if (!a) return false
    range.selectNodeContents(a)
    sel.removeAllRanges()
    sel.addRange(range)
  }
  if (target) document.execCommand('createLink', false, encodeLinkTarget(target))
  else document.execCommand('unlink')
  return true
}

function redactAround(node: Node | null): HTMLElement | null {
  const el = node instanceof HTMLElement ? node : node?.parentElement
  const holder = el?.closest('[data-redact]')
  const root = el?.closest('[contenteditable="true"]')
  return holder instanceof HTMLElement && root?.contains(holder) ? holder : null
}

export function selectionRedaction(): string | null {
  const sel = window.getSelection()
  const node = sel?.rangeCount ? sel.getRangeAt(0).startContainer : savedSel?.range.startContainer
  return redactAround(node ?? null)?.dataset.redact ?? null
}

function editorRootOf(range: Range): HTMLElement | null {
  const startEl =
    range.startContainer instanceof HTMLElement
      ? range.startContainer
      : range.startContainer.parentElement
  return startEl?.closest('[contenteditable="true"]') ?? null
}

function markRange(range: Range, label: string): boolean {
  const root = editorRootOf(range)
  if (!root) return false

  const texts: Text[] = []
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    const text = n as Text
    if (!text.data.length) continue
    if (text === range.startContainer || text === range.endContainer) continue
    if (range.intersectsNode(text)) texts.push(text)
  }
  for (const endpoint of [range.startContainer, range.endContainer]) {
    if (endpoint instanceof Text && endpoint.data.length && range.intersectsNode(endpoint)) {
      texts.push(endpoint)
    }
  }
  if (!texts.length) return false
  for (const text of texts) {
    const from = text === range.startContainer ? range.startOffset : 0
    const to = text === range.endContainer ? range.endOffset : text.data.length
    if (to <= from) continue

    if (to < text.data.length) text.splitText(to)
    let target = text
    if (from > 0) target = target.splitText(from)
    const span = document.createElement('span')
    span.dataset.redact = label
    span.style.textDecoration = 'underline'
    target.parentNode?.insertBefore(span, target)
    span.appendChild(target)
  }
  return true
}

function unmarkRange(range: Range): boolean {
  const root = editorRootOf(range)
  if (!root) return false
  const marked = Array.from(root.querySelectorAll<HTMLElement>('[data-redact]'))
  let hit = false
  for (const el of marked) {
    if (!range.intersectsNode(el)) continue
    hit = true
    if (el.dataset.runContainer === 'true') {
      delete el.dataset.redact
      const rest = (el.style.textDecoration || '')
        .split(/\s+/)
        .filter((token) => token && token !== 'underline')
      el.style.textDecoration = rest.join(' ')
      continue
    }
    const parent = el.parentNode
    if (!parent) continue
    while (el.firstChild) parent.insertBefore(el.firstChild, el)
    parent.removeChild(el)
  }
  return hit
}

export function applySelectionRedaction(label: string | null): boolean {
  if (!restoreEditSelection()) return false
  const sel = window.getSelection()
  if (!sel?.rangeCount) return false
  const range = sel.getRangeAt(0)
  if (range.collapsed) return false
  return label === null ? unmarkRange(range) : markRange(range, label)
}

export function applySelectionParagraphFormat(patch: {
  bullet?: 'char' | 'number' | 'blip' | 'none'
  bulletChar?: string
  bulletFont?: string
  numType?: string
  startAt?: number
  bulletImage?: { base64: string; ext: string }
  lineSpacingPct?: number
  spaceBeforePt?: number
  spaceAfterPt?: number
  rtl?: boolean
}): boolean {
  const sel = window.getSelection()
  if (!sel?.rangeCount) return false
  const range = sel.getRangeAt(0)

  const startEl =
    range.startContainer instanceof HTMLElement
      ? range.startContainer
      : range.startContainer.parentElement
  const root =
    startEl?.closest('[data-src-para]')?.parentElement ??
    (startEl?.querySelector('[data-src-para]') ? startEl : null) ??
    (savedSel?.root.isConnected ? savedSel.root : null)
  if (!root) return false
  const blocks = Array.from(root.children).filter(
    (el): el is HTMLElement =>
      el instanceof HTMLElement && el.tagName === 'DIV' && range.intersectsNode(el),
  )
  if (!blocks.length) return false
  let bullet = patch.bullet
  if (bullet && bullet !== 'none' && !patch.bulletChar && !patch.numType && !patch.bulletImage) {
    const cur = blocks[0]!.dataset.bullet ?? blocks[0]!.dataset.hadBullet
    if (cur === bullet) bullet = 'none'
  }
  for (const b of blocks) {
    if (bullet) {
      b.dataset.bullet = bullet
      if (bullet === 'char' && patch.bulletChar) {
        b.dataset.bulletChar = patch.bulletChar
        if (patch.bulletFont) b.dataset.bulletFont = patch.bulletFont
        else delete b.dataset.bulletFont
      } else if (bullet !== 'char') {
        delete b.dataset.bulletChar
        delete b.dataset.bulletFont
      }
      if (bullet === 'number') {
        if (patch.numType) b.dataset.numType = patch.numType
        if (patch.startAt != null) b.dataset.startAt = String(patch.startAt)
      } else {
        delete b.dataset.numType
        delete b.dataset.startAt
      }
      if (bullet === 'blip' && patch.bulletImage) {
        const { base64, ext } = patch.bulletImage
        b.dataset.bulletImgSrc = `data:${IMAGE_MIME[ext.toLowerCase()] ?? 'image/png'};base64,${base64}`
        b.dataset.bulletImgExt = ext
      } else if (bullet !== 'blip') {
        delete b.dataset.bulletImgSrc
        delete b.dataset.bulletImgExt
      }
      refreshEditorBullet(b, root)
    } else if (
      (patch.numType != null || patch.startAt != null) &&
      (b.dataset.bullet ?? b.dataset.hadBullet) === 'number'
    ) {

      b.dataset.bullet = 'number'
      if (patch.numType) b.dataset.numType = patch.numType
      if (patch.startAt != null) b.dataset.startAt = String(patch.startAt)
      refreshEditorBullet(b, root)
    }
    if (patch.lineSpacingPct != null) {
      b.dataset.lineSpacingPct = String(patch.lineSpacingPct)

      b.style.lineHeight = String(patch.lineSpacingPct / 100)
    }
    if (patch.spaceBeforePt != null) b.dataset.spaceBeforePt = String(patch.spaceBeforePt)
    if (patch.spaceAfterPt != null) b.dataset.spaceAfterPt = String(patch.spaceAfterPt)
    if (patch.rtl != null) {
      b.dataset.rtl = patch.rtl ? '1' : '0'
      b.dir = patch.rtl ? 'rtl' : 'ltr'
    }
  }
  const touched = new Set(blocks)

  if (patch.startAt != null) {
    const isNum = (el: Element | null): el is HTMLElement =>
      el instanceof HTMLElement &&
      el.tagName === 'DIV' &&
      (el.dataset.bullet ?? el.dataset.hadBullet) === 'number'
    const schemeOf = (el: HTMLElement) =>
      el.dataset.numType ?? el.dataset.hadNumType ?? 'arabicPeriod'
    const seeds = blocks.filter(isNum)
    if (seeds.length) {
      const scheme = schemeOf(seeds[0]!)
      const extend = (from: HTMLElement, dir: 'previousElementSibling' | 'nextElementSibling') => {
        for (let el = from[dir]; isNum(el) && schemeOf(el) === scheme; el = el[dir]) {
          if (touched.has(el)) continue
          el.dataset.bullet = 'number'
          el.dataset.startAt = String(patch.startAt)
          touched.add(el)
          refreshEditorBullet(el, root)
        }
      }
      extend(seeds[0]!, 'previousElementSibling')
      extend(seeds[seeds.length - 1]!, 'nextElementSibling')

      for (const el of touched) if (isNum(el)) refreshEditorBullet(el, root)
    }
  }

  if (bullet || patch.numType != null || patch.startAt != null) {
    for (const el of Array.from(root.children)) {
      if (!(el instanceof HTMLElement) || el.tagName !== 'DIV' || touched.has(el)) continue
      if ((el.dataset.bullet ?? el.dataset.hadBullet) === 'number' && el.dataset.bulletText != null)
        refreshEditorBullet(el, root)
    }
  }
  return true
}

export function liveRtl(): boolean | null | undefined {
  const root = document.querySelector('[data-src-para]')?.parentElement
  if (!(root instanceof HTMLElement)) return undefined
  const blocks = Array.from(root.children).filter(
    (el): el is HTMLElement => el instanceof HTMLElement && el.tagName === 'DIV',
  )
  if (!blocks.length) return false
  const sel = window.getSelection()
  const range = sel && sel.rangeCount ? sel.getRangeAt(0) : null
  const found = new Set<boolean>()
  for (const b of blocks) {
    if (range && !range.intersectsNode(b)) continue
    found.add(window.getComputedStyle(b).direction === 'rtl')
  }
  if (!found.size) for (const b of blocks) found.add(window.getComputedStyle(b).direction === 'rtl')
  return found.size === 1 ? [...found][0]! : null
}

export function liveBulletChar(): string | null | undefined {
  const root = document.querySelector('[data-src-para]')?.parentElement
  if (!root) return undefined
  const blocks = Array.from(root.children).filter(
    (el): el is HTMLElement => el instanceof HTMLElement && el.tagName === 'DIV',
  )
  if (!blocks.length || !blocks.some((b) => b.dataset.bullet)) return undefined
  const found = new Set<string>()
  for (const b of blocks) {
    const kind = b.dataset.bullet ?? b.dataset.hadBullet
    if (!kind || kind === 'none') {
      found.add('')
      continue
    }
    if (kind === 'number') {
      found.add(`#num:${b.dataset.numType ?? b.dataset.hadNumType ?? 'arabicPeriod'}`)
      continue
    }
    if (kind === 'blip') {
      found.add('#img')
      continue
    }

    const glyph = b.dataset.bulletChar
      ? bulletRunText(b.dataset.bulletChar, b.dataset.bulletFont)
      : b.dataset.bullet === 'char' && b.dataset.hadBullet == null
        ? '•'
        : null
    if (glyph == null) return null
    found.add(glyph)
  }
  return found.size === 1 ? [...found][0]! : null
}

export function liveAlign(): 'left' | 'center' | 'right' | 'justify' | null | undefined {
  const root = document.querySelector('[data-src-para]')?.parentElement
  if (!(root instanceof HTMLElement)) return undefined
  const rootAlign = cssAlign(root.style.textAlign)
  const blocks = Array.from(root.children).filter(
    (el): el is HTMLElement => el instanceof HTMLElement && el.tagName === 'DIV',
  )
  if (!blocks.length) return rootAlign ?? 'left'
  const sel = window.getSelection()
  const range = sel && sel.rangeCount ? sel.getRangeAt(0) : null
  const found = new Set<NonNullable<ReturnType<typeof cssAlign>>>()
  for (const b of blocks) {
    if (range && !range.intersectsNode(b)) continue
    found.add(cssAlign(b.style.textAlign) ?? rootAlign ?? 'left')
  }

  if (!found.size)
    for (const b of blocks) found.add(cssAlign(b.style.textAlign) ?? rootAlign ?? 'left')
  return found.size === 1 ? [...found][0]! : null
}

export function resizeSelectionFont(dir: 1 | -1, mode: FontSizeStep['mode'] = 'ladder'): void {
  const root = document.activeElement
  if (!(root instanceof HTMLElement) || !root.isContentEditable) return
  const norm = parseFloat(root.dataset.norm ?? '') || 1

  const selRange = (() => {
    const sel = window.getSelection()
    return sel && sel.rangeCount ? sel.getRangeAt(0) : null
  })()
  const preSizes = new Map<Node, number>()
  if (selRange) {
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
    while (walker.nextNode()) {
      const node = walker.currentNode
      if (!selRange.intersectsNode(node) || !node.parentElement) continue
      const px = parseFloat(window.getComputedStyle(node.parentElement).fontSize)
      if (Number.isFinite(px)) preSizes.set(node, px)
    }
  }
  document.execCommand('styleWithCSS', false, 'false')
  document.execCommand('fontSize', false, '7')
  const spans: HTMLElement[] = []
  root.querySelectorAll('font[size="7"]').forEach((f) => {
    const font = f as HTMLElement
    let basePx: number | undefined
    const walker = document.createTreeWalker(font, NodeFilter.SHOW_TEXT)
    while (walker.nextNode()) {
      const snap = preSizes.get(walker.currentNode)
      if (snap !== undefined) {
        basePx = snap
        break
      }
    }
    basePx ??=
      parseFloat(window.getComputedStyle(font.parentElement ?? root).fontSize) ||
      (DEFAULT_FONT_SIZE_PT * 96) / 72
    const pt = applyFontSizeStep(pxToPt(basePx, norm), { dir, mode })
    const span = document.createElement('span')
    span.style.fontSize = `${(pt * 96 * norm) / 72}px`
    while (font.firstChild) span.appendChild(font.firstChild)
    font.replaceWith(span)

    releaseFragment(span.closest('[data-layout-fragment]'))
    span.querySelectorAll<HTMLElement>('[data-layout-fragment]').forEach(releaseFragment)
    spans.push(span)
  })
  reselectSpans(spans)
}

function reselectSpans(spans: HTMLElement[]): void {
  if (!spans.length) return
  const sel = window.getSelection()
  if (!sel) return
  const range = document.createRange()
  const first = spans[0]!
  const last = spans[spans.length - 1]!

  range.setStart(first, 0)
  range.setEnd(last, last.childNodes.length)
  sel.removeAllRanges()
  sel.addRange(range)
  saveEditSelection()
}

export function firstFontFamily(cssList: string): string {
  return (cssList.split(',')[0] ?? '').trim().replace(/^['"]|['"]$/g, '')
}

export function applySelectionFontFamily(family: string): void {
  const root = document.activeElement
  if (!(root instanceof HTMLElement) || !root.isContentEditable) return
  document.execCommand('styleWithCSS', false, 'true')
  document.execCommand('fontName', false, family)

  root.querySelectorAll('font[face]').forEach((f) => {
    const font = f as HTMLElement
    const span = document.createElement('span')
    span.style.fontFamily = displayFontFamily(font.getAttribute('face') || family)
    while (font.firstChild) span.appendChild(font.firstChild)
    font.replaceWith(span)
  })
  root.querySelectorAll('span').forEach((s) => {
    if (s.style.fontFamily && firstFontFamily(s.style.fontFamily) === family)
      s.style.fontFamily = displayFontFamily(family)
  })
}

export function setSelectionFontSizePt(pt: number): void {
  const root = document.activeElement
  if (!(root instanceof HTMLElement) || !root.isContentEditable) return
  const norm = parseFloat(root.dataset.norm ?? '') || 1
  const px = Math.min(400, Math.max(8, (pt * 96) / 72)) * norm
  const selection = window.getSelection()
  const range = selection?.rangeCount ? selection.getRangeAt(0) : null
  if (selection && range?.collapsed && root.contains(range.startContainer)) {

    const span = document.createElement('span')
    span.dataset.caretFontSize = 'true'
    span.style.fontSize = `${px}px`
    const marker = document.createTextNode('\u200b')
    span.appendChild(marker)
    range.insertNode(span)
    const caret = document.createRange()
    caret.setStart(marker, 1)
    caret.collapse(true)
    selection.removeAllRanges()
    selection.addRange(caret)
    saveEditSelection()
    return
  }
  document.execCommand('styleWithCSS', false, 'false')
  document.execCommand('fontSize', false, '7')
  const spans: HTMLElement[] = []
  root.querySelectorAll('font[size="7"]').forEach((f) => {
    const font = f as HTMLElement
    const span = document.createElement('span')
    span.style.fontSize = `${px}px`
    while (font.firstChild) span.appendChild(font.firstChild)
    font.replaceWith(span)
    spans.push(span)
  })
  reselectSpans(spans)
}

function pxToPt(px: number, norm: number): number {
  return Math.round(((px * 72) / (96 * norm)) * 2) / 2
}

function normalizeCss(c: string): string {
  if (/^#?[0-9A-Fa-f]{8}$/.test(c)) return `#${c.replace(/^#/, '').slice(0, 6)}`
  return c.startsWith('#') ? c : `#${c}`
}

function rgbToHex(rgb: string): string | undefined {
  const m = /rgba?\((\d+),\s*(\d+),\s*(\d+)/.exec(rgb)
  if (!m) return undefined
  const h = (n: string) => parseInt(n, 10).toString(16).padStart(2, '0')
  return `#${h(m[1]!)}${h(m[2]!)}${h(m[3]!)}`.toUpperCase()
}
