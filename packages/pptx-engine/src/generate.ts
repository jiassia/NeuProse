import type {
  SlideElement,
  TextElement,
  TextBody,
  Paragraph,
  ParagraphDefaultRunProps,
  TextRun,
  Transform,
  PPrDirty,
} from './types'
import { escapeXmlText, escapeXmlAttr } from './xml-utils'
import { hasRedactExtIn, redactExtXml, syncRedactExt } from './redaction-xml'

type BulletModel = NonNullable<Paragraph['bullet']>

function bulletSizeXml(b: BulletModel): string {
  if (b.sizePt != null) return `<a:buSzPts val="${clampInt(b.sizePt * 100, 100, 400000)}"/>`
  if (b.sizePct != null) return `<a:buSzPct val="${clampInt(b.sizePct * 1000, 25000, 400000)}"/>`
  return ''
}

function bulletGlyphXml(b: BulletModel): string {
  if (b.type === 'number')
    return `<a:buAutoNum type="${escapeXmlAttr(b.numType ?? 'arabicPeriod')}"${b.startAt != null ? ` startAt="${b.startAt}"` : ''}/>`
  if (b.type === 'blip')
    return b.blipEmbedId
      ? `<a:buBlip><a:blip r:embed="${escapeXmlAttr(b.blipEmbedId)}"/></a:buBlip>`
      : ''
  return `<a:buChar char="${escapeXmlAttr(b.char ?? '•')}"/>`
}

export function patchTextElementXml(el: TextElement, originalXml: string): string {
  if (!el.text || !el.text.paragraphs.length) return originalXml

  if (el.textMoved) return rebuildTxBody(el, originalXml)

  const modelParagraphs = el.text.paragraphs

  const modelRuns: TextRun[] = modelParagraphs.flatMap((p) => p.runs)
  const runSpans = findRunSpans(originalXml)

  const paragraphSpans = findParagraphSpans(originalXml)
  const paragraphsAligned =
    paragraphSpans.length === modelParagraphs.length &&
    paragraphSpans.every(
      (span, index) =>
        findRunSpans(originalXml.slice(span.start, span.end)).length ===
        modelParagraphs[index]!.runs.length,
    )

  const aligned =
    paragraphsAligned &&
    runSpans.length === modelRuns.length &&
    runSpans.length > 0 &&
    runSpans.every((s, i) => (s.kind === 'br' || !!s.newlineOnly) === isSoftBreakRun(modelRuns[i]!))
  if (aligned) {
    let out = ''
    let cursor = 0
    for (let i = 0; i < runSpans.length; i++) {
      const span = runSpans[i]!
      out += originalXml.slice(cursor, span.start)
      const slice = originalXml.slice(span.start, span.end)
      out +=
        span.kind === 'br' || span.newlineOnly
          ? slice
          : span.raw
            ? (modelRuns[i]!.rawXml ?? generateRunXml(modelRuns[i]!))
            : patchRun(slice, modelRuns[i]!)
      cursor = span.end
    }
    out += originalXml.slice(cursor)
    return out
  }

  return rebuildTxBody(el, originalXml)
}

const PPR_CHILD_RE: Record<'lnSpc' | 'spcBef' | 'spcAft' | 'bullet', RegExp> = {
  lnSpc: /<a:lnSpc\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/a:lnSpc>)/g,
  spcBef: /<a:spcBef\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/a:spcBef>)/g,
  spcAft: /<a:spcAft\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/a:spcAft>)/g,
  bullet:
    /<a:bu(?:ClrTx|Clr|SzTx|SzPct|SzPts|FontTx|Font|None|AutoNum|Char|Blip)\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/a:bu(?:ClrTx|Clr|SzTx|SzPct|SzPts|FontTx|Font|None|AutoNum|Char|Blip)>)/g,
}

function buildPPrGroup(p: Paragraph, group: 'lnSpc' | 'spcBef' | 'spcAft' | 'bullet'): string {
  switch (group) {
    case 'lnSpc':
      if (p.lineExact != null) return `<a:lnSpc>${spcPtsXml(p.lineExact)}</a:lnSpc>`
      if (p.lineHeight != null) return `<a:lnSpc>${spcPctXml(p.lineHeight)}</a:lnSpc>`
      return ''
    case 'spcBef':
      if (p.spaceBefore != null) return `<a:spcBef>${spcPtsXml(p.spaceBefore)}</a:spcBef>`
      if (p.spaceBeforePct != null) return `<a:spcBef>${spcPctXml(p.spaceBeforePct)}</a:spcBef>`
      return ''
    case 'spcAft':
      if (p.spaceAfter != null) return `<a:spcAft>${spcPtsXml(p.spaceAfter)}</a:spcAft>`
      if (p.spaceAfterPct != null) return `<a:spcAft>${spcPctXml(p.spaceAfterPct)}</a:spcAft>`
      return ''
    case 'bullet': {
      const b = p.bullet
      if (!b) return ''
      if (b.type === 'none') return '<a:buNone/>'
      let s = ''
      if (b.colorNodeXml) s += `<a:buClr>${b.colorNodeXml}</a:buClr>`
      else if (b.color) s += `<a:buClr><a:srgbClr val="${hex6(b.color)}"/></a:buClr>`
      s += bulletSizeXml(b)
      if (b.font) s += `<a:buFont typeface="${escapeXmlAttr(b.font)}"/>`
      s += bulletGlyphXml(b)
      return s
    }
  }
}

export function patchParagraphPPrXml(paraXml: string, p: Paragraph, which: PPrDirty): string {
  const ALIGN_MAP: Record<string, string> = {
    left: 'l',
    center: 'ctr',
    right: 'r',
    justify: 'just',
  }

  let m = /<a:pPr\b([^>]*?)(\/?)>/.exec(paraXml)
  if (!m) {
    paraXml = paraXml.replace(/^<a:p>/, '<a:p><a:pPr></a:pPr>')
    m = /<a:pPr\b([^>]*?)(\/?)>/.exec(paraXml)!
  } else if (m[2] === '/') {
    paraXml =
      paraXml.slice(0, m.index) + `<a:pPr${m[1]}></a:pPr>` + paraXml.slice(m.index + m[0].length)
    m = /<a:pPr\b([^>]*?)(\/?)>/.exec(paraXml)!
  }
  const openEnd = m.index + m[0].length
  const closeAt = paraXml.indexOf('</a:pPr>', openEnd)
  if (closeAt < 0) return paraXml
  let openTag = paraXml.slice(m.index, openEnd)
  let inner = paraXml.slice(openEnd, closeAt)

  const setPPrAttr = (name: string, value: string | undefined) => {
    const re = new RegExp(`\\s${name}="[^"]*"`)
    if (value === undefined) {
      openTag = openTag.replace(re, '')
      return
    }
    if (re.test(openTag)) openTag = openTag.replace(re, ` ${name}="${escapeXmlAttr(value)}"`)
    else openTag = openTag.replace(/^<a:pPr/, `<a:pPr ${name}="${escapeXmlAttr(value)}"`)
  }
  if (which.align) setPPrAttr('algn', p.align ? ALIGN_MAP[p.align] : undefined)
  if (which.rtl) setPPrAttr('rtl', p.rtl != null ? (p.rtl ? '1' : '0') : undefined)
  if (which.level) setPPrAttr('lvl', p.level ? String(p.level) : undefined)
  if (which.indents) {
    setPPrAttr('marL', p.marL != null ? String(clampInt(p.marL, 0, 51206400)) : undefined)
    setPPrAttr(
      'indent',
      p.indent != null ? String(clampInt(p.indent, -51206400, 51206400)) : undefined,
    )
  }

  const groups: Array<'lnSpc' | 'spcBef' | 'spcAft' | 'bullet'> = [
    'lnSpc',
    'spcBef',
    'spcAft',
    'bullet',
  ]
  const kept: Record<string, string> = {}
  for (const g of groups) {
    const re = PPR_CHILD_RE[g]
    re.lastIndex = 0
    kept[g] = (inner.match(re) ?? []).join('')
    inner = inner.replace(re, '')
  }
  const block = groups.map((g) => (which[g] ? buildPPrGroup(p, g) : kept[g])).join('')

  return paraXml.slice(0, m.index) + openTag + block + inner + paraXml.slice(closeAt)
}

function findParagraphSpans(xml: string): Array<{ start: number; end: number }> {
  const spans: Array<{ start: number; end: number }> = []
  const re = /<a:p>/g
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    const close = xml.indexOf('</a:p>', re.lastIndex)
    if (close < 0) break
    const end = close + '</a:p>'.length
    spans.push({ start: m.index, end })
    re.lastIndex = end
  }
  return spans
}

export function patchElementPPr(el: TextElement, xml: string, which: PPrDirty): string | null {
  const paras = el.text?.paragraphs ?? []
  const spans = findParagraphSpans(xml)
  if (spans.length !== paras.length || !spans.length) return null
  let out = ''
  let cursor = 0
  for (let i = 0; i < spans.length; i++) {
    const s = spans[i]!
    out += xml.slice(cursor, s.start)
    out +=
      which.paraIndices && !which.paraIndices.includes(i)
        ? xml.slice(s.start, s.end)
        : patchParagraphPPrXml(xml.slice(s.start, s.end), paras[i]!, which)
    cursor = s.end
  }
  out += xml.slice(cursor)
  return out
}

function isSoftBreakRun(r: TextRun): boolean {
  return r.text === '\n' && !r.field
}

interface Span {
  start: number
  end: number
  kind: 'r' | 'br'
  newlineOnly?: boolean

  raw?: boolean
}

function findRunSpans(xml: string): Span[] {
  const spans: Span[] = []
  const re = /<a:r>|<a:r\s[^>]*>|<a:br\b[^>]*\/>|<a:br\b[^>]*>|<mc:AlternateContent\b[^>]*>/g
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    const start = m.index
    if (m[0].startsWith('<mc:AlternateContent')) {

      const head = xml.slice(re.lastIndex, re.lastIndex + 400)
      if (!/^\s*<mc:Choice\b[^>]*>\s*<a14:m\b/.test(head)) continue
      const close = xml.indexOf('</mc:AlternateContent>', re.lastIndex)
      if (close < 0) break
      const end = close + '</mc:AlternateContent>'.length
      spans.push({ start, end, kind: 'r', raw: true })
      re.lastIndex = end
      continue
    }
    if (m[0].startsWith('<a:br')) {
      if (m[0].endsWith('/>')) {
        spans.push({ start, end: re.lastIndex, kind: 'br' })
      } else {
        const close = xml.indexOf('</a:br>', re.lastIndex)
        if (close < 0) break
        const end = close + '</a:br>'.length
        spans.push({ start, end, kind: 'br' })
        re.lastIndex = end
      }
      continue
    }
    const close = xml.indexOf('</a:r>', re.lastIndex)
    if (close < 0) break
    const end = close + '</a:r>'.length

    const newlineOnly = /<a:t(?:\s[^>]*)?>\r?\n<\/a:t>/.test(xml.slice(start, end))
    spans.push({ start, end, kind: 'r', ...(newlineOnly ? { newlineOnly: true } : {}) })
    re.lastIndex = end
  }
  return spans
}

const MIN_FONT_SIZE_PT = 1
const MAX_FONT_SIZE_PT = 4000
export function szAttr(pt: number): string {
  const safe = Number.isFinite(pt) ? pt : MIN_FONT_SIZE_PT
  return String(Math.round(Math.min(MAX_FONT_SIZE_PT, Math.max(MIN_FONT_SIZE_PT, safe)) * 100))
}

export function clampInt(v: number, min: number, max: number): number {
  return Math.min(max, Math.max(min, Math.round(Number.isFinite(v) ? v : min)))
}

export const COORD_MAX = 27273042316900

export const clampEmu = (v: number): number => clampInt(v, -COORD_MAX, COORD_MAX)
export const clampPosEmu = (v: number): number => clampInt(v, 0, COORD_MAX)
const emuAttr = (v: number) => String(clampEmu(v))
const posEmuAttr = (v: number) => String(clampPosEmu(v))
const angleAttr = (v: number) => String(clampInt(v, -2147483648, 2147483647))
const spcPtsXml = (pt: number) => `<a:spcPts val="${clampInt(pt * 100, 0, 158400)}"/>`
const spcPctXml = (pct: number) => `<a:spcPct val="${clampInt(pct * 1000, 0, 13200000)}"/>`

const literal = (s: string) => s.replace(/\$/g, '$$$$')

function patchRun(runXml: string, run: TextRun): string {
  let out = runXml

  const selfClosingT = /<a:t(\s[^>]*?)?\/>/
  if (run.text && selfClosingT.test(out)) {
    out = out.replace(selfClosingT, (_all, attrs: string | undefined) => {
      return `<a:t${attrs ?? ''}>${escapeXmlText(run.text)}</a:t>`
    })
  }
  out = out.replace(
    /(<a:t(?:\s[^>]*)?>)([\s\S]*?)(<\/a:t>)/,
    (_all, open: string, _text: string, close: string) => {
      return `${open}${escapeXmlText(run.text)}${close}`
    },
  )

  if (!/<a:t/.test(runXml)) return out

  if (run.paraMark && !run.text) return out

  out = patchRunProps(out, run)
  return out
}

function patchRunProps(runXml: string, run: TextRun): string {
  const attrPatch = (rprOpen: string): string => {
    let tag = rprOpen
    tag = setBoolAttr(tag, 'b', run.boldImplicit ? undefined : run.bold)
    tag = setBoolAttr(tag, 'i', run.italicImplicit ? undefined : run.italic)

    const uVal = run.underline
      ? run.underlineImplicit
        ? undefined
        : (run.underlineStyle ?? 'sng')
      : /\su="[^"]*"/.test(tag) || run.underlineExplicitNone
        ? 'none'
        : undefined
    tag = setAttr(tag, 'u', uVal, /\su="[^"]*"/)

    const strikeVal = run.strike
      ? (run.strikeStyle ?? 'sngStrike')
      : /\sstrike="[^"]*"/.test(tag)
        ? 'noStrike'
        : undefined
    tag = setAttr(tag, 'strike', strikeVal, /\sstrike="[^"]*"/)

    const blVal = run.baseline
      ? String(Math.round(run.baseline * 1000))
      : /\sbaseline="[^"]*"/.test(tag)
        ? '0'
        : undefined
    tag = setAttr(tag, 'baseline', blVal, /\sbaseline="[^"]*"/)
    tag = setAttr(
      tag,
      'sz',
      run.fontSize != null && !run.fontSizeImplicit ? szAttr(run.fontSize) : undefined,
      /\ssz="[^"]*"/,
    )
    return tag
  }

  const hasRPr = /<a:rPr\b/.test(runXml)
  if (hasRPr) {

    runXml = runXml.replace(/<a:rPr\b([^>]*?)(\/?)>/, (_all, attrs: string, selfClose: string) => {
      const patched = attrPatch(`<a:rPr${attrs}`)
      return `${patched}${selfClose ? '/>' : '>'}`
    })

    if (run.color && !run.colorFollowsTheme && !run.colorInherited) {
      runXml = patchRunColor(runXml, run.color)
    }

    if (run.fontFamily && !run.latinFont && !run.eaFont && !run.fontImplicit) {
      runXml = patchRunFont(runXml, run.fontFamily)
    }
    runXml = patchRunHlink(runXml, run)

    if (run.redact) {
      runXml = syncRedactExt(runXml, 'a:rPr', run.redact)
    } else if (hasRedactExtIn(runXml)) {
      runXml = syncRedactExt(runXml, 'a:rPr')
    }
  } else {

    const attrs = buildRPrAttrs(run)
    const color = run.colorNodeXml
      ? `<a:solidFill>${run.colorNodeXml}</a:solidFill>`
      : run.color && !run.colorFollowsTheme && !run.colorInherited
        ? `<a:solidFill><a:srgbClr val="${hex6(run.color)}"/></a:solidFill>`
        : ''
    const font =
      run.fontFamily && !run.fontImplicit && !run.latinFont && !run.eaFont
        ? fontSlotsXml(escapeXmlAttr(run.fontFamily))
        : ''
    const inner = color + font + hlinkXml(run)
    const rpr = inner ? `<a:rPr${attrs}>${inner}</a:rPr>` : `<a:rPr${attrs}/>`
    runXml = runXml.replace(/(<a:r(?:\s[^>]*)?>)/, `$1${rpr}`)
  }
  return runXml
}

function hlinkXml(run: TextRun): string {

  if (run.hyperlinkRId === undefined || (!run.hyperlinkRId && !run.hyperlinkAction)) return ''
  return (
    `<a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${escapeXmlAttr(run.hyperlinkRId)}"` +
    (run.hyperlinkAction ? ` action="${escapeXmlAttr(run.hyperlinkAction)}"` : '') +
    (run.hyperlinkTooltip ? ` tooltip="${escapeXmlAttr(run.hyperlinkTooltip)}"` : '') +
    '/>'
  )
}

function ownRPr(runXml: string) {
  const runOpen = /^<[^\s/>]+(?:"[^"]*"|'[^']*'|[^"'>])*?>/.exec(runXml)?.[0]
  const rPr = runOpen
    ? topLevelChildren(runXml, runOpen.length, runXml.length).find((c) => c.name === 'a:rPr')
    : undefined
  if (!rPr) return null
  const el = runXml.slice(rPr.start, rPr.end)
  const selfAttrs = /^<a:rPr\b((?:"[^"]*"|'[^']*'|[^"'>])*?)\/>$/.exec(el)?.[1]
  if (selfAttrs !== undefined) {
    return { ...rPr, attrs: selfAttrs, selfClosing: true, innerStart: rPr.end, innerEnd: rPr.end }
  }
  const open = /^<a:rPr\b(?:"[^"]*"|'[^']*'|[^"'>])*?>/.exec(el)?.[0]
  if (!open) return null
  const innerEnd = rPr.start + el.lastIndexOf('</')
  return { ...rPr, attrs: '', selfClosing: false, innerStart: rPr.start + open.length, innerEnd }
}

function patchRunHlink(runXml: string, run: TextRun): string {
  const existing = /<a:hlinkClick\b[^>]*>/.exec(runXml)?.[0]
  const existingRId = existing
    ? (/\br:id=(?:"([^"]*)"|'([^']*)')/.exec(existing)?.slice(1, 3).find(Boolean) ?? undefined)
    : undefined
  const existingAction = existing
    ? (/\baction=(?:"([^"]*)"|'([^']*)')/.exec(existing)?.slice(1, 3).find(Boolean) ?? undefined)
    : undefined
  if (existingRId === run.hyperlinkRId && existingAction === run.hyperlinkAction) return runXml

  runXml = runXml.replace(
    /<a:hlinkClick\b[^>]*\/>|<a:hlinkClick\b[^>]*>[\s\S]*?<\/a:hlinkClick>/,
    '',
  )
  const hlink = hlinkXml(run)
  if (!hlink) return runXml
  const rPr = ownRPr(runXml)
  if (!rPr) return runXml
  if (rPr.selfClosing) {
    return (
      runXml.slice(0, rPr.start) + `<a:rPr${rPr.attrs}>${hlink}</a:rPr>` + runXml.slice(rPr.end)
    )
  }

  const at =
    topLevelChildren(runXml, rPr.innerStart, rPr.innerEnd).find(
      (c) => c.name === 'a:rtl' || c.name === 'a:extLst',
    )?.start ?? rPr.innerEnd
  return runXml.slice(0, at) + hlink + runXml.slice(at)
}

function fontSlotsXml(esc: string): string {
  return `<a:latin typeface="${esc}"/><a:ea typeface="${esc}"/><a:cs typeface="${esc}"/>`
}

const FONT_SLOTS = ['a:latin', 'a:ea', 'a:cs']
const IS_FONT_SLOT = new Set(FONT_SLOTS)

const AFTER_FONT_SLOTS = new Set(['a:sym', 'a:hlinkClick', 'a:hlinkMouseOver', 'a:rtl', 'a:extLst'])

function setTypeface(el: string, esc: string): string {
  const tag = /^<[^\s/>]+(?:"[^"]*"|'[^']*'|[^"'>])*>/.exec(el)?.[0]
  if (!tag) return el

  const name = /^<[^\s/>]+/.exec(tag)![0]
  const close = tag.endsWith('/>') ? '/>' : '>'
  let had = false
  const attrs = tag
    .slice(name.length, tag.length - close.length)
    .replace(/\s([^\s=/>]+)\s*=\s*("[^"]*"|'[^']*')/g, (whole, attr: string) => {
      if (attr !== 'typeface') return whole
      had = true
      return ` typeface="${esc}"`
    })

  return name + (had ? attrs : `${attrs} typeface="${esc}"`) + close + el.slice(tag.length)
}

const RPR_KNOWN_CHILDREN = new Set([
  'a:ln',
  'a:noFill',
  'a:solidFill',
  'a:gradFill',
  'a:blipFill',
  'a:pattFill',
  'a:grpFill',
  'a:effectLst',
  'a:effectDag',
  'a:highlight',
  'a:uLnTx',
  'a:uLn',
  'a:uFillTx',
  'a:uFill',
  'a:latin',
  'a:ea',
  'a:cs',
  'a:sym',
  'a:hlinkClick',
  'a:hlinkMouseOver',
  'a:rtl',
  'a:extLst',
])

function patchRunFontUnscannable(runXml: string, escaped: string): string {
  const esc = literal(escaped)
  if (/<a:latin\b/.test(runXml)) {
    runXml = runXml.replace(/(<a:latin\b[^>]*?\btypeface=")[^"]*(")/, `$1${esc}$2`)
    if (/<a:ea\b/.test(runXml)) {
      runXml = runXml.replace(/(<a:ea\b[^>]*?\btypeface=")[^"]*(")/, `$1${esc}$2`)
    } else {
      runXml = runXml.replace(
        /(<a:latin\b[^>]*\/>|<a:latin\b[^>]*>[\s\S]*?<\/a:latin>)/,
        `$1<a:ea typeface="${esc}"/>`,
      )
    }
    return runXml
  }
  const fonts = `<a:latin typeface="${esc}"/><a:ea typeface="${esc}"/>`
  if (/<a:rPr\b[^>]*\/>/.test(runXml)) {
    return runXml.replace(/<a:rPr\b([^>]*?)\/>/, `<a:rPr$1>${fonts}</a:rPr>`)
  }
  return runXml.replace(/<\/a:rPr>/, `${fonts}</a:rPr>`)
}

function patchRunFont(runXml: string, family: string): string {
  const esc = escapeXmlAttr(family)

  if (/<!--|<!\[CDATA\[|<\?/.test(runXml)) return patchRunFontUnscannable(runXml, esc)

  for (const [, name] of runXml.matchAll(/<\/?([^\s/>!?][^\s/>]*)/g)) {
    if (!/^[a-zA-Z][\w:]*$/.test(name!)) return patchRunFontUnscannable(runXml, esc)
  }

  const runOpen = /^<[^\s/>]+(?:"[^"]*"|'[^']*'|[^"'>])*?>/.exec(runXml)?.[0]
  if (!runOpen) return patchRunFontUnscannable(runXml, esc)
  const rPr = topLevelChildren(runXml, runOpen.length, runXml.length).find(
    (c) => c.name === 'a:rPr',
  )

  if (!rPr) return patchRunFontUnscannable(runXml, esc)
  const el = runXml.slice(rPr.start, rPr.end)

  const selfAttrs = /^<a:rPr\b((?:"[^"]*"|'[^']*'|[^"'>])*?)\/>$/.exec(el)?.[1]
  if (selfAttrs !== undefined) {
    return (
      runXml.slice(0, rPr.start) +
      `<a:rPr${selfAttrs}>${fontSlotsXml(esc)}</a:rPr>` +
      runXml.slice(rPr.end)
    )
  }
  const rPrOpen = /^<a:rPr\b(?:"[^"]*"|'[^']*'|[^"'>])*?>/.exec(el)?.[0]
  if (!rPrOpen) return patchRunFontUnscannable(runXml, esc)
  const innerStart = rPr.start + rPrOpen.length

  const innerEnd = rPr.start + el.lastIndexOf('</')
  if (innerEnd <= innerStart) return patchRunFontUnscannable(runXml, esc)
  const children = topLevelChildren(runXml, innerStart, innerEnd)

  if (children.some((c) => !RPR_KNOWN_CHILDREN.has(c.name))) {
    return patchRunFontUnscannable(runXml, esc)
  }
  const slots = children.filter((c) => IS_FONT_SLOT.has(c.name))

  if (new Set(slots.map((c) => c.name)).size !== slots.length) {
    return patchRunFontUnscannable(runXml, esc)
  }

  const block = FONT_SLOTS.map((tag) => {
    const found = slots.find((s) => s.name === tag)
    if (!found) return `<${tag} typeface="${esc}"/>`
    return setTypeface(runXml.slice(found.start, found.end), esc)
  }).join('')

  const at = slots.length
    ? slots[0]!.start
    : (children.find((c) => AFTER_FONT_SLOTS.has(c.name))?.start ?? innerEnd)
  let out = runXml
  for (const c of [...slots].reverse()) out = out.slice(0, c.start) + out.slice(c.end)
  return out.slice(0, at) + block + out.slice(at)
}

function patchRunColor(runXml: string, color: string): string {
  const hex = hex6(color)
  const fill = `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`
  const rPr = ownRPr(runXml)
  if (!rPr) return runXml
  if (rPr.selfClosing) {
    return runXml.slice(0, rPr.start) + `<a:rPr${rPr.attrs}>${fill}</a:rPr>` + runXml.slice(rPr.end)
  }
  const { innerStart } = rPr
  const children = topLevelChildren(runXml, innerStart, rPr.innerEnd)

  const existing = children.find((c) => FILL_TAGS.has(c.name))
  if (existing) {
    const existingXml = runXml.slice(existing.start, existing.end)

    const patched = /^<a:solidFill>\s*<a:srgbClr\b/.test(existingXml)
      ? existingXml.replace(/(<a:srgbClr\b[^>]*?\bval=")[^"]*(")/, `$1${hex}$2`)
      : fill
    return runXml.slice(0, existing.start) + patched + runXml.slice(existing.end)
  }
  const at = children.find((c) => c.name === 'a:ln')?.end ?? innerStart
  return runXml.slice(0, at) + fill + runXml.slice(at)
}

function buildRPrAttrs(run: TextRun): string {

  let s = ''

  if (run.lang != null) s += ` lang="${escapeXmlAttr(run.lang)}"`
  if (run.altLang != null) s += ` altLang="${escapeXmlAttr(run.altLang)}"`
  if (run.fontSize != null && !run.fontSizeImplicit) s += ` sz="${szAttr(run.fontSize)}"`
  if (run.bold != null && !run.boldImplicit) s += ` b="${run.bold ? '1' : '0'}"`
  if (run.italic != null && !run.italicImplicit) s += ` i="${run.italic ? '1' : '0'}"`
  if (run.underline && !run.underlineImplicit)
    s += ` u="${escapeXmlAttr(run.underlineStyle ?? 'sng')}"`
  else if (run.underlineExplicitNone) s += ' u="none"'
  if (run.strike) s += ` strike="${escapeXmlAttr(run.strikeStyle ?? 'sngStrike')}"`
  else if (run.strikeExplicitNone) s += ' strike="noStrike"'
  if (run.kern != null) s += ` kern="${Math.round(run.kern * 100)}"`
  if (run.capExplicit) s += ` cap="${escapeXmlAttr(run.capExplicit)}"`
  if (run.letterSpacing != null) s += ` spc="${Math.round(run.letterSpacing * 100)}"`
  if (run.baseline != null) s += ` baseline="${Math.round(run.baseline * 1000)}"`
  return s
}

function setBoolAttr(tag: string, name: string, val: boolean | undefined): string {
  if (val === undefined) return tag
  return setAttr(tag, name, val ? '1' : '0', new RegExp(`\\s${name}="[^"]*"`))
}

function setAttr(tag: string, name: string, value: string | undefined, existingRe: RegExp): string {
  if (value === undefined) return tag
  if (existingRe.test(tag)) {
    return tag.replace(existingRe, ` ${name}="${escapeXmlAttr(value)}"`)
  }

  return tag.replace(/^<a:rPr/, `<a:rPr ${name}="${escapeXmlAttr(value)}"`)
}

export function isConnectorXml(xml: string): boolean {
  return /^\s*<p:cxnSp[\s/>]/.test(xml)
}

function injectTxBody(body: TextBody, originalXml: string, paras: string): string {
  if (isConnectorXml(originalXml)) return originalXml
  const anchor =
    body.anchor === 'middle' ? ' anchor="ctr"' : body.anchor === 'bottom' ? ' anchor="b"' : ''
  const txBody = `<p:txBody><a:bodyPr${anchor}/><a:lstStyle/>${paras}</p:txBody>`

  for (const re of [/<\/p:style>/, /<\/p:spPr>/, /<p:spPr\b[^>]*\/>/]) {
    const at = re.exec(originalXml)
    if (!at) continue
    const end = at.index + at[0].length
    return originalXml.slice(0, end) + txBody + originalXml.slice(end)
  }

  const close = originalXml.lastIndexOf('</p:sp>')
  return close < 0 ? originalXml : originalXml.slice(0, close) + txBody + originalXml.slice(close)
}

export function rebuildTxBody(el: TextElement, originalXml: string): string {
  const body = el.text!

  const paras = body.paragraphs.map((p) => generateParagraphXml(p)).join('') || '<a:p/>'

  const txOpen = /<p:txBody\b[^>]*>/.exec(originalXml)
  if (!txOpen) return injectTxBody(body, originalXml, paras)
  const txStart = txOpen.index
  const txContentStart = txStart + txOpen[0].length
  const txEnd = originalXml.lastIndexOf('</p:txBody>')
  const inner = originalXml.slice(txContentStart, txEnd)

  const bodyPr =
    /<a:bodyPr\b(?:[^>]*?)(?:\/>|>[\s\S]*?<\/a:bodyPr>)/.exec(inner)?.[0] ?? '<a:bodyPr/>'
  const lstStyle = /<a:lstStyle\b(?:[^>]*?)(?:\/>|>[\s\S]*?<\/a:lstStyle>)/.exec(inner)?.[0] ?? ''

  return originalXml.slice(0, txContentStart) + bodyPr + lstStyle + paras + originalXml.slice(txEnd)
}

export function generateParagraphXml(p: Paragraph): string {
  const alignMap: Record<string, string> = { left: 'l', center: 'ctr', right: 'r', justify: 'just' }
  const ex = p.pPrExplicit
  const want = (k: keyof NonNullable<Paragraph['pPrExplicit']>) => !ex || !!ex[k]

  const pPrAttrs: string[] = []
  if (p.marL != null && want('marL')) pPrAttrs.push(`marL="${clampInt(p.marL, 0, 51206400)}"`)
  if (p.marR != null && want('marR')) pPrAttrs.push(`marR="${Math.round(p.marR)}"`)
  if (p.defTabSz != null && want('defTabSz')) pPrAttrs.push(`defTabSz="${Math.round(p.defTabSz)}"`)
  if (p.indent != null && want('indent'))
    pPrAttrs.push(`indent="${clampInt(p.indent, -51206400, 51206400)}"`)
  if (p.align && want('align')) pPrAttrs.push(`algn="${alignMap[p.align]}"`)
  if (p.rtl != null) pPrAttrs.push(`rtl="${p.rtl ? 1 : 0}"`)
  if (p.eaLnBrk != null && want('eaLnBrk')) pPrAttrs.push(`eaLnBrk="${p.eaLnBrk ? 1 : 0}"`)
  if (p.latinLnBrk != null && want('latinLnBrk'))
    pPrAttrs.push(`latinLnBrk="${p.latinLnBrk ? 1 : 0}"`)
  if (p.hangingPunct != null && want('hangingPunct'))
    pPrAttrs.push(`hangingPunct="${p.hangingPunct ? 1 : 0}"`)
  if (p.level) pPrAttrs.push(`lvl="${p.level}"`)

  let kids = ''
  if (want('lnSpc')) {
    if (p.lineExact != null) kids += `<a:lnSpc>${spcPtsXml(p.lineExact)}</a:lnSpc>`
    else if (p.lineHeight != null) kids += `<a:lnSpc>${spcPctXml(p.lineHeight)}</a:lnSpc>`
  }
  if (want('spcBef')) {
    if (p.spaceBefore != null) kids += `<a:spcBef>${spcPtsXml(p.spaceBefore)}</a:spcBef>`
    else if (p.spaceBeforePct != null) kids += `<a:spcBef>${spcPctXml(p.spaceBeforePct)}</a:spcBef>`
  }
  if (want('spcAft')) {
    if (p.spaceAfter != null) kids += `<a:spcAft>${spcPtsXml(p.spaceAfter)}</a:spcAft>`
    else if (p.spaceAfterPct != null) kids += `<a:spcAft>${spcPctXml(p.spaceAfterPct)}</a:spcAft>`
  }
  if (p.bullet && want('bullet')) {
    const b = p.bullet
    if (b.type === 'none') kids += '<a:buNone/>'
    else {
      if (b.colorNodeXml) kids += `<a:buClr>${b.colorNodeXml}</a:buClr>`
      else if (b.color) kids += `<a:buClr><a:srgbClr val="${hex6(b.color)}"/></a:buClr>`
      kids += bulletSizeXml(b)
      if (b.font) kids += `<a:buFont typeface="${escapeXmlAttr(b.font)}"/>`
      kids += bulletGlyphXml(b)
    }
  }
  if (p.tabStops?.length && want('tabLst')) {
    kids += `<a:tabLst>${p.tabStops
      .map(
        (t) =>
          `<a:tab pos="${Math.round(t.pos)}"${t.algn ? ` algn="${escapeXmlAttr(t.algn)}"` : ''}/>`,
      )
      .join('')}</a:tabLst>`
  }

  if (p.defRPr) kids += defRPrXml(p.defRPr)

  const attrStr = pPrAttrs.length ? ` ${pPrAttrs.join(' ')}` : ''
  const pPr = kids
    ? `<a:pPr${attrStr}>${kids}</a:pPr>`
    : pPrAttrs.length
      ? `<a:pPr${attrStr}/>`
      : ''
  const runs = p.runs.map((r) => generateRunXml(r)).join('')
  return `<a:p>${pPr}${runs}</a:p>`
}

function defRPrXml(d: ParagraphDefaultRunProps): string {
  let attrs = ''
  if (d.fontSize != null) attrs += ` sz="${szAttr(d.fontSize)}"`
  if (d.bold != null) attrs += ` b="${d.bold ? 1 : 0}"`
  if (d.italic != null) attrs += ` i="${d.italic ? 1 : 0}"`
  if (d.cap) attrs += ` cap="${escapeXmlAttr(d.cap)}"`
  let inner = ''
  if (d.colorNodeXml) inner += `<a:solidFill>${d.colorNodeXml}</a:solidFill>`
  else if (d.color) inner += `<a:solidFill><a:srgbClr val="${hex6(d.color)}"/></a:solidFill>`
  if (d.latinFont) inner += `<a:latin typeface="${escapeXmlAttr(d.latinFont)}"/>`
  if (d.eaFont) inner += `<a:ea typeface="${escapeXmlAttr(d.eaFont)}"/>`
  if (d.csFont) inner += `<a:cs typeface="${escapeXmlAttr(d.csFont)}"/>`
  if (!attrs && !inner) return ''
  return inner ? `<a:defRPr${attrs}>${inner}</a:defRPr>` : `<a:defRPr${attrs}/>`
}

function generateRunXml(r: TextRun): string {
  if (r.rawXml) return r.rawXml

  if (isSoftBreakRun(r)) return '<a:br/>'
  if (r.text.includes('\n') && !r.field) {
    return r.text
      .split('\n')
      .map((part) => (part ? generateRunXml({ ...r, text: part }) : ''))
      .join('<a:br/>')
  }
  const attrs = buildRPrAttrs(r)

  const ln = r.outline
    ? `<a:ln w="${Math.round(r.outline.widthEmu)}"><a:solidFill><a:srgbClr val="${hex6(r.outline.color)}"/></a:solidFill></a:ln>`
    : ''

  const color = r.colorNodeXml
    ? `<a:solidFill>${r.colorNodeXml}</a:solidFill>`
    : r.color && !r.colorInherited
      ? `<a:solidFill><a:srgbClr val="${hex6(r.color)}"/></a:solidFill>`
      : ''

  const highlight = r.highlight
    ? `<a:highlight><a:srgbClr val="${hex6(r.highlight)}"/></a:highlight>`
    : ''

  const font =
    r.latinFont || r.eaFont || r.csFont
      ? (r.latinFont ? `<a:latin typeface="${escapeXmlAttr(r.latinFont)}"/>` : '') +
        (r.eaFont ? `<a:ea typeface="${escapeXmlAttr(r.eaFont)}"/>` : '') +
        (r.csFont ? `<a:cs typeface="${escapeXmlAttr(r.csFont)}"/>` : '')
      : r.fontFamily && !r.fontImplicit
        ? fontSlotsXml(escapeXmlAttr(r.fontFamily))
        : ''

  const hlink = hlinkXml(r)

  const redact = r.redact ? redactExtXml(r.redact) : ''
  const rprInner = ln + color + highlight + font + hlink
  const rPr = redact
    ? `<a:rPr${attrs}>${rprInner}<a:extLst>${redact}</a:extLst></a:rPr>`
    : rprInner
      ? `<a:rPr${attrs}>${rprInner}</a:rPr>`
      : attrs
        ? `<a:rPr${attrs}/>`
        : '<a:rPr/>'

  if (r.field) {
    return (
      `<a:fld id="{${fieldGuid()}}" type="${escapeXmlAttr(r.field)}">` +
      `${rPr}<a:t>${escapeXmlText(r.text)}</a:t></a:fld>`
    )
  }
  return `<a:r>${rPr}<a:t>${escapeXmlText(r.text)}</a:t></a:r>`
}

function fieldGuid(): string {
  const hex = () =>
    Math.floor(Math.random() * 0x10000)
      .toString(16)
      .toUpperCase()
      .padStart(4, '0')
  return `${hex()}${hex()}-${hex()}-${hex()}-${hex()}-${hex()}${hex()}${hex()}`
}

function hex6(color: string): string {
  let c = color.replace(/^#/, '').toUpperCase()
  if (c.length === 3 || c.length === 4) c = [...c.slice(0, 3)].map((ch) => ch + ch).join('')
  if (c.length >= 6) c = c.slice(0, 6)

  return /^[0-9A-F]{6}$/.test(c) ? c : '000000'
}

function alphaXml(color: string): string {
  const c = color.replace(/^#/, '')
  if (c.length < 8) return ''
  const a = parseInt(c.slice(6, 8), 16)
  if (!Number.isFinite(a) || a >= 255) return ''
  return `<a:alpha val="${Math.round((a / 255) * 100000)}"/>`
}

function srgbClrXml(color: string): string {
  const alpha = alphaXml(color)
  return alpha
    ? `<a:srgbClr val="${hex6(color)}">${alpha}</a:srgbClr>`
    : `<a:srgbClr val="${hex6(color)}"/>`
}

const FILL_TAGS = new Set([
  'a:noFill',
  'a:solidFill',
  'a:gradFill',
  'a:blipFill',
  'a:pattFill',
  'a:grpFill',
])

export interface AlternateContentBranch {

  start: number
  end: number
  tag: string
  fallback: boolean
}

export function alternateContentBranches(xml: string): AlternateContentBranch[] | null {
  const open = /^<mc:AlternateContent\b(?:"[^"]*"|'[^']*'|[^"'>])*>/.exec(xml)
  if (!open) return null
  const end = xml.lastIndexOf('</mc:AlternateContent>')
  if (end < 0) return null
  const out: AlternateContentBranch[] = []
  for (const w of topLevelChildren(xml, open[0].length, end)) {
    if (w.name !== 'mc:Choice' && w.name !== 'mc:Fallback') continue
    const wOpen = /^<[^\s/>]+(?:"[^"]*"|'[^']*'|[^"'>])*?>/.exec(xml.slice(w.start, w.end))?.[0]
    if (!wOpen || wOpen.endsWith('/>')) continue
    const close = xml.lastIndexOf('</', w.end)
    const root = topLevelChildren(xml, w.start + wOpen.length, close)[0]
    if (root) out.push({ ...root, tag: root.name, fallback: w.name === 'mc:Fallback' })
  }
  return out.length ? out : null
}

export function topLevelChildren(
  xml: string,
  from: number,
  to: number,
): Array<{ name: string; start: number; end: number }> {
  const out: Array<{ name: string; start: number; end: number }> = []
  const re = /<(\/?)([a-zA-Z][\w:]*)((?:"[^"]*"|'[^']*'|[^"'>])*?)(\/?)>/g
  re.lastIndex = from
  let depth = 0
  let curStart = -1
  let curName = ''
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null && m.index < to) {
    const closing = m[1] === '/'
    const selfClose = m[4] === '/'
    if (!closing && !selfClose) {
      if (depth === 0) {
        curStart = m.index
        curName = m[2]!
      }
      depth++
    } else if (closing) {
      depth--
      if (depth === 0) out.push({ name: curName, start: curStart, end: re.lastIndex })
    } else if (selfClose && depth === 0) {
      out.push({ name: m[2]!, start: m.index, end: re.lastIndex })
    }
  }
  return out
}

function expandEmptySpPr(xml: string): string {
  return xml.replace(
    /<p:spPr(\s[^>]*?)?\/>/,
    (_all, attrs: string | undefined) => `<p:spPr${attrs ?? ''}></p:spPr>`,
  )
}

export interface GradientFillPatch {
  stops: Array<{ pos: number; color: string }>

  angle?: number

  radial?: boolean

  path?: 'circle' | 'rect' | 'shape'

  fillTo?: { l: number; t: number; r: number; b: number }
}

export type FillPatch = 'none' | string | GradientFillPatch | { rawFillXml: string }

function gsLstXml(stops: GradientFillPatch['stops']): string {

  return `<a:gsLst>${stops
    .map(
      (s) =>
        `<a:gs pos="${Math.round(Math.max(0, Math.min(1, s.pos)) * 100000)}">${srgbClrXml(s.color)}</a:gs>`,
    )
    .join('')}</a:gsLst>`
}

function gradPathXml(
  kind: 'circle' | 'rect' | 'shape',
  fillTo?: { l: number; t: number; r: number; b: number },
): string {
  const pct = (v: number) => Math.round(v * 100000)
  const ftr = fillTo ?? { l: 0.5, t: 0.5, r: 0.5, b: 0.5 }
  return `<a:path path="${kind}"><a:fillToRect l="${pct(ftr.l)}" t="${pct(ftr.t)}" r="${pct(ftr.r)}" b="${pct(ftr.b)}"/></a:path>`
}

function gradPathKind(patch: GradientFillPatch): 'circle' | 'rect' | 'shape' | undefined {
  return patch.path ?? (patch.radial ? 'circle' : undefined)
}

function buildFillXml(fill: FillPatch): string {
  if (typeof fill === 'object' && 'rawFillXml' in fill) return fill.rawFillXml
  if (typeof fill === 'object') {
    const kind = gradPathKind(fill)
    return `<a:gradFill rotWithShape="1">${gsLstXml(fill.stops)}${
      kind
        ? gradPathXml(kind, fill.fillTo)
        : `<a:lin ang="${Math.round(fill.angle ?? 0)}" scaled="1"/>`
    }</a:gradFill>`
  }
  if (fill === 'none') return '<a:noFill/>'
  return `<a:solidFill>${srgbClrXml(fill)}</a:solidFill>`
}

function patchFillNodeXml(existingXml: string, existingName: string, fill: FillPatch): string {
  if (typeof fill === 'string' && fill !== 'none' && existingName === 'a:solidFill') {

    if (fill.replace(/^#/, '').length >= 8) return `<a:solidFill>${srgbClrXml(fill)}</a:solidFill>`
    const alpha = /<a:alpha\s[^>]*\/>/.exec(existingXml)?.[0]
    return alpha
      ? `<a:solidFill><a:srgbClr val="${hex6(fill)}">${alpha}</a:srgbClr></a:solidFill>`
      : `<a:solidFill><a:srgbClr val="${hex6(fill)}"/></a:solidFill>`
  }
  if (typeof fill === 'object' && !('rawFillXml' in fill) && existingName === 'a:gradFill') {
    return patchGradFillXml(existingXml, fill)
  }
  return buildFillXml(fill)
}

function patchGradFillXml(gradXml: string, patch: GradientFillPatch): string {
  const open = /^<a:gradFill((?:"[^"]*"|'[^']*'|[^"'>])*?)(\/?)>/.exec(gradXml)
  if (!open || open[2] === '/') return buildFillXml(patch)
  const innerStart = open[0].length
  const innerEnd = gradXml.lastIndexOf('</a:gradFill>')
  if (innerEnd < 0) return buildFillXml(patch)
  const children = topLevelChildren(gradXml, innerStart, innerEnd)

  const parts: string[] = []
  let gsIdx = -1
  let hasShade = false
  for (const c of children) {
    const seg = gradXml.slice(c.start, c.end)
    if (c.name === 'a:gsLst') {
      gsIdx = parts.length
      parts.push(gsLstXml(patch.stops))
    } else if (c.name === 'a:lin' || c.name === 'a:path') {
      const kind = gradPathKind(patch)
      if (kind) {
        if (c.name === 'a:path') {
          const existingKind = /path="([^"]*)"/.exec(seg)?.[1]

          const keep = patch.path ? existingKind === patch.path && !patch.fillTo : !patch.fillTo
          parts.push(keep ? seg : gradPathXml(patch.path ?? kind, patch.fillTo))
          hasShade = true
        }
      } else if (c.name === 'a:lin') {
        const scaled = /\sscaled="([^"]*)"/.exec(seg)?.[1] ?? '1'
        parts.push(`<a:lin ang="${Math.round(patch.angle ?? 0)}" scaled="${scaled}"/>`)
        hasShade = true
      }
    } else {
      parts.push(seg)
    }
  }
  if (gsIdx < 0) return buildFillXml(patch)
  if (!hasShade) {
    const kind = gradPathKind(patch)
    const shade = kind
      ? gradPathXml(kind, patch.fillTo)
      : `<a:lin ang="${Math.round(patch.angle ?? 0)}" scaled="1"/>`
    parts.splice(gsIdx + 1, 0, shade)
  }
  return `<a:gradFill${open[1] ?? ''}>${parts.join('')}</a:gradFill>`
}

export function patchElementFill(originalXml: string, fill: FillPatch): string {
  originalXml = expandEmptySpPr(originalXml)
  const spPrOpen = /<p:spPr(\s[^>]*)?>/.exec(originalXml)
  if (!spPrOpen) return originalXml
  const innerStart = spPrOpen.index + spPrOpen[0].length
  const spPrClose = originalXml.indexOf('</p:spPr>', innerStart)
  if (spPrClose < 0) return originalXml

  const children = topLevelChildren(originalXml, innerStart, spPrClose)
  const existing = children.find((c) => FILL_TAGS.has(c.name))
  if (existing) {
    const fillXml = patchFillNodeXml(
      originalXml.slice(existing.start, existing.end),
      existing.name,
      fill,
    )
    return originalXml.slice(0, existing.start) + fillXml + originalXml.slice(existing.end)
  }
  const fillXml = buildFillXml(fill)

  const anchor =
    children.find((c) => c.name === 'a:prstGeom' || c.name === 'a:custGeom') ??
    children.find((c) => c.name === 'a:xfrm')
  const at = anchor ? anchor.end : innerStart
  return originalXml.slice(0, at) + fillXml + originalXml.slice(at)
}

export interface StrokePatch {
  color: string
  widthEmu: number

  dash?: string

  cap?: 'flat' | 'rnd' | 'sq'

  compound?: 'sng' | 'dbl' | 'thickThin' | 'thinThick' | 'tri'

  join?: 'round' | 'bevel' | 'miter'

  gradient?: { stops: Array<{ pos: number; color: string }>; angle: number }
}

const JOIN_XML: Record<NonNullable<StrokePatch['join']>, string> = {
  round: '<a:round/>',
  bevel: '<a:bevel/>',

  miter: '<a:miter lim="800000"/>',
}

function strokeFillXml(stroke: StrokePatch | null): string {
  if (!stroke) return '<a:noFill/>'
  if (stroke.gradient)
    return buildFillXml({ stops: stroke.gradient.stops, angle: stroke.gradient.angle })
  return `<a:solidFill>${srgbClrXml(stroke.color)}</a:solidFill>`
}

function setLnAttr(attrs: string, name: string, value: string | null): string {
  const re = new RegExp(`\\s${name}="[^"]*"`)
  if (value === null) return attrs.replace(re, '')
  const decl = `${name}="${value}"`
  return re.test(attrs) ? attrs.replace(re, ` ${decl}`) : ` ${decl}${attrs}`
}

function patchLnXml(lnXml: string, stroke: StrokePatch | null): string {
  const open = /^<a:ln((?:"[^"]*"|'[^']*'|[^"'>])*?)(\/?)>/.exec(lnXml)
  if (!open) return lnXml
  let attrs = open[1] ?? ''
  if (stroke) {
    attrs = setLnAttr(attrs, 'w', String(clampInt(stroke.widthEmu, 0, 20116800)))
    if (stroke.cap !== undefined) attrs = setLnAttr(attrs, 'cap', stroke.cap)
    if (stroke.compound !== undefined)
      attrs = setLnAttr(attrs, 'cmpd', stroke.compound === 'sng' ? null : stroke.compound)
  }
  const fillXml = strokeFillXml(stroke)
  const dashXml =
    stroke?.dash && stroke.dash !== 'solid'
      ? `<a:prstDash val="${escapeXmlAttr(stroke.dash)}"/>`
      : ''
  const joinXml = stroke?.join ? JOIN_XML[stroke.join] : ''
  if (open[2] === '/') return `<a:ln${attrs}>${fillXml}${dashXml}${joinXml}</a:ln>`
  const innerStart = open[0].length
  const innerEnd = lnXml.lastIndexOf('</a:ln>')
  if (innerEnd < 0) return lnXml
  const children = topLevelChildren(lnXml, innerStart, innerEnd)
  const fill = children.find((c) => FILL_TAGS.has(c.name))

  let inner = fill
    ? lnXml.slice(innerStart, fill.start) + fillXml + lnXml.slice(fill.end, innerEnd)
    : fillXml + lnXml.slice(innerStart, innerEnd)
  if (stroke && stroke.dash !== undefined) {
    inner = inner.replace(/<a:prstDash\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/a:prstDash>)/, '')
    if (dashXml) {

      const fillEnd = inner.indexOf(fillXml) + fillXml.length
      inner = inner.slice(0, fillEnd) + dashXml + inner.slice(fillEnd)
    }
  }
  if (stroke && stroke.join !== undefined) {
    inner = inner.replace(
      /<a:(?:round|bevel|miter)\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/a:(?:round|bevel|miter)>)/,
      '',
    )

    const dashEl = /<a:prstDash\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/a:prstDash>)/.exec(inner)
    const at = dashEl ? dashEl.index + dashEl[0].length : inner.indexOf(fillXml) + fillXml.length
    inner = inner.slice(0, at) + joinXml + inner.slice(at)
  }
  return `<a:ln${attrs}>${inner}</a:ln>`
}

export function patchElementStroke(originalXml: string, stroke: StrokePatch | null): string {
  originalXml = expandEmptySpPr(originalXml)
  const spPrOpen = /<p:spPr(\s[^>]*)?>/.exec(originalXml)
  if (!spPrOpen) return originalXml
  const innerStart = spPrOpen.index + spPrOpen[0].length
  const spPrClose = originalXml.indexOf('</p:spPr>', innerStart)
  if (spPrClose < 0) return originalXml

  const children = topLevelChildren(originalXml, innerStart, spPrClose)
  const existing = children.find((c) => c.name === 'a:ln')
  if (existing) {
    const patched = patchLnXml(originalXml.slice(existing.start, existing.end), stroke)
    return originalXml.slice(0, existing.start) + patched + originalXml.slice(existing.end)
  }

  const lnXml = stroke
    ? `<a:ln w="${clampInt(stroke.widthEmu, 0, 20116800)}"${stroke.cap ? ` cap="${stroke.cap}"` : ''}${
        stroke.compound && stroke.compound !== 'sng' ? ` cmpd="${stroke.compound}"` : ''
      }>${strokeFillXml(stroke)}${
        stroke.dash && stroke.dash !== 'solid'
          ? `<a:prstDash val="${escapeXmlAttr(stroke.dash)}"/>`
          : ''
      }${stroke.join ? JOIN_XML[stroke.join] : ''}</a:ln>`
    : '<a:ln><a:noFill/></a:ln>'

  const anchor =
    children.find((c) => FILL_TAGS.has(c.name)) ??
    children.find((c) => c.name === 'a:prstGeom' || c.name === 'a:custGeom') ??
    children.find((c) => c.name === 'a:xfrm')

  const at = anchor ? anchor.end : innerStart
  return originalXml.slice(0, at) + lnXml + originalXml.slice(at)
}

export function patchPictureSrcRect(
  originalXml: string,
  srcRect: { l: number; t: number; r: number; b: number } | null,
): string {

  const blipFillOpen = /<p:blipFill(\s[^>]*)?>/.exec(originalXml)
  if (!blipFillOpen) return originalXml
  const innerStart = blipFillOpen.index + blipFillOpen[0].length
  const blipFillClose = originalXml.indexOf('</p:blipFill>', innerStart)
  if (blipFillClose < 0) return originalXml

  const existing = /<a:srcRect[^/]*\/>|<a:srcRect[^>]*>[\s\S]*?<\/a:srcRect>/.exec(
    originalXml.slice(blipFillOpen.index, blipFillClose + '</p:blipFill>'.length),
  )
  let xmlInner = originalXml
  if (existing) {
    const absStart = blipFillOpen.index + existing.index
    xmlInner = originalXml.slice(0, absStart) + originalXml.slice(absStart + existing[0].length)
  }

  if (!srcRect) return xmlInner

  const to5 = (v: number) => Math.round(Math.max(0, Math.min(1, v)) * 100000)
  const l = to5(srcRect.l)
  const t = to5(srcRect.t)
  const r = to5(srcRect.r)
  const b = to5(srcRect.b)
  const attrs =
    (l ? ` l="${l}"` : '') +
    (t ? ` t="${t}"` : '') +
    (r ? ` r="${r}"` : '') +
    (b ? ` b="${b}"` : '')
  const srcRectXml = `<a:srcRect${attrs}/>`

  const blipFillOpenNew = /<p:blipFill(\s[^>]*)?>/.exec(xmlInner)
  if (!blipFillOpenNew) return xmlInner
  const innerStartNew = blipFillOpenNew.index + blipFillOpenNew[0].length
  const blipFillCloseNew = xmlInner.indexOf('</p:blipFill>', innerStartNew)
  if (blipFillCloseNew < 0) return xmlInner

  const children = topLevelChildren(xmlInner, innerStartNew, blipFillCloseNew)
  const blipChild = children.find((c) => c.name === 'a:blip')
  const insertAt = blipChild ? blipChild.end : innerStartNew
  return xmlInner.slice(0, insertAt) + srcRectXml + xmlInner.slice(insertAt)
}

export interface BackgroundImagePatch {
  imageRid: string

  tile?: boolean
}

export type BackgroundFillPatch = string | GradientFillPatch | BackgroundImagePatch

export function patchSlideBackgroundXml(bodyPrefix: string, fill: BackgroundFillPatch): string {
  const fillXml =
    typeof fill === 'object' && 'imageRid' in fill
      ? `<a:blipFill><a:blip r:embed="${fill.imageRid}"/>` +
        (fill.tile
          ? '<a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/>'
          : '<a:stretch><a:fillRect/></a:stretch>') +
        '</a:blipFill>'
      : buildFillXml(fill)
  const bgXml = `<p:bg><p:bgPr>${fillXml}<a:effectLst/></p:bgPr></p:bg>`
  const existing = /<p:bg>[\s\S]*?<\/p:bg>|<p:bg\s[^>]*\/>/.exec(bodyPrefix)
  if (existing) {
    return (
      bodyPrefix.slice(0, existing.index) +
      bgXml +
      bodyPrefix.slice(existing.index + existing[0].length)
    )
  }
  const cSld = /<p:cSld(\s[^>]*)?>/.exec(bodyPrefix)
  if (!cSld) return bodyPrefix
  const at = cSld.index + cSld[0].length
  return bodyPrefix.slice(0, at) + bgXml + bodyPrefix.slice(at)
}

export function removeSlideBackgroundXml(bodyPrefix: string): string {
  const existing = /<p:bg>[\s\S]*?<\/p:bg>|<p:bg\s[^>]*\/>/.exec(bodyPrefix)
  if (!existing) return bodyPrefix
  return bodyPrefix.slice(0, existing.index) + bodyPrefix.slice(existing.index + existing[0].length)
}

export function patchSlideShowMasterSpXml(bodyPrefix: string, hidden: boolean): string {
  const open = /<p:sld((?:\s(?:"[^"]*"|'[^']*'|[^"'>])*?)?)>/.exec(bodyPrefix)
  if (!open) return bodyPrefix
  let attrs = (open[1] ?? '').replace(/\s+showMasterSp=(?:"[^"]*"|'[^']*')/, '')
  if (hidden) attrs += ' showMasterSp="0"'
  return (
    bodyPrefix.slice(0, open.index) +
    `<p:sld${attrs}>` +
    bodyPrefix.slice(open.index + open[0].length)
  )
}

export type SlideTransitionKind =
  | 'none'
  | 'morph'
  | 'fade'
  | 'push'
  | 'wipe'
  | 'split'
  | 'circle'
  | 'cover'
  | 'pull'
  | 'dissolve'
  | 'zoom'
  | 'random'

export const TRANSITION_KINDS = [
  'none',
  'morph',
  'fade',
  'push',
  'wipe',
  'split',
  'circle',
  'cover',
  'pull',
  'dissolve',
  'zoom',
  'random',
] as const satisfies readonly SlideTransitionKind[]

const TRANSITION_INNER: Record<Exclude<SlideTransitionKind, 'none' | 'morph'>, string> = {
  fade: '<p:fade/>',
  push: '<p:push dir="u"/>',
  wipe: '<p:wipe dir="l"/>',
  split: '<p:split orient="horz" dir="out"/>',
  circle: '<p:circle/>',
  cover: '<p:cover dir="l"/>',
  pull: '<p:pull dir="l"/>',
  dissolve: '<p:dissolve/>',
  zoom: '<p:zoom/>',
  random: '<p:random/>',
}

const MORPH_TRANSITION_XML =
  '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
  '<mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/main" Requires="p159">' +
  '<p:transition xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" spd="slow" p14:dur="800">' +
  '<p159:morph option="byObject"/></p:transition></mc:Choice>' +
  '<mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback>' +
  '</mc:AlternateContent>'

const TRANSITION_RE = /<p:transition\b[^>]*\/>|<p:transition\b[^>]*>[\s\S]*?<\/p:transition>/

const AC_TRANSITION_RE =
  /<mc:AlternateContent\b[^>]*>\s*<mc:Choice\b[^>]*>\s*<p:transition\b[\s\S]*?<\/mc:AlternateContent>/

function transitionInsertPos(body: string): number {
  const clrMap = /<p:clrMapOvr\b[^>]*\/>|<p:clrMapOvr\b[^>]*>[\s\S]*?<\/p:clrMapOvr>/.exec(body)
  if (clrMap) return clrMap.index + clrMap[0].length
  const cSldEnd = body.indexOf('</p:cSld>')
  return cSldEnd >= 0 ? cSldEnd + '</p:cSld>'.length : -1
}

export function patchSlideTransitionXml(bodySuffix: string, kind: SlideTransitionKind): string {
  const advTm = readSlideAdvanceTimeXml(bodySuffix)
  const stripped = bodySuffix.replace(AC_TRANSITION_RE, '').replace(TRANSITION_RE, '')
  if (kind === 'none') return advTm == null ? stripped : patchSlideAdvanceTimeXml(stripped, advTm)
  const xml =
    kind === 'morph'
      ? MORPH_TRANSITION_XML
      : `<p:transition>${TRANSITION_INNER[kind]}</p:transition>`
  const at = transitionInsertPos(stripped)
  if (at < 0) return stripped
  const out = stripped.slice(0, at) + xml + stripped.slice(at)
  return advTm == null ? out : patchSlideAdvanceTimeXml(out, advTm)
}

export function readSlideTransitionXml(bodySuffix: string): SlideTransitionKind {

  const m = AC_TRANSITION_RE.exec(bodySuffix) ?? TRANSITION_RE.exec(bodySuffix)
  if (!m) return 'none'
  if (/<[\w.]+:morph[\s/>]/.test(m[0])) return 'morph'
  const kind = /<p:(fade|push|wipe|split|circle|cover|pull|dissolve|zoom|random)\b/.exec(m[0])?.[1]
  return (kind as SlideTransitionKind | undefined) ?? 'none'
}

function patchAdvTmAttr(block: string, ms: number | null): string {
  return block.replace(/<p:transition\b[^>]*>/g, (tag) => {
    const cleaned = tag.replace(/\s+advTm="[^"]*"/, '')
    if (ms == null) return cleaned
    return cleaned.replace(
      /(\s*\/)?>$/,
      (_m, close: string | undefined) => ` advTm="${clampInt(ms, 0, 4294967295)}"${close ?? ''}>`,
    )
  })
}

export function patchSlideAdvanceTimeXml(bodySuffix: string, ms: number | null): string {
  const m = AC_TRANSITION_RE.exec(bodySuffix) ?? TRANSITION_RE.exec(bodySuffix)
  if (m)
    return (
      bodySuffix.slice(0, m.index) +
      patchAdvTmAttr(m[0], ms) +
      bodySuffix.slice(m.index + m[0].length)
    )
  if (ms == null) return bodySuffix
  const at = transitionInsertPos(bodySuffix)
  if (at < 0) return bodySuffix
  return (
    bodySuffix.slice(0, at) +
    `<p:transition advTm="${clampInt(ms, 0, 4294967295)}"/>` +
    bodySuffix.slice(at)
  )
}

export function readSlideAdvanceTimeXml(bodySuffix: string): number | null {
  const m = AC_TRANSITION_RE.exec(bodySuffix) ?? TRANSITION_RE.exec(bodySuffix)
  const adv = m && /\badvTm="(\d+)"/.exec(m[0])
  return adv ? Number(adv[1]) : null
}

const SLD_OPEN_RE = /<p:sld\b[^>]*>/

export function patchSlideHiddenXml(bodyPrefix: string, hidden: boolean): string {
  const m = SLD_OPEN_RE.exec(bodyPrefix)
  if (!m) return bodyPrefix
  let tag = m[0].replace(/\s+show="[^"]*"/, '')
  if (hidden) tag = `${tag.slice(0, -1)} show="0">`
  return bodyPrefix.slice(0, m.index) + tag + bodyPrefix.slice(m.index + m[0].length)
}

export function readSlideHiddenXml(bodyPrefix: string): boolean {
  const m = SLD_OPEN_RE.exec(bodyPrefix)
  return !!m && /\sshow="0"/.test(m[0])
}

export function generateXfrmXml(t: Transform, tag = 'a:xfrm'): string {
  const attrs =
    (t.rot ? ` rot="${angleAttr(t.rot)}"` : '') +
    (t.flipH ? ' flipH="1"' : '') +
    (t.flipV ? ' flipV="1"' : '')
  const o = t.offset
  return `<${tag}${attrs}><a:off x="${emuAttr(o.x)}" y="${emuAttr(o.y)}"/><a:ext cx="${posEmuAttr(o.cx)}" cy="${posEmuAttr(o.cy)}"/></${tag}>`
}

export function patchElementXfrm(el: SlideElement, originalXml: string): string {
  const t = el.transform
  const isFrame = el.type === 'table' || el.type === 'chart' || el.type === 'passthrough'
  const xfrmTag = isFrame ? 'p:xfrm' : 'a:xfrm'
  const open = new RegExp(`<${xfrmTag}(\\s[^>]*)?>`).exec(originalXml)
  if (open) {
    const start = open.index
    const close = originalXml.indexOf(`</${xfrmTag}>`, start)
    if (close < 0) return originalXml
    const end = close + `</${xfrmTag}>`.length
    const inner = originalXml.slice(start + open[0].length, close)

    const rest = inner.replace(/<a:off\s[^>]*\/>|<a:ext\s[^>]*\/>/g, '')
    const attrs =
      (t.rot ? ` rot="${angleAttr(t.rot)}"` : '') +
      (t.flipH ? ' flipH="1"' : '') +
      (t.flipV ? ' flipV="1"' : '')
    const o = t.offset
    const replaced =
      `<${xfrmTag}${attrs}>` +
      `<a:off x="${emuAttr(o.x)}" y="${emuAttr(o.y)}"/><a:ext cx="${posEmuAttr(o.cx)}" cy="${posEmuAttr(o.cy)}"/>` +
      rest +
      `</${xfrmTag}>`
    return originalXml.slice(0, start) + replaced + originalXml.slice(end)
  }
  if (isFrame) return originalXml

  const spPr = /<(p:spPr|p:grpSpPr|pic:spPr)(\s[^>]*?)?(\/?)>/.exec(originalXml)
  if (!spPr) return originalXml
  const tag = spPr[1]!
  if (spPr[3] === '/') {
    const openTag = `<${tag}${spPr[2] ?? ''}>`
    return (
      originalXml.slice(0, spPr.index) +
      openTag +
      generateXfrmXml(t) +
      `</${tag}>` +
      originalXml.slice(spPr.index + spPr[0].length)
    )
  }
  const insertAt = spPr.index + spPr[0].length
  return originalXml.slice(0, insertAt) + generateXfrmXml(t) + originalXml.slice(insertAt)
}

export function patchBodyPrAutofit(
  xml: string,
  fontScale: number,
  lnSpcReduction?: number,
): string {
  const attrs =
    (fontScale < 0.999 ? ` fontScale="${clampInt(fontScale * 100000, 1000, 100000)}"` : '') +
    (lnSpcReduction ? ` lnSpcReduction="${clampInt(lnSpcReduction * 100000, 0, 13200000)}"` : '')
  return xml.replace(
    /<a:normAutofit\b[^>]*?(?:\/>|>\s*<\/a:normAutofit>)/,
    `<a:normAutofit${attrs}/>`,
  )
}
