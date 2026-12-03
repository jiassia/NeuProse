import type { SdtShell } from './types'

export interface SdtRange {

  openStart: number

  openEnd: number

  closeStart: number

  closeEnd: number
}

export interface SdtChainLevel extends SdtRange {

  shell: SdtShell
}

export function sdtRanges(xml: string): SdtRange[] {
  const ranges: SdtRange[] = []
  const stack: Array<{ openStart: number; openEnd: number; closeStart: number }> = []
  const tagRe = /<(\/?)([A-Za-z0-9:._-]+)((?:"[^"]*"|'[^']*'|[^"'>])*)>/g
  let m: RegExpExecArray | null
  while ((m = tagRe.exec(xml)) !== null) {
    const closing = m[1] === '/'
    const selfClosing = m[3].endsWith('/')
    const top = stack[stack.length - 1]
    if (!closing && m[2] === 'w:sdt') {
      if (!selfClosing) stack.push({ openStart: m.index, openEnd: -1, closeStart: -1 })
      continue
    }
    if (!closing && m[2] === 'w:sdtContent') {
      if (top) {
        top.openEnd = m.index + m[0].length
        if (selfClosing) top.closeStart = top.openEnd
      }
      continue
    }
    if (closing && m[2] === 'w:sdtContent') {
      if (top) top.closeStart = m.index
      continue
    }
    if (closing && m[2] === 'w:sdt') {
      const level = stack.pop()
      if (level && level.openEnd !== -1 && level.closeStart !== -1) {
        ranges.push({
          openStart: level.openStart,
          openEnd: level.openEnd,
          closeStart: level.closeStart,
          closeEnd: m.index + m[0].length,
        })
      }
    }
  }
  return ranges.sort((a, b) => a.openStart - b.openStart)
}

const shellFromRange = (xml: string, range: SdtRange): SdtShell => ({
  ...sdtMeta(xml.slice(range.openStart, range.closeEnd)),
  openXml: xml.slice(range.openStart, range.openEnd),
  closeXml: xml.slice(range.closeStart, range.closeEnd),
})

function chainOf(
  xml: string,
  ranges: SdtRange[],
  childStart: number,
  childEnd: number,
): SdtChainLevel[] {
  const chain: SdtChainLevel[] = []
  for (const range of ranges) {
    if (range.openEnd === -1 || range.closeStart === -1) continue
    if (range.openStart >= childStart || range.closeEnd <= childEnd) continue
    chain.push({ ...range, shell: shellFromRange(xml, range) })
  }
  return chain
}

export function parseSdtBlock(
  sdtXml: string,
): { shell: SdtShell; pXml: string; chain: SdtChainLevel[] } | null {

  const contentOpen = /<w:sdtContent(?:\s[^>]*)?>/.exec(sdtXml)
  if (!contentOpen) return null

  const contentTagEnd = contentOpen.index + contentOpen[0].length

  const contentClose = sdtXml.lastIndexOf('</w:sdtContent>')
  if (contentClose < contentTagEnd) return null

  const innerContent = sdtXml.slice(contentTagEnd, contentClose)
  const pStart = innerContent.search(/<w:p[\s/>]/)
  if (pStart === -1) return null

  let depth = 0
  let pEnd = -1
  const tagRe = /<\/?w:p(?=[\s/>])/g
  let m: RegExpExecArray | null
  while ((m = tagRe.exec(innerContent)) !== null) {
    if (m[0].startsWith('</')) {
      if (depth === 1) {
        pEnd = m.index + m[0].length + 1
        break
      }
      depth--
    } else {
      depth++
    }
  }
  if (pEnd === -1) {

    const selfClose = /<w:p\/>/.exec(innerContent)
    pEnd = selfClose ? selfClose.index + selfClose[0].length : innerContent.length
  }
  const pXml = innerContent.slice(pStart, pEnd)

  const openXml = sdtXml.slice(0, contentTagEnd)
  const closeXml = sdtXml.slice(contentClose)

  const ranges = sdtRanges(sdtXml)

  let chain = chainOf(sdtXml, ranges, contentTagEnd + pStart, contentTagEnd + pEnd)
  if (chain.length === 0) {
    chain = [
      {
        openStart: 0,
        openEnd: contentTagEnd,
        closeStart: contentClose,
        closeEnd: sdtXml.length,
        shell: { ...sdtMeta(sdtXml), openXml, closeXml },
      },
    ]
  }

  return { shell: chain[0]!.shell, pXml, chain }
}

export function sdtMeta(
  sdtXml: string,
): Pick<SdtShell, 'alias' | 'tag' | 'controlType' | 'lock' | 'id'> {
  const sdtPrXml = /<w:sdtPr>([\s\S]*?)<\/w:sdtPr>/.exec(sdtXml)?.[1] ?? ''

  const attrVal = (tag: string): string => {
    const m = /\bw:val=(?:"([^"]*)"|'([^']*)')/.exec(tag)
    return m?.[1] ?? m?.[2] ?? ''
  }
  const alias = attrVal(/<w:alias[^>]*>/.exec(sdtPrXml)?.[0] ?? '')
  const tag = attrVal(/<w:tag[^>]*>/.exec(sdtPrXml)?.[0] ?? '')

  const lock = attrVal(/<w:lock[^>]*>/.exec(sdtPrXml)?.[0] ?? '')
  const id = attrVal(/<w:id[^>]*>/.exec(sdtPrXml)?.[0] ?? '')
  let controlType: SdtShell['controlType'] = 'text'
  if (/<w:date[\s/>]/.test(sdtPrXml)) controlType = 'date'
  else if (/<w:dropDownList[\s/>]|<w:comboBox[\s/>]/.test(sdtPrXml)) controlType = 'dropdown'
  else if (/<w:checkbox[\s/>]/.test(sdtPrXml)) controlType = 'checkbox'
  else if (/<w:text[\s/>]|<w:richText[\s/>]/.test(sdtPrXml)) controlType = 'text'
  return { alias, tag, controlType, lock, id }
}

interface SdtPart {
  name: string

  start: number
  end: number

  childStart: number
  childEnd: number

  chain: SdtChainLevel[]
}

export function splitSdtParts(sdtXml: string): SdtPart[] | null {
  const contentOpen = /<w:sdtContent(?:\s[^>]*)?>/.exec(sdtXml)
  if (!contentOpen) return null
  const innerStart = contentOpen.index + contentOpen[0].length
  const innerEnd = sdtXml.lastIndexOf('</w:sdtContent>')
  if (innerEnd <= innerStart) return null

  const children: Array<{ name: string; start: number; end: number }> = []
  const tagRe = /<(\/?)([A-Za-z0-9:._-]+)((?:"[^"]*"|'[^']*'|[^"'>])*)>/g
  tagRe.lastIndex = innerStart
  let depth = 0
  let start = -1
  let name = ''
  let m: RegExpExecArray | null
  while ((m = tagRe.exec(sdtXml)) !== null && m.index < innerEnd) {

    if (m[2] === 'w:sdt' || m[2] === 'w:sdtContent') continue
    if (m[1] === '/') {
      depth--
      if (depth === 0) children.push({ name, start, end: m.index + m[0].length })
    } else if (m[3].endsWith('/')) {
      if (depth === 0) children.push({ name: m[2], start: m.index, end: m.index + m[0].length })
    } else {
      if (depth === 0) {
        start = m.index
        name = m[2]
      }
      depth++
    }
  }

  const parts = children.filter((c) => c.name === 'w:p' || c.name === 'w:tbl')
  if (parts.length < 2) return null
  const ranges = sdtRanges(sdtXml)
  return parts.map((c, k) => ({
    name: c.name,
    start: k === 0 ? 0 : c.start,
    end: k === parts.length - 1 ? sdtXml.length : parts[k + 1].start,
    childStart: c.start,
    childEnd: c.end,
    chain: chainOf(sdtXml, ranges, c.start, c.end),
  }))
}

export function sdtTableXml(sdtXml: string): string | null {
  const contentOpen = /<w:sdtContent(?:\s[^>]*)?>/.exec(sdtXml)
  if (!contentOpen) return null
  const contentTagEnd = contentOpen.index + contentOpen[0].length
  const contentClose = sdtXml.lastIndexOf('</w:sdtContent>')
  if (contentClose <= contentTagEnd) return null
  const inner = sdtXml.slice(contentTagEnd, contentClose)
  const tblStart = inner.search(/<w:tbl[\s>]/)
  if (tblStart === -1) return null
  const pStart = inner.search(/<w:p[\s/>]/)
  if (pStart !== -1 && pStart < tblStart) return null

  let depth = 0
  const tagRe = /<\/?w:tbl(?=[\s/>])/g
  tagRe.lastIndex = tblStart
  let m: RegExpExecArray | null
  while ((m = tagRe.exec(inner)) !== null) {
    if (m[0].startsWith('</')) {
      depth--
      if (depth === 0) return inner.slice(tblStart, m.index + '</w:tbl>'.length)
    } else depth++
  }
  return null
}
