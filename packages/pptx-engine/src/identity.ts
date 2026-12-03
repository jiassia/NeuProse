import type { Slide, SlideElement } from './types'
import { creationIdExtXml, creationIdXml } from './xml-utils'

const CREATION_ID_RE = /<a16:creationId[^>]*\bid="\{?([0-9A-Fa-f-]{36})\}?"/

export function elementDurableId(el: SlideElement): string | null {
  const xml = el.anchor?.originalXml
  if (!xml) {

    const nvId = (el as { nvId?: number | string }).nvId
    return nvId != null ? `e_${nvId}` : null
  }
  const open = /<p:cNvPr\b[^>]*?(\/?)>/.exec(xml)
  if (!open) return null
  const own =
    open[1] === '/'
      ? open[0]
      : xml.slice(open.index, xml.indexOf('</p:cNvPr>', open.index) + '</p:cNvPr>'.length)
  const creation = CREATION_ID_RE.exec(own)
  if (creation) return `e_${creation[1]!.slice(0, 8).toLowerCase()}`
  const cnvpr = /\bid="(\d+)"/.exec(open[0])
  return cnvpr ? `e_${cnvpr[1]!}` : null
}

export function slideDurableId(slide: Slide): string {
  const m = /slide(\d+)\.xml$/.exec(slide.path)
  return m ? `s_${m[1]}` : `s_${slide.path.replace(/[^a-zA-Z0-9]/g, '_')}`
}

export function elementCNvPrId(el: SlideElement): string | null {
  const xml = el.anchor?.originalXml
  if (!xml) {
    const nvId = (el as { nvId?: number | string }).nvId
    return nvId != null ? `e_${nvId}` : null
  }
  const open = /<p:cNvPr\b[^>]*?(\/?)>/.exec(xml)
  if (!open) return null
  const id = /\bid="(\d+)"/.exec(open[0])
  return id ? `e_${id[1]!}` : null
}

export function matchesElementRef(el: SlideElement, id: string): boolean {
  return el.id === id || elementDurableId(el) === id || elementCNvPrId(el) === id
}

export function ensureCreationId(el: SlideElement): void {
  const xml = el.anchor?.originalXml
  if (!xml) return
  const open = /<p:cNvPr\b[^>]*?(\/?)>/.exec(xml)
  if (!open) return
  if (open[1] === '/') {

    el.anchor.originalXml =
      xml.slice(0, open.index + open[0].length - 2) +
      `>${creationIdXml()}</p:cNvPr>` +
      xml.slice(open.index + open[0].length)
    return
  }
  const close = xml.indexOf('</p:cNvPr>', open.index)
  if (close < 0) return
  const own = xml.slice(open.index, close)
  if (CREATION_ID_RE.test(own)) return

  const extLstClose = own.lastIndexOf('</a:extLst>')
  if (extLstClose >= 0 && own.slice(extLstClose + '</a:extLst>'.length).trim() === '') {
    const at = open.index + extLstClose
    el.anchor.originalXml = xml.slice(0, at) + creationIdExtXml() + xml.slice(at)
    return
  }
  el.anchor.originalXml = xml.slice(0, close) + creationIdXml() + xml.slice(close)
}

export function groupChildDurableId(grp: SlideElement, child: SlideElement): string | null {
  const nvId = (child as { nvId?: number | string }).nvId
  const xml = grp.anchor?.originalXml
  if (xml && nvId != null) {
    const open = new RegExp(`<p:cNvPr\\b[^>]*\\bid="${nvId}"[^>]*?(\\/?)>`).exec(xml)
    if (open) {
      const own =
        open[1] === '/'
          ? open[0]
          : xml.slice(open.index, xml.indexOf('</p:cNvPr>', open.index) + '</p:cNvPr>'.length)
      const creation = CREATION_ID_RE.exec(own)
      if (creation) return `e_${creation[1]!.slice(0, 8).toLowerCase()}`
    }
  }
  return elementDurableId(child)
}
