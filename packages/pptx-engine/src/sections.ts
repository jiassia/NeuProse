import { randomUUID } from 'node:crypto'
import { resolveTarget } from './zip'
import { escapeXmlAttr } from './xml-utils'
import { unescapeXml } from './notes'
import type { OpenedPptx } from './index'

export interface SectionInfo {

  id: string
  name: string

  slideIndices: number[]
}

const PRES_PATH = 'ppt/presentation.xml'

const SECTION_EXT_URI = '{521415D9-36F7-43E2-AB2F-B90AF26B5E84}'
const P14_NS = 'http://schemas.microsoft.com/office/powerpoint/2010/main'

function newSectionId(): string {
  return `{${randomUUID().toUpperCase()}}`
}

function range(start: number, end: number): number[] {
  const out: number[] = []
  for (let i = start; i < end; i++) out.push(i)
  return out
}

interface SlideEntry {
  sldId: string
  rId: string
  deckIndex: number
}

function readSlideEntries(opened: OpenedPptx): SlideEntry[] {
  const { archive, deck } = opened
  const pres = archive.readText(PRES_PATH)
  if (!pres) return []
  const inner = /<p:sldIdLst>([\s\S]*?)<\/p:sldIdLst>/.exec(pres)?.[1] ?? ''
  const rels = archive.readRels(PRES_PATH)
  const out: SlideEntry[] = []
  for (const m of inner.matchAll(/<p:sldId\b[^>]*\/>/g)) {
    const sldId = /\bid="(\d+)"/.exec(m[0])?.[1]
    const rId = /\br:id="([^"]+)"/.exec(m[0])?.[1]
    if (!sldId || !rId) continue
    const rel = rels.get(rId)
    const path = rel ? resolveTarget(PRES_PATH, rel.target) : undefined
    const deckIndex = path ? deck.slides.findIndex((s) => s.path === path) : -1
    out.push({ sldId, rId, deckIndex })
  }
  return out
}

export function getSections(opened: OpenedPptx): SectionInfo[] {
  const pres = opened.archive.readText(PRES_PATH)
  if (!pres) return []
  const lst = /<p14:sectionLst[^>]*>([\s\S]*?)<\/p14:sectionLst>/.exec(pres)?.[1]
  if (!lst) return []
  const entries = readSlideEntries(opened)
  const bySldId = new Map(entries.map((e) => [e.sldId, e.deckIndex]))
  const byRid = new Map(entries.map((e) => [e.rId, e.deckIndex]))
  const out: SectionInfo[] = []
  for (const m of lst.matchAll(/<p14:section\b([^>]*?)(?:\/>|>([\s\S]*?)<\/p14:section>)/g)) {
    const attrs = m[1] ?? ''
    const inner = m[2] ?? ''
    const name = unescapeXml(/\bname="([^"]*)"/.exec(attrs)?.[1] ?? '')
    const id = /\bid="([^"]+)"/.exec(attrs)?.[1] ?? newSectionId()
    const slideIndices: number[] = []
    for (const sm of inner.matchAll(/<p14:sldId\s[^>]*id="([^"]+)"/g)) {
      const idx = bySldId.get(sm[1]!) ?? byRid.get(sm[1]!) ?? -1
      if (idx >= 0) slideIndices.push(idx)
    }
    out.push({ id, name, slideIndices })
  }
  return out
}

export function setSections(opened: OpenedPptx, sections: SectionInfo[]): void {
  const { archive } = opened
  const pres = archive.readText(PRES_PATH)
  if (!pres) return
  const byIndex = new Map(readSlideEntries(opened).map((e) => [e.deckIndex, e.sldId]))

  let next = pres.replace(
    /<p:ext\b[^>]*>\s*<p14:sectionLst[\s\S]*?<\/p14:sectionLst>\s*<\/p:ext>/,
    '',
  )
  next = next.replace(/<p:extLst>\s*<\/p:extLst>/, '')

  if (sections.length) {
    const secXml = sections
      .map((s) => {
        const ids = s.slideIndices.map((i) => byIndex.get(i)).filter((v): v is string => v != null)
        const lst = ids.length
          ? `<p14:sldIdLst>${ids.map((id) => `<p14:sldId id="${id}"/>`).join('')}</p14:sldIdLst>`
          : '<p14:sldIdLst/>'
        return `<p14:section name="${escapeXmlAttr(s.name)}" id="${s.id || newSectionId()}">${lst}</p14:section>`
      })
      .join('')
    const ext = `<p:ext uri="${SECTION_EXT_URI}"><p14:sectionLst xmlns:p14="${P14_NS}">${secXml}</p14:sectionLst></p:ext>`
    if (/<\/p:extLst>/.test(next)) {
      next = next.replace('</p:extLst>', () => `${ext}</p:extLst>`)
    } else if (/<p:extLst\/>/.test(next)) {
      next = next.replace('<p:extLst/>', () => `<p:extLst>${ext}</p:extLst>`)
    } else {
      next = next.replace('</p:presentation>', () => `<p:extLst>${ext}</p:extLst></p:presentation>`)
    }
  }
  archive.entries.set(PRES_PATH, Buffer.from(next, 'utf8'))
}

export function normalizeSections(
  sections: SectionInfo[],
  total: number,
): { lead: number[]; starts: number[]; sections: SectionInfo[] } {
  if (!sections.length) return { lead: range(0, total), starts: [], sections: [] }
  const starts = new Array<number>(sections.length)
  let nextStart = total
  for (let i = sections.length - 1; i >= 0; i--) {
    const indices = sections[i]!.slideIndices
    let own = nextStart
    for (let k = 0; k < indices.length; k++) own = Math.min(own, indices[k]!)
    starts[i] = Math.min(own, nextStart)
    nextStart = starts[i]!
  }
  const norm = sections.map((s, i) => ({
    ...s,
    slideIndices: range(starts[i]!, i + 1 < sections.length ? starts[i + 1]! : total),
  }))
  return { lead: range(0, starts[0]!), starts, sections: norm }
}

export function addSection(
  opened: OpenedPptx,
  atSlideIndex: number,
  name: string,
): SectionInfo[] | null {
  const total = opened.deck.slides.length
  if (atSlideIndex < 0 || atSlideIndex >= total) return null
  const cur = getSections(opened)
  const newSec: SectionInfo = { id: newSectionId(), name, slideIndices: [] }
  let next: SectionInfo[]
  if (!cur.length) {
    next = []
    if (atSlideIndex > 0)
      next.push({
        id: newSectionId(),
        name: 'Default Section',
        slideIndices: range(0, atSlideIndex),
      })
    newSec.slideIndices = range(atSlideIndex, total)
    next.push(newSec)
  } else {
    const { starts, sections } = normalizeSections(cur, total)
    if (atSlideIndex < starts[0]!) {

      newSec.slideIndices = range(atSlideIndex, starts[0]!)
      next = [newSec, ...sections]
    } else {

      let g = sections.length - 1
      for (let i = 0; i < sections.length; i++) {
        const end = i + 1 < sections.length ? starts[i + 1]! : total
        if (atSlideIndex >= starts[i]! && atSlideIndex < end) {
          g = i
          break
        }
      }
      const end = g + 1 < sections.length ? starts[g + 1]! : total
      newSec.slideIndices = range(atSlideIndex, end)
      const gSec = { ...sections[g]!, slideIndices: range(starts[g]!, atSlideIndex) }
      next = [...sections.slice(0, g), gSec, newSec, ...sections.slice(g + 1)]
    }
  }
  setSections(opened, next)
  return getSections(opened)
}

export function renameSection(opened: OpenedPptx, id: string, name: string): SectionInfo[] | null {
  const cur = getSections(opened)
  const s = cur.find((x) => x.id === id)
  if (!s) return null
  s.name = name
  setSections(opened, cur)
  return getSections(opened)
}

export function removeSection(
  opened: OpenedPptx,
  id: string,
  _opts?: { keepSlides?: boolean },
): SectionInfo[] | null {
  const total = opened.deck.slides.length
  const cur = getSections(opened)
  const i = cur.findIndex((x) => x.id === id)
  if (i < 0) return null
  const { sections } = normalizeSections(cur, total)
  const removed = sections.splice(i, 1)[0]!
  if (sections.length) {
    if (i > 0) {
      sections[i - 1]!.slideIndices = [...sections[i - 1]!.slideIndices, ...removed.slideIndices]
    } else {
      sections[0]!.slideIndices = [...removed.slideIndices, ...sections[0]!.slideIndices]
    }
  }
  setSections(opened, sections)
  return getSections(opened)
}

export function moveSlide(opened: OpenedPptx, fromIndex: number, toIndex: number): boolean {
  const { deck, archive } = opened
  const total = deck.slides.length
  if (fromIndex < 0 || fromIndex >= total) return false
  const to = Math.max(0, Math.min(toIndex, total - 1))
  if (fromIndex === to) return false

  const cur = getSections(opened)
  let labels: number[] | null = null
  if (cur.length) {
    const { sections } = normalizeSections(cur, total)
    labels = new Array<number>(total).fill(-1)
    sections.forEach((s, si) => {
      for (const i of s.slideIndices) labels![i] = si
    })
  }

  const pres = archive.readText(PRES_PATH)
  if (!pres) return false
  const m = /<p:sldIdLst>([\s\S]*?)<\/p:sldIdLst>/.exec(pres)
  if (!m) return false
  const tags = [...m[1]!.matchAll(/<p:sldId\b[^>]*\/>/g)].map((t) => t[0])
  if (tags.length !== total) return false
  const [tag] = tags.splice(fromIndex, 1)
  tags.splice(to, 0, tag!)
  archive.entries.set(
    PRES_PATH,
    Buffer.from(
      pres.replace(m[0], () => `<p:sldIdLst>${tags.join('')}</p:sldIdLst>`),
      'utf8',
    ),
  )

  const [slide] = deck.slides.splice(fromIndex, 1)
  deck.slides.splice(to, 0, slide!)

  if (labels) {
    labels.splice(fromIndex, 1)
    const adopt = to < labels.length ? labels[to]! : (labels[labels.length - 1] ?? -1)
    labels.splice(to, 0, adopt)
    const rebuilt = cur.map((s, si) => ({
      ...s,
      slideIndices: labels!.flatMap((l, pos) => (l === si ? [pos] : [])),
    }))
    setSections(opened, rebuilt)
  }
  return true
}

export function moveSection(
  opened: OpenedPptx,
  id: string,
  dir: 'up' | 'down',
): SectionInfo[] | null {
  const { deck, archive } = opened
  const total = deck.slides.length
  const cur = getSections(opened)
  const idx = cur.findIndex((s) => s.id === id)
  if (idx < 0) return null
  const j = dir === 'up' ? idx - 1 : idx + 1
  if (j < 0 || j >= cur.length) return null

  const { lead, sections } = normalizeSections(cur, total)
  const order = [...sections]
  ;[order[idx], order[j]] = [order[j]!, order[idx]!]
  const newOldOrder = [...lead, ...order.flatMap((s) => s.slideIndices)]
  if (newOldOrder.length !== total) return null

  const pres = archive.readText(PRES_PATH)
  if (!pres) return null
  const m = /<p:sldIdLst>([\s\S]*?)<\/p:sldIdLst>/.exec(pres)
  if (!m) return null
  const tags = [...m[1]!.matchAll(/<p:sldId\b[^>]*\/>/g)].map((t) => t[0])
  if (tags.length !== total) return null
  const newInner = newOldOrder.map((i) => tags[i]!).join('')
  archive.entries.set(
    PRES_PATH,
    Buffer.from(
      pres.replace(m[0], () => `<p:sldIdLst>${newInner}</p:sldIdLst>`),
      'utf8',
    ),
  )

  deck.slides = newOldOrder.map((i) => deck.slides[i]!)

  let pos = lead.length
  const rebuilt = order.map((s) => {
    const indices = range(pos, pos + s.slideIndices.length)
    pos += s.slideIndices.length
    return { ...s, slideIndices: indices }
  })
  setSections(opened, rebuilt)
  return getSections(opened)
}
