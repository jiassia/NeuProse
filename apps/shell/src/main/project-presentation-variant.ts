import { createHash } from 'node:crypto'
import { posix } from 'node:path'
import { deleteSlide, getSections, getSlideNotes, openPptx, savePptx, setSections, unescapeXml } from '@neuprose/pptx-engine'
import { readSlideSourceExcerpts } from '@neuprose/pipelines/slides'
import { estimateNotesSeconds } from '../../../slides/src/shared/speaking-plan'
import { RuntimeError } from '../../../../packages/agent-runtime/src/types'

const marker = /<p:ext uri="\{C19E443A-6B67-48B9-AD02-4898D7CDC597\}"><np:edition xmlns:np="urn:neuprose:presentation:edition:1">([^<]*)<\/np:edition><\/p:ext>/
const hash = (bytes: Uint8Array) => 'disk:' + createHash('sha256').update(bytes).digest('hex')
const invalid = (message: string): never => { throw new RuntimeError('INVALID_ARGUMENT', message) }

interface Edition {
  sourcePath: string; sourceVersion: string; audience: string; targetMinutes: number; selectedPages: number[]; sourcePageCount: number
}
function selectedPages(raw: unknown, total: number): number[] {
  const values = raw === undefined ? Array.from({ length: total }, (_, i) => i + 1) : raw
  if (!Array.isArray(values) || !values.length || values.length > 200 || new Set(values).size !== values.length ||
      values.some(n => !Number.isInteger(n) || n < 1 || n > total)) invalid('Select distinct page numbers from the original presentation.')
  return [...values as number[]].sort((a, b) => a - b)
}
function readEdition(xml: string): Edition | undefined {
  const data = marker.exec(xml)?.[1]
  if (!data || data.length > 12000) return
  try {
    const value = JSON.parse(unescapeXml(data))
    if (typeof value.sourcePath !== 'string' || typeof value.audience !== 'string' || value.audience.length > 240 ||
        !/^disk:[0-9a-f]{64}$/.test(value.sourceVersion) || !Number.isSafeInteger(value.sourcePageCount) ||
        !Number.isFinite(value.targetMinutes) || !Array.isArray(value.selectedPages)) return
    return { sourcePath: value.sourcePath, sourceVersion: value.sourceVersion, audience: value.audience,
      targetMinutes: value.targetMinutes, selectedPages: selectedPages(value.selectedPages, value.sourcePageCount), sourcePageCount: value.sourcePageCount }
  } catch { return }
}
function setEdition(xml: string, edition: Edition) {
  const data = JSON.stringify(edition).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
  const entry = '<p:ext uri="{C19E443A-6B67-48B9-AD02-4898D7CDC597}"><np:edition xmlns:np="urn:neuprose:presentation:edition:1">' + data + '</np:edition></p:ext>'
  const clean = xml.replace(marker, '')
  const closing = /<\/p:extLst>(?=\s*<\/p:presentation>)/
  if (closing.test(clean)) return clean.replace(closing, () => entry + '</p:extLst>')
  return clean.replace(/(?:<p:extLst\s*\/>\s*)?<\/p:presentation>/, () => '<p:extLst>' + entry + '</p:extLst></p:presentation>')
}
export const variantFields = {
  path: { type: 'string', minLength: 1, maxLength: 4096 }, version: { type: 'string' },
  selectedPages: { type: 'array', minItems: 1, maxItems: 200, uniqueItems: true, items: { type: 'integer', minimum: 1 } },
  audience: { type: 'string', minLength: 1, maxLength: 240 }, targetMinutes: { type: 'number', minimum: 1, maximum: 1440 },
}

export async function inspectOrDerivePresentation(bytes: Buffer, sourcePath: string, input: Record<string, unknown>, create: boolean) {
  const version = hash(bytes)
  if ((create || input.version !== undefined) && input.version !== version)
    throw new RuntimeError('CONFLICT', 'The presentation version changed. Inspect it again before creating a version.')
  const opened = await openPptx(bytes)
  const count = opened.deck.slides.length
  if (!count || count > 200) invalid('Choose a presentation containing 1–200 slides.')
  const chosen = selectedPages(input.selectedPages, count)
  const chosenSet = new Set(chosen)
  const parts = opened.deck.slides.map(s => s.path)
  const map = (number: number) => {
    const slide = opened.deck.slides[number - 1]!
    const notes = getSlideNotes(opened.archive, slide.path)
    const title = /<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>/.exec(slide.originalXml)?.[1] ?? ''
    return { page: number, title: unescapeXml(title).slice(0, 300), scriptSeconds: estimateNotesSeconds(notes),
      sources: [...new Set(readSlideSourceExcerpts(slide.originalXml).map(item => item.document))] }
  }
  const selected = chosen.map(map)
  const omitted = parts.map((_, i) => i + 1).filter(i => !chosenSet.has(i))
  const xmlPath = 'ppt/presentation.xml'
  const presentation = opened.archive.readText(xmlPath)!
  const scriptSeconds = selected.reduce((sum, slide) => sum + (slide.scriptSeconds ?? 0), 0)
  const targetSeconds = typeof input.targetMinutes === 'number' ? input.targetMinutes * 60 : undefined
  let remaining = scriptSeconds
  const optionalPages = []
  if (targetSeconds !== undefined) for (const page of selected.slice(1).reverse()) {
    if (remaining <= targetSeconds) break
    if (page.scriptSeconds) { optionalPages.unshift(page.page); remaining -= page.scriptSeconds }
  }
  const outline = { version, sourcePageCount: count, selected, omitted, derivedFrom: readEdition(presentation), scriptSeconds,
    ...(targetSeconds !== undefined ? { targetSeconds, overBySeconds: Math.max(0, scriptSeconds - targetSeconds), optionalPages } : {}),
    slidesWithoutScript: selected.filter(slide => slide.scriptSeconds === null).map(slide => slide.page) }
  if (!create) return { outline }
  if (typeof input.audience !== 'string' || !input.audience.trim() || input.audience.length > 240 ||
      typeof input.targetMinutes !== 'number' || !Number.isFinite(input.targetMinutes) || input.targetMinutes < 1 || input.targetMinutes > 1440)
    invalid('Set the target audience and a speaking time between 1 and 1440 minutes.')
  if (omitted.length && /<p:custShowLst\b/.test(presentation))
    throw new RuntimeError('CAPABILITY_UNSUPPORTED', 'Resolve existing custom shows before removing pages in an audience version.')
  const before = chosen.map(n => ({ path: parts[n - 1]!, xml: opened.archive.readText(parts[n - 1]!) }))
  const sections = getSections(opened)
  for (const page of [...omitted].reverse()) {
    if (!deleteSlide(opened, page - 1)) invalid('Could not remove an unselected slide.')
  }
  if (sections.length && omitted.length) {
    setSections(opened, sections.map(section => ({ ...section, slideIndices: section.slideIndices.map(i => chosen.indexOf(i + 1)).filter(i => i >= 0) }))
      .filter(section => section.slideIndices.length))
  }
  const edition: Edition = { sourcePath, sourceVersion: version, audience: String(input.audience).trim(), targetMinutes: Number(input.targetMinutes),
    selectedPages: chosen, sourcePageCount: count }
  opened.archive.entries.set(xmlPath, Buffer.from(setEdition(opened.archive.readText(xmlPath)!, edition)))
  const output = Buffer.from(await savePptx(opened))
  const reopened = await openPptx(output)
  if (reopened.deck.slides.length !== chosen.length || before.some((s, i) => reopened.deck.slides[i]?.path !== s.path ||
      reopened.archive.readText(s.path) !== s.xml) || omitted.some(n => reopened.archive.has(parts[n - 1]!)) ||
      JSON.stringify(readEdition(reopened.archive.readText(xmlPath)!)) !== JSON.stringify(edition))
    throw new RuntimeError('CAPABILITY_UNSUPPORTED', 'The selected slides or version metadata could not be preserved.')
  // A hyperlink, zoom or retained presentation object may still require an omitted slide.
  for (const rels of reopened.archive.entries.keys()) {
    if (!rels.endsWith('.rels')) continue
    const part = rels === '_rels/.rels' ? '' : rels.replace(/(^|\/)\_rels\/([^/]+)\.rels$/, '$1$2')
    for (const rel of reopened.archive.readRels(part).values()) {
      if (rel.targetMode === 'External' || !rel.target || rel.target.startsWith('#')) continue
      const target = decodeURIComponent(rel.target.split('#')[0]!).replaceAll('\\', '/')
      const resolved = target.startsWith('/') ? target.slice(1) : posix.normalize(posix.join(posix.dirname(part), target))
      if (!reopened.archive.has(resolved))
        throw new RuntimeError('CAPABILITY_UNSUPPORTED', 'The selected slides depend on an unavailable part. Include their linked slides and try again.')
    }
  }
  return { outline, edition, output }
}
