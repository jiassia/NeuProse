import { createHash } from 'node:crypto'
import { realpathSync } from 'node:fs'
import { extname, relative, resolve } from 'node:path'
import { openPptx } from '@neuprose/pptx-engine'
import { readSlideSourceExcerpts, type ResearchLocation } from '@neuprose/pipelines/slides'
import { readBasicWorkbook } from '@neuprose/xlsx-gateway/gateway/xlsx-gateway'
import { decodeCsvBuffer, parseCsv } from '@neuprose/xlsx-gateway/gateway/csv-import'
import { parseAddress, parseRange } from '@neuprose/xlsx-gateway/domain/cell-address'
import { readSavedProjectFile } from '../../../apps/shell/src/main/project-saved-file'
import { inspectResearchWord } from '../../../apps/shell/src/main/research-word-source'
import { pdfText } from './formats/pdf'

type Inspection = { doi?: string; check: (anchor: string) => boolean }
const hash = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex')
const safeText = (s: string) => s.replace(/[\r\n\t]+/g, ' ').replace(/&/g, '&amp;')
  .replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/([\\`*_[\]|])/g, '\\$1')

// A unique DOI explicitly identified on the first page can label a paper. Do
// not assign DOIs from a bibliography or guess identifiers for local sources.
function firstPageDoi(text: string) {
  const matches = [...text.matchAll(/(?:\bdoi\s*:\s*|https?:\/\/(?:dx\.)?doi\.org\/)(10\.\d{4,9}\/[A-Z0-9._;()/:+-]+)/gi)]
  const found = new Set(matches.map(m => m[1]!.replace(/[.,;:]+$/, '').toLowerCase()))
  return found.size === 1 ? [...found][0] : undefined
}

async function inspect(path: string, bytes: Buffer): Promise<Inspection> {
  const ext = extname(path).toLowerCase()
  if (ext === '.pdf') {
    const pdf = await pdfText(bytes, { maxChars: 12000, select: () => [1, 1] })
    return { doi: firstPageDoi(pdf.pages_read[0]?.text ?? ''),
      check: anchor => Number(anchor.slice(3)) >= 1 && Number(anchor.slice(3)) <= pdf.pages }
  }
  if (ext === '.docx' || ext === '.doc') {
    const word = await inspectResearchWord(path, bytes)
    const ids = new Set(word.paragraphs.map(p => p.paragraph))
    return { check: anchor => ids.has(Number(anchor.slice('block: '.length))) }
  }
  if (ext === '.xlsx') {
    const { snapshot } = await readBasicWorkbook(bytes)
    const bounds = new Map(snapshot.sheets.map(sheet => {
      let row = -1, col = -1
      for (const address of Object.keys(sheet.cells)) {
        const cell = parseAddress(address)
        row = Math.max(row, cell.row); col = Math.max(col, cell.column)
      }
      return [sheet.name, { row, col }] as const
    }))
    return { check: anchor => {
      const split = anchor.lastIndexOf('!')
      const sheet = bounds.get(anchor.slice(0, split)), area = parseRange(anchor.slice(split + 1))
      return !!sheet && area.endRow <= sheet.row && area.endColumn <= sheet.col
    } }
  }
  if (ext === '.csv') {
    const rows = parseCsv(decodeCsvBuffer(bytes))
    return { check: anchor => {
      const area = parseRange(anchor.slice('range: '.length))
      return area.endRow < rows.length && rows.some(row => row.length > area.endColumn)
    } }
  }
  if (ext === '.md' || ext === '.tex') {
    const lines = new TextDecoder().decode(bytes).split(/\r\n|\r|\n/).length
    return { check: anchor => Number(anchor.slice(6)) >= 1 && Number(anchor.slice(6)) <= lines }
  }
  return { check: anchor => anchor === 'image' }
}

export interface ResearchEvidenceOptions {
  deck: Uint8Array
  root: string
  allowedPaths?: ReadonlySet<string>
  manifest?: string
}

export async function verifyResearchEvidence(options: ResearchEvidenceOptions) {
  const base = realpathSync.native(options.root), deck = await openPptx(options.deck)
  const deckSha256 = hash(options.deck)
  const files = new Map<string, Inspection & { sha256: string }>()
  const slides: { page: number; sources: (ResearchLocation & { doi?: string })[] }[] = []
  const markdown = ['# Research slide sources', '', 'Presentation SHA-256: `' + deckSha256 + '`', '',
    'Paths are relative to the source folder. SHA-256 identifies the exact file used; locations follow the slide order. Word block indices start at 0. PDF pages and text lines start at 1.', '',
    'Verification covers source files and locations. It does not evaluate claims or slide layout. DOIs are included only when identified unambiguously on the first page of a PDF.', '']
  if (!deck.deck.slides.length) throw new Error('The presentation has no slides')
  for (const [index, slide] of deck.deck.slides.entries()) {
    const page = index + 1
    const entries = readSlideSourceExcerpts(slide.originalXml).flatMap(entry => entry.research ? [entry.research] : [])
    const sources: (ResearchLocation & { doi?: string })[] = []
    if (!entries.length) throw new Error('Slide ' + page + ' has no source evidence')
    for (const research of entries) {
      const { sourcePath, sha256, anchor } = research
      if (options.allowedPaths && !options.allowedPaths.has(sourcePath)) throw new Error('Unselected evidence: ' + sourcePath)
      let file = files.get(sourcePath)
      if (!file) {
        const path = resolve(base, sourcePath)
        const boundary = () => {
          if (relative(path, realpathSync.native(path)) !== '')
            throw new Error('Evidence points through a filesystem link: ' + sourcePath)
        }
        const bytes = await readSavedProjectFile(path, boundary)
        if (hash(bytes) !== sha256) throw new Error('Source SHA-256 mismatch: ' + sourcePath)
        file = { ...await inspect(sourcePath, bytes), sha256 }
        files.set(sourcePath, file)
      }
      if (file.sha256 !== sha256) throw new Error('Inconsistent slide source hash: ' + sourcePath)
      if (!file.check(anchor)) throw new Error('Source location does not exist: ' + sourcePath + ' · ' + anchor)
      if (!sources.some(s => s.sourcePath === sourcePath && s.anchor === anchor && s.label === research.label))
        sources.push({ ...research, ...(file.doi ? { doi: file.doi } : {}) })
    }
    slides.push({ page, sources })
    markdown.push('## Slide ' + page, '', '| Source | Location | Label | DOI | SHA-256 |', '| --- | --- | --- | --- | --- |')
    for (const source of sources) markdown.push('| ' + [source.sourcePath, source.anchor, source.label ?? '—',
      source.doi ?? '—', source.sha256].map(safeText).join(' | ') + ' |')
    markdown.push('')
  }
  const result = markdown.join('\n')
  if (options.manifest !== undefined && options.manifest.replace(/^\uFEFF/, '').replace(/\r\n/g, '\n') !== result)
    throw new Error('The sources manifest does not match this deck and its source files')
  return { markdown: result, deckSha256, slides }
}
