import { createHash } from 'node:crypto'
import { unescapeXml } from '@neuprose/pptx-engine'
import type { SceneSlide, SceneSource, TrustedLedger } from './scene-contract'

const namespace = 'urn:neuprose:presentation:source-excerpts:1'
const extUri = '{A2585BAE-89DB-428C-B466-3687DF3DB73A}'
const block = /<p:ext uri="\{A2585BAE-89DB-428C-B466-3687DF3DB73A\}"><np:excerpts xmlns:np="urn:neuprose:presentation:source-excerpts:1">([^<]*)<\/np:excerpts><\/p:ext>/
const privateLocation = /(?:file:\/\/|[A-Z]:[\\/]|\\\\[^\\\s]+\\|\/(?:Users|home)\/[^\s/]+\/)/i
const credential = /\b(?:api[_ -]?key|access[_ -]?token|password|authorization)\s*[:=]|\b(?:sk-[A-Za-z0-9_-]{12,}|ghp_[A-Za-z0-9]{16,})/i

/** Keep local paths and signed URL parameters out of published speaker-note citations. */
export function publishedSourceReference(source: SceneSource): string {
  const clean = (raw: string) => {
    const value = raw.trim()
    if (/^https?:\/\//i.test(value)) {
      try { const url = new URL(value); return url.origin + url.pathname } catch { return '' }
    }
    if (credential.test(value)) return ''
    return privateLocation.test(value) ? value.split(/[\\/]/).at(-1) ?? '' : value
  }
  return [clean(source.label), clean(source.locator)].filter(Boolean).join(': ')
}

export interface SlideSourceExcerpt {
  document: string
  excerpt: string
  version?: string
  tableRow?: number
  research?: ResearchLocation
}
export interface ResearchLocation {
  sourcePath: string
  sha256: string
  anchor: string
  label?: string
}
export function readResearchLocation(value: unknown): ResearchLocation | undefined {
  if (!value || typeof value !== 'object') return
  const { sourcePath, sha256, anchor, label } = value as Partial<ResearchLocation>
  if (typeof sourcePath !== 'string' || sourcePath.length > 512 || /[\\:]/u.test(sourcePath) || Array.from(sourcePath).some(c => c.charCodeAt(0) < 32) ||
      sourcePath.split('/').some(p => !p || p.startsWith('.')) || typeof sha256 !== 'string' || !/^[a-f0-9]{64}$/.test(sha256) ||
      typeof anchor !== 'string' || anchor.length > 256 || typeof label !== 'undefined' && (typeof label !== 'string' || label.length > 128)) return
  const ok = /\.pdf$/i.test(sourcePath) ? /^p\. [1-9]\d{0,5}$/.test(anchor)
    : /\.docx?$/i.test(sourcePath) ? /^block: (0|[1-9]\d{0,6})$/.test(anchor)
    : /\.xlsx$/i.test(sourcePath) ? /^[^\r\n]{1,31}![A-Z]{1,3}[1-9]\d{0,6}:[A-Z]{1,3}[1-9]\d{0,6}$/.test(anchor)
    : /\.csv$/i.test(sourcePath) ? /^range: [A-Z]{1,3}[1-9]\d{0,6}:[A-Z]{1,3}[1-9]\d{0,6}$/.test(anchor)
    : /\.(?:png|jpe?g|gif|bmp|webp)$/i.test(sourcePath) ? anchor === 'image'
    : /\.(?:tex|md)$/i.test(sourcePath) && /^line: [1-9]\d{0,6}$/.test(anchor)
  if (ok) return { sourcePath, sha256, anchor, ...(label ? { label } : {}) }
}
export function slideSourceExcerpts(
  ledger: TrustedLedger,
  page: SceneSlide,
  resolveClaimSource?: (sourceId: string) => ResearchLocation | undefined,
): SlideSourceExcerpt[] {
  if (ledger.sourceStatus !== 'source-grounded') return []
  const ids = new Set([...page.claimIds, ...page.elements.flatMap(element => element.claimIds)])
  const result: SlideSourceExcerpt[] = []
  const seen = new Set<string>()
  for (const claim of ledger.claims) {
    if (!ids.has(claim.id) || privateLocation.test(claim.text) || credential.test(claim.text)) continue
    for (const id of claim.sourceIds) {
      const source = ledger.sources.find(entry => entry.id === id)
      if (!source) continue
      const research = readResearchLocation(resolveClaimSource?.(id))
      if (!research && source.kind !== 'document' && source.kind !== 'attachment') continue
      const document = (research?.sourcePath ?? source.label).split(/[\\/]/).at(-1)?.trim().slice(0, 255)
      if (!document || credential.test(document) || /[?#]/.test(document)) continue
      const entry = { document, excerpt: claim.text.slice(0, 1200), ...(research ? { research } : {}),
        ...(source.snapshotRevision ? { version: createHash('sha256').update(source.snapshotRevision).digest('hex') } : {}),
        ...(claim.tableRow ? { tableRow: claim.tableRow.rowIndex + 1 } : {}) }
      const identity = JSON.stringify(entry)
      if (seen.has(identity)) continue
      seen.add(identity)
      result.push(entry)
      if (result.length === 48) return result
    }
  }
  return result
}

/** The presentation schema places the slide-level extension list last, after timing and other slide data. */
export function setSlideSourceExcerpts(suffix: string, excerpts: SlideSourceExcerpt[]): string {
  const clean = suffix.replace(block, '')
  if (!excerpts.length) return clean
  const escaped = JSON.stringify(excerpts).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
  const ext = '<p:ext uri="' + extUri + '"><np:excerpts xmlns:np="' + namespace + '">' + escaped + '</np:excerpts></p:ext>'
  if (/<\/p:extLst>\s*<\/p:sld>/.test(clean)) return clean.replace(/<\/p:extLst>(?=\s*<\/p:sld>)/, () => ext + '</p:extLst>')
  if (/<p:extLst\s*\/>\s*<\/p:sld>/.test(clean)) return clean.replace(/<p:extLst\s*\/>(?=\s*<\/p:sld>)/, () => '<p:extLst>' + ext + '</p:extLst>')
  return clean.replace(/<\/p:sld>/, () => '<p:extLst>' + ext + '</p:extLst></p:sld>')
}

export function readSlideSourceExcerpts(slideXml: string): SlideSourceExcerpt[] {
  const data = block.exec(slideXml)?.[1]
  if (!data || data.length > 512000) return []
  try {
    const records: unknown = JSON.parse(unescapeXml(data))
    if (!Array.isArray(records) || records.length > 48) return []
    return records.flatMap((record): SlideSourceExcerpt[] => {
      if (!record || typeof record.document !== 'string' || typeof record.excerpt !== 'string' ||
          record.document.length > 255 || record.excerpt.length > 1200) return []
      const research = readResearchLocation(record.research)
      return [{ document: record.document, excerpt: record.excerpt, ...(research ? { research } : {}),
        ...(typeof record.version === 'string' && /^[\da-f]{64}$/.test(record.version) ? { version: record.version } : {}),
        ...(Number.isSafeInteger(record.tableRow) && record.tableRow > 0 ? { tableRow: record.tableRow } : {}) }]
    })
  } catch { return [] }
}
