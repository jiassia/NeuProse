import type { DocumentTabKind } from '../shared/tabs-api'

export const DOCUMENT_EXTENSIONS = {
  docs: ['docx', 'doc', 'dot', 'odt', 'ott', 'hwpx', 'hwp'],
  sheets: ['xlsx', 'xlsm', 'xls', 'csv', 'tsv', 'ods', 'ots'],
  slides: ['pptx', 'ppt', 'odp', 'otp'],
  pdf: ['pdf'],
  markdown: ['md', 'markdown', 'txt', 'json'],
  latex: ['tex'],
} as const satisfies Record<DocumentTabKind, readonly string[]>

export const ALL_DOCUMENT_EXTENSIONS = Object.values(DOCUMENT_EXTENSIONS).flat()
const matcher = (values: readonly string[]) => new RegExp(`\\.(?:${values.join('|')})$`, 'i')
const DOCX_RE = matcher(DOCUMENT_EXTENSIONS.docs)
const XLSX_RE = matcher(DOCUMENT_EXTENSIONS.sheets)
const PPTX_RE = matcher(DOCUMENT_EXTENSIONS.slides)
const PDF_RE = matcher(DOCUMENT_EXTENSIONS.pdf)
const TEXT_RE = matcher(DOCUMENT_EXTENSIONS.markdown)
const LATEX_RE = matcher(DOCUMENT_EXTENSIONS.latex)

export { DOCX_RE, XLSX_RE, PPTX_RE, PDF_RE, TEXT_RE, LATEX_RE }

export function appForPath(path: string): DocumentTabKind | undefined {
  if (DOCX_RE.test(path)) return 'docs'
  if (XLSX_RE.test(path)) return 'sheets'
  if (PPTX_RE.test(path)) return 'slides'
  if (PDF_RE.test(path)) return 'pdf'
  if (TEXT_RE.test(path)) return 'markdown'
  if (LATEX_RE.test(path)) return 'latex'
  return undefined
}

export function renameStaysInApp(from: string, newName: string): boolean {
  const current = appForPath(from)
  if (!current) return true
  return appForPath(newName) === current
}
