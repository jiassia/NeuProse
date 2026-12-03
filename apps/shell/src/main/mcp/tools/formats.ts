export type SessionFamily = 'docx' | 'pptx' | 'xlsx'

export type EditorFamily = SessionFamily | 'md' | 'pdf'

export interface McpFormats {

  generate?: string

  save?: readonly string[]

  read?: string
}

export interface FormatFamily {
  family: EditorFamily

  label: string

  editorOpen: readonly string[]

  editorSave: readonly string[]

  editorExport: readonly string[]

  mcp?: McpFormats
}

export const FORMAT_FAMILIES: readonly FormatFamily[] = [
  {
    family: 'docx',
    label: 'Word document',

    editorOpen: ['docx', 'odt', 'ott', 'doc', 'dot', 'hwpx', 'hwp'],
    editorSave: ['docx'],
    editorExport: ['pdf'],
    mcp: { generate: 'docx', save: ['docx'], read: 'docx' },
  },
  {
    family: 'xlsx',
    label: 'spreadsheet',

    editorOpen: ['xlsx', 'xlsm', 'xls', 'csv', 'tsv', 'ods', 'ots'],

    editorSave: ['xlsx', 'xlsm', 'csv'],
    editorExport: ['pdf'],
    mcp: { generate: 'xlsx', save: ['xlsx'] },
  },
  {
    family: 'pptx',
    label: 'presentation',

    editorOpen: ['pptx', 'odp', 'otp'],
    editorSave: ['pptx'],
    editorExport: ['pdf'],
    mcp: { generate: 'pptx', save: ['pptx'] },
  },

  {
    family: 'md',
    label: 'Markdown document',
    editorOpen: ['md', 'markdown'],
    editorSave: ['md', 'markdown'],
    editorExport: ['docx', 'pdf'],
  },
  {
    family: 'pdf',
    label: 'PDF document',
    editorOpen: ['pdf'],
    editorSave: ['pdf'],

    editorExport: ['docx', 'xlsx', 'pptx'],

    mcp: { read: 'pdf' },
  },
]

const BY_FAMILY = new Map(FORMAT_FAMILIES.map((f) => [f.family, f]))

export function formatFamily(family: EditorFamily): FormatFamily {
  const found = BY_FAMILY.get(family)
  if (!found) throw new Error(`unknown format family "${family}"`)
  return found
}

export function familyLabel(family: EditorFamily): string {
  return formatFamily(family).label
}

export function generateExtension(family: SessionFamily): string {
  const ext = formatFamily(family).mcp?.generate
  if (!ext) throw new Error(`family "${family}" has no MCP generation format`)
  return ext
}

export function withSaveExtension(family: SessionFamily, filePath: string): string {
  const formats = formatFamily(family).mcp?.save ?? []
  const ext = filePath.toLowerCase().match(/\.([a-z0-9]+)$/)?.[1]
  if (ext === undefined) return `${filePath}.${formats[0] ?? family}`
  if (formats.includes(ext)) return filePath
  const wanted = formats.map((e) => `.${e}`).join(' or ')
  throw new Error(`a ${familyLabel(family)} session must be saved as ${wanted} (got ".${ext}")`)
}

export function capabilityReport(options: { generating?: boolean } = {}): Array<{
  family: EditorFamily
  label: string
  editor: { open: readonly string[]; save: readonly string[]; export: readonly string[] }
  mcp?: McpFormats
}> {
  const generating = options.generating !== false
  return FORMAT_FAMILIES.map((f) => {
    const mcp = f.mcp ? { ...f.mcp } : undefined
    if (mcp && !generating) delete mcp.generate
    return {
      family: f.family,
      label: f.label,
      editor: { open: f.editorOpen, save: f.editorSave, export: f.editorExport },
      ...(mcp && Object.keys(mcp).length > 0 ? { mcp } : {}),
    }
  })
}
