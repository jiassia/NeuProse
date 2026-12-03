import {
  File,
  FileCode2,
  FileSearch2,
  FileText,
  Presentation,
  Sigma,
  Table2,
  type LucideIcon,
} from 'lucide-react'

export type HomeModule = 'docs' | 'sheets' | 'slides' | 'markdown' | 'pdf' | 'latex'

const FILE_MODULES = new Map<string, HomeModule>()
const MODULE_EXTENSIONS: Record<HomeModule, string[]> = {
  docs: ['doc', 'docx', 'dot', 'dotx', 'docm', 'rtf', 'odt', 'ott', 'hwp', 'hwpx'],
  sheets: ['xls', 'xlsx', 'xlsm', 'csv', 'tsv', 'ods', 'ots'],
  slides: ['ppt', 'pptx', 'odp', 'otp'],
  markdown: ['md', 'markdown', 'txt', 'json'],
  pdf: ['pdf'],
  latex: ['tex', 'ltx', 'bib'],
}
const MODULE_ICONS: Record<HomeModule, LucideIcon> = {
  docs: FileText,
  sheets: Table2,
  slides: Presentation,
  markdown: FileCode2,
  pdf: FileSearch2,
  latex: Sigma,
}

for (const [module, extensions] of Object.entries(MODULE_EXTENSIONS) as [HomeModule, string[]][]) {
  for (const ext of extensions) FILE_MODULES.set(ext, module)
}

export function moduleOfExt(ext: string): HomeModule | undefined {
  return FILE_MODULES.get(ext.toLowerCase().replace(/^\./, ''))
}

export function FileBadge({ ext, size }: { ext: string; size: number }) {
  const module = moduleOfExt(ext)
  const Icon = module ? MODULE_ICONS[module] : File
  return <Icon size={size} strokeWidth={1.75} aria-hidden="true" focusable="false" />
}
