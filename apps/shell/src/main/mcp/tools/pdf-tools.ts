import { existsSync } from 'node:fs'
import { readFile } from 'node:fs/promises'
import { basename, extname, isAbsolute } from 'node:path'
import { z } from 'zod'
import { readPdfText } from '../../../../../pdf/src/main/read-text'
import type { McpToolDefinition } from '../mcp-server'

const PDF_EXT = '.pdf'

const MAX_TOTAL_CHARS = 80_000

export function parsePageList(spec: string, pageCount: number): number[] {
  const pages = new Set<number>()
  for (const part of spec.split(',')) {
    const trimmed = part.trim()
    if (!trimmed) continue
    const range = trimmed.match(/^(\d+)(?:\s*-\s*(\d+))?$/)
    if (!range) throw new Error(`invalid page "${trimmed}" — use "3" or "1-5,8"`)
    const from = Number(range[1])
    const to = range[2] === undefined ? from : Number(range[2])
    if (to < from) throw new Error(`invalid page range "${trimmed}" — end must not precede start`)
    for (let p = from; p <= to; p++) {
      if (p < 1 || p > pageCount) throw new Error(`page ${p} is out of range (1-${pageCount})`)
      pages.add(p)
    }
  }
  if (pages.size === 0) throw new Error('pages must list at least one page, e.g. "1-5,8"')
  return [...pages].sort((a, b) => a - b)
}

export function createPdfTools(): McpToolDefinition[] {
  return [
    {
      name: 'read_pdf',
      description:
        'Read a PDF file: page count, metadata (title/author), and per-page text with page size. ' +
        'Text is extracted in content order, so complex multi-column layouts may scramble the ' +
        'reading order. Scanned pages have no text layer and come back with empty text and ' +
        'hasTextLayer:false. Large documents are capped; use `pages` for a bounded read.',
      inputSchema: {
        path: z.string().describe('absolute path to a .pdf file'),
        pages: z
          .string()
          .optional()
          .describe('1-based pages to read, e.g. "3" or "1-5,8"; default is the whole document'),
      },
      handler: async (args) => {
        const filePath = String(args.path ?? '')
        if (!isAbsolute(filePath)) throw new Error('path must be absolute')
        if (extname(filePath).toLowerCase() !== PDF_EXT)
          throw new Error('path must point to a .pdf file')
        if (!existsSync(filePath)) throw new Error(`file not found: ${filePath}`)

        const bytes = new Uint8Array(await readFile(filePath))

        const open = () =>
          readPdfText(bytes, { charBudget: 0 }).catch(() => {
            throw new Error('could not open the PDF — it may be encrypted or corrupt')
          })

        const pageCount = (await open()).pageCount

        const spec = typeof args.pages === 'string' ? args.pages.trim() : ''
        const wanted = spec ? parsePageList(spec, pageCount) : undefined

        const doc = await readPdfText(bytes, {
          ...(wanted ? { pages: wanted } : {}),
          charBudget: MAX_TOTAL_CHARS,
        })
        return {
          path: filePath,
          name: basename(filePath),
          pageCount: doc.pageCount,
          info: doc.info,
          pages: doc.pages,
          truncated: doc.truncated,
        }
      },
    },
  ]
}
