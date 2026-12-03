import type { AgentToolDef } from './types'
import type { AgentSkill } from './skill'

const KB_CONTEXT_MAX_CHARS = 12_000

export interface KbFileInfo {

  path: string

  folder: string
  name: string
  ext: string
  sizeBytes: number
}

export interface KbSearchHit {
  path: string
  name: string
  ext: string
  folder: string

  snippet: string
}

export interface KbReadPage {
  text: string

  totalChars: number
  offset: number
}

export interface KnowledgeBaseDeps {

  listFiles(): KbFileInfo[]
  search(query: string, limit: number): Promise<KbSearchHit[]>

  read(path: string, offset: number): Promise<KbReadPage>

  alsoCitable?(): readonly string[]
}

const FILE_NAV_SCHEME = 'filenav://'

export function formatKbSize(bytes: number): string {
  if (bytes < 1024) return `${bytes}B`
  if (bytes < 1024 * 1024) return `${Math.round(bytes / 1024)}KB`
  return `${(bytes / 1024 / 1024).toFixed(1)}MB`
}

const KB_SYSTEM_PROMPT = `## Knowledge base
The user's starred files form a knowledge base; each turn's context
lists them (index | folder | file | type | size, with the absolute path).
- Use it only when the request refers to those files or their contents; drafting,
  rewriting or formatting the open document from the request alone never needs it.
- When the request touches the knowledge base, search it first (search_knowledge_base)
  and read the promising files (read_knowledge_file, paged by offset) before
  answering. Never answer corpus questions from file names alone.
- A full-text search matches literal words only: if it returns nothing, retry
  with synonyms or the other language before
  concluding the corpus does not cover the topic.
- Long files are paged: the result reports totalChars and the next offset; keep
  reading with offset while it matters.
- Cite what you used: right after a statement drawn from a file, write
  [file name](cite link) — copy the cite link exactly as the list or a search
  result gives it (it is already encoded). Cite ONLY links that appear there;
  never invent or edit one.
- Say so plainly when the knowledge base does not contain the answer.`

export function kbCiteHref(path: string): string {
  const encoded = encodeURIComponent(path)
    .replace(/%2F/g, '/')
    .replace(/\(/g, '%28')
    .replace(/\)/g, '%29')
  return FILE_NAV_SCHEME + encoded
}

const KB_EMPTY =
  'The knowledge base is empty (the user has starred no files). Do not search it again; work from the request and the open document.'

export function createKnowledgeBaseSkill(deps: KnowledgeBaseDeps): AgentSkill {
  const readTool: AgentToolDef = {
    name: 'read_knowledge_file',
    description:
      'Read a page of a knowledge-base file’s parsed text (docx/pdf/xlsx/pptx/text are parsed locally). ' +
      'Read offset=0 first; continue with the returned offset while totalChars says more remains.',
    inputSchema: {
      type: 'object',
      properties: {
        index: {
          type: 'integer',
          description: 'file index from the knowledge-base list (0-based)',
        },
        offset: { type: 'integer', description: 'character offset to read from; default 0' },
      },
      required: ['index'],
    },
  }
  const searchTool: AgentToolDef = {
    name: 'search_knowledge_base',
    description:
      'Full-text search over the knowledge base (the user’s starred files), for requests that refer to those files; not for writing or formatting from the request alone. ' +
      'Returns the matching files with a snippet around the first hit. Literal-word matching: ' +
      'retry with synonyms or the other language when it returns nothing.',
    inputSchema: {
      type: 'object',
      properties: {
        query: { type: 'string', description: 'search words' },
        limit: { type: 'integer', description: 'max results, default 8, at most 20' },
      },
      required: ['query'],
    },
  }
  const empty = () => deps.listFiles().length === 0
  return {
    id: 'knowledge-base',

    get systemPrompt() {
      return empty() ? '' : KB_SYSTEM_PROMPT
    },
    get tools() {
      return empty() ? [] : [readTool, searchTool]
    },
    buildContext: () => {
      const files = deps.listFiles()
      if (files.length === 0) return ''
      const plain = files.map(
        (f, i) => `${i} | ${f.folder} | ${f.name} | .${f.ext} | ${formatKbSize(f.sizeBytes)}`,
      )
      const paths = files.map((f, i) => `${i} = ${f.path}\n    cite: ${kbCiteHref(f.path)}`)
      const withPaths = `${plain.join('\n')}\n\nAbsolute paths and cite links:\n${paths.join('\n')}`

      const body =
        withPaths.length <= KB_CONTEXT_MAX_CHARS
          ? withPaths
          : `${plain.join('\n')}\n\n(The corpus is large; cite links come with search results.)`
      return `Knowledge base — the user's starred files (index | folder | file | type | size):\n${body}`
    },
    executeTool: async (call) => {
      if (deps.listFiles().length === 0) {
        return { output: KB_EMPTY, isError: true, summary: 'knowledge base empty' }
      }
      if (call.name === 'search_knowledge_base') {
        const query = typeof call.input.query === 'string' ? call.input.query : ''
        if (!query.trim()) {
          return { output: 'query must not be empty', isError: true, summary: 'search ""' }
        }
        const limitRaw = Number(call.input.limit)
        const limit = Number.isFinite(limitRaw)
          ? Math.min(Math.max(1, Math.floor(limitRaw)), 20)
          : 8
        const hits = await deps.search(query, limit)
        if (hits.length === 0)
          return { output: 'no match. Retry with synonyms or the other language.', summary: query }
        const lines = hits.map(
          (h) =>
            `${h.folder}/${h.name}\n  path: ${h.path}\n  cite: ${kbCiteHref(h.path)}\n  snippet: ${h.snippet}`,
        )
        return { output: lines.join('\n'), summary: `${query} → ${hits.length}` }
      }
      if (call.name === 'read_knowledge_file') {
        const files = deps.listFiles()
        const index = Number(call.input.index)
        const file = Number.isInteger(index) ? files[index] : undefined
        if (!file) {
          return {
            output: `no knowledge-base file at index ${call.input.index}`,
            isError: true,
            summary: `read #${call.input.index}`,
          }
        }
        const offsetRaw = Number(call.input.offset)
        const page = await deps.read(file.path, Number.isFinite(offsetRaw) ? offsetRaw : 0)
        const more = page.offset + page.text.length < page.totalChars
        return {
          output:
            `${file.folder}/${file.name} — characters ${page.offset}..${page.offset + page.text.length} of ${page.totalChars}` +
            (more ? ' (continue with offset)' : ' (end)') +
            `\n\n${page.text}`,
          summary: `${file.name}@${page.offset}`,
        }
      }
      return { output: `unknown tool: ${call.name}`, isError: true, summary: call.name }
    },
    verifyResponse: (response) => {
      const cited = [...response.matchAll(/\]\((filenav:\/\/[^)\s]+)\)/g)].map((m) => m[1]!)
      if (cited.length === 0) return null

      const known = new Set([
        ...deps.listFiles().map((f) => f.path),
        ...(deps.alsoCitable?.() ?? []),
      ])
      const unknown = cited.filter((href) => {
        const raw = href.slice(FILE_NAV_SCHEME.length)
        let decoded = raw
        try {
          decoded = decodeURIComponent(raw)
        } catch {

        }
        return !known.has(decoded)
      })
      if (unknown.length === 0) return null
      return (
        `These citations are not knowledge-base paths: ${unknown.join(', ')}. ` +
        'Cite only the cite links given verbatim in the knowledge-base list or a search result, or remove the citation.'
      )
    },
  }
}
