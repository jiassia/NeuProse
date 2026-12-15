import { posix } from 'node:path'
import { lstat, opendir } from 'node:fs/promises'
import type { Lang } from '@neuprose/i18n'
import { RuntimeError, type ConversationScope, type RuntimeResearchPresentation, type RuntimeToolContext, type RuntimeToolDefinition } from '../../../../packages/agent-runtime/src/types'
import { manuscriptParagraphs } from './project-fact-check'
import {
  isResearchManuscript, researchSourceRole, selectResearchSourceRoles, MAX_RESEARCH_REFERENCES,
  type ResearchSourceRoleLedger, type ResearchSourceSelection,
} from './research-source-roles'

type Search = { results: { url: string; title: string; snippet: string; publishedAt?: string }[]; retrievedAt?: string }
const field = (maxLength: number) => ({ type: 'string', minLength: 1, maxLength })
const invalid = (message: string): never => { throw new RuntimeError('INVALID_ARGUMENT', message) }
const oneLine = (text: string) => text.replace(/[\r\n]+/g, ' ')
const escapeLabel = (text: string) => oneLine(text).replace(/[\\[\]]/g, '\\$&')

export type ResearchSourceBasket = Pick<RuntimeResearchPresentation, 'sourcePaths' | 'sourceDirectories'>

export function researchBasketContains(basket: ResearchSourceBasket, path: string): boolean {
  return basket.sourcePaths.includes(path) || (basket.sourceDirectories?.some(directory =>
    directory === '.' || directory === path || path.startsWith(directory + '/')) ?? false)
}

/** Inventory only. Naming a file, or putting it next to a thesis, does not establish authorship. */
export function researchFolderIndexTool(
  locate: (scope: ConversationScope, path: unknown, right: 'read') => { path: string; actual: string },
  authority?: {
    ledger: ResearchSourceRoleLedger
    inheritedSelection?: (scope: ConversationScope) => ResearchSourceSelection | undefined
    getLanguage?: () => Lang
  },
  basket?: ResearchSourceBasket,
): RuntimeToolDefinition {
  return {
    name: 'folder_index_research_sources', effect: 'read',
    description: 'Inventory a mixed research folder and report user-authorized manuscript and reference roles. Omit role proposals to simply inventory. Supplying mainManuscript or references without an explicit user designation requests a host confirmation. Unassigned sources have no author identity.',
    inputSchema: { type: 'object', additionalProperties: false, properties: {
      mainManuscript: field(512), references: { type: 'array', maxItems: MAX_RESEARCH_REFERENCES, uniqueItems: true, items: field(512) },
    } },
    async execute(input, ctx) {
      if (input.references !== undefined && (!Array.isArray(input.references) || input.references.length > MAX_RESEARCH_REFERENCES))
        return invalid('Choose up to twenty reference sources')
      const main = input.mainManuscript === undefined ? null : locate(ctx.scope, input.mainManuscript, 'read').path
      const references = ((input.references as unknown[] | undefined) ?? []).map(value => locate(ctx.scope, value, 'read').path)
      if (main && references.includes(main)) return invalid('Choose a different path for each source role')
      const files = new Map<string, { path: string; format: string }>()
      const remember = (path: string) => {
        if (!researchSourceRole(path)) return
        files.set(path, { path, format: posix.extname(path).slice(1).toLowerCase() })
        if (files.size > 2000) throw new RuntimeError('PAYLOAD_LIMIT', 'Select a folder with at most 2000 research inputs')
      }
      for (const path of basket?.sourcePaths ?? []) {
        if (ctx.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Research inventory cancelled')
        const location = locate(ctx.scope, path, 'read')
        const stat = await lstat(location.actual)
        if (!stat.isFile() || locate(ctx.scope, path, 'read').actual !== location.actual)
          throw new RuntimeError('CONFLICT', 'A selected source file changed')
        remember(location.path)
      }
      const pending = basket ? [...(basket.sourceDirectories ?? [])] : ['.']
      const visited = new Set<string>()
      let inspected = 0
      while (pending.length) {
        const dir = pending.pop()!
        const location = locate(ctx.scope, dir, 'read')
        if (visited.has(location.path)) continue
        visited.add(location.path)
        for await (const entry of await opendir(location.actual)) {
          if (ctx.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Research inventory cancelled')
          if (++inspected > 20000) throw new RuntimeError('PAYLOAD_LIMIT', 'Select a smaller research folder')
          if (entry.name.startsWith('.') || entry.name.startsWith('~$') || entry.name === 'node_modules' || entry.isSymbolicLink()) continue
          const path = posix.join(location.path, entry.name)
          if (entry.isDirectory()) { pending.push(path); continue }
          if (!entry.isFile() || !researchSourceRole(path)) continue
          remember(locate(ctx.scope, path, 'read').path)
        }
        if (locate(ctx.scope, dir, 'read').actual !== location.actual) throw new RuntimeError('CONFLICT', 'Research folder changed')
      }
      const available = [...files.keys()]
      if (main && (!available.includes(main) || !isResearchManuscript(main)))
        return invalid('The proposed main manuscript must be an indexed research document')
      if (references.some(path => !available.includes(path))) return invalid('Choose references from the indexed files')
      const selection = await selectResearchSourceRoles({
        ledger: authority?.ledger, context: ctx, available, proposal: { mainManuscript: main, references },
        inherited: authority?.inheritedSelection?.(ctx.scope),
        language: authority?.getLanguage?.(),
      })
      if (ctx.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Research inventory cancelled')
      return {
        mainManuscript: selection.mainManuscript,
        references: selection.references,
        files: [...files.values()].sort((a, b) => a.path < b.path ? -1 : a.path > b.path ? 1 : 0)
          .map(file => ({ ...file, role: researchSourceRole(file.path, selection)! })),
      }
    },
  }
}
type Entry = { title: string; href: string; quote: string; kind: 'search-snippet' | 'local-excerpt'; chapters: string[]; version?: string; published?: string; retrieved?: string }
export function sourceBasketTool(deps: {
  search(scope: ConversationScope, receipt: string): Search | undefined
  locate(scope: ConversationScope, path: unknown, right: 'read'): { path: string; actual: string }
  sourceText(scope: ConversationScope, location: { path: string; actual: string }, page?: number, version?: unknown): Promise<{ text: string; source: string; version: string }>
  saveFile(path: string, contents: string, context: RuntimeToolContext): Promise<unknown>
}): RuntimeToolDefinition {
  return {
    name: 'folder_create_source_basket', effect: 'write',
    description: 'Save selected search hits and verified local passages as an editable Markdown source basket grouped by intended chapters. A web item uses its actual web_search receiptId and zero-based result index; it is identified as a search snippet, never as read full text. A local item uses path, version and an exact quote. Duplicate URLs are merged. Provide output, language and chapter for each selection.',
    inputSchema: { type: 'object', additionalProperties: false, required: ['output', 'language', 'items'], properties: {
      output: field(4096), language: { type: 'string', enum: ['zh', 'en'] }, items: { type: 'array', minItems: 1, maxItems: 30,
        items: { type: 'object', additionalProperties: false, required: ['chapter'], properties: { chapter: field(180),
          receiptId: field(180), index: { type: 'integer', minimum: 0, maximum: 19 }, path: field(4096), version: field(512),
          quote: field(1200), page: { type: 'integer', minimum: 1, maximum: 100000 } } } } } },
    async execute(input, ctx) {
      if (typeof input.output !== 'string' || !/\.md$/i.test(input.output) || !Array.isArray(input.items) || !input.items.length ||
          input.items.length > 30 || !['zh', 'en'].includes(String(input.language))) return invalid('Choose a new Markdown file and one to thirty sources.')
      const zh = input.language === 'zh', entries = new Map<string, Entry>(), sources = []
      for (const item of input.items) {
        if (ctx.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Source basket creation cancelled.')
        if (!item || typeof item.chapter !== 'string' || !item.chapter.trim() || item.chapter.length > 180) return invalid('Choose a chapter for each selection.')
        let key: string, entry: Entry
        if (item.receiptId !== undefined) {
          if (item.path !== undefined || typeof item.receiptId !== 'string' || !Number.isSafeInteger(item.index) || item.index < 0 || item.index > 19)
            return invalid('Choose a result from a web search in this conversation.')
          const search = deps.search(ctx.scope, item.receiptId), hit = search?.results[item.index]
          if (!hit) throw new RuntimeError('RESOURCE_NOT_FOUND', 'The search receipt or result is unavailable in this conversation.')
          const url = new URL(hit.url)
          if (!['http:', 'https:'].includes(url.protocol) || url.username || url.password) return invalid('This search result has no public source URL.')
          const href = url.href
          url.hash = ''
          for (const name of [...url.searchParams.keys()]) if (/^(utm_|fbclid$|gclid$)/i.test(name)) url.searchParams.delete(name)
          key = url.href
          entry = { title: hit.title, href, quote: hit.snippet, kind: 'search-snippet', chapters: [],
            ...(hit.publishedAt ? { published: hit.publishedAt } : {}), ...(search?.retrievedAt ? { retrieved: search.retrievedAt } : {}) }
        } else {
          if (typeof item.quote !== 'string' || !item.quote.trim() || item.quote.length > 1200 || typeof item.version !== 'string' ||
              (item.page !== undefined && (!Number.isSafeInteger(item.page) || item.page < 1 || item.page > 100000)))
            return invalid('Local excerpts require an exact quote and source version.')
          const file = deps.locate(ctx.scope, item.path, 'read')
          const value = await deps.sourceText(ctx.scope, file, item.page, item.version)
          const paragraphs = manuscriptParagraphs(value.text, /\.docx$/i.test(file.path) && value.source === 'editor')
          if (!paragraphs.some(line => line.includes(item.quote))) throw new RuntimeError('CONFLICT', 'The selected excerpt is absent from the source: ' + file.path)
          key = JSON.stringify([file.path, value.version, item.page, item.quote])
          const href = posix.relative(posix.dirname(input.output.replaceAll('\\', '/')), file.path).split('/').map(encodeURIComponent).join('/')
          entry = { title: file.path, href: href + (item.page ? '#page=' + item.page : ''), quote: item.quote, kind: 'local-excerpt', chapters: [], version: value.version }
          sources.push({ path: file.path, absolutePath: file.actual, version: value.version, ...(item.page ? { page: item.page } : {}) })
        }
        const row = entries.get(key) ?? entry
        if (!row.chapters.includes(item.chapter)) row.chapters.push(item.chapter)
        entries.set(key, row)
      }
      const lines = ['# ' + (zh ? '写作资料篮' : 'Writing sources')]
      for (const row of entries.values()) lines.push('', '## ' + escapeLabel(row.title), '',
        (zh ? '计划使用章节' : 'Chapters') + ' — ' + row.chapters.map(oneLine).join(' / '), '',
        (row.kind === 'search-snippet' ? (zh ? '搜索摘要' : 'Search snippet') : (zh ? '已核对原文' : 'Verified local excerpt')) +
          ' · [' + escapeLabel(row.title) + '](<' + row.href.replaceAll('>', '%3E') + '>)',
        ...(row.kind === 'search-snippet' ? [(zh ? '发布日期' : 'Publication date') + ' — ' + (row.published ?? (zh ? '未提供' : 'Unavailable'))] : []),
        ...(row.retrieved ? [(zh ? '检索于' : 'Retrieved') + ' ' + row.retrieved] : []), ...(row.version ? [row.version] : []),
        '', ...row.quote.split(/\r\n|\n|\r/).map(line => '> ' + line))
      const receipt = await deps.saveFile(input.output, lines.join('\n') + '\n', ctx)
      return { ...(receipt as Record<string, unknown>), entries: [...entries.values()], sources }
    },
  }
}
