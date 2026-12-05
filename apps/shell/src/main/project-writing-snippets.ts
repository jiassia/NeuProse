import { createHash } from 'node:crypto'
import { posix } from 'node:path'
import { RuntimeError, type ConversationScope, type RuntimeToolContext, type RuntimeToolDefinition } from '../../../../packages/agent-runtime/src/types'
import { manuscriptParagraphs } from './project-fact-check'

type File = { path: string; actual: string }
const field = (maxLength: number) => ({ type: 'string', minLength: 1, maxLength })
const text = (value: unknown, max: number): value is string => typeof value === 'string' && !!value.trim() && value.length <= max
const invalid = (message: string): never => { throw new RuntimeError('INVALID_ARGUMENT', message) }
const versionOf = (bytes: Buffer) => 'disk:' + createHash('sha256').update(bytes).digest('hex')
export function writingSnippetTools(deps: {
  locate(scope: ConversationScope, path: unknown, right: 'read' | 'create'): File
  sourceText(scope: ConversationScope, file: File, page?: number, version?: unknown): Promise<{ text: string; source: string; version: string }>
  readDisk(scope: ConversationScope, file: File): Promise<Buffer>
  saveFile(path: string, contents: string, context: RuntimeToolContext): Promise<unknown>
}): RuntimeToolDefinition[] {
  const format = 'neuprose-writing-snippet/1'
  const validateCard = (value: unknown): value is { format: string; purpose: string; path: string; version: string; quote: string; page?: number } => {
    if (!value || typeof value !== 'object') return false
    const v = value as Record<string, unknown>
    return v.format === format && text(v.purpose, 240) && text(v.path, 4096) && text(v.version, 512) && text(v.quote, 4000) &&
      (v.page === undefined || (typeof v.page === 'number' && Number.isInteger(v.page) && v.page > 0 && v.page <= 100000))
  }
  const pathField = field(4096), versionField = field(512)
  return [{
    name: 'folder_save_excerpt', effect: 'write',
    description: 'Save a user-selected exact paragraph with its purpose and verified origin as a searchable, portable .snippet.json in this workspace. Use the version from folder_read; use page for a PDF. Does not change the source.',
    inputSchema: { type: 'object', additionalProperties: false, required: ['output', 'purpose', 'path', 'version', 'quote'],
      properties: { output: pathField, purpose: field(240), path: pathField, version: versionField, quote: field(4000), page: { type: 'integer', minimum: 1, maximum: 100000 } } },
    async execute(input, ctx) {
      const card = { ...input, format }
      if (!validateCard(card) || !text(input.output, 4096) || !input.output.endsWith('.snippet.json')) return invalid('Select a paragraph, its source version and a new .snippet.json file.')
      const file = deps.locate(ctx.scope, card.path, 'read')
      const read = await deps.sourceText(ctx.scope, file, card.page, card.version)
      if (!manuscriptParagraphs(read.text, /\.docx$/i.test(file.path) && read.source === 'editor').some(line => line.includes(card.quote)))
        throw new RuntimeError('CONFLICT', 'The excerpt does not occur in this source paragraph.')
      const record = { format, purpose: card.purpose, path: file.path, version: read.version, quote: card.quote, ...(card.page ? { page: card.page } : {}) }
      if (ctx.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Excerpt cancelled.')
      const receipt = await deps.saveFile(input.output, JSON.stringify(record, null, 2) + '\n', ctx)
      return { ...(receipt as object), sources: [{ path: file.path, absolutePath: file.actual, version: read.version, ...(card.page ? { page: card.page } : {}) }] }
    },
  }, {
    name: 'folder_reuse_excerpt', effect: 'write',
    description: 'Publish an independent editable Markdown copy of a saved excerpt. Pass the inspected .snippet.json version. Preserve the original passage by default, or supply adapted text that will be marked as adapted. If the source has changed, ask the user before explicitly using the archived quote. The exported copy retains the original relative link and version independently of the snippet.',
    inputSchema: { type: 'object', additionalProperties: false, required: ['snippet', 'version', 'output', 'language'],
      properties: { snippet: pathField, version: versionField, output: pathField, language: { enum: ['zh', 'en'], type: 'string' }, adapted: field(8000), useArchived: { type: 'boolean' } } },
    async execute(input, ctx) {
      if (!text(input.snippet, 4096) || !input.snippet.endsWith('.snippet.json') || !text(input.output, 4096) || !/\.md$/i.test(input.output) ||
          !['zh', 'en'].includes(String(input.language)) || (input.adapted !== undefined && !text(input.adapted, 8000))) return invalid('Select a saved snippet and a new Markdown output.')
      const source = deps.locate(ctx.scope, input.snippet, 'read'), bytes = await deps.readDisk(ctx.scope, source)
      if (bytes.length > 64000 || versionOf(bytes) !== input.version) throw new RuntimeError('CONFLICT', 'Read the current snippet version again.')
      let card: unknown
      try { card = JSON.parse(bytes.toString('utf8')) } catch { return invalid('Invalid excerpt file.') }
      if (!validateCard(card)) return invalid('Invalid excerpt format.')
      const file = deps.locate(ctx.scope, card.path, 'read')
      let current = false
      try {
        const read = await deps.sourceText(ctx.scope, file, card.page)
        current = read.version === card.version && manuscriptParagraphs(read.text, /\.docx$/i.test(file.path) && read.source === 'editor').some(line => line.includes(card.quote))
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error
      }
      if (!current && input.useArchived !== true) throw new RuntimeError('CONFLICT', 'The original has changed or is unavailable. Confirm before using the archived excerpt.')
      if (ctx.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Excerpt cancelled.')
      const out = deps.locate(ctx.scope, input.output, 'create'), zh = input.language === 'zh', adapted = typeof input.adapted === 'string' && input.adapted !== card.quote
      const link = posix.relative(posix.dirname(out.path), file.path).split('/').map(encodeURIComponent).join('/') + (card.page ? '#page=' + card.page : '')
      const label = adapted ? (zh ? '已改写' : 'Adapted') : (zh ? '原文摘录' : 'Verbatim excerpt')
      const content = [adapted ? String(input.adapted) : card.quote, '', '---', '', label + ' · ' + (current ? (zh ? '已核对来源' : 'Checked source') : (zh ? '使用存档版本' : 'Archived version')),
        '[' + file.path.replace(/[\\\[\]]/g, '\\$&') + '](<' + link + '>) · `' + card.version.replaceAll('`', '') + '`', ''].join('\n')
      const receipt = await deps.saveFile(out.path, content, ctx)
      return { ...(receipt as object), adapted, current, sources: [{ path: source.path, absolutePath: source.actual, version: versionOf(bytes) }] }
    },
  }]
}
