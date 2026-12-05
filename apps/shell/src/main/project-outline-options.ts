import { posix } from 'node:path'
import { RuntimeError, type ConversationScope, type RuntimeToolContext, type RuntimeToolDefinition } from '../../../../packages/agent-runtime/src/types'
import { manuscriptParagraphs } from './project-fact-check'

type File = { path: string; actual: string }
const field = (maxLength: number) => ({ type: 'string', minLength: 1, maxLength })
const short = (value: unknown, max: number): value is string => typeof value === 'string' && !!value.trim() && value.length <= max && !/[\r\n\0]/.test(value)
const list = (value: unknown, max: number): value is string[] => Array.isArray(value) && value.length <= max && value.every(line => short(line, 300))
const strList = (maxItems: number) => ({ type: 'array', maxItems, items: field(300) })
const invalid = (message: string): never => { throw new RuntimeError('INVALID_ARGUMENT', message) }

export function outlineOptionsTool(deps: {
  locate(scope: ConversationScope, path: unknown, right: 'read' | 'create'): File
  sourceText(scope: ConversationScope, file: File, page?: number, version?: unknown): Promise<{ text: string; version: string; source: string }>
  saveFile(path: string, content: string, context: RuntimeToolContext): Promise<unknown>
}): RuntimeToolDefinition {
  return {
    name: 'folder_save_outline_options', effect: 'write',
    description: 'Compare three to five editorial angles in a single editable Markdown. Each needs a distinct question and outline, its audience, missing materials and zero or more versioned local quotations. Use empty sources for brainstorming without materials. After the author picks an angle, read the saved comparison and create their selected outline as a separate manuscript, keeping the other options.',
    inputSchema: { type: 'object', additionalProperties: false, required: ['output', 'language', 'options'], properties: {
      output: field(4096), language: { type: 'string', enum: ['zh', 'en'] }, options: { type: 'array', minItems: 3, maxItems: 5, items: {
        type: 'object', additionalProperties: false, required: ['question', 'audience', 'sections', 'missing', 'sources'], properties: {
          question: field(240), audience: field(200), sections: strList(10), missing: strList(8), sources: { type: 'array', maxItems: 3,
            items: { type: 'object', additionalProperties: false, required: ['path', 'version', 'quote'], properties: {
              path: field(4096), version: field(512), quote: field(1000), page: { type: 'integer', minimum: 1, maximum: 100000 } } } },
        } } } } },
    async execute(input, ctx) {
      if (!short(input.output, 4096) || !/\.md$/i.test(input.output) || !['zh', 'en'].includes(String(input.language)) ||
          !Array.isArray(input.options) || input.options.length < 3 || input.options.length > 5) return invalid('Choose 3–5 outlines and a new Markdown output.')
      const out = deps.locate(ctx.scope, input.output, 'create'), zh = input.language === 'zh'
      const lines = [zh ? '# 写作提纲对比' : '# Outline comparison'], sources = []
      const questions = new Set<string>(), structures = new Set<string>()
      const key = (s: string) => s.trim().normalize('NFC').toLowerCase()
      const cache = new Map<string, { lines: string[]; version: string }>()
      for (const option of input.options) {
        if (ctx.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Outline comparison cancelled.')
        if (!option || !short(option.question, 240) || !short(option.audience, 200) || !list(option.sections, 10) || option.sections.length < 2 ||
            !list(option.missing, 8) || !Array.isArray(option.sources) || option.sources.length > 3) return invalid('Each angle needs a question, audience, distinct structure, missing materials and sources.')
        const question = key(option.question), structure = JSON.stringify(option.sections.map(key))
        if (questions.has(question) || structures.has(structure)) return invalid('Give each angle a distinct central question and sequence of sections.')
        questions.add(question); structures.add(structure)
        lines.push('', '## ' + questions.size + '. ' + option.question, '', (zh ? '读者' : 'Audience') + ' · ' + option.audience, '',
          zh ? '### 提纲' : '### Outline', ...option.sections.map((s: string, i: number) => (i + 1) + '. ' + s), '', zh ? '### 现有材料' : '### Available material')
        if (!option.sources.length) lines.push(zh ? '尚无已核对的材料。' : 'No material has been verified.')
        for (const ref of option.sources) {
          if (!ref || !short(ref.quote, 1000) || !short(ref.version, 512) || (ref.page !== undefined && (!Number.isSafeInteger(ref.page) || ref.page < 1 || ref.page > 100000))) return invalid('Select a versioned local source and an exact quotation.')
          const file = deps.locate(ctx.scope, ref.path, 'read')
          const id = JSON.stringify([file.path, ref.page, ref.version])
          let material = cache.get(id)
          if (!material) {
            const read = await deps.sourceText(ctx.scope, file, ref.page, ref.version)
            material = { version: read.version, lines: manuscriptParagraphs(read.text, /\.docx$/i.test(file.path) && read.source === 'editor') }
            cache.set(id, material)
          }
          if (!material.lines.some(line => line.includes(ref.quote))) throw new RuntimeError('CONFLICT', 'The outline quotes a passage that is absent from ' + file.path)
          const href = posix.relative(posix.dirname(out.path), file.path).split('/').map(encodeURIComponent).join('/') + (ref.page ? '#page=' + ref.page : '')
          lines.push('- [' + file.path.replace(/[\\\[\]]/g, '\\$&') + '](<' + href + '>) · ' + material.version, '  > ' + ref.quote)
          sources.push({ path: file.path, absolutePath: file.actual, version: material.version, ...(ref.page ? { page: ref.page } : {}) })
        }
        lines.push('', zh ? '### 待补材料' : '### Missing material', ...option.missing.map((s: string) => '- ' + s))
        if (!option.missing.length) lines.push(zh ? '未列出。' : 'None listed.')
      }
      if (ctx.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Outline comparison cancelled.')
      const receipt = await deps.saveFile(out.path, lines.join('\n') + '\n', ctx)
      return { ...(receipt as object), options: questions.size, sources }
    },
  }
}
