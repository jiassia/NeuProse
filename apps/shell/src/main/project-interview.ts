import { RuntimeError, type ConversationScope, type RuntimeToolContext, type RuntimeToolDefinition } from '../../../../packages/agent-runtime/src/types'

type Turn = { id: string; text: string }
const field = (maxLength: number) => ({ type: 'string', minLength: 1, maxLength })
const list = (maxItems: number, maxLength: number) => ({ type: 'array', maxItems, items: field(maxLength) })
const plain = (value: unknown, max: number): value is string => typeof value === 'string' && !!value.trim() && value.length <= max
const bullet = (value: string) => value.replace(/\r?\n/g, '\n  ')
const heading = (value: string) => value.replace(/[\r\n]+/g, ' ')
const invalid = (message: string): never => { throw new RuntimeError('INVALID_ARGUMENT', message) }

export function projectInterviewTools(deps: {
  turns(scope: ConversationScope): Turn[]
  saveFile(path: string, content: string, context: RuntimeToolContext): Promise<unknown>
}): RuntimeToolDefinition[] {
  return [{
    name: 'folder_interview_answers', effect: 'read',
    description: 'List the original user answers in this folder conversation, including later corrections or instructions to skip a question. Use their actual IDs and verbatim excerpts when saving a text interview. Ask one optional question at a time and stop when the writer requests it.',
    inputSchema: { type: 'object', additionalProperties: false, properties: { offset: { type: 'integer', minimum: 0 } } },
    async execute(input, ctx) {
      const turns = deps.turns(ctx.scope), offset = input.offset ?? 0
      if (typeof offset !== 'number' || !Number.isInteger(offset) || offset < 0 || offset > turns.length) return invalid('Invalid interview offset.')
      const answers = turns.slice(offset, offset + 12).map(turn => ({ id: turn.id, text: turn.text.slice(0, 4000), truncated: turn.text.length > 4000 }))
      return { answers, ...(offset + answers.length < turns.length ? { nextOffset: offset + answers.length } : {}) }
    },
  }, {
    name: 'folder_create_interview_notes', effect: 'write',
    description: 'Save an editable Markdown interview from original user turns in this conversation only. Quote only exact user wording and prefer the latest correction. Keep interpretations separate from the original answers. Put unresolved names or facts in the separate unconfirmed list. Omit skipped questions. Always create a new file.',
    inputSchema: { type: 'object', additionalProperties: false, required: ['output', 'title', 'answers', 'unconfirmed', 'language'], properties: {
      output: field(4096), title: field(180), language: { enum: ['zh', 'en'], type: 'string' }, unconfirmed: list(40, 300),
      answers: { type: 'array', minItems: 1, maxItems: 40, items: { type: 'object', additionalProperties: false,
        required: ['turn', 'quote', 'topic'], properties: { turn: field(160), quote: field(4000), topic: field(180), interpretation: field(1000) } } } } },
    async execute(input, ctx) {
      if (!plain(input.output, 4096) || !/\.md$/i.test(input.output) || !plain(input.title, 180) ||
          !['zh', 'en'].includes(String(input.language)) || !Array.isArray(input.answers) || !input.answers.length || input.answers.length > 40 ||
          !Array.isArray(input.unconfirmed) || input.unconfirmed.length > 40 || input.unconfirmed.some(value => !plain(value, 300)))
        return invalid('Choose a Markdown output, title, interview answers and any unconfirmed details.')
      const turns = new Map(deps.turns(ctx.scope).map(turn => [turn.id, turn.text]))
      const zh = input.language === 'zh', lines = ['# ' + heading(input.title)]
      for (const item of input.answers) {
        if (!item || !plain(item.turn, 160) || !plain(item.quote, 4000) || !plain(item.topic, 180) ||
            (item.interpretation !== undefined && !plain(item.interpretation, 1000)) || !turns.get(item.turn)?.includes(item.quote))
          throw new RuntimeError('CONFLICT', 'The quoted answer does not match an original user message in this conversation.')
        lines.push('', '## ' + heading(item.topic), '', ...item.quote.split(/\r\n|\n|\r/).map((line: string) => '> ' + line),
          '', (zh ? '原话记录' : 'Original answer') + ' `' + item.turn + '`')
        if (item.interpretation) lines.push('', (zh ? '整理意见' : 'Interpretation') + ' — ' + item.interpretation)
      }
      if (input.unconfirmed.length) lines.push('', '## ' + (zh ? '待确认' : 'To confirm'), '', ...input.unconfirmed.map(value => '- ' + bullet(value)))
      return deps.saveFile(input.output, lines.join('\n') + '\n', ctx)
    },
  }]
}
