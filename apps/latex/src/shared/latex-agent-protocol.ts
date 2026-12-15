export const MAX_LATEX_SOURCE_CHARS = 32_000
export const MAX_LATEX_REPLACEMENT_CHARS = 64_000
export const MAX_LATEX_REPLY_CHARS = 16_000

export interface LatexModelAnswer {
  reply: string
  edit: { replacement: string } | null
}

/** Only the application chooses the target; the model may supply replacement text. */
export function parseLatexModelAnswer(raw: string): LatexModelAnswer | null {
  // JSON may use six characters for a single escaped UTF-16 code unit.
  if (raw.length > (MAX_LATEX_REPLACEMENT_CHARS + MAX_LATEX_REPLY_CHARS) * 6 + 256) return null
  const trimmed = raw.trim()
  const fenced = /^```(?:json)?\s*\r?\n([\s\S]*?)\r?\n```\s*$/i.exec(trimmed)
  let parsed: unknown
  try {
    parsed = JSON.parse(fenced ? fenced[1]! : trimmed) as unknown
  } catch {
    return null
  }
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return null
  const value = parsed as Record<string, unknown>
  if (Object.keys(value).some((key) => key !== 'reply' && key !== 'edit')) return null
  if (
    typeof value.reply !== 'string' ||
    !value.reply.trim() ||
    value.reply.length > MAX_LATEX_REPLY_CHARS
  )
    return null
  if (value.edit === null) return { reply: value.reply, edit: null }
  if (!value.edit || typeof value.edit !== 'object' || Array.isArray(value.edit)) return null
  const edit = value.edit as Record<string, unknown>
  if (
    Object.keys(edit).some((key) => key !== 'replacement') ||
    typeof edit.replacement !== 'string' ||
    edit.replacement.length > MAX_LATEX_REPLACEMENT_CHARS ||
    // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
    /[\u0000\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/u.test(
      edit.replacement,
    )
  )
    return null
  return { reply: value.reply, edit: { replacement: edit.replacement.replace(/\r\n?/g, '\n') } }
}
