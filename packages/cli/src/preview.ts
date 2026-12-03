import { flagBool, flagString, type ParsedArgs } from './args'
import { CliError, EXIT } from './result'

export function clipText(text: string, max: number): { text: string; truncated: boolean } {
  if (text.length <= max) return { text, truncated: false }
  return { text: `${text.slice(0, max)}…(+${text.length - max} chars)`, truncated: true }
}

export function previewChars(args: ParsedArgs, fallback: number): number {
  if (flagBool(args, 'full')) return Infinity
  const raw = flagString(args, 'max-chars')
  if (raw === undefined) return fallback
  const n = Number(raw)
  if (!Number.isInteger(n) || n < 1 || n > MAX_PREVIEW_CHARS)
    throw new CliError(
      EXIT.usage,
      `--max-chars must be a positive integer up to ${MAX_PREVIEW_CHARS} (got ${raw}); use --full for uncapped output`,
      undefined,
      {
        reason: 'invalid_argument',
      },
    )
  return n
}

export const MAX_PREVIEW_CHARS = 1_000_000
