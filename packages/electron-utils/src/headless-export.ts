export type HeadlessExportModule = 'docs' | 'sheets' | 'slides' | 'markdown' | 'html'

export type HeadlessExportFormat = 'pdf' | 'docx' | 'html' | 'md'

export const HEADLESS_TARGETS: Record<HeadlessExportModule, readonly HeadlessExportFormat[]> = {
  docs: ['pdf', 'html', 'md'],
  sheets: ['pdf'],
  slides: ['pdf'],
  markdown: ['pdf'],
  html: ['pdf', 'docx'],
}

const ALL_TARGETS: readonly HeadlessExportFormat[] = ['pdf', 'docx', 'html', 'md']

export interface HeadlessExportTarget {
  outPath: string
  format: HeadlessExportFormat
}

export const HEADLESS_EXPORT_FLAG = '--headless-export'

export const HEADLESS_EXIT = {
  success: 0,
  badArgs: 1,
  inputError: 2,
  conversionFailure: 3,
} as const

export type HeadlessExitCode = (typeof HEADLESS_EXIT)[keyof typeof HEADLESS_EXIT]

export interface HeadlessExportRequest {

  input: string
  targetFormat: HeadlessExportFormat

  outPath: string

  json: boolean
}

export type HeadlessArgvParse =
  | { kind: 'none' }
  | { kind: 'ok'; request: HeadlessExportRequest }
  | { kind: 'error'; json: boolean; message: string }

export type HeadlessExportOutcome =
  | { ok: true; input: string; outPath: string }
  | { ok: false; code: Exclude<HeadlessExitCode, 0>; message: string }

const MODULE_BY_EXTENSION: ReadonlyArray<readonly [RegExp, HeadlessExportModule]> = [
  [/\.docx$/i, 'docs'],
  [/\.(xlsx|xlsm|xls|csv|tsv)$/i, 'sheets'],
  [/\.pptx$/i, 'slides'],
  [/\.(md|markdown)$/i, 'markdown'],
  [/\.(html|htm)$/i, 'html'],
]

export function headlessModuleFor(inputPath: string): HeadlessExportModule | null {
  for (const [pattern, module] of MODULE_BY_EXTENSION) if (pattern.test(inputPath)) return module
  return null
}

export const HEADLESS_SUPPORTED_EXTENSIONS =
  '.docx, .xlsx, .xlsm, .xls, .csv, .pptx, .md, .markdown, .html, .htm'

function readOption(argv: readonly string[], index: number, flag: string): string | null {
  const arg = argv[index] ?? ''
  if (arg.startsWith(`${flag}=`)) return arg.slice(flag.length + 1)
  const next = argv[index + 1]

  return next === undefined || next.startsWith('--') ? null : next
}

function consumesNext(argv: readonly string[], index: number, flag: string): boolean {
  return !(argv[index] ?? '').startsWith(`${flag}=`)
}

export function parseHeadlessExportArgv(argv: readonly string[]): HeadlessArgvParse {
  const flagAt = argv.findIndex(
    (arg) => arg === HEADLESS_EXPORT_FLAG || arg.startsWith(`${HEADLESS_EXPORT_FLAG}=`),
  )
  if (flagAt === -1) return { kind: 'none' }
  const json = argv.includes('--json')
  const fail = (message: string): HeadlessArgvParse => ({ kind: 'error', json, message })

  let input: string | null = null
  let to: string | null = null
  let outPath: string | null = null

  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i] ?? ''
    if (arg === HEADLESS_EXPORT_FLAG || arg.startsWith(`${HEADLESS_EXPORT_FLAG}=`)) {
      input = readOption(argv, i, HEADLESS_EXPORT_FLAG)
      if (input === null) return fail(`${HEADLESS_EXPORT_FLAG} needs an input file`)
      if (consumesNext(argv, i, HEADLESS_EXPORT_FLAG)) i++
      continue
    }
    if (arg === '--to' || arg.startsWith('--to=')) {
      to = readOption(argv, i, '--to')
      if (to === null) return fail('--to needs a target format')
      if (consumesNext(argv, i, '--to')) i++
      continue
    }
    if (arg === '--out' || arg.startsWith('--out=')) {
      outPath = readOption(argv, i, '--out')
      if (outPath === null) return fail('--out needs an output path')
      if (consumesNext(argv, i, '--out')) i++
      continue
    }
  }

  if (!input) return fail(`${HEADLESS_EXPORT_FLAG} needs an input file`)
  if (!to) return fail(`--to is required (${ALL_TARGETS.join(', ')})`)
  const targetFormat = ALL_TARGETS.find((f) => f === to.toLowerCase())
  if (!targetFormat) {
    return fail(`unsupported target format "${to}" (${ALL_TARGETS.join(', ')})`)
  }
  if (!outPath) return fail('--out is required')

  return { kind: 'ok', request: { input, targetFormat, outPath, json } }
}

export function headlessSummary(outcome: HeadlessExportOutcome): string {
  return outcome.ok
    ? `Exported ${outcome.input} to ${outcome.outPath}`
    : `Export failed: ${outcome.message}`
}

export function formatHeadlessEnvelope(outcome: HeadlessExportOutcome, json: boolean): string {
  const summary = headlessSummary(outcome).replace(/\s*[\r\n]+\s*/g, ' ')
  if (!json) return summary
  return JSON.stringify(
    outcome.ok
      ? { status: 'ok', summary, output_path: outcome.outPath }
      : { status: 'error', summary, error: outcome.message.replace(/\s*[\r\n]+\s*/g, ' ') },
  )
}

export function headlessExitCode(outcome: HeadlessExportOutcome): HeadlessExitCode {
  return outcome.ok ? HEADLESS_EXIT.success : outcome.code
}

export interface HeadlessExportReport {
  ok: boolean
  error?: string
}

export interface HeadlessWaitOptions {

  timeoutMs?: number
  pollMs?: number
}

export const headlessSleep = (ms: number): Promise<void> =>
  new Promise((resolve) => setTimeout(resolve, ms))

export async function pollUntilReady(
  ready: () => boolean,
  stallMessage: string | (() => string),
  { timeoutMs = 180_000, pollMs = 250 }: HeadlessWaitOptions = {},
): Promise<void> {
  const deadline = Date.now() + timeoutMs
  while (!ready()) {
    if (Date.now() > deadline) {
      throw new Error(typeof stallMessage === 'function' ? stallMessage() : stallMessage)
    }
    await headlessSleep(pollMs)
  }
}

export function documentFontsSettled(timeoutMs = 30_000): Promise<unknown> {
  if (typeof document === 'undefined' || !('fonts' in document)) return Promise.resolve()
  return Promise.race([document.fonts.ready, headlessSleep(timeoutMs)])
}

export async function runHeadlessRendererExport(
  outPath: string,
  waitUntilReady: () => Promise<void>,
  exportFile: (outPath: string) => Promise<boolean>,
): Promise<HeadlessExportReport> {
  try {
    await waitUntilReady()
    const ok = await exportFile(outPath)
    return ok ? { ok: true } : { ok: false, error: 'export did not produce a file' }
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) }
  }
}
