import { execFile } from 'node:child_process'

export interface PrinterOption {
  name: string

  translation: string
  values: string[]
  defaultValue?: string
}

const OPTION_NAME_RE = /^[A-Za-z0-9_.+-]{1,64}$/
const OPTION_VALUE_RE = /^[A-Za-z0-9_.+-]{1,64}$/

export const DRIVER_OPTION_NAMES: readonly string[] = [
  'cupsPrintQuality',
  'ColorModel',
  'MediaType',
]

export function isValidOptionName(value: unknown): value is string {
  return typeof value === 'string' && OPTION_NAME_RE.test(value)
}

export function isValidOptionValue(value: unknown): value is string {
  return typeof value === 'string' && OPTION_VALUE_RE.test(value)
}

export function parseLpOptions(raw: string): PrinterOption[] {
  const out: PrinterOption[] = []
  for (const line of raw.split('\n')) {
    const m = /^([A-Za-z0-9_.+-]+)\/([^:\n]{1,128}):\s*(.+)$/.exec(line.trim())
    if (!m || m[1] === undefined || m[2] === undefined || m[3] === undefined) continue
    const name = m[1]
    const translation = m[2]
    const values: string[] = []
    let defaultValue: string | undefined
    for (const token of m[3].split(/\s+/)) {
      const isDefault = token.startsWith('*')
      const value = isDefault ? token.slice(1) : token
      if (!OPTION_VALUE_RE.test(value)) continue
      if (isDefault) defaultValue = value
      if (!values.includes(value)) values.push(value)
    }
    if (!OPTION_NAME_RE.test(name) || values.length === 0) continue
    out.push({
      name,
      translation: translation.trim(),
      values,
      ...(defaultValue ? { defaultValue } : {}),
    })
  }
  return out
}

export async function queryPrinterOptions(
  queue: string,
  execFileFn: typeof execFile = execFile,
): Promise<PrinterOption[]> {
  return new Promise((resolve) => {
    execFileFn('/usr/bin/lpoptions', ['-p', queue, '-l'], (err, stdout) => {
      if (err) resolve([])
      else resolve(parseLpOptions(String(stdout)))
    })
  })
}
