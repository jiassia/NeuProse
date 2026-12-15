import { CliError, EXIT } from './result'

export interface ParsedArgs {
  positionals: string[]
  flags: Record<string, string | true>
  repeatedFlags?: Record<string, (string | true)[]>
}

export function parseArgs(
  argv: readonly string[],
  booleans: ReadonlySet<string> = new Set(),
): ParsedArgs {
  const positionals: string[] = []
  const flags: Record<string, string | true> = Object.create(null)
  const repeatedFlags: Record<string, (string | true)[]> = Object.create(null)
  const setFlag = (key: string, value: string | true) => {
    if (Object.hasOwn(flags, key)) {
      const occurrences = repeatedFlags[key] ?? (repeatedFlags[key] = [flags[key]!])
      occurrences.push(value)
    }
    flags[key] = value
  }
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i]
    if (arg === '--') {
      positionals.push(...argv.slice(i + 1))
      break
    }
    if (arg === '-h') {
      setFlag('help', true)
      continue
    }
    if (!arg.startsWith('--') || arg.length === 2) {
      positionals.push(arg)
      continue
    }
    const eq = arg.indexOf('=')
    if (eq !== -1) {
      const key = arg.slice(2, eq)
      const value = arg.slice(eq + 1)

      if (booleans.has(key)) {
        throw new CliError(
          EXIT.usage,
          `--${key} is a boolean flag; use --${key}, not --${key}=<value>`,
          undefined,
          { reason: 'invalid_argument' },
        )
      }
      setFlag(key, value)
      continue
    }
    const key = arg.slice(2)
    const next = argv[i + 1]
    if (!booleans.has(key) && next !== undefined && !next.startsWith('--')) {
      setFlag(key, next)
      i++
    } else {
      setFlag(key, true)
    }
  }
  return Object.keys(repeatedFlags).length ? { positionals, flags, repeatedFlags } : { positionals, flags }
}

export function flagString(args: ParsedArgs, name: string): string | undefined {
  const v = args.flags[name]
  return typeof v === 'string' ? v : undefined
}

export function flagBool(args: ParsedArgs, name: string): boolean {
  return args.flags[name] !== undefined
}
