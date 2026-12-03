import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { cliErrorMessage, type CliJsonOk, type CliRunOutcome, type CliRunner } from './cli-runner'

async function withTempDir<T>(fn: (dir: string) => Promise<T>): Promise<T> {
  const dir = await mkdtemp(join(tmpdir(), 'neuprose-mcp-'))
  try {
    return await fn(dir)
  } finally {
    await rm(dir, { recursive: true, force: true })
  }
}

async function stage(dir: string, name: string, content: string): Promise<string> {
  const path = join(dir, name)
  await writeFile(path, content, 'utf8')
  return path
}

export async function createFileViaCli(
  runner: CliRunner,
  opts: {
    type: 'docx' | 'pptx' | 'xlsx'

    input: { name: string; content: string }
    out: string
    overwrite?: boolean
  },
): Promise<{ outcome: CliRunOutcome; summary: string; outputPath: string }> {
  return withTempDir(async (dir) => {
    const inputPath = await stage(dir, opts.input.name, opts.input.content)
    const args = ['create', '--type', opts.type, '--from', inputPath]
    return runCreate(runner, args, opts.out, opts.overwrite)
  })
}

export async function createPptxViaCli(
  runner: CliRunner,
  opts: { ops: unknown[]; out: string; overwrite?: boolean },
): Promise<{ outcome: CliRunOutcome; summary: string; outputPath: string }> {
  return withTempDir(async (dir) => {
    const opsPath = await stage(dir, 'ops.json', JSON.stringify(opts.ops))
    return runCreate(
      runner,
      ['create', '--type', 'pptx', '--ops', opsPath],
      opts.out,
      opts.overwrite,
    )
  })
}

async function runCreate(
  runner: CliRunner,
  baseArgs: string[],
  out: string,
  overwrite: boolean | undefined,
  runOptions?: { input: string },
): Promise<{ outcome: CliRunOutcome; summary: string; outputPath: string }> {
  const args = [...baseArgs, '--out', out, ...(overwrite ? ['--force'] : [])]
  const outcome = await runner.run(args, runOptions)
  if (!outcome.ok || !outcome.json || outcome.json.status !== 'ok') {
    throw new Error(cliErrorMessage(outcome))
  }
  return { outcome, summary: outcome.json.summary, outputPath: outcome.json.output_path ?? out }
}

export async function readDocxTextViaCli(runner: CliRunner, path: string): Promise<string> {
  const outcome = await runner.run(['docs', 'read', path, '--full'])
  if (!outcome.ok || !outcome.json || outcome.json.status !== 'ok') {
    throw new Error(cliErrorMessage(outcome))
  }
  const items = (outcome.json.detail?.items ?? []) as Array<{ text?: string }>
  return items
    .map((item) => String(item.text ?? ''))
    .join('\n')
    .replace(/\n+$/, '')
}

export async function readDocxPropertiesViaCli(
  runner: CliRunner,
  path: string,
): Promise<Record<string, unknown>> {
  const outcome = await runner.run(['docs', 'read', path, '--properties'])
  if (!outcome.ok || !outcome.json || outcome.json.status !== 'ok') {
    throw new Error(cliErrorMessage(outcome))
  }
  const properties = outcome.json.detail?.properties
  if (typeof properties !== 'object' || properties === null) {
    throw new Error('docs read returned no properties detail')
  }
  return properties as Record<string, unknown>
}

export async function mergeTemplateViaCli(
  runner: CliRunner,
  opts: {
    templatePath: string
    data: Record<string, unknown>
    out: string
    overwrite?: boolean
    strict?: boolean
  },
): Promise<CliJsonOk> {
  return withTempDir(async (dir) => {
    const dataPath = await stage(dir, 'data.json', JSON.stringify(opts.data))
    const args = [
      'merge',
      opts.templatePath,
      '--data',
      dataPath,
      '--out',
      opts.out,
      ...(opts.overwrite ? ['--force'] : []),
      ...(opts.strict ? ['--strict'] : []),
    ]
    const outcome = await runner.run(args)
    if (!outcome.ok || !outcome.json || outcome.json.status !== 'ok') {
      throw new Error(cliErrorMessage(outcome))
    }
    return outcome.json
  })
}

export async function sheetLinksViaCli(
  runner: CliRunner,
  opts: {
    path: string
    update?: boolean
    break?: number[]
    out?: string
    overwrite?: boolean
  },
): Promise<CliJsonOk> {
  const args = ['sheet', 'links', opts.path]
  if (opts.break !== undefined) args.push('--break', opts.break.join(','))
  else if (opts.update) args.push('--update')
  if (opts.out !== undefined) args.push('--out', opts.out, ...(opts.overwrite ? ['--force'] : []))
  const outcome = await runner.run(args)
  if (!outcome.ok || !outcome.json || outcome.json.status !== 'ok') {
    throw new Error(cliErrorMessage(outcome))
  }
  return outcome.json
}

export async function convertViaCli(
  runner: CliRunner,
  opts: {
    path: string
    to: string
    out?: string
    overwrite?: boolean
    password?: string
    sheet?: string
  },
): Promise<CliJsonOk> {
  const args = [
    'convert',
    opts.path,
    '--to',
    opts.to,
    ...(opts.out !== undefined ? ['--out', opts.out] : []),
    ...(opts.overwrite ? ['--force'] : []),
    ...(opts.password !== undefined ? ['--password', opts.password] : []),
    ...(opts.sheet !== undefined ? ['--sheet', opts.sheet] : []),
    '--json',
  ]
  const outcome = await runner.run(args)
  if (!outcome.ok || !outcome.json || outcome.json.status !== 'ok') {
    throw new Error(cliErrorMessage(outcome))
  }
  return outcome.json
}

export async function docsCheckViaCli(runner: CliRunner, path: string): Promise<CliJsonOk> {
  const outcome = await runner.run(['docs', 'check', path, '--json'])
  if (!outcome.ok || !outcome.json || outcome.json.status !== 'ok') {
    throw new Error(cliErrorMessage(outcome))
  }
  return outcome.json
}
