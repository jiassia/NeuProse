import { randomUUID } from 'node:crypto'
import { mkdirSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { basename, extname, isAbsolute, join, resolve } from 'node:path'
import { assertAllowed, readInput, type PathContext } from '../fs'
import { CliError, EXIT } from '../result'
import { exportViaApp } from './app-export'
import { rasterizePdf } from './slide-spec'

export const RENDERABLE = [
  'pdf',
  'docx',
  'xlsx',
  'xlsm',
  'csv',
  'pptx',
  'md',
  'markdown',
  'html',
  'htm',
]

export interface RenderOptions {
  outDir: string
  scale: number

  only?: number

  range?: { flag: string; oneBased: boolean }
  log: (message: string) => void
}

export interface RenderedFile {
  page: number
  path: string
  width: number
  height: number
}

export function parseScale(raw: string | undefined): number {
  const scale = raw === undefined ? 1 : Number(raw)
  if (!(scale > 0 && scale <= 4))
    throw new CliError(EXIT.usage, '--scale must be between 0 and 4', undefined, {
      reason: 'invalid_argument',
    })
  return scale
}

export function outputDirectory(spec: string | undefined, ctx: PathContext): string {
  if (!spec)
    throw new CliError(EXIT.usage, 'missing --out <directory>', undefined, {
      reason: 'missing_argument',
    })
  const dir = isAbsolute(spec) ? spec : resolve(ctx.cwd, spec)
  return assertAllowed(dir, ctx.env, 'write')
}

export async function renderToPngs(
  path: string,
  ctx: PathContext,
  opts: RenderOptions,
): Promise<RenderedFile[]> {
  const ext = extname(path).slice(1).toLowerCase()
  if (!RENDERABLE.includes(ext)) {
    throw new CliError(
      EXIT.usage,
      `cannot render .${ext || '?'}`,
      { supported: RENDERABLE },
      { reason: 'unsupported' },
    )
  }
  const tmpPdf = ext === 'pdf' ? null : join(tmpdir(), `neuprose-render-${randomUUID()}.pdf`)
  try {
    if (tmpPdf) await exportViaApp(path, 'pdf', tmpPdf, { env: ctx.env, log: opts.log })
    const pages = await rasterizePdf(readInput(tmpPdf ?? path), opts.scale, opts.only, opts.range)
    mkdirSync(opts.outDir, { recursive: true })
    const stem = basename(path, extname(path))
    return pages.map((p) => {
      const out = join(opts.outDir, `${stem}-${String(p.index + 1).padStart(2, '0')}.png`)
      writeFileSync(out, p.png)
      return { page: p.index, path: out, width: p.width, height: p.height }
    })
  } finally {
    if (tmpPdf) rmSync(tmpPdf, { force: true })
  }
}
