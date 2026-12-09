import { randomBytes } from 'node:crypto'
import { dirname, extname } from 'node:path'
import { fileURLToPath } from 'node:url'
import { generateImageTool, localMediaRoots } from '@neuprose/ai-search'
import {
  MAX_REMOTE_IMAGE_BYTES,
  fetchRemoteImage,
  readBodyCapped,
} from '@neuprose/electron-utils/remote-image'
import { flagBool, flagString } from '../args'
import { cliAiSettingsSource, prepareCloud } from '../cloud'
import { resolveInput, resolveOutput, writeOutput } from '../fs'
import type { CommandDef } from '../registry'
import { CliError, EXIT } from '../result'

const ASPECTS = ['1:1', '4:3', '16:9', '9:16', '3:4', '2:3', '3:2', 'auto']

const EXTS_BY_MIME: Record<string, readonly string[]> = {
  'image/png': ['png'],
  'image/jpeg': ['jpg', 'jpeg'],
  'image/webp': ['webp'],
  'image/gif': ['gif'],
}

export const imageCommand: CommandDef = {
  name: 'image',
  summary:
    'Generate an image from a prompt with the configured image provider and save it as a file.',
  usage: 'image <prompt> [--out <file>] [--aspect 16:9] [--ref <image>]... [--force]',
  options: [
    {
      name: 'out',
      value: 'file',
      description: 'where to save (default: generated-image-<time>.<ext> in cwd)',
    },
    {
      name: 'aspect',
      value: 'ratio',
      description: '1:1 | 4:3 | 16:9 | 9:16 | 3:4 | 2:3 | 3:2 | auto',
    },
    {
      name: 'ref',
      value: 'images',
      description: 'reference or edit-target images (paths or URLs), comma-separated',
    },
    { name: 'force', description: 'overwrite an existing output file' },
  ],
  async run(args, ctx) {
    const prompt = args.positionals.join(' ').trim()
    if (!prompt)
      throw new CliError(EXIT.usage, 'missing <prompt>', undefined, { reason: 'missing_argument' })
    const aspect = flagString(args, 'aspect')
    if (aspect && !ASPECTS.includes(aspect)) {
      throw new CliError(EXIT.usage, `--aspect must be one of ${ASPECTS.join(', ')}`, undefined, {
        reason: 'invalid_argument',
      })
    }
    const refs = (flagString(args, 'ref') ?? '')
      .split(',')
      .map((r) => r.trim())
      .filter(Boolean)

      .map((r) =>
        /^https?:\/\//i.test(r)
          ? r
          : resolveInput(r.startsWith('file:') ? fileURLToPath(r) : r, ctx),
      )

    const out = flagString(args, 'out')
    const force = flagBool(args, 'force')
    const stem = out ?? `generated-image-${stamp()}`
    const outExt = out ? extname(out).slice(1).toLowerCase() : ''

    const chosen = resolveOutput(out && outExt ? out : `${stem}.png`, ctx, { force, fresh: true })

    const chosenExt = outExt || 'png'
    const base = chosen.slice(0, -chosenExt.length)
    for (const ext of siblingExtensions(chosenExt)) {
      resolveOutput(`${base}${ext}`, ctx, { force, fresh: true })
    }
    await prepareCloud(ctx.env)

    const mediaRoots = localMediaRoots(
      ...refs.filter((r) => !/^https?:\/\//i.test(r)).map((r) => dirname(r)),
    )
    const r = await generateImageTool(
      cliAiSettingsSource(ctx.env),
      {
        prompt,
        aspectRatio: aspect,
        ...(refs.length ? { referenceImageUrls: refs } : {}),
      },
      { mediaRoots },
    )
    if (!r.url)
      throw new CliError(EXIT.app, r.error ?? 'image generation failed', undefined, {
        suggestion:
          'retry once later; if it persists, configure a BYOK image provider under Settings (AI Media) or continue without generated images',
      })
    const image = await loadImage(r.url)
    const ext = EXTS_BY_MIME[image.mime]?.[0] ?? 'png'

    const renamed = Boolean(out && outExt && !(EXTS_BY_MIME[image.mime] ?? []).includes(outExt))
    const output = renamed
      ? resolveOutput(`${chosen.slice(0, -outExt.length)}${ext}`, ctx, { force, fresh: true })
      : (out && outExt) || ext === 'png'
        ? chosen
        : resolveOutput(`${stem}.${ext}`, ctx, { force, fresh: true })
    writeOutput(output, image.bytes)
    return {
      summary: `saved ${image.bytes.byteLength} bytes (${image.mime}) to ${output}`,
      outputPath: output,
      detail: {
        mime: image.mime,
        bytes: image.bytes.byteLength,
        source_url: r.url,
      },
      ...(renamed
        ? {
            warnings: [
              {
                code: 'output_renamed',
                message: `provider returned ${image.mime}; saved with .${ext} instead of .${outExt}`,
                suggestion: 'read output_path for the real file name',
              },
            ],
          }
        : {}),
    }
  },
}

export function siblingExtensions(outExt: string): string[] {
  const outMime = Object.entries(EXTS_BY_MIME).find(([, exts]) => exts.includes(outExt))?.[0]
  return Object.entries(EXTS_BY_MIME)
    .filter(([mime]) => mime !== outMime)
    .map(([, exts]) => exts[0]!)
}

async function loadImage(url: string): Promise<{ bytes: Uint8Array; mime: string }> {
  const response = await fetchRemoteImage(url)
  if (!response?.ok) throw new CliError(EXIT.app, `could not download the generated image: ${url}`)
  const mime = response.headers.get('content-type')?.split(';')[0]?.trim() || 'image/png'
  return { bytes: await readBodyCapped(response, MAX_REMOTE_IMAGE_BYTES), mime }
}

function stamp(): string {
  return (
    new Date().toISOString().replace(/[-:.]/g, '').replace('Z', '').replace('T', '-') +
    '-' +
    randomBytes(2).toString('hex')
  )
}
