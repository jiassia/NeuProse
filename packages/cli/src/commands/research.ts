import { createHash } from 'node:crypto'
import { dirname, join } from 'node:path'
import type { ParsedArgs } from '../args'
import { extension, readInput, resolveInput } from '../fs'
import type { CommandContext, CommandDef, OptionDef } from '../registry'
import { verifyResearchEvidence } from '../research-evidence'
import {
  collectResearchPaths,
  RESEARCH_MANIFEST,
  researchOutput,
  resolveResearchRoot,
  validatedPath,
  writeResearchOutputs,
} from '../research-paths'
import { buildResearchSlides, RESEARCH_LANGS, RESEARCH_SCENARIOS } from '../research-slides'
import { extractResearchSources } from '../research-sources'
import { CliError, EXIT, type CommandResult } from '../result'

const slideOptions: OptionDef[] = [
  {
    name: 'dir',
    value: 'folder',
    description:
      'Use this folder as the source root and include supported files in its subfolders.',
  },
  {
    name: 'input',
    value: 'file|glob',
    description:
      'Select a file or quoted glob. Repeat for more files, or combine with --dir to filter that folder.',
  },
  { name: 'file', value: 'file|glob', description: 'Alias for --input. Also repeatable.' },
  {
    name: 'main',
    value: 'file',
    description:
      'Explicit author manuscript (PDF, Word, Markdown or TeX). Other inputs remain references.',
  },
  {
    name: 'template',
    value: 'file.pptx',
    description:
      'Explicit PowerPoint template. With --dir, input, main and template paths are relative to it.',
  },
  {
    name: 'scenario',
    value: 'name',
    description: `Choose ${RESEARCH_SCENARIOS.join(', ')} (default: lab-meeting).`,
  },
  {
    name: 'lang',
    value: 'language',
    description:
      'Choose auto, zh or en (default: auto). Source excerpts stay in the original language.',
  },
  {
    name: 'output',
    value: 'file.pptx',
    description:
      'Write a new editable deck and sources-manifest.md beside it. Relative to the current directory.',
  },
]

const verifyOptions: OptionDef[] = [
  {
    name: 'deck',
    value: 'file.pptx',
    description: 'Read the generated deck without opening the app.',
  },
  {
    name: 'dir',
    value: 'folder',
    description: 'Use the original source root reported when generating the deck.',
  },
  {
    name: 'manifest',
    value: 'file.md',
    description:
      'Compare against this evidence file (default: sources-manifest.md beside the deck).',
  },
]

export const researchCommand: CommandDef = {
  name: 'research',
  summary:
    'Create editable slides from local files or verify a presentation against its sources.',
  usage:
    'research slides (--dir <folder> | --input <file|glob> ...) --output <file.pptx> [options]\n       neuprose research verify --deck <file.pptx> --dir <source-root> [--manifest <file.md>]',
  options: [...slideOptions, ...verifyOptions.filter((option) => option.name !== 'dir')],
  async run(args, ctx) {
    const [verb, ...unexpected] = args.positionals
    if (unexpected.length || (verb !== 'slides' && verb !== 'verify')) {
      throw new CliError(
        EXIT.usage,
        'Use neuprose research slides or neuprose research verify.',
        undefined,
        { reason: 'invalid_argument' },
      )
    }
    const known = new Set(
      (verb === 'slides' ? slideOptions : verifyOptions).map((option) => option.name),
    )
    for (const name of Object.keys(args.flags)) {
      if (name !== 'json' && !known.has(name))
        throw new CliError(EXIT.usage, `--${name} is not used by research ${verb}.`, undefined, {
          reason: 'unknown_option',
        })
    }
    return verb === 'slides' ? runResearchSlides(args, ctx) : runResearchVerify(args, ctx)
  },
}

function values(args: ParsedArgs, name: string): string[] {
  const flag = args.flags[name]
  if (flag === undefined) return []
  return (args.repeatedFlags?.[name] ?? [flag]).map((value) => {
    if (typeof value !== 'string' || !value.trim())
      throw new CliError(EXIT.usage, `Provide a value for --${name}.`, undefined, {
        reason: 'missing_argument',
      })
    return value
  })
}

function option(args: ParsedArgs, name: string, required?: false): string | undefined
function option(args: ParsedArgs, name: string, required: true): string
function option(args: ParsedArgs, name: string, required = false): string | undefined {
  const occurrences = values(args, name)
  if (occurrences.length > 1)
    throw new CliError(EXIT.usage, `Specify --${name} once.`, undefined, {
      reason: 'invalid_argument',
    })
  if (!occurrences.length && required)
    throw new CliError(EXIT.usage, `Provide --${name}.`, undefined, { reason: 'missing_argument' })
  return occurrences[0]
}

function enumOption<const T extends string>(
  args: ParsedArgs,
  name: string,
  allowed: readonly T[],
  fallback: T,
): T {
  const value = option(args, name) ?? fallback
  const match = allowed.find((item) => item === value)
  if (!match)
    throw new CliError(EXIT.usage, `--${name} must be one of ${allowed.join(', ')}.`, undefined, {
      reason: 'invalid_argument',
    })
  return match
}

export async function runResearchSlides(
  args: ParsedArgs,
  ctx: CommandContext,
): Promise<CommandResult> {
  const scenario = enumOption(args, 'scenario', RESEARCH_SCENARIOS, 'lab-meeting')
  const language = enumOption(args, 'lang', RESEARCH_LANGS, 'auto')
  const destination = researchOutput(option(args, 'output', true), ctx)
  const selected = collectResearchPaths(
    {
      directory: option(args, 'dir'),
      inputs: [...values(args, 'input'), ...values(args, 'file')],
      main: option(args, 'main'),
      template: option(args, 'template'),
    },
    ctx,
  )
  const templateBytes = selected.template ? readInput(selected.template.path) : undefined
  const evidence = await extractResearchSources(selected.inputs)
  const built = await buildResearchSlides(evidence, { scenario, language, templateBytes })
  const allowedPaths = new Set(selected.inputs.map((input) => input.file))
  const proof = await verifyResearchEvidence({
    deck: built.compiled.bytes,
    root: selected.root,
    allowedPaths,
  })
  writeResearchOutputs(destination, built.compiled.bytes, proof.markdown, ctx)

  return {
    summary: `Created ${built.compiled.compiledSlideIds.length} editable slides.`,
    outputPath: destination.output,
    warnings: [
      ...built.warnings.map((message) => ({ code: 'research_source_limit', message })),
      ...built.compiled.diagnostics,
    ],
    detail: {
      sources_manifest: destination.manifest,
      source_root: selected.root,
      deck_sha256: proof.deckSha256,
      scenario,
      language: built.locale,
      requested_language: language,
      main_manuscript: selected.inputs.find((item) => item.role === 'author')?.file ?? null,
      template:
        selected.template && templateBytes
          ? {
              file: selected.template.file,
              sha256: createHash('sha256').update(templateBytes).digest('hex'),
            }
          : null,
      selected_sources: evidence.map((item) => ({
        file: item.input.file,
        role: item.input.role,
        sha256: item.sourceSha256,
      })),
      native_objects: built.compiled.objectMap.reduce<Record<string, number>>((count, item) => {
        count[item.kind] = (count[item.kind] ?? 0) + 1
        return count
      }, {}),
      checks: built.compiled.checks,
    },
  }
}

async function runResearchVerify(args: ParsedArgs, ctx: CommandContext): Promise<CommandResult> {
  const root = resolveResearchRoot(option(args, 'dir', true), ctx)
  const deck = resolveInput(validatedPath(option(args, 'deck', true), ctx.cwd), ctx)
  if (extension(deck) !== 'pptx')
    throw new CliError(EXIT.usage, '--deck must be a .pptx file.', undefined, {
      reason: 'invalid_argument',
    })
  const manifestOption = option(args, 'manifest')
  const manifest = resolveInput(
    manifestOption
      ? validatedPath(manifestOption, ctx.cwd)
      : join(dirname(deck), RESEARCH_MANIFEST),
    ctx,
  )
  const supplied = new TextDecoder('utf-8', { fatal: true }).decode(readInput(manifest))
  const proof = await verifyResearchEvidence({ deck: readInput(deck), root, manifest: supplied })
  return {
    summary: `Verified sources for ${proof.slides.length} slides.`,
    detail: {
      source_root: root,
      sources_manifest: manifest,
      deck_sha256: proof.deckSha256,
      slides: proof.slides.length,
    },
  }
}
