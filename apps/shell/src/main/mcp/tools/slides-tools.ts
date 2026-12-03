import { z } from 'zod'
import { outlineToOps, parsePptxOutline, type PptxSourceFormat } from '../pptx-outline'
import { createPptxViaCli } from '../headless-cli'
import { resolveOutputPath } from './document-tools'
import { generateExtension } from './formats'
import type { FamilyDriver, SessionHost, TargetResolver } from './session-tools'
import { contentTarget } from './session-tools'
import type { McpToolDefinition } from '../mcp-server'
import type { CliRunner } from '../cli-runner'

export interface SlidesToolDeps {

  defaultSaveDir: () => string

  background?: boolean

  slides?: SlidesControl

  cli?: CliRunner

  resolveTarget?: TargetResolver
}

export interface SlidesTxnRequest {
  ops: unknown[]
  isolation?: 'atomic' | 'per_op'
  dryRun?: boolean
}

export interface SlidesControl {

  openBlankTab: () => Promise<number>

  runTxn: (wcId: number, req: SlidesTxnRequest) => Promise<unknown>

  readDeck: (wcId: number) => Promise<unknown>

  saveDeck: (wcId: number, path: string, overwrite: boolean) => Promise<{ path: string }>
}

const PPTX_EXT = `.${generateExtension('pptx')}`

function createHeadlessPptxTool(deps: SlidesToolDeps): McpToolDefinition {
  return {
    name: 'create_pptx',
    description:
      'Create a PowerPoint .pptx file from an outline and save it to disk without opening the app UI. ' +
      'By default `outline` is Markdown where `# Title` starts each slide, `## text` adds a bold line, ' +
      '`- text` a bullet (indent two spaces per level) and `1. text` a numbered bullet. Use ' +
      'format:"json" to pass {"slides":[{"title":"...","bullets":["...","...",{"text":"...","level":1}]}]} instead. ' +
      'Returns the absolute path of the written file.',
    inputSchema: {
      title: z.string().describe('presentation title, used as the file name'),
      outline: z
        .string()
        .describe(
          'Markdown outline (default) or a JSON string of {"slides":[...]} when format is "json"',
        ),
      format: z.enum(['markdown', 'json']).optional().describe('outline format; default markdown'),
      path: z
        .string()
        .optional()
        .describe('absolute output path; default is a new file in the default save folder'),
      overwrite: z
        .boolean()
        .optional()
        .describe('allow replacing an existing file at `path`; default false'),
    },
    handler: async (args) => {
      const title = String(args.title ?? '').trim()
      if (!title) throw new Error('title must not be empty')
      if (typeof args.outline !== 'string') {
        throw new Error('outline must be a string (markdown by default, JSON with format:"json")')
      }
      if (!deps.cli) throw new Error('headless generation is not available in this build')
      const format: PptxSourceFormat = args.format === 'json' ? 'json' : 'markdown'
      const ops = outlineToOps(parsePptxOutline(format, args.outline))

      const targetPath = resolveOutputPath({
        defaultSaveDir: deps.defaultSaveDir,
        ext: PPTX_EXT,
        title,
        requestedPath: typeof args.path === 'string' ? args.path : undefined,
        overwrite: args.overwrite === true,
      })

      const { summary, outputPath } = await createPptxViaCli(deps.cli, {
        ops,
        out: targetPath,
        overwrite: args.overwrite === true,
      })
      return { path: outputPath, summary }
    },
  }
}

export function createSlidesTools(deps: SlidesToolDeps, host: SessionHost): McpToolDefinition[] {
  return [

    ...(deps.background === false ? [] : [createHeadlessPptxTool(deps)]),
    ...createDeckContentTools(deps, host),
  ]
}

export function slidesDriver(slides: SlidesControl): FamilyDriver {
  return {
    family: 'pptx',
    openBlankTab: () => slides.openBlankTab(),
    save: (wcId, path, overwrite) => slides.saveDeck(wcId, path, overwrite),
  }
}

function createDeckContentTools(deps: SlidesToolDeps, host: SessionHost): McpToolDefinition[] {
  const slides = deps.slides
  if (!slides) return []

  const target = contentTarget(host, deps.resolveTarget, 'pptx')
  const documentField = z
    .string()
    .optional()
    .describe(
      "tab id or path of an open presentation to edit instead of the session's own tab " +
        '(from open_documents {action:"list"}); the edit lands in that live deck, and a ' +
        'mutating tool switches the UI to that tab first so the user sees it happen',
    )

  return [
    {
      name: 'read_deck',
      description:
        'Read the visible presentation: every slide with its elements (ids, types, text, geometry) ' +
        'so you can target follow-up edits. Element ids and slide indexes are what apply_slide_ops ' +
        'addresses; geometry is document-space EMU (1 px = 9525 EMU on a standard 16:9 deck).',
      inputSchema: { document: documentField },
      handler: async (args) => slides.readDeck(await target(args.document)),
    },
    {
      name: 'apply_slide_ops',
      description:
        'Apply slide editing ops to the visible presentation as one transaction (atomic by default, ' +
        'plan-validated with snapshot rollback; per_op isolation skips failures instead). Ops address ' +
        '{slide, el} and use document-space EMU. Common ops: setText, setFont, setParagraphFormat, ' +
        'addElement (textbox/shapes/lines), addTable, addChart, addBlankSlide, deleteSlide, moveSlide, ' +
        'duplicateSlide, deleteElement, setFill, setStroke, setTransform, setBackground, applyTheme, ' +
        'findReplace, setTableCell, tableStructure, setTransition, setNotes. A failing atomic batch ' +
        'changes nothing — fix the op named in the error and resend the whole batch. ' +
        'Use read_deck for ids and geometry first.',
      inputSchema: {
        ops: z.array(z.any()).describe('array of op objects (at most 50 per transaction)').max(50),
        isolation: z
          .enum(['atomic', 'per_op'])
          .optional()
          .describe('atomic (default) applies all-or-nothing; per_op applies independently'),
        dryRun: z
          .boolean()
          .optional()
          .describe('validate and plan the batch without changing the deck'),
        document: documentField,
      },
      handler: async (args) => {
        const wc = await target(args.document, { focus: true })
        const result = (await slides.runTxn(wc, {
          ops: (Array.isArray(args.ops) ? args.ops : []) as unknown[],
          isolation:
            args.isolation === 'per_op' || args.isolation === 'atomic' ? args.isolation : undefined,
          dryRun: args.dryRun === true,
        })) as { applied?: boolean; failures?: Array<{ index: number; error: string }> }

        if (result?.applied === false && args.dryRun !== true) {
          const details = (result.failures ?? []).map((f) => `[${f.index}] ${f.error}`).join('\n')
          throw new Error(details || 'the transaction could not be applied')
        }
        return result
      },
    },
  ]
}
