import { z } from 'zod'
import type { CommandRegistry, OptionDef } from '../registry'
import type { McpMode } from './run'
import { READ_UNITS } from '../length-units'
import type { JsonSchema } from '../op-catalog'
import type { TypedKey, TypedSchemas } from './op-schemas'

export type ParamKind =
  'string' | 'string-array' | 'boolean' | 'integer' | 'number' | 'inline-json' | 'inline-md' | 'inline-html'

export interface ParamSpec {

  key: string

  option?: string
  kind?: ParamKind

  choices?: readonly string[]

  typed?: TypedKey
  description?: string
  required?: boolean
}

export interface PositionalSpec {
  key: string
  description: string
  optional?: boolean
}

export interface ToolSpec {
  name: string
  command: string
  verb?: string
  description: string
  positionals?: PositionalSpec[]

  fixed?: string[]

  options?: (string | ParamSpec)[]

  images?: boolean

  plainText?: boolean
  readOnly?: boolean

  openWorld?: boolean

  localOnly?: boolean
}

export interface ResolvedParam extends Required<Pick<ParamSpec, 'key' | 'option' | 'kind'>> {
  description: string
  required: boolean
  choices?: readonly string[]
  typed?: TypedKey
}

export interface ResolvedTool extends ToolSpec {
  params: ResolvedParam[]
}

const INTEGER_OPTIONS = new Set([
  'slide',
  'page',
  'max',
  'max-chars',
  'max-rows',
  'cols',
  'pad',
  'tile',
  'block',
])
const NUMBER_OPTIONS = new Set(['scale'])

const OPS_JSON = 'inline-json' as const

const READ_THEN_APPLY =
  'Get target IDs and indexes from *_read first. '
const GUI_OPEN =
  'An open tab may overwrite edits. Writing requires force.'

export const TOOLS: ToolSpec[] = [
  {
    name: 'research_slides',
    command: 'research',
    verb: 'slides',
    localOnly: true,
    description:
      'Use dir or inputs to create an editable research PPTX and sources-manifest.md offline.',
    options: [
      { key: 'dir', description: 'Project folder' },
      { key: 'inputs', option: 'input', kind: 'string-array', description: 'Selected local files or globs' },
      { key: 'main', description: 'User-designated manuscript' },
      { key: 'template', description: 'PPTX template' },
      { key: 'scenario', description: 'lab-meeting | thesis-defense | conference | proposal | grant' },
      { key: 'lang', description: 'auto | zh | en' },
      { key: 'output', description: 'New .pptx path', required: true },
    ],
  },
  {
    name: 'research_verify',
    command: 'research',
    verb: 'verify',
    localOnly: true,
    readOnly: true,
    description:
      'Verify the deck and manifest against the original sources.',
    options: [
      { key: 'deck', description: 'Saved PPTX', required: true },
      { key: 'dir', description: 'source_root from generation', required: true },
      { key: 'manifest', description: 'Defaults to sources-manifest.md beside deck' },
    ],
  },
  {
    name: 'agent_start',
    command: 'agent',
    verb: 'start',
    localOnly: true,
    openWorld: true,
    description:
      'Start a literal document Agent task through the running app RuntimeRouter and live editor. The file must already be open. Reuse request_id and identical prompt after uncertain delivery; do not submit a new key. Returns a run receipt, not completed document or file-save success.',
    positionals: [{ key: 'file', description: 'path of an already open document' }],
    options: [
      { key: 'prompt', required: true },
      { key: 'request_id', option: 'request-id', required: true },
      {
        key: 'conversation',
        description: 'conversation id belonging to this document; default selected conversation',
      },
    ],
  },
  {
    name: 'agent_status',
    command: 'agent',
    verb: 'status',
    localOnly: true,
    readOnly: true,
    description:
      'Inspect the real run and task status from the same document Agent service. Unknown, partial, ready and saved remain distinct.',
    positionals: [{ key: 'file', description: 'path of the task document' }],
    options: [{ key: 'run_id', option: 'run-id', required: true }, 'conversation'],
  },
  {
    name: 'agent_stop',
    command: 'agent',
    verb: 'stop',
    localOnly: true,
    description:
      'Stop this document Agent run through the host cancellation and authority fence. A fencing or unknown response is not proof that writes have stopped.',
    positionals: [{ key: 'file', description: 'path of the task document' }],
    options: [{ key: 'run_id', option: 'run-id', required: true }, 'conversation'],
  },
  {
    name: 'agent_history',
    command: 'agent',
    verb: 'history',
    localOnly: true,
    readOnly: true,
    description:
      'Read one page of authoritative document Agent history without replaying tools. On an expired cursor load the returned reset snapshot.',
    positionals: [{ key: 'file', description: 'path of the task document' }],
    options: [
      'conversation',
      'cursor',
      { key: 'limit', kind: 'integer', description: 'history page size, 1 to 200' },
    ],
  },
  {
    name: 'agent_conversations',
    command: 'agent',
    verb: 'conversations',
    localOnly: true,
    readOnly: true,
    description:
      "List this document's independent Agent conversations. Does not expose other documents' chats.",
    positionals: [{ key: 'file', description: 'path of an already open document' }],
  },
  {
    name: 'info',
    command: 'info',
    readOnly: true,
    description:
      'Metadata and a structure summary of a document (docx, xlsx, pptx, pdf, md, html, csv): page or slide count, sheets, block count, size. Runs locally.',
    positionals: [{ key: 'file', description: 'path of the document' }],
    options: ['password'],
  },
  {
    name: 'convert',
    command: 'convert',
    description:
      'Convert a document to another format with the Neuprose engines (pdf, docx, xlsx, pptx, md, html, csv; the `to` description lists the routes). Targets that need layout (to pdf, docx to html, html to docx) start a hidden Neuprose process for 1-6 s. Output defaults to the input name with the new extension.',
    positionals: [{ key: 'file', description: 'path of the source document' }],
    options: ['to', 'out', 'force', 'password', 'sheet'],
  },
  {
    name: 'create_docx',
    command: 'create',
    description:
      'Create a new Word document from Markdown (GFM; headings, lists, tables, images by relative path, $formulas$) or from a restricted-HTML fragment (tags per guide docs). Give exactly one of markdown, html or from. Edits to an existing .docx go through docs_apply instead.',
    fixed: ['--type', 'docx'],
    options: [
      {
        key: 'markdown',
        option: 'from',
        kind: 'inline-md',
        description: 'the document as Markdown text',
      },
      {
        key: 'html',
        option: 'from',
        kind: 'inline-html',
        description: 'the document as a restricted-HTML fragment',
      },
      { key: 'from', description: 'path of an existing .md or .html file to build from' },
      { key: 'out', description: 'output .docx path (required)', required: true },
      'force',
    ],
  },
  {
    name: 'create_xlsx',
    command: 'create',
    description:
      'Create a new workbook from data: a 2-D array of cell values, { "sheets": [{ "name", "rows" }] } for several sheets, or a .csv/.json file. Strings starting with "=" are formulas. Give exactly one of data or from. Formatting, charts and more sheets afterwards: sheet_apply.',
    fixed: ['--type', 'xlsx'],
    options: [
      {
        key: 'data',
        option: 'from',
        kind: OPS_JSON,
        typed: 'xlsx-data',
        description: 'rows as a 2-D array, or { "sheets": [{ "name", "rows" }] }',
      },
      { key: 'from', description: 'path of a .csv or .json file to build from' },
      'header',
      'decimal',
      { key: 'out', description: 'output .xlsx path (required)', required: true },
      'force',
    ],
  },
  {
    name: 'create_pdf',
    command: 'create',
    description:
      'Print a document (md, html, docx, xlsx, pptx) to a new PDF with the Neuprose renderer, in a hidden Neuprose process.',
    fixed: ['--type', 'pdf'],
    options: [
      { key: 'from', description: 'path of the document to print', required: true },
      { key: 'out', description: 'output .pdf path (required)', required: true },
      'force',
    ],
  },
  {
    name: 'create_pptx',
    command: 'create',
    images: true,
    description:
      'Create a PPTX for up to 5 slides or concrete content without a design brief. Supply ops on a blank slide or a spec (1280x720 px, see guide slides spec). Render and audit inline or with slides_render and slides_audit. For longer or design-sensitive decks use deck_start, deck_page, and deck_build.',
    fixed: ['--type', 'pptx'],
    options: [
      {
        key: 'ops',
        kind: OPS_JSON,
        typed: 'slides-op-names',
        description: 'JSON array of slides ops, the same objects slides_apply takes (guide slides)',
      },
      {
        key: 'spec',
        kind: OPS_JSON,
        typed: 'object',
        description: 'a deck spec object { "pages": [...] } (guide slides spec)',
      },
      {
        key: 'spec_dir',
        option: 'spec',
        description:
          'path of a directory of one-page spec files taken in name order (the deck_* tools write one)',
      },
      'outline',
      { key: 'out', description: 'output .pptx path (required)', required: true },
      'force',
      {
        key: 'render',
        kind: 'boolean',
        description:
          'render one PNG per slide after writing and return them as images (detail.previews); starts a hidden Neuprose process for a few seconds',
      },
      {
        key: 'audit',
        kind: 'boolean',
        description: 'include the geometry audit of the built deck under detail.audit',
      },
    ],
  },
  {
    name: 'docs_read',
    command: 'docs',
    verb: 'read',
    readOnly: true,
    description:
      'Structure and text of a .docx as 0-based blocks (paragraphs, headings, tables, images, charts) with a 200-character preview each; the block indexes are what docs_apply ops target. Flags add comments, tracked changes, styles, sections, fields, notes or header/footer text. Use full for whole block text, range to narrow.',
    positionals: [{ key: 'file', description: 'path of the .docx' }],
    options: [
      'range',
      'html',
      'full',
      'max-chars',
      'comments',
      'revisions',
      'styles',
      'header-footer',
      'sections',
      'fields',
      'notes',
      'properties',
    ],
  },
  {
    name: 'docs_apply',
    command: 'docs',
    verb: 'apply',
    description:
      'Edit a .docx with a batch of ops (the op reference: guide docs, or the neuprose://guide/docs resource). ' +
      READ_THEN_APPLY +
      'Block indexes inside one batch are live: after an insert adds two blocks, later indexes shift by two. Atomic by default: one rejected op leaves the file untouched and comes back with its index and reason; fix that op and resend the whole batch. dry_run validates without writing. ' +
      GUI_OPEN,
    positionals: [{ key: 'file', description: 'path of the .docx' }],
    options: [
      {
        key: 'ops',
        kind: OPS_JSON,
        typed: 'docs-ops',
        description:
          'JSON array of ops, every entry with "op"; target is { "blockIndexes": [n] } or { "nodeType": "docHeading"|"docParagraph"|"docListItem"|"image"|"table", "headingLevel"? }',
        required: true,
      },
      'track',
      'author',
      'dry-run',
      'best-effort',
      'stop-on-error',
      'out',
      'force',
    ],
  },
  {
    name: 'docs_check',
    command: 'docs',
    verb: 'check',
    readOnly: true,
    description:
      'Consistency checks on a .docx: fields not evaluated, broken references, stale TOC, missing images, empty charts, empty headings; one finding per issue.',
    positionals: [{ key: 'file', description: 'path of the .docx' }],
  },
  {
    name: 'merge',
    command: 'merge',
    description:
      'Replace {{key}} from JSON in a DOCX, PPTX or XLSX template. Dotted keys address nested values, braces allow spaces, and whole cells keep the value type. Reports used and unused keys plus unresolved locations and reasons (missing key, split formatting, nested group). Use strict to reject unresolved keys. ' +
      GUI_OPEN,
    positionals: [{ key: 'file', description: 'path of the template (.docx, .pptx or .xlsx)' }],
    options: [
      {
        key: 'data',
        kind: OPS_JSON,
        typed: 'object',
        description: 'the values as a JSON object, e.g. { "name": "Ada", "amount": 12 }',
        required: true,
      },
      { key: 'out', description: 'output path (required)', required: true },
      'force',
      'strict',
    ],
  },
  {
    name: 'pdf_read',
    command: 'pdf',
    verb: 'read',
    readOnly: true,
    description:
      'Text layer of a PDF page by page (1-based page, width_pt/height_pt, text clipped to 4000 characters with truncated: true) plus page count, encrypted flag and title/author/producer metadata; extracted locally with pdfium, no app process. Reads pages 1-20 by default and says how to get the rest: page or range narrows, full reads every page uncapped. Scanned pages come back with empty text (convert to docx runs OCR).',
    positionals: [{ key: 'file', description: 'path of the .pdf' }],
    options: ['page', 'range', 'password', 'full', 'max-chars'],
  },
  {
    name: 'sheet_read',
    command: 'sheet',
    verb: 'read',
    readOnly: true,
    description:
      'Cells of one worksheet as raw values (0.25, date serials) with formulas keyed by A1 address, plus sheet features (panes, filter, charts, tables). Defaults to the active sheet and up to 500x100 cells; the result says when it truncated. stats for counts and the sheet list, formats for styling, column widths and row heights, where to list only cells of one kind.',
    positionals: [{ key: 'file', description: 'path of the .xlsx' }],
    options: ['sheet', 'range', 'cols', 'max-rows', 'where', 'stats', 'formats'],
  },
  {
    name: 'sheet_apply',
    command: 'sheet',
    verb: 'apply',
    description:
      'Edit an XLSX with cells (values, formulas and styles by address) or ops (the workbook DSL in guide sheets). ' +
      READ_THEN_APPLY +
      'Ops run in order, each seeing the previous result; structural ops (rows, columns, sheets) need their own batch. ' +
      GUI_OPEN,
    positionals: [{ key: 'file', description: 'path of the .xlsx' }],
    options: [
      'sheet',
      {
        key: 'cells',
        kind: OPS_JSON,
        typed: 'cells',
        description:
          'JSON array of { "cell": "B2", "sheet"?, "value"? | "formula"?, "style"? }; style takes the format fields of the format_range op',
      },
      {
        key: 'ops',
        kind: OPS_JSON,
        typed: 'sheets-ops',
        description: 'JSON array of workbook DSL ops',
      },
      'dry-run',
      'best-effort',
      'stop-on-error',
      'out',
      'force',
    ],
  },
  {
    name: 'sheet_check',
    command: 'sheet',
    verb: 'check',
    readOnly: true,
    description:
      'Consistency checks on an .xlsx: formula errors, formulas not evaluated, missing sheet references, broken defined names, chart references, number overflow; one finding per issue.',
    positionals: [{ key: 'file', description: 'path of the .xlsx' }],
  },
  {
    name: 'slides_read',
    command: 'slides',
    verb: 'read',
    readOnly: true,
    description:
      'Structure of a .pptx: slides s_<n> with their elements e_* (kind, text preview, EMU geometry), tables and with full the whole text and speaker notes. The ids are what slides_apply ops target; ids of edited or created elements change, so read again before a second batch. layouts lists the master layouts for addSlideWithLayout.',
    positionals: [{ key: 'file', description: 'path of the .pptx' }],
    options: ['slide', 'full', 'layouts', 'max-chars', { key: 'units', choices: READ_UNITS }],
  },
  {
    name: 'slides_apply',
    command: 'slides',
    verb: 'apply',
    description:
      'Edit a .pptx with a batch of ops (setText, addElement, addPicture, deleteElement, setTransform, addSlide ...; guide slides). ' +
      READ_THEN_APPLY +
      "setText runs inherit the element's first run style unless a field is set. Ops run in order; a later op may target a slide an earlier op added. Atomic by default. After the edit, slides_audit for overflow and slides_render to look. " +
      GUI_OPEN,
    positionals: [{ key: 'file', description: 'path of the .pptx' }],
    options: [
      {
        key: 'ops',
        kind: OPS_JSON,
        typed: 'slides-ops',
        description: 'JSON array of ops; target is { "slide": <index|"s_n">, "el"?: "e_*" }',
        required: true,
      },
      'dry-run',
      'best-effort',
      'stop-on-error',
      'isolation',
      'out',
      'force',
    ],
  },
  {
    name: 'slides_audit',
    command: 'slides',
    verb: 'audit',
    readOnly: true,
    description:
      'Layout audit of a .pptx: text overflow, out-of-bounds or fully off-slide elements, overlaps and stretched pictures (box aspect off the cropped source aspect by more than 5%) per slide, with the element ids and a suggested setTransform op for slides_apply. Heuristic glyph widths; confirm with slides_render.',
    positionals: [{ key: 'file', description: 'path of the .pptx' }],
    options: ['slide'],
  },
  {
    name: 'slides_render',
    command: 'slides',
    verb: 'render',
    readOnly: true,
    images: true,
    description:
      'One PNG per slide (960x540 at scale 1 for 16:9), written to a directory and returned as images so you can look at the pages. Starts a hidden Neuprose process (a few seconds). Use after building or editing a deck; slide renders one page.',
    positionals: [{ key: 'file', description: 'path of the .pptx' }],
    options: [
      { key: 'out', description: 'directory for the PNGs (required)', required: true },
      'slide',
      'scale',
    ],
  },
  {
    name: 'slides_check',
    command: 'slides',
    verb: 'check',
    readOnly: true,
    description:
      'Check a deck-flow file on disk: an outline.json (core hook and page plan) or one page spec, which is checked against outline.json and style.md beside it or one folder up. The deck_* tools call this for you; use it directly when the files were written by other means.',
    positionals: [{ key: 'file', description: 'path of outline.json or a page .json' }],
    options: ['outline', 'page'],
  },
  {
    name: 'slides_replace',
    command: 'slides',
    verb: 'replace',
    description:
      'Rebuild one slide of a .pptx from a one-page spec file on disk (a deck the staged flow built); the other slides keep their ids and content. deck_replace does the same from an inline page.',
    positionals: [{ key: 'file', description: 'path of the .pptx' }],
    options: [
      { key: 'slide', kind: 'integer', description: '0-based slide to rebuild', required: true },
      { key: 'spec', description: 'path of the one-page spec file', required: true },
      'outline',
      'out',
      'force',
    ],
  },
  {
    name: 'render',
    command: 'render',
    readOnly: true,
    images: true,
    description:
      'One PNG per page of a document (docx, xlsx, pptx, pdf, md, html) as the Neuprose renderer lays it out, written to a directory and returned as images. Starts a hidden Neuprose process. page renders one page; grid adds a contact sheet of every page.',
    positionals: [{ key: 'file', description: 'path of the document' }],
    options: [
      { key: 'out', description: 'directory for the PNGs (required)', required: true },
      'page',
      'scale',
      'el',
      'pad',
      'grid',
      'cols',
      'tile',
    ],
  },
  {
    name: 'guide',
    command: 'guide',
    readOnly: true,
    plainText: true,
    description:
      'The op reference an agent reads before writing ops: guide("docs"), guide("sheets") or guide("slides") list the groups; topic narrows to one group or one op. guide("slides", "design") is the staged deck workflow and guide("slides", "spec") the outline and page spec format (deck_start returns both). Also available as neuprose://guide/* resources.',
    positionals: [
      { key: 'domain', description: 'slides | docs | sheets' },
      {
        key: 'topic',
        description: 'a group, an op name, or for slides: design | spec',
        optional: true,
      },
    ],
    options: ['index'],
  },
  {
    name: 'capabilities',
    command: 'capabilities',
    readOnly: true,
    description:
      'Which cloud features are configured in Neuprose: web search, image search, image generation, media understanding. Check once before planning photos or live facts; everything else runs locally.',
  },
  {
    name: 'search',
    command: 'search',
    openWorld: true,
    readOnly: true,
    description:
      'Web search, or image search with images=true, through the provider configured in Neuprose (the query leaves the machine). Image results carry imageUrl, width and height for addPicture / insert_image.',
    positionals: [{ key: 'query', description: 'the search query' }],
    options: ['images', 'max'],
  },
  {
    name: 'image',
    command: 'image',
    openWorld: true,
    description:
      'Generate an image from a prompt with the BYOK image provider configured in Neuprose and save it; the result names the real format. ref images steer edits or style.',
    positionals: [{ key: 'prompt', description: 'what to draw' }],
    options: ['out', 'aspect', 'ref', 'force'],
  },
  {
    name: 'media',
    command: 'media',
    openWorld: true,
    readOnly: true,
    description:
      'Describe or extract from an image, audio or video file (or URL) with the configured provider; the file leaves the machine.',
    positionals: [{ key: 'source', description: 'path or URL of the media' }],
    options: ['ask'],
  },
  {
    name: 'open',
    command: 'open',
    localOnly: true,
    description:
      'Open a document in the Neuprose app for the user (starts the app if needed), optionally selecting a slide, element, block, range or page. Only when the user asks to see the file: an open tab makes later *_apply calls refuse to write.',
    positionals: [{ key: 'file', description: 'path of the document' }],
    options: ['slide', 'el', 'block', 'range', 'sheet', 'page'],
  },
  {
    name: 'selection',
    command: 'selection',
    localOnly: true,
    readOnly: true,
    description:
      "What the user currently has selected in the Neuprose editor showing this file: slide + element ids, a block range with its text, a sheet range, or a pdf page. The user's own pointer for 'this one' / 'here'; needs the file open in the app.",
    positionals: [{ key: 'file', description: 'path of the document open in Neuprose' }],
  },
]

export function resolveTools(registry: CommandRegistry): ResolvedTool[] {
  return TOOLS.map((tool) => resolveTool(tool, registry))
}

export function resolveTool(tool: ToolSpec, registry: CommandRegistry): ResolvedTool {
  const def = registry.get(tool.command)
  if (!def) throw new Error(`mcp tool ${tool.name}: unknown command ${tool.command}`)
  const defs = new Map((def.options ?? []).map((o) => [o.name, o]))
  const params = (tool.options ?? []).map((entry): ResolvedParam => {
    const spec: ParamSpec = typeof entry === 'string' ? { key: entry } : entry
    const option = spec.option ?? spec.key
    const opt = defs.get(option)
    if (!opt) throw new Error(`mcp tool ${tool.name}: ${tool.command} has no --${option}`)
    return {
      key: spec.key.replace(/-/g, '_'),
      option,
      kind: spec.kind ?? defaultKind(opt),
      description: spec.description ?? stripVerbPrefix(opt.description),
      required: spec.required ?? false,
      ...(spec.choices ? { choices: spec.choices } : {}),
      ...(spec.typed ? { typed: spec.typed } : {}),
    }
  })
  return { ...tool, params }
}

function defaultKind(opt: OptionDef): ParamKind {
  if (!opt.value) return 'boolean'
  if (INTEGER_OPTIONS.has(opt.name)) return 'integer'
  if (NUMBER_OPTIONS.has(opt.name)) return 'number'
  return 'string'
}

export function stripVerbPrefix(description: string): string {
  const m = /^([a-z][\w .<>/-]{0,28}): /.exec(description)
  return m ? description.slice(m[0].length) : description
}

export type ZodShape = Record<string, z.ZodTypeAny>

export const PATH_KEYS = new Set(['file', 'from', 'outline'])

const REMOTE_PATH_NOTE = '; or an http(s) URL, such as the one POST /files returned for an upload'
const REMOTE_OUT_NOTE = '; omit it and the file comes back in the result as a download URL'

export function toolShape(
  tool: ResolvedTool,
  mode: McpMode = 'stdio',
  typed?: TypedSchemas,
): ZodShape {
  const remote = mode === 'http'
  const shape: ZodShape = {}
  for (const p of tool.positionals ?? []) {
    const note = remote && PATH_KEYS.has(p.key) ? REMOTE_PATH_NOTE : ''
    const s = z.string().describe(p.description + note)
    shape[p.key] = p.optional ? s.optional() : s
  }
  for (const p of tool.params) {
    let description = p.description
    let required = p.required
    if (remote && p.key === 'out') {
      description = description.replace(/ \(required\)$/, '') + REMOTE_OUT_NOTE
      required = false
    } else if (remote && p.kind === 'string' && PATH_KEYS.has(p.option)) {
      description += REMOTE_PATH_NOTE
    }
    const typedSchema = typed && p.typed ? typed[p.typed] : undefined
    const base = p.choices
      ? z.enum(p.choices)
      : typedSchema
        ? inlineJsonSchema(typedSchema)
        : kindSchema(p.kind)
    const s = base.describe(description)
    shape[p.key] = required ? s : s.optional()
  }
  return shape
}

function kindSchema(kind: ParamKind): z.ZodTypeAny {
  switch (kind) {
    case 'boolean':
      return z.boolean()
    case 'integer':
      return z.number().int().nonnegative()
    case 'number':
      return z.number()
    case 'string-array':
      return z.array(z.string().min(1)).min(1)
    case 'inline-json':
      return z.union([z.array(z.unknown()), z.record(z.string(), z.unknown())])
    default:
      return z.string()
  }
}

function inlineJsonSchema(schema: JsonSchema): z.ZodTypeAny {
  if (schema.type === 'array') return z.array(z.unknown()).meta(schema)
  if (schema.type === 'object') return z.record(z.string(), z.unknown()).meta(schema)
  return z.union([z.array(z.unknown()), z.record(z.string(), z.unknown())]).meta(schema)
}

export interface InlineFile {
  option: string
  ext: string
  text: string
}

export interface BuiltCall {

  argv: string[]
  inline: InlineFile[]
}

export function buildArgv(tool: ResolvedTool, args: Record<string, unknown>): BuiltCall {
  const argv: string[] = [tool.command, ...(tool.verb ? [tool.verb] : []), ...(tool.fixed ?? [])]
  for (const p of tool.positionals ?? []) {
    const v = args[p.key]
    if (v === undefined || v === null || v === '') {
      if (!p.optional) throw new Error(`missing ${p.key}`)
      continue
    }
    argv.push(String(v))
  }
  const inline: InlineFile[] = []
  for (const p of tool.params) {
    const v = args[p.key]
    if (v === undefined || v === null) continue
    if (p.kind === 'boolean') {
      if (v === true) argv.push(`--${p.option}`)
      continue
    }
    if (p.kind === 'string-array') {
      for (const item of v as string[]) argv.push(`--${p.option}`, item)
      continue
    }
    if (p.kind === 'inline-json') {
      inline.push({ option: p.option, ext: '.json', text: JSON.stringify(v) })
      continue
    }
    if (p.kind === 'inline-md' || p.kind === 'inline-html') {
      inline.push({
        option: p.option,
        ext: p.kind === 'inline-md' ? '.md' : '.html',
        text: String(v),
      })
      continue
    }
    argv.push(`--${p.option}`, String(v))
  }
  return { argv, inline }
}
