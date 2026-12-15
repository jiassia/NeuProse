import { createHash, randomUUID } from 'node:crypto'
import { lstatSync, unlinkSync, writeFileSync } from 'node:fs'
import { opendir } from 'node:fs/promises'
import { basename, extname, isAbsolute, relative, resolve, sep } from 'node:path'
import { parseFileBytes, pdfToTextPages } from '@neuprose/file-parse'
import { projectCitationHref } from '../../../../packages/agent-runtime/src/ui-contracts'
import { RuntimeError, type ConversationScope, type RuntimeToolContext, type RuntimeToolDefinition } from '../../../../packages/agent-runtime/src/types'
import { createAccessPolicy, hiddenSourceEntry as hiddenEntry } from './agent-access-policy'
import type { PdfOcrReview } from '../../../pdf/src/shared/ipc'
import { includeReviewedRegions } from '../../../pdf/src/shared/reviewed-reading'
import { inspectOrDerivePresentation, variantFields } from './project-presentation-variant'
import { createProjectPptx, projectPptxOutline } from './project-create-pptx'
import { readSavedProjectFile } from './project-saved-file'
import { mergeWordReviews, mergeWordReviewsSchema } from './project-merge-word-reviews'
import { reviewManuscriptDraft } from './project-draft-review'
import { checkManuscriptFact, manuscriptParagraphs } from './project-fact-check'
import { projectSourceSearch } from './project-source-search'
import { projectEvidenceTools } from './project-claim-evidence'
import { convertProjectCopy } from './project-format-copy'
import { checkSlideSources } from './project-slide-sources'
import { writingWorkflowTools } from './project-writing-workflow'
import { projectInterviewTools } from './project-interview'
import { researchBasketContains, researchFolderIndexTool, sourceBasketTool, type ResearchSourceBasket } from './project-source-basket'
import { writingSnippetTools } from './project-writing-snippets'
import { outlineOptionsTool } from './project-outline-options'
import { prepareProjectDelivery, deliverySchema } from './project-delivery'
import { periodicChangeNotes, periodicFixedSections, readTableReportLink, recheckTableSections, renderTableReport,
  tableCriteria, tableReportSections, type ReportBaseline } from './project-table-report-link'
import { compareAmountRows, summarizeProjectTable, tableSummarySchema, type ProjectAmountRow } from './project-table-summary'
import type { WorkspaceFact } from '../../../../packages/project-store/src/conversation-index'

interface FolderToolsOptions {
  siblingsOnly?: boolean
  researchSourceRoles?: Parameters<typeof researchFolderIndexTool>[1]
  researchSources?: ResearchSourceBasket
  directory(scope: ConversationScope): string
  facts?(scope: ConversationScope): WorkspaceFact[]
  recordFactPassages?(scope: ConversationScope, label: string, passage: NonNullable<WorkspaceFact['passages']>[number]): void
  interviewTurns?(scope: ConversationScope): { id: string; text: string }[]
  searchReceipt?: Parameters<typeof sourceBasketTool>[0]['search']
  reviewedPdf?(path: string, sha256: string): PdfOcrReview
  liveSource(path: string, visiblePdfPage?: number): Promise<{ text: string; revision: string; textOrigin?: string } | undefined>
  stagePath(scope: ConversationScope, name: string): string
  commit: RuntimeToolDefinition['execute']
}

const siblingSource = (name: string) => /\.(?:docx?|xlsx|xlsm|csv|tsv|pdf|pptx?|md|markdown|txt|tex|bib)$/i.test(name)
const pathField = { type: 'string', minLength: 1, maxLength: 4096 }
const offsetField = { type: 'integer', minimum: 0 }
const digest = (bytes: Buffer) => createHash('sha256').update(bytes).digest('hex')
const researchFolderToolNames = new Set([
  'folder_index_research_sources', 'folder_read', 'folder_inspect_word_sources',
  'folder_table_summary', 'folder_compare_tables', 'folder_check_sources',
])

function numberField(value: unknown, fallback: number, min: number, max: number): number {
  if (value === undefined) return fallback
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < min || value > max)
    throw new RuntimeError('INVALID_ARGUMENT', 'Invalid page offset or limit.')
  return value
}

export function projectFolderTools(options: FolderToolsOptions): RuntimeToolDefinition[] {
  function locate(scope: ConversationScope, path: unknown, right: 'read' | 'create') {
    const root = options.directory(scope)
    if (typeof path !== 'string' || !path.trim() || isAbsolute(path) || /^[a-z]:/i.test(path) || path.length > 4096 ||
        path.split(/[\\/]/).some(part => part === '..' || (part !== '.' && hiddenEntry(part))))
      throw new RuntimeError('INVALID_ARGUMENT', 'Use a visible path relative to the selected folder.')
    if (options.siblingsOnly && (right !== 'read' || (path !== '.' && (/[\\/]/.test(path) || !siblingSource(path)))))
      throw new RuntimeError('CAPABILITY_DENIED', 'Choose a source filename in the current document folder.')
    const requested = resolve(root, path)
    const projectRelative = (file: string) => relative(root, file).split(sep).join('/')
    const verifyBasketPath = (resolved: string) => {
      const path = projectRelative(resolved)
      if (right === 'read' && options.researchSources &&
          (path.split('/').some(hiddenEntry) || !researchBasketContains(options.researchSources, path)))
        throw new RuntimeError('CAPABILITY_DENIED', 'Select this source or its folder in the research basket before reading it.')
    }
    verifyBasketPath(requested)
    const { path: actual, grant } = createAccessPolicy({ authorizedRoots: () => [root] }).check(requested, right)
    // Canonicalization alone would let a selected path be redirected to another in-project file.
    if (relative(resolve(grant.root, path), actual) || relative(grant.root, actual).split(sep).some(hiddenEntry))
      throw new RuntimeError('CAPABILITY_DENIED', 'Source paths cannot follow links or hidden entries.')
    if (right === 'read') {
      const stat = lstatSync(actual, { throwIfNoEntry: false })
      if (stat?.isFile() && stat.nlink > 1)
        throw new RuntimeError('CAPABILITY_DENIED', 'Hard-linked sources are not supported.')
    }
    verifyBasketPath(actual)
    return { actual, path: projectRelative(actual) }
  }
  function readDisk(scope: ConversationScope, location: { actual: string; path: string }) {
    return readSavedProjectFile(location.actual, () => {
      if (locate(scope, location.path, 'read').actual !== location.actual)
        throw new RuntimeError('CONFLICT', 'Source moved before or during reading.')
    })
  }
  function diskSource(path: string, hash: string) {
    const review = extname(path).toLowerCase() === '.pdf' ? options.reviewedPdf?.(path, hash) : undefined
    const version = 'disk:' + hash + (review?.status === 'confirmed' ? ':ocr:' + review.revision : '')
    return { review, version }
  }
  async function sourceText(scope: ConversationScope, location: { actual: string; path: string }, page?: number, expectedVersion?: unknown) {
    if (page !== undefined && extname(location.actual).toLowerCase() !== '.pdf')
      throw new RuntimeError('CAPABILITY_UNSUPPORTED', 'Page-specific extraction requires a PDF.')
    const live = await options.liveSource(location.actual, page)
    let text: string, version: string, textOrigin: string | undefined
    if (live) {
      text = live.text
      textOrigin = live.textOrigin
      version = 'editor:' + live.revision
    } else {
      const bytes = await readDisk(scope, location)
      const hash = digest(bytes)
      const disk = diskSource(location.actual, hash)
      version = disk.version
      const pages = disk.review?.status === 'confirmed' ? disk.review.pages : undefined
      const readableRegions = disk.review?.regions?.filter(region => region.text && !region.feedback?.unreadable) ?? []
      const pageText = (original: string, n: number) => includeReviewedRegions(pages?.[String(n)] ?? original,
        readableRegions.filter(region => region.page === n))
      if (page !== undefined && pages?.[String(page)] !== undefined) {
        text = pageText('', page)
        textOrigin = 'user-confirmed'
      } else if (page !== undefined) {
        text = pageText((await pdfToTextPages(bytes, Infinity, page))[0] ?? '', page)
        textOrigin = readableRegions.some(region => region.page === page) ? 'includes-user-confirmed' : 'pdf-text'
      } else if (pages) {
        text = (await pdfToTextPages(bytes)).map((native, index) => pageText(native, index + 1)).join('\n\n')
        textOrigin = Object.keys(pages).length || readableRegions.length ? 'includes-user-confirmed' : 'pdf-text'
      } else if (/\.(?:snippet|workflow|evidence)\.json$/i.test(location.path)) {
        if (bytes.length > 2_000_000) throw new RuntimeError('PAYLOAD_LIMIT', 'This writing record exceeds 2 MB.')
        text = new TextDecoder('utf-8', { fatal: true }).decode(bytes)
        JSON.parse(text)
      } else {
        const result = await parseFileBytes(location.actual, bytes)
        if (!result.ok || typeof result.text !== 'string')
          throw new RuntimeError('CAPABILITY_UNSUPPORTED', result.error ?? 'Text extraction is unavailable for this file.')
        text = result.text
      }
      if (disk.review && diskSource(location.actual, hash).version !== version)
        throw new RuntimeError('CONFLICT', 'The user-confirmed PDF reading text changed during extraction.')
    }
    if (locate(scope, location.path, 'read').actual !== location.actual || (expectedVersion !== undefined && expectedVersion !== version))
      throw new RuntimeError('CONFLICT', 'Source version changed. Restart from the first page.')
    return { text, version, source: live ? 'editor' : 'disk', ...(textOrigin ? { textOrigin } : {}) }
  }
  async function tableSummary(input: Record<string, unknown>, context: RuntimeToolContext, onRow?: (row: ProjectAmountRow) => void) {
    const location = locate(context.scope, input.path, 'read')
    if (await options.liveSource(location.actual))
      throw new RuntimeError('CAPABILITY_UNSUPPORTED', 'Use the open worksheet range reader or save and close the document before summarizing.')
    const bytes = await readDisk(context.scope, location), version = 'disk:' + digest(bytes)
    if (input.version !== undefined && input.version !== version)
      throw new RuntimeError('CONFLICT', 'Worksheet source version changed.')
    const result = await summarizeProjectTable(location.actual, bytes, input, onRow)
    locate(context.scope, input.path, 'read')
    const citationHref = /\.xlsx$/i.test(location.path) && input.sheet
      ? projectCitationHref(location.path, version, input.sheet + '!' + input.range) : undefined
    return { path: location.path, absolutePath: location.actual, version, ...result, ...(citationHref ? { citationHref } : {}) }
  }
  async function verifyTableFile(context: RuntimeToolContext, path: string, version: string) {
    const location = locate(context.scope, path, 'read')
    if (context.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Report preparation cancelled.')
    if (await options.liveSource(location.actual) || 'disk:' + digest(await readDisk(context.scope, location)) !== version)
      throw new RuntimeError('CONFLICT', 'A source opened or changed during report preparation. Review it again: ' + path)
  }
  async function saveFile(path: string, contents: string | Buffer, context: RuntimeToolContext) {
    const location = locate(context.scope, path, 'create')
    const stage = options.stagePath(context.scope, randomUUID() + '-' + basename(location.path))
    writeFileSync(stage, contents, { flag: 'wx' })
    let result: unknown
    try {
      result = await options.commit({ source: stage, destination: location.actual, mode: 'create' }, context)
    } catch (error) {
      throw new RuntimeError(error instanceof RuntimeError ? error.code : 'SAVE_FAILED',
        (error instanceof Error ? error.message : String(error)) + ' Draft retained in the task workspace: ' + basename(stage),
        error instanceof RuntimeError ? error.sideEffect : 'may-have-occurred')
    }
    try { unlinkSync(stage) } catch { /* The committed document already exists. */ }
    return result
  }
  const catalog: RuntimeToolDefinition[] = [
    projectSourceSearch({ locate, sourceText, hiddenEntry }),
    ...projectEvidenceTools({ locate, sourceText, readDisk, saveFile }),
    ...(['folder_check_slide_sources', 'folder_export_slide_sources'] as const).map((name): RuntimeToolDefinition => {
      const publish = name === 'folder_export_slide_sources'
      return { name, effect: publish ? 'write' : 'read',
        description: publish ? 'Save a public Markdown source list by current slide number. Use the saved deck version from folder_check_slide_sources. Optionally link DOI identifiers explicitly designated for public sharing. Omits private excerpts, paths and document names.' :
          'Inspect the supporting quotes embedded in each slide. Map source document labels to workspace files to check current text and version. Report missing or changed evidence without altering any slide.',
        inputSchema: { type: 'object', required: publish ? ['path', 'version', 'output'] : ['path'], additionalProperties: false,
          properties: { path: pathField, version: { type: 'string' }, ...(publish ? { output: pathField, publicSources: { type: 'array', maxItems: 24, items: {
            type: 'object', additionalProperties: false, required: ['document', 'doi'], properties: { document: pathField, doi: { type: 'string', maxLength: 200 } } } } } : { materials: { type: 'array', maxItems: 24,
            items: { type: 'object', additionalProperties: false, required: ['document', 'path'], properties: { path: pathField, document: pathField } } } }) } },
        async execute(input, context) {
          const loc = locate(context.scope, input.path, 'read')
          if (extname(loc.path).toLowerCase() !== '.pptx' || await options.liveSource(loc.actual)) throw new RuntimeError('CAPABILITY_UNSUPPORTED', '请先保存并关闭演示稿。')
          const bytes = await readDisk(context.scope, loc), version = 'disk:' + digest(bytes)
          if ((publish || input.version !== undefined) && input.version !== version) throw new RuntimeError('CONFLICT', '演示稿已变化，请重新核对。')
          const result = await checkSlideSources(bytes, publish ? undefined : input.materials, async name => {
            const file = locate(context.scope, name, 'read'), current = await sourceText(context.scope, file)
            const text = current.source === 'editor' && /\.docx$/i.test(file.path) ? manuscriptParagraphs(current.text, true).join('\n') : current.text
            return { path: file.path, absolutePath: file.actual, version: current.version, text }
          }, publish ? input.publicSources : undefined)
          const sources = [{ path: loc.path, absolutePath: loc.actual, version }, ...result.sources]
          if (!publish) return { version, pages: result.pages, sources }
          const out = locate(context.scope, input.output, 'create')
          if (!/\.md$/i.test(out.path)) throw new RuntimeError('INVALID_ARGUMENT', '请指定新的 Markdown 文件。')
          const receipt = await saveFile(out.path, result.manifest, context)
          return { ...(receipt as Record<string, unknown>), sources }
        } }
    }),
    ...(['folder_preview_format_copy', 'folder_create_format_copy'] as const).map((name): RuntimeToolDefinition => {
      const create = name === 'folder_create_format_copy'
      return { name, effect: create ? 'write' : 'read',
        description: (create ? 'Create a separate editable manuscript using the exact saved version from preview. ' : 'Preview a saved manuscript in another format and inspect source and reopened object counts before creating the copy. ') +
          'Supports Word (.docx), Markdown and LaTeX with a local Pandoc installation. The new manuscript includes a migration report. Specify a new output filename; review links, raw syntax and objects that change.',
        inputSchema: { type: 'object', required: create ? ['path', 'output', 'version'] : ['path', 'output'], additionalProperties: false,
          properties: { path: pathField, output: pathField, version: { type: 'string' } } },
        async execute(input, context) {
          const source = locate(context.scope, input.path, 'read'), output = locate(context.scope, input.output, 'create')
          if (await options.liveSource(source.actual)) throw new RuntimeError('CONFLICT', '请保存并关闭源稿后核对版本。')
          const bytes = await readDisk(context.scope, source), version = 'disk:' + digest(bytes)
          if ((create || input.version !== undefined) && input.version !== version) throw new RuntimeError('CONFLICT', '源稿已改动，请重新预览。')
          const { bytes: result, ...report } = await convertProjectCopy(bytes, source.path, output.path, version, context.signal)
          const provenance = { path: source.path, absolutePath: source.actual, version }
          if (!create) return { ...provenance, ...report }
          if (context.signal.aborted || await options.liveSource(source.actual) || 'disk:' + digest(await readDisk(context.scope, source)) !== version)
            throw new RuntimeError('CONFLICT', '转换期间源稿已变化，请重新预览。')
          const receipt = await saveFile(output.path, result, context)
          return { ...(receipt as Record<string, unknown>), ...report, sources: [provenance] }
        } }
    }),
    ...writingWorkflowTools({ locate, readDisk, liveSource: options.liveSource, saveFile }),
    ...(options.interviewTurns ? projectInterviewTools({ turns: options.interviewTurns, saveFile }) : []),
    {
      name: 'folder_inspect_word_sources', effect: 'read',
      description: 'Inspect a saved Word manuscript or reference. Return section and block locators, figures and captions, OMML, table values, chart series and legacy conversion warnings. The file role comes from the user-selected basket, never the document format.',
      inputSchema: { type: 'object', additionalProperties: false, required: ['path'],
        properties: { path: pathField, offset: offsetField, limit: { type: 'integer', minimum: 1, maximum: 32 } } },
      async execute(input, context) {
        const file = locate(context.scope, input.path, 'read')
        if (!/\.docx?$/i.test(file.path)) throw new RuntimeError('INVALID_ARGUMENT', 'Select a Word file')
        const { inspectResearchWord } = await import('./research-word-source')
        const word = await inspectResearchWord(file.path, await readDisk(context.scope, file))
        const offset = numberField(input.offset, 0, 0, 1_000_000), limit = numberField(input.limit, 12, 1, 32)
        const headingBlocks = new Set(word.sections.map(s => s.paragraph))
        const entries = [
          ...word.sections.map(s => ({ ...s, kind: 'heading' })),
          ...word.paragraphs.filter(p => p.text.trim() && !headingBlocks.has(p.paragraph))
            .map(p => ({ paragraph: p.paragraph, text: p.text.slice(0, 1200), truncated: p.text.length > 1200, kind: 'passage' })),
          ...word.figures.map(({ data: _data, ...s }) => ({ ...s, kind: 'image' })),
          ...word.equations.map(s => ({ ...s, kind: 'equation' })),
          ...word.tables.map(({ xml: _xml, ...s }) => ({ ...s, kind: 'table' })),
          ...word.charts.map(s => ({ ...s, kind: 'chart' })),
        ].sort((a, b) => a.paragraph - b.paragraph)
        if (context.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Word inspection cancelled')
        const selected = entries.slice(offset, offset + limit)
        if (JSON.stringify(selected).length > 250000) throw new RuntimeError('PAYLOAD_LIMIT', 'Select fewer Word assets or inspect a specific object in Word')
        return { path: word.sourcePath, sha256: word.sha256, warnings: word.warnings, entries: selected,
          total: entries.length, ...(offset + limit < entries.length ? { nextOffset: offset + limit } : {}) }
      },
    },
    researchFolderIndexTool(locate, options.researchSourceRoles, options.researchSources),
    sourceBasketTool({ search: options.searchReceipt ?? (() => undefined), locate, sourceText, saveFile }),
    ...writingSnippetTools({ locate, sourceText, readDisk, saveFile }),
    outlineOptionsTool({ locate, sourceText, saveFile }),
    {
      name: 'folder_facts', effect: 'read',
      description: 'Look up user-confirmed facts and terms for this project only, including their source versions and applicable manuscripts. Check source versions before citing. Only the user may confirm or change a card.',
      inputSchema: { type: 'object', additionalProperties: false, properties: { query: { type: 'string', maxLength: 240 } } },
      async execute(input, context) {
        options.directory(context.scope)
        if (input.query !== undefined && (typeof input.query !== 'string' || input.query.length > 240))
          throw new RuntimeError('INVALID_ARGUMENT', 'Invalid fact query.')
        const query = String(input.query ?? '').trim().toLowerCase()
        return { facts: (options.facts?.(context.scope) ?? []).filter(fact =>
          [fact.label, fact.value, fact.appliesTo].some(text => text.toLowerCase().includes(query))) }
      },
    },
    {
      name: 'folder_list', effect: 'read',
      description: options.siblingsOnly
        ? 'List supported source filenames beside the current saved document, without reading contents. Omit path.'
        : 'List ordinary files and subfolders directly in the selected project. For the project root pass {} with no path. Traverse subfolders by their returned relative path. Listing does not read contents.',
      inputSchema: { type: 'object', additionalProperties: false, properties: { path: pathField, offset: offsetField, limit: { type: 'integer', minimum: 1, maximum: 200 } } },
      async execute(input, context) {
        if (context.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Folder listing cancelled.')
        if (options.siblingsOnly && input.path !== undefined && input.path !== '.')
          throw new RuntimeError('CAPABILITY_DENIED', 'Only the current document folder can be listed.')
        const location = locate(context.scope, input.path ?? '.', 'read')
        const offset = numberField(input.offset, 0, 0, 1_000_000), limit = numberField(input.limit, 100, 1, 200)
        const items = []
        let position = 0
        for await (const entry of await opendir(location.actual)) {
          if (context.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Folder listing cancelled.')
          if (hiddenEntry(entry.name) || !(entry.isDirectory() || entry.isFile())) continue
          if (options.siblingsOnly && (!entry.isFile() || !siblingSource(entry.name))) continue
          if (position++ < offset) continue
          if (items.length === limit) break
          items.push({ path: [location.path, entry.name].filter(Boolean).join('/'), kind: entry.isDirectory() ? 'directory' : 'file' })
        }
        if (locate(context.scope, input.path ?? '.', 'read').actual !== location.actual)
          throw new RuntimeError('CONFLICT', 'The listed folder changed.')
        return { items, ...(position > offset + limit ? { nextOffset: offset + limit } : {}) }
      },
    },
    {
      name: 'folder_read', effect: 'read',
      description: (options.siblingsOnly
        ? 'Read one source beside the current saved document by filename. Cite its filename and page when applicable. '
        : 'Read one project source by path relative to the selected project root. Never prefix the root folder name. Cite returned citationHref verbatim when available. ') +
        'Supports Word, Excel, CSV, PDF and other documents. Prefers the open editor buffer. For PDF specify a 1-based visible page. Pass the same version, path and page with nextOffset as the UTF-16 offset when continuing. Empty PDF text requires inspection or OCR.',
      inputSchema: { type: 'object', required: ['path'], additionalProperties: false, properties: { path: pathField, page: { type: 'integer', minimum: 1 }, quote: { type: 'string', minLength: 1, maxLength: 1000, description: 'Exact Word, Markdown or plain-text passage for an in-text citation. Read the document before choosing.' }, offset: offsetField, version: { type: 'string' }, limit: { type: 'integer', minimum: 1, maximum: 32000 } } },
      async execute(input, context) {
        if (context.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Source read cancelled.')
        const location = locate(context.scope, input.path, 'read')
        if (!location.path) throw new RuntimeError('INVALID_ARGUMENT', 'Choose a file to read.')
        const offset = numberField(input.offset, 0, 0, 100_000_000), limit = numberField(input.limit, 16000, 1, 32000)
        const page = input.page === undefined ? undefined : numberField(input.page, 1, 1, 100000)
        const { text, version, source, textOrigin } = await sourceText(context.scope, location, page, input.version)
        if (context.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Source read cancelled.')
        let quoteAnchor: string | undefined
        if (input.quote !== undefined) {
          const quote = input.quote
          if (!/\.(docx|md|markdown|txt)$/i.test(location.path) || typeof quote !== 'string' || !quote.trim() || quote.length > 1000)
            throw new RuntimeError('INVALID_ARGUMENT', 'Choose an exact passage from a Word, Markdown or text document.')
          const paragraphs = manuscriptParagraphs(text, source === 'editor' && /\.docx$/i.test(location.path))
          if (!paragraphs.some(line => line.includes(quote))) throw new RuntimeError('CONFLICT', 'The quoted text was not found in this document.')
          quoteAnchor = 'quote: ' + quote
        }
        if (offset > text.length) throw new RuntimeError('INVALID_ARGUMENT', 'Offset exceeds source length.')
        const splitsSurrogatePair = (index: number) =>
          /[\uD800-\uDBFF]/.test(text[index - 1] ?? '') && /[\uDC00-\uDFFF]/.test(text[index] ?? '')
        if (splitsSurrogatePair(offset))
          throw new RuntimeError('INVALID_ARGUMENT', 'Source offset is outside a valid UTF-16 boundary.')
        let end = Math.min(text.length, offset + limit)
        if (splitsSurrogatePair(end)) {
          end--
          // A limit of one still needs to advance past a supplementary character.
          if (end === offset) end += 2
        }
        return { path: location.path, ...(!options.siblingsOnly ? { absolutePath: location.actual } : {}), version, source, ...(textOrigin ? { textOrigin } : {}), offset, totalLength: text.length, text: text.slice(offset, end),
          ...(quoteAnchor ? { quoteAnchor, ...(!options.siblingsOnly ? { citationHref: projectCitationHref(location.path, version, quoteAnchor) } : {}) } : {}),
          ...(page === undefined ? {} : { page, textStatus: text.trim() ? 'present' : 'no-text',
            ...(text.trim() && !options.siblingsOnly ? { citationHref: projectCitationHref(location.path, version, 'p. ' + page) } : {}) }), ...(end < text.length ? { nextOffset: end } : {}) }
      },
    },
    {
      name: 'folder_review_draft', effect: 'read',
      description: 'Check a proposed shorter paragraph or abstract against a specific version and paragraph range of the manuscript. Read folder_read first. In abstract mode choose only body paragraphs as evidence. Returns exact character counts, missing required phrases or citations, unsupported written quantities and matching source paragraphs. Literal matches alone do not verify the meaning of a claim. Report unmet constraints before proposing an edit.',
      inputSchema: { type: 'object', additionalProperties: false,
        required: ['path', 'version', 'mode', 'firstParagraph', 'lastParagraph', 'candidate'], properties: {
          path: pathField, version: { type: 'string', minLength: 1 }, mode: { enum: ['compression', 'abstract'], type: 'string' },
          firstParagraph: { type: 'integer', minimum: 1 }, lastParagraph: { type: 'integer', minimum: 1 },
          candidate: { type: 'string', minLength: 1, maxLength: 32000 }, maxCharacters: { type: 'integer', minimum: 1, maximum: 32000 },
            title: { type: 'string', maxLength: 300 }, keywords: { type: 'array', maxItems: 16, items: { type: 'string', maxLength: 120 } },
            recheck: { type: 'boolean', description: 'Recheck a previously reviewed draft against the current manuscript; pass the previous manuscript version.' },
          retain: { type: 'array', maxItems: 40, items: { type: 'string', minLength: 1, maxLength: 500 } },
        } },
      async execute(input, context) {
        const location = locate(context.scope, input.path, 'read')
        const ext = extname(location.actual).toLowerCase()
        if (!['.txt', '.md', '.markdown', '.tex', '.docx'].includes(ext) || !input.version)
          throw new RuntimeError('INVALID_ARGUMENT', 'Choose a versioned Word, text, Markdown or LaTeX manuscript.')
          const source = await sourceText(context.scope, location, undefined, input.recheck === true ? undefined : input.version)
        const lines = manuscriptParagraphs(source.text, ext === '.docx' && source.source === 'editor')
          const changed = source.version !== input.version
          if (changed && Number(input.lastParagraph) > lines.length)
            return { path: location.path, absolutePath: location.actual, version: source.version, previousVersion: input.version, status: 'needs-review', reason: 'source-range-changed' }
        return { path: location.path, absolutePath: location.actual, version: source.version,
            ...reviewManuscriptDraft(lines, input), ...(changed ? { status: 'needs-review', previousVersion: input.version, reason: 'source-version-changed' } : {}) }
      },
    },
    {
      name: 'folder_check_facts', effect: 'read',
      description: 'Compare one user-confirmed card against explicitly named fields (label: value) in a selected manuscript. Report original excerpts and paragraph numbers for review, respecting saved exceptions. For free-form scope descriptions, check the card applies to the manuscript first. No text is modified. Continue with nextOffset and the same version and factRevision.',
      inputSchema: { type: 'object', required: ['path', 'label'], additionalProperties: false, properties: {
        path: pathField, label: { type: 'string', minLength: 1, maxLength: 120 },
        offset: offsetField, version: { type: 'string' }, factRevision: { type: 'string' },
      } },
      async execute(input, context) {
        const location = locate(context.scope, input.path, 'read')
        const fact = options.facts?.(context.scope).find(card => card.label === input.label)
        if (!fact) throw new RuntimeError('INVALID_ARGUMENT', 'Select a confirmed card in this workspace.')
        const scopePath = fact.appliesTo.trim().replaceAll('\\', '/').normalize('NFC')
        if (/^[^,，;；|\n]+\.(?:md|markdown|txt|tex|docx)$/i.test(scopePath) &&
            scopePath !== (scopePath.includes('/') ? location.path : basename(location.path)).normalize('NFC'))
          throw new RuntimeError('INVALID_ARGUMENT', 'The confirmed card names a different manuscript.')
        const ext = extname(location.path).toLowerCase()
        if (!['.txt', '.md', '.markdown', '.tex', '.docx'].includes(ext))
          throw new RuntimeError('CAPABILITY_UNSUPPORTED', 'Select a text, Markdown, LaTeX or Word manuscript.')
        const offset = numberField(input.offset, 0, 0, 8_000_000)
        if ((offset && (!input.version || !input.factRevision)) || (input.factRevision && input.factRevision !== fact.revision))
          throw new RuntimeError('CONFLICT', 'Restart the comparison with the current card and manuscript.')
        const { text, version, source } = await sourceText(context.scope, location, undefined, input.version)
        if (text.length > 8_000_000) throw new RuntimeError('PAYLOAD_LIMIT', 'The manuscript exceeds the fact comparison budget.')
        const checked = checkManuscriptFact(text, location.path, fact, ext === '.docx' && source === 'editor', offset)
        options.recordFactPassages?.(context.scope, fact.label, { path: location.path, revision: fact.revision, version, offset,
          endOffset: checked.nextOffset ?? null, paragraphs: checked.paragraphs })
        return { path: location.path, absolutePath: location.actual, version, label: fact.label, expected: fact.value, appliesTo: fact.appliesTo,
          factRevision: fact.revision, source: fact.source, ...checked }
      },
    },
    {
      name: 'folder_check_sources', effect: 'read',
      description: 'Recheck versions returned by folder_read or folder_table_summary before reusing citations or report figures. Supply the recorded paths and versions. A changed version means the excerpt or figures must be verified again.',
      inputSchema: { type: 'object', required: ['sources'], additionalProperties: false, properties: {
        sources: { type: 'array', minItems: 1, maxItems: 20, items: { type: 'object', required: ['path', 'version'],
          additionalProperties: false, properties: { path: pathField, version: { type: 'string', minLength: 1, maxLength: 512 } } } },
      } },
      async execute(input, context) {
        if (!Array.isArray(input.sources) || !input.sources.length || input.sources.length > 20)
          throw new RuntimeError('INVALID_ARGUMENT', 'Specify 1–20 recorded sources.')
        const sources = []
        for (const item of input.sources) {
          if (context.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Source check cancelled.')
          if (!item || typeof item !== 'object' || typeof item.version !== 'string' || !item.version)
            throw new RuntimeError('INVALID_ARGUMENT', 'Each source requires its path and recorded version.')
          const location = locate(context.scope, item.path, 'read')
          try {
            const live = await options.liveSource(location.actual)
            const version = live ? 'editor:' + live.revision : diskSource(location.actual, digest(await readDisk(context.scope, location))).version
            sources.push({ path: location.path, recordedVersion: item.version, version, status: version === item.version ? 'unchanged' : 'needs-review' })
          } catch (error) {
            const missing = (error as NodeJS.ErrnoException).code === 'ENOENT'
            sources.push({ path: location.path, recordedVersion: item.version, status: missing ? 'missing' : 'unavailable',
              reason: error instanceof Error ? error.message : String(error) })
          }
        }
        options.directory(context.scope)
        return { sources }
      },
    },
    {
      name: 'folder_table_summary', effect: 'read', inputSchema: tableSummarySchema,
      description: 'Check quality and compute grouped signed decimal totals from a closed project XLSX, CSV or TSV. Specify an A1 range with headers, exact field names and included statuses. XLSX requires the sheet name. Use repeatable IDs only when the user confirms that repeated IDs are separate records. Optionally require ISO text dates and a specific unit column value. Review addressed findings before using calculated results.',
      execute: tableSummary,
    },
    {
      name: 'folder_compare_tables', effect: 'read',
      description: 'Compare two saved XLSX/CSV/TSV versions by the same unique record key, status filter, group and signed amount columns. Returns added, removed, reclassified and corrected records with cell addresses and their contributions to the total change. Inspect quality issues before reporting. Use both versions with nextOffset to page through the changes.',
      inputSchema: { type: 'object', additionalProperties: false,
        required: [...tableSummarySchema.required, 'oldPath', 'oldRange'], properties: { ...tableSummarySchema.properties,
          oldPath: pathField, oldRange: tableSummarySchema.properties.range, oldSheet: tableSummarySchema.properties.sheet,
          oldVersion: { type: 'string' }, offset: offsetField } },
      async execute(input, context) {
        const offset = numberField(input.offset, 0, 0, 100000)
        if (offset && (!input.oldVersion || !input.version))
          throw new RuntimeError('CONFLICT', 'Continuation requires both recorded source versions.')
        const oldRows = new Map<string, ProjectAmountRow>(), newRows = new Map<string, ProjectAmountRow>()
        const previous = await tableSummary({ ...input, path: input.oldPath, range: input.oldRange, sheet: input.oldSheet, version: input.oldVersion },
          context, row => oldRows.set(row.id, row))
        if (context.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Comparison cancelled.')
        const current = await tableSummary(input, context, row => newRows.set(row.id, row))
        const sources = [previous, current].map(({ path, absolutePath, version, criteria, status, issues }) => ({ path, absolutePath, version,
          criteria, status, ...(status !== 'calculated' ? { issues: issues.map(({ address, reason, first }) => ({ address, reason, ...(first ? { first } : {}) })) } : {}) }))
        if (previous.status !== 'calculated' || current.status !== 'calculated') return { status: 'needs-review', sources }
        return { status: 'calculated', sources, previousTotal: previous.total, currentTotal: current.total,
          ...compareAmountRows(oldRows, newRows, offset) }
      },
    },
    {
      name: 'folder_create_table_report', effect: 'write',
      description: 'Create an editable Markdown report using verified worksheet arithmetic, when the user asks to save a report. Pass the source version from folder_table_summary and the same criteria. Supply a new output .md path and report language zh or en. A chart is included for 1–30 groups unless chart is false. A changed source or unresolved quality issue prevents publication.',
      inputSchema: { ...tableSummarySchema, required: [...tableSummarySchema.required, 'version', 'output', 'language'],
        properties: { ...tableSummarySchema.properties, output: pathField, language: { type: 'string', enum: ['zh', 'en'] }, chart: { type: 'boolean' } } },
      async execute(input, context) {
        if (typeof input.version !== 'string' || typeof input.output !== 'string' || !/\.md$/i.test(input.output) || (input.language !== 'zh' && input.language !== 'en'))
          throw new RuntimeError('INVALID_ARGUMENT', 'Specify the verified source version, report language and a new Markdown output path.')
        const data = await tableSummary(input, context)
        if (data.status !== 'calculated') return data
        const output = locate(context.scope, input.output, 'create')
        const sections = tableReportSections(data, output.path, data.path, data.version, input.language, input.chart !== false)
        const report = renderTableReport({ source: data.path, version: data.version, criteria: data.criteria, total: data.total, language: input.language, sections })
        await verifyTableFile(context, data.path, data.version)
        const receipt = await saveFile(output.path, report, context)
        return { ...(receipt as Record<string, unknown>), sourcePath: data.path, sourceVersion: data.version }
      },
    },
    {
      name: 'folder_recheck_table_report', effect: 'read',
      description: 'Recalculate an explicitly linked Markdown report against its saved source and original criteria. Pass the report version from folder_read. Preview previous and proposed report sections independently, including generated chart data, and locate intact anchors. Use an individually reviewed edit for selected passages. Leave manually edited sections and missing sources for user review.',
      inputSchema: { type: 'object', additionalProperties: false, required: ['path', 'version'], properties: { path: pathField, version: { type: 'string' } } },
      async execute(input, context) {
        const report = locate(context.scope, input.path, 'read')
        if (!/\.md$/i.test(report.path) || typeof input.version !== 'string') throw new RuntimeError('INVALID_ARGUMENT', 'Select the version of a saved Markdown report.')
        const read = await sourceText(context.scope, report, undefined, input.version)
        const link = readTableReportLink(read.text)
        if (!link) return { status: 'no-verifiable-link', report: report.path }
        const reportSource = { path: report.path, absolutePath: report.actual, version: read.version }
        const base = { report: report.path, path: link.source, previousVersion: link.version, previousTotal: link.total,
          paragraph: link.paragraphNumber, ...(link.paragraphNumber ? { excerpt: link.paragraph } : {}) }
        const criteria = tableCriteria(link.criteria)
        try {
          const current = await tableSummary({ ...criteria, path: link.source, version: undefined }, context)
          const candidate = current.status === 'calculated' ? tableReportSections(current, report.path, current.path, current.version,
            link.language === 'zh' ? 'zh' : 'en', Boolean(link.sections?.chart), link.baseline) : undefined
          const updates = recheckTableSections(read.text, link, candidate)
          return { ...base, status: current.status !== 'calculated' || current.version !== link.version || !link.paragraphNumber ||
            updates.some(update => update.status !== 'unchanged') ? 'needs-review' : 'current', updates,
            version: current.version, currentTotal: current.status === 'calculated' ? current.total : null,
            currentGroups: current.status === 'calculated' ? current.groups : undefined, issues: current.issues, criteria: current.criteria,
            sources: [reportSource, { path: current.path, absolutePath: current.absolutePath, version: current.version, criteria: current.criteria }] }
        } catch (error) {
          if ((error as NodeJS.ErrnoException).code === 'ENOENT')
            return { ...base, status: 'missing-source', updates: recheckTableSections(read.text, link), sources: [reportSource] }
          if (error instanceof RuntimeError && ['INVALID_ARGUMENT', 'CAPABILITY_UNSUPPORTED'].includes(error.code))
            return { ...base, status: 'needs-review', reason: error.message, updates: recheckTableSections(read.text, link), sources: [reportSource] }
          throw error
        }
      },
    },
    {
      name: 'folder_create_periodic_table_report', effect: 'write',
      description: 'After the user selects a prior linked Markdown report and the saved table for the current period, reuse the recorded calculation criteria and create a fresh Markdown copy. Supply both versions from folder_read or folder_table_summary; omit sourceVersion only when the new file is absent. Use fixedHeadings only for headings explicitly chosen by the user for reuse. Choose the prior report as the previous-period or prior-year baseline. With missing data, the new draft marks it pending. The prior report stays intact.',
      inputSchema: { type: 'object', additionalProperties: false, required: ['report', 'reportVersion', 'path', 'range', 'period', 'output'], properties: {
        report: pathField, reportVersion: { type: 'string' }, path: pathField, sourceVersion: { type: 'string' },
        range: tableSummarySchema.properties.range, sheet: tableSummarySchema.properties.sheet, output: pathField,
        period: { type: 'string', minLength: 1, maxLength: 120 }, comparison: { type: 'string', enum: ['previous', 'year-over-year'] },
        fixedHeadings: { type: 'array', maxItems: 20, uniqueItems: true, items: { type: 'string', minLength: 1, maxLength: 120 } },
        language: { type: 'string', enum: ['zh', 'en'] },
      } },
      async execute(input, context) {
        const report = locate(context.scope, input.report, 'read'), output = locate(context.scope, input.output, 'create')
        const source = locate(context.scope, input.path, 'read')
        if (!/\.md$/i.test(report.path) || !/\.md$/i.test(output.path) || !/\.(xlsx|csv|tsv)$/i.test(source.path) ||
            typeof input.reportVersion !== 'string' || !/^disk:[a-f0-9]{64}$/.test(input.reportVersion) ||
            typeof input.period !== 'string' || !input.period.trim() || input.period.length > 120 || /[\r\n]/.test(input.period) ||
            typeof input.range !== 'string' || (input.comparison !== undefined && input.comparison !== 'previous' && input.comparison !== 'year-over-year') ||
            (input.language !== undefined && input.language !== 'zh' && input.language !== 'en'))
          throw new RuntimeError('INVALID_ARGUMENT', 'Select a saved linked Markdown report, the current period and table range, and a new Markdown output.')
        const read = await sourceText(context.scope, report, undefined, input.reportVersion)
        const link = readTableReportLink(read.text)
        if (!link) throw new RuntimeError('INVALID_ARGUMENT', 'Choose a previous report with verifiable table criteria.')
        if (!link.paragraphNumber || recheckTableSections(read.text, link).some(section => section.id === 'criteria' && section.status === 'manually-edited'))
          throw new RuntimeError('CONFLICT', 'Verify the prior report’s edited figures and criteria before using it as a baseline.')
        if (report.path.toLowerCase() === output.path.toLowerCase()) throw new RuntimeError('CONFLICT', 'Choose a new output path for this period.')
        const fixed = periodicFixedSections(read.text, input.fixedHeadings)
        const language = input.language ?? link.language ?? (/[\u3400-\u9fff]/.test(link.paragraph) ? 'zh' : 'en')
        const baseline: ReportBaseline = { path: link.source, version: link.version, criteria: link.criteria, total: link.total,
          kind: input.comparison === 'year-over-year' ? 'year-over-year' : 'previous' }
        let current: Awaited<ReturnType<typeof tableSummary>> | undefined
        try {
          current = await tableSummary({ ...tableCriteria(link.criteria), path: source.path, range: input.range, sheet: input.sheet,
            previousTotal: link.total, version: input.sourceVersion }, context)
        } catch (error) {
          if ((error as NodeJS.ErrnoException).code !== 'ENOENT' || input.sourceVersion !== undefined) throw error
        }
        if (current && input.sourceVersion === undefined)
          throw new RuntimeError('CONFLICT', 'Review the current source and supply its saved version before creating this report.')
        if (current?.status === 'needs-review') return current
        const oldSource = { path: report.path, absolutePath: report.actual, version: input.reportVersion }
        const sources = current ? [oldSource, { path: current.path, absolutePath: current.absolutePath, version: current.version, criteria: current.criteria }] : [oldSource]
        await verifyTableFile(context, report.path, input.reportVersion)
        if (current) await verifyTableFile(context, current.path, current.version)
        else {
          try {
            await readDisk(context.scope, source)
            throw new RuntimeError('CONFLICT', 'The current source is now available. Review its version first.')
          } catch (error) {
            if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error
          }
        }
        if (current?.status !== 'calculated') {
          const heading = language === 'zh' ? '# 周期报告 · ' : '# Periodic report · '
          const contents = [heading + input.period.replace(/[\\[\]*_`<>]/g, '\\$&'), ...fixed, periodicChangeNotes(language, link), ''].join('\n\n')
          const receipt = await saveFile(output.path, contents, context)
          return { ...(receipt as Record<string, unknown>), status: 'data-pending', reason: current?.status ?? 'missing-source', sources }
        }
        const sections = tableReportSections(current, output.path, current.path, current.version, language, true, baseline)
        const contents = renderTableReport({ source: current.path, version: current.version, criteria: current.criteria, total: current.total,
          period: input.period, language, baseline, sections }, [...fixed, periodicChangeNotes(language, link, sections.summary, current.total)])
        const receipt = await saveFile(output.path, contents, context)
        return { ...(receipt as Record<string, unknown>), status: 'saved', period: input.period, total: current.total,
          baseline, changePercent: current.changePercent, sources }
      },
    },
    {
      name: 'folder_merge_word_reviews', effect: 'write', inputSchema: mergeWordReviewsSchema,
      description: 'Merge native Word comments and replies from the user’s versioned manuscript and its review copies into a new local Markdown review checklist. Retains authors, dates, per-copy status, exact quotations and source versions. Ambiguous or changed anchors are listed separately. Use disk versions from folder_read, then specify a new .md output and report language. Original Word files are never edited.',
      async execute(input, context) {
        const result = await mergeWordReviews(input, async path => {
          const location = locate(context.scope, path, 'read')
          if (await options.liveSource(location.actual)) throw new RuntimeError('CONFLICT', 'Save and close this review document before merging: ' + location.path)
          return { path: location.path, bytes: await readDisk(context.scope, location) }
        }, context.signal)
        if (context.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Review merge cancelled.')
        const { report, ...summary } = result
        const sources = summary.sources.map(item => ({ ...item, absolutePath: locate(context.scope, item.path, 'read').actual }))
        const receipt = await saveFile(input.output as string, report, context)
        return { ...(receipt as Record<string, unknown>), ...summary, sources }
      },
    },
    {
      name: 'folder_create_delivery', effect: 'write', inputSchema: deliverySchema,
      description: 'Prepare a local ZIP containing only the deliverables explicitly selected by the user. Preview the final saved bytes, paths, versions, native Word comment counts and optional recorded PDF source pages. References are checked but never bundled unless separately selected. Use create with the previewed file versions and a new .zip output only when the user requests the package; resolve all issues first.',
      async execute(input, context) {
        const result = await prepareProjectDelivery(input, async path => {
          const location = locate(context.scope, path, 'read')
          return { path: location.path, bytes: await readDisk(context.scope, location) }
        }, context.signal)
        if (result.status !== 'prepared') return result
        const receipt = await saveFile(input.output as string, result.bytes, context)
        return { ...(receipt as Record<string, unknown>), status: 'saved', manifest: result.manifest }
      },
    },
    {
      name: 'folder_presentation_outline', effect: 'read',
      description: 'Inspect a closed saved PPTX, its slide titles, speaker time estimates, source names and original edition metadata. Pass selectedPages to preview a shorter version. To check a derived file against its source, pass derivedFrom.sourcePath and sourceVersion to folder_check_sources.',
      inputSchema: { type: 'object', required: ['path'], additionalProperties: false,
          properties: { path: pathField, version: variantFields.version, selectedPages: variantFields.selectedPages, targetMinutes: variantFields.targetMinutes } },
      async execute(input, context) {
        const location = locate(context.scope, input.path, 'read')
        if (extname(location.path).toLowerCase() !== '.pptx' || await options.liveSource(location.actual))
          throw new RuntimeError('CAPABILITY_UNSUPPORTED', 'Select a saved and closed PPTX.')
        const { outline } = await inspectOrDerivePresentation(await readDisk(context.scope, location), location.path, input, false)
        return { ...outline, path: location.path, absolutePath: location.actual }
      },
    },
    {
      name: 'folder_create_presentation_variant', effect: 'write',
      description: 'Create an independent native PPTX for a chosen audience and duration. Preview using folder_presentation_outline, then supply the exact source version, selected 1-based pages and a distinct new output path. Retains selected content, notes and their sources in original order. Never overwrites either version.',
      inputSchema: { type: 'object', required: ['path', 'version', 'output', 'selectedPages', 'audience', 'targetMinutes'],
        additionalProperties: false, properties: { ...variantFields, output: pathField } },
      async execute(input, context) {
        const location = locate(context.scope, input.path, 'read'), output = locate(context.scope, input.output, 'create')
        if (extname(location.path).toLowerCase() !== '.pptx' || extname(output.path).toLowerCase() !== '.pptx' || await options.liveSource(location.actual))
          throw new RuntimeError('CAPABILITY_UNSUPPORTED', 'Choose a closed PPTX source and a new PPTX file.')
        const result = await inspectOrDerivePresentation(await readDisk(context.scope, location), location.path, input, true)
        if (!result.output || !result.edition || context.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Publication cancelled.')
        if (await options.liveSource(location.actual) || 'disk:' + digest(await readDisk(context.scope, location)) !== result.edition.sourceVersion)
          throw new RuntimeError('CONFLICT', 'The source changed during preparation. Inspect it again.')
        const receipt = await saveFile(output.path, result.output, context)
        return { ...(receipt as Record<string, unknown>), edition: result.edition, selected: result.outline.selected }
      },
    },
    {
      name: 'folder_create_pptx', effect: 'write',
      description: 'Create a new editable PowerPoint presentation in the authorized project folder from a Markdown outline. Use a relative .pptx path in an existing folder and one # Title per slide (1–100 slides). Never overwrites.',
      inputSchema: { type: 'object', required: ['path', 'outline'], additionalProperties: false,
        properties: { path: { ...pathField, pattern: '\\.[pP][pP][tT][xX]$', description: 'Relative filename including the .pptx extension.' }, outline: projectPptxOutline } },
      async execute(input, context) {
        const { scope, signal } = context
        if (!scope.projectWorkspaceId || !scope.projectLocationVersion || context.actor !== 'root-coordinator' ||
            options.siblingsOnly || options.researchSources || context.options?.researchPresentation)
          throw new RuntimeError('CAPABILITY_DENIED', 'Presentation creation requires a writable project folder.')
        const output = locate(scope, input.path, 'create')
        if (extname(output.path).toLowerCase() !== '.pptx' || Object.keys(input).some(key => key !== 'path' && key !== 'outline'))
          throw new RuntimeError('INVALID_ARGUMENT', 'Specify only a relative .pptx path and a Markdown outline.')
        if (signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Presentation creation cancelled.')
        if (lstatSync(output.actual, { throwIfNoEntry: false }))
          throw new RuntimeError('ALREADY_EXISTS', 'Choose a new presentation filename.')
        const { bytes, slideCount } = await createProjectPptx(input.outline)
        if (signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Presentation creation cancelled.')
        if (locate(scope, output.path, 'create').actual !== output.actual)
          throw new RuntimeError('CONFLICT', 'The project destination changed during generation.')
        const receipt = await saveFile(output.path, bytes, context)
        try {
          if (!(await readDisk(scope, output)).equals(bytes)) throw new Error('Saved bytes changed.')
        } catch {
          throw new RuntimeError('SAVE_FAILED', 'Presentation committed but could not be verified. Check ' + output.path, 'may-have-occurred')
        }
        return { ...(receipt as Record<string, unknown>), path: output.path, slideCount, verified: true }
      },
    },
    {
      name: 'folder_create_text', effect: 'write',
      description: 'Create a new editable UTF-8 Markdown, plain text, CSV, TSV, TeX or BibTeX file in the selected folder. Use a filename for a root output or a relative path in an existing subfolder. Returns the actual saved path. Never replaces an existing file.',
      inputSchema: { type: 'object', required: ['path', 'text'], additionalProperties: false, properties: { path: pathField, text: { type: 'string', maxLength: 2000000 } } },
      async execute(input, context) {
        const location = locate(context.scope, input.path, 'create')
        if (typeof input.text !== 'string' || input.text.length > 2_000_000 || !['.md', '.markdown', '.txt', '.csv', '.tsv', '.tex', '.bib'].includes(extname(location.path).toLowerCase()))
          throw new RuntimeError('INVALID_ARGUMENT', 'Expected a supported text document and up to 2 million characters.')
        return saveFile(location.path, input.text, context)
      },
    },
  ]
  if (options.siblingsOnly) return catalog.filter(tool => tool.name === 'folder_read' || tool.name === 'folder_list')
  return options.researchSources ? catalog.filter(tool => researchFolderToolNames.has(tool.name)) : catalog
}
