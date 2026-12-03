import { clipText } from '../preview'
import type { Editor } from '@tiptap/core'
import JSZip from 'jszip'
import {
  applyTrackedChangesXml,
  BLANK_BULLET_NUM_ID,
  BLANK_ORDERED_NUM_ID,
  buildBlankDocx,
  cleanMoveRangeMarkers,
  compareDocuments,
  countTrackedChangesXml,
  findChartWorkbookPath,
  nextNoteId,
  parseChartPartXml,
  parseDocx,
  parsePropertyChanges,
  patchChartPartXml,
  patchChartWorkbookXlsxBase64,
  pendingHeadingLevel,
  planRemoveParts,
  readDocxPartBase64,
  readSections,
  removePartsRefusalMessage,
  removePartsRefusalMessageFor,
  saveDocx,
  type CommentInfo,
  type CompareGranularity,
  type CompareIgnore,
  type CompareSummary,
  type DocumentProperties,
  type HeaderFooter,
  type HfPartInfo,
  type NoteInfo,
  type PropertyChanges,
  type RemovePartsOptions,
  type RemovedPartBinding,
  type RemovePartsPlan,
  type RevisionXmlFilter,
  type SaveOptions,
  type SectionInfo,
  type StyleUpsert,
  type PictureWatermarkSpec,
  type WatermarkSpec,
  isContentControlLock,
  type ContentControlSpec,
} from '@neuprose/docx-engine'
import type { FloatSpec } from '../../../../apps/docs/src/renderer/ai/floating-ops'
import type { AiNotesAccess, NoteKind } from '../../../../apps/docs/src/renderer/ai/note-ops'
import type { AiCommentsAccess } from '../../../../apps/docs/src/renderer/ai/tools'
import { ensureDom } from '../dom'
import type { PathContext } from '../fs'
import type { BatchMode } from '../batch'
import { classifyOpError, opSuggestion, type OpFailure } from '../op-errors'
import {
  signatureFromSchema,
  withFingerprint,
  type JsonSchema,
  type OpCatalog,
  type OpEntry,
} from '../op-catalog'
import { CliError, EXIT } from '../result'
import { readImageSource } from './image-source'
import { imageSize } from './image-size'
import { applySectionEdits, pageSetupAccess } from './docx-sections'

async function docsModules() {
  await ensureDom()
  const [
    { Editor },
    extensions,
    convert,
    protocol,
    ops,
    tools,
    locale,
    comments,
    hfText,
    revisions,
    pageSetup,
    revisionOps,
    floating,
    noteOps,
    tableOps,
  ] = await Promise.all([
    import('@tiptap/core'),
    import('../../../../apps/docs/src/renderer/editor/extensions'),
    import('../../../../apps/docs/src/renderer/editor/convert'),
    import('../../../../apps/docs/src/renderer/ai/protocol'),
    import('../../../../apps/docs/src/renderer/ai/ops'),
    import('../../../../apps/docs/src/renderer/ai/tools'),
    import('../../../../apps/docs/src/renderer/i18n/locale'),
    import('../../../../apps/docs/src/renderer/editor/comments'),
    import('../../../../apps/docs/src/renderer/editor/hf-text'),
    import('../../../../apps/docs/src/renderer/editor/revisions'),
    import('../../../../apps/docs/src/renderer/ai/page-setup'),
    import('../../../../apps/docs/src/renderer/ai/revision-ops'),
    import('../../../../apps/docs/src/renderer/ai/floating-ops'),
    import('../../../../apps/docs/src/renderer/ai/note-ops'),
    import('../../../../apps/docs/src/renderer/ai/table-ops'),
  ])
  locale.setModuleLang('en')
  return {
    Editor,
    extensions,
    convert,
    protocol,
    ops,
    tools,
    comments,
    hfText,
    revisions,
    pageSetup,
    revisionOps,
    floating,
    noteOps,
    tableOps,
  }
}

type Parsed = Awaited<ReturnType<typeof parseDocx>>
type Modules = Awaited<ReturnType<typeof docsModules>>

type HfView = 'default' | 'first' | 'even'
type HfSlot = `${'header' | 'footer'}${'' | 'First' | 'Even'}`

interface SectionHfEdit {

  lastBlockIndex: number
  kind: 'header' | 'footer'
  variant: HfView
  hf: HeaderFooter
}

interface SideState {
  hf: Partial<Record<HfSlot, HeaderFooter | null>>
  hfDirty: Set<HfSlot>

  hfSection: Map<string, SectionHfEdit>
  titlePg: boolean
  evenOddHf: boolean
  titlePgDirty: boolean
  evenOddHfDirty: boolean
  comments: CommentInfo[]
  commentsDirty: boolean

  sectPr: Map<number, string>

  styleUpserts: Map<string, StyleUpsert>

  watermark?: WatermarkSpec | PictureWatermarkSpec | null
  watermarkText: string | null
  footnotes: NoteInfo[]
  endnotes: NoteInfo[]
  notesDirty: boolean

  revisionParts: Map<string, string> | null
  revisionPartsDirty: Set<string>

  properties?: PropertyChanges

  removeParts?: RemovePartsOptions

  contentControls?: SaveOptions['contentControls']
}

export interface OpenDocument {
  parsed: Parsed
  editor: Editor
  numIds: { bullet: string | null; ordered: string | null }
  mods: Modules
  side: SideState
}

function hfFromPart(part: HfPartInfo | null | undefined): HeaderFooter | null {
  if (
    !part ||
    (!part.text && !part.hasPageNumber && part.paras.length === 0 && !part.images?.length)
  )
    return null
  return {
    text: part.text,
    pageNumber: part.hasPageNumber,
    paras: part.paras.length > 0 ? part.paras : undefined,
  }
}

function sideStateOf(parsed: Parsed): SideState {
  const dflt = (kind: 'header' | 'footer'): HeaderFooter | null => {
    const text = kind === 'header' ? parsed.headerText : parsed.footerText
    const pageNumber = kind === 'header' ? parsed.headerHasPageNumber : parsed.footerHasPageNumber
    const paras = kind === 'header' ? parsed.headerParas : parsed.footerParas
    return text || pageNumber || paras?.length
      ? { text: text ?? '', pageNumber, paras: paras ?? undefined }
      : null
  }
  return {
    hf: {
      header: dflt('header'),
      footer: dflt('footer'),
      headerFirst: hfFromPart(parsed.headerFirst),
      footerFirst: hfFromPart(parsed.footerFirst),
      headerEven: hfFromPart(parsed.headerEven),
      footerEven: hfFromPart(parsed.footerEven),
    },
    hfDirty: new Set(),
    hfSection: new Map(),
    titlePg: parsed.titlePg ?? false,
    evenOddHf: parsed.evenAndOddHeaders ?? false,
    titlePgDirty: false,
    evenOddHfDirty: false,
    comments: [...parsed.comments],
    commentsDirty: false,
    sectPr: new Map(),
    styleUpserts: new Map(),
    watermarkText: parsed.watermarkText ?? null,
    footnotes: [...parsed.footnotes],
    endnotes: [...parsed.endnotes],
    notesDirty: false,
    revisionParts: null,
    revisionPartsDirty: new Set(),
  }
}

export async function openDocument(bytes: Uint8Array): Promise<OpenDocument> {
  const mods = await docsModules()
  const parsed = await parseDocx(bytes)
  const editor = new mods.Editor({
    element: document.createElement('div'),
    extensions: mods.extensions.editorExtensions,
  })
  editor.commands.setContent(
    mods.convert.blocksToPmDoc(parsed.blocks, readSections(parsed)) as never,
  )
  editor.storage.listNumbering.styles = parsed.styles
  const numIds = {
    bullet: mods.protocol.findNumId(parsed.blocks, 'bullet') ?? BLANK_BULLET_NUM_ID,
    ordered: mods.protocol.findNumId(parsed.blocks, 'ordered') ?? BLANK_ORDERED_NUM_ID,
  }
  return { parsed, editor, numIds, mods, side: sideStateOf(parsed) }
}

export async function blankDocument(options?: {
  omitGeneratorFields?: boolean
}): Promise<OpenDocument> {
  return openDocument(await buildBlankDocx(options))
}

export async function saveDocument(doc: OpenDocument): Promise<Uint8Array> {
  const plan = doc.mods.convert.pmDocToSavePlan(doc.editor.getJSON() as never, doc.parsed.blocks)
  const { side } = doc
  const hf = (slot: HfSlot) => (side.hfDirty.has(slot) ? (side.hf[slot] ?? undefined) : undefined)
  const sectionHf = [...side.hfSection.values()].map((edit) => ({
    lastBlockIndex: edit.lastBlockIndex,
    kind: edit.kind,
    variant: edit.variant,
    hf: edit.hf,
  }))
  const sectionEdits = applySectionEdits(doc, plan)
  const options: SaveOptions = {
    ...sectionEdits.options,
    ...(sectionHf.length > 0 ? { sectionHf } : {}),
    trailingSectPrChange: plan.trailingSectPrChange,
    header: hf('header'),
    footer: hf('footer'),
    headerFirst: hf('headerFirst'),
    footerFirst: hf('footerFirst'),
    headerEven: hf('headerEven'),
    footerEven: hf('footerEven'),
    titlePg: side.titlePgDirty ? side.titlePg : undefined,
    evenAndOddHeaders: side.evenOddHfDirty ? side.evenOddHf : undefined,
    comments: side.commentsDirty ? side.comments : undefined,
    styleUpserts: side.styleUpserts.size > 0 ? [...side.styleUpserts.values()] : undefined,
    watermark: side.watermark,
    footnotes: side.notesDirty ? side.footnotes : undefined,
    endnotes: side.notesDirty ? side.endnotes : undefined,
    properties: side.properties,
    removeParts: side.removeParts,
    contentControls: side.contentControls,
    ...(await chartPartPatches(doc, plan.chartPatches)),
  }
  for (const path of side.revisionPartsDirty) {
    options.partXml = { ...options.partXml, [path]: side.revisionParts!.get(path)! }
  }
  return saveDocx(doc.parsed, sectionEdits.saveBlocks, options)
}

export interface DocxCompareOptions {

  author?: string

  date?: string

  granularity?: CompareGranularity

  ignore?: readonly CompareIgnore[]
}

export async function compareDocxFiles(
  original: Uint8Array,
  revised: Uint8Array,
  options: DocxCompareOptions = {},
): Promise<{ bytes: Uint8Array; summary: CompareSummary }> {
  const [originalDoc, revisedDoc] = await Promise.all([parseDocx(original), parseDocx(revised)])
  const result = await compareDocuments(originalDoc, revisedDoc, options)
  return { bytes: result.bytes, summary: result.summary }
}

const REVISION_PART_RE = /^word\/(?:header\d*|footer\d*|footnotes|endnotes)\.xml$/

async function revisionParts(doc: OpenDocument): Promise<Map<string, string>> {
  if (doc.side.revisionParts) return doc.side.revisionParts
  const zip = await JSZip.loadAsync(doc.parsed.internal.originalBytes)
  const parts = new Map<string, string>()
  for (const [name, entry] of Object.entries(zip.files)) {
    if (REVISION_PART_RE.test(name) && !entry.dir) parts.set(name, await entry.async('string'))
  }
  doc.side.revisionParts = parts
  return parts
}

export async function countRevisionsElsewhere(doc: OpenDocument): Promise<number> {
  let n = 0
  for (const xml of (await revisionParts(doc)).values()) n += countTrackedChangesXml(xml)
  return n
}

async function countOrphanMoveRangeMarkers(doc: OpenDocument): Promise<number> {
  let n = 0
  const zip = await JSZip.loadAsync(doc.parsed.internal.originalBytes)
  const body = zip.file('word/document.xml')
  if (body) n += cleanMoveRangeMarkers(await body.async('string')).removed
  for (const xml of (await revisionParts(doc)).values()) n += cleanMoveRangeMarkers(xml).removed
  return n
}

function setContentControl(
  doc: OpenDocument,
  op: Record<string, unknown>,
  name: 'wrap_content_control' | 'unwrap_content_control',
): { error?: string; output?: string } {
  const { side } = doc
  const controls = side.contentControls ?? {}
  if (name === 'unwrap_content_control') {
    const tag = typeof op.tag === 'string' ? op.tag.trim() : ''
    if (!tag) return { error: 'unwrap_content_control needs a tag' }
    const anyShell = doc.parsed.blocks.some((b) =>
      (b.sdtShells ?? (b.sdtShell ? [b.sdtShell] : [])).some((shell) => shell.tag === tag),
    )
    if (!anyShell) {

      const inline = doc.parsed.blocks.some((b) =>
        (b.inlineContentControls ?? []).some((c) => c.tag === tag),
      )
      if (inline)
        return {
          error: `the content control tagged ${tag} is inline (run-level); inline controls are reported but not unwrapped — unwrap_content_control works on block-level controls`,
        }
      return { error: `no content control is tagged ${tag}` }
    }
    side.contentControls = { ...controls, unwrap: [...(controls.unwrap ?? []), { tag }] }
    return { output: `unwrap the content control tagged ${tag}` }
  }
  const start = Number(op.startBlockIndex)
  const end = Number(op.endBlockIndex ?? op.startBlockIndex)
  if (!Number.isInteger(start) || !Number.isInteger(end) || start < 0 || end < start) {
    return {
      error:
        'wrap_content_control needs startBlockIndex and endBlockIndex (endBlockIndex >= startBlockIndex)',
    }
  }
  const root = doc.editor.state.doc
  if (end >= root.childCount) {
    return { error: `block ${end} is past the end of the document (${root.childCount} blocks)` }
  }
  const docxIndexes: number[] = []
  for (let i = start; i <= end; i++) {
    const docxIndex = root.child(i).attrs.docxIndex
    if (typeof docxIndex !== 'number') {
      return { error: `block ${i} has no original document index, so it cannot be wrapped` }
    }
    docxIndexes.push(docxIndex)
  }
  const inRange = new Set(docxIndexes)
  for (const docxIndex of docxIndexes) {
    const group = doc.parsed.blocks[docxIndex]?.sdtShell?.group
    if (group === undefined) continue
    const straddles = doc.parsed.blocks.some(
      (b, i) => b.sdtShell?.group === group && !inRange.has(i),
    )
    if (straddles) {
      return {
        error: `blocks ${start}-${end} cut through an existing content control; wrap all of it or none of it`,
      }
    }
  }
  const spec: ContentControlSpec = {}
  if (typeof op.tag === 'string' && op.tag.trim()) spec.tag = op.tag.trim()
  if (typeof op.title === 'string' && op.title.trim()) spec.title = op.title.trim()
  if (op.lock !== undefined && op.lock !== null) {
    if (!isContentControlLock(op.lock)) {
      return {
        error: `unknown lock "${String(op.lock)}": none, sdtLocked, contentLocked or sdtContentLocked`,
      }
    }
    spec.lock = op.lock
  }
  side.contentControls = {
    ...controls,
    wrap: [...(controls.wrap ?? []), { docxIndexes, spec }],
  }
  return {
    output: `wrap blocks ${start}-${end} in a content control${spec.tag ? ` tagged ${spec.tag}` : ''}`,
  }
}

async function applyRevisionOp(
  doc: OpenDocument,
  op: Record<string, unknown>,
  mode: 'accept' | 'reject',
): Promise<{ output?: string; error?: string }> {
  const { op: _op, ...input } = op
  const ops = doc.mods.revisionOps
  const sel = ops.validateSelector(input)
  if ('error' in sel) return { error: sel.error }
  const bodyOnly = !!sel.ids || sel.blockIndex !== undefined || !!sel.blockRange
  const body = ops.applyRevisionSelection(doc.editor, sel, mode)
  let elsewhere = 0
  if (!bodyOnly) {
    const filter: RevisionXmlFilter = {
      ...(sel.author !== undefined ? { author: sel.author } : {}),
      ...(sel.type !== undefined ? { type: sel.type } : {}),
      ...(sel.before !== undefined ? { before: sel.before } : {}),
    }
    for (const [path, xml] of await revisionParts(doc)) {
      const r = applyTrackedChangesXml(xml, mode, filter)
      if (r.xml === xml) continue
      elsewhere += r.applied
      doc.side.revisionParts!.set(path, r.xml)
      doc.side.revisionPartsDirty.add(path)
    }
  }
  if ('error' in body && elsewhere === 0) {

    const orphans = await countOrphanMoveRangeMarkers(doc)
    if (orphans > 0)
      return {
        output: `No tracked changes remain. ${orphans} orphan move-range marker(s) will be dropped when the document is saved.`,
      }
    return { error: body.error }
  }
  const verb = mode === 'accept' ? 'Accepted' : 'Rejected'
  const done = 'error' in body ? [] : body.entries
  const parts: string[] = []
  if (done.length)
    parts.push(`${done.length} tracked change(s) (${done.map((e) => e.id).join(', ')})`)
  if (elsewhere) parts.push(`${elsewhere} in headers, footers and notes`)
  const left = ops.listRevisionEntries(doc.editor.state.doc)
  const leftElsewhere = await countRevisionsElsewhere(doc)
  const still: string[] = []
  if (left.length) still.push(`Still ${ops.describePending(left)}`)
  if (leftElsewhere)
    still.push(
      `${left.length ? 'and' : 'Still'} ${leftElsewhere} in headers, footers and notes${bodyOnly ? ' (ids address the body; all: true or author / type / before reach them)' : ''}`,
    )
  return {
    output: `${verb} ${parts.join(' and ')}. ${still.length ? `${still.join(' ')}.` : 'No tracked changes remain.'}`,
  }
}

async function chartPartPatches(
  doc: OpenDocument,
  patches: ReturnType<Modules['convert']['pmDocToSavePlan']>['chartPatches'],
): Promise<Pick<SaveOptions, 'partXml' | 'partBinary'>> {
  const partXml: Record<string, string> = {}
  const partBinary: Record<string, string> = {}
  const original = doc.parsed.internal.originalBytes
  for (const { partPath, patch } of patches) {
    const part = doc.parsed.extras.chartParts[partPath]
    if (!part) continue
    const patched = patchChartPartXml(part, patch)
    partXml[partPath] = patched
    const wbPath = await findChartWorkbookPath(original, partPath)
    const wb = wbPath ? await readDocxPartBase64(original, wbPath) : null
    const display = wb ? parseChartPartXml(patched, partPath) : null
    if (wbPath && wb && display) {
      const updated = await patchChartWorkbookXlsxBase64(
        wb,
        display.categories,
        display.series.map((s, i) => ({
          name: s.name ?? `Series${i + 1}`,
          values: s.values as (number | null)[],
        })),
      )
      if (updated) partBinary[wbPath] = updated
    }
  }
  return {
    ...(Object.keys(partXml).length ? { partXml } : {}),
    ...(Object.keys(partBinary).length ? { partBinary } : {}),
  }
}

export function closeDocument(doc: OpenDocument): void {
  doc.editor.destroy()
}

export interface BlockSummary {
  index: number
  type: string
  level?: number

  kind?: string
  text: string

  table?: ReturnType<Modules['tableOps']['describeTable']>

  contentControl?: ContentControlSummary

  contentControls?: ContentControlSummary[]

  inlineContentControls?: InlineContentControlSummary[]

  truncated?: true
}

export interface InlineContentControlSummary {
  tag: string
  title: string
  lock: string
  id: string

  text: string
}

export interface ContentControlSummary {

  tag: string

  title: string

  lock: string

  id: string
}

export const PREVIEW_CHARS = 200

function plainLeafText(leaf: { type: { name: string }; attrs: Record<string, unknown> }): string {
  if (leaf.type.name !== 'hardBreak') return ''
  const { pageBreak, colBreak, wrapBreak, mathBreak } = leaf.attrs ?? {}
  return pageBreak || colBreak || wrapBreak || mathBreak ? '' : '\n'
}

export function describeDocument(
  doc: OpenDocument,
  range?: [number, number],
  maxChars = PREVIEW_CHARS,
): BlockSummary[] {
  const out: BlockSummary[] = []
  const root = doc.editor.state.doc
  const [start, end] = range ?? [0, root.childCount - 1]
  for (let i = start; i <= Math.min(end, root.childCount - 1); i++) {
    const node = root.child(i)

    const { text, truncated } = clipText(
      node.textBetween(0, node.content.size, '', plainLeafText),
      maxChars,
    )
    out.push({
      index: i,
      type: node.type.name.replace(/^doc/, '').toLowerCase(),
      ...(typeof node.attrs.level === 'number' ? { level: node.attrs.level } : {}),
      ...(node.type.name === 'docProtected' ? { kind: protectedKind(node.attrs) } : {}),
      ...(node.type.name === 'docTable' ? { table: doc.mods.tableOps.describeTable(node) } : {}),
      ...(contentControlOf(doc, node) ? { contentControl: contentControlOf(doc, node)! } : {}),
      ...(contentControlsOf(doc, node).length > 0
        ? { contentControls: contentControlsOf(doc, node) }
        : {}),
      ...(inlineControlsOf(doc, node).length > 0
        ? { inlineContentControls: inlineControlsOf(doc, node) }
        : {}),
      text,
      ...(truncated ? { truncated } : {}),
    })
  }
  return out
}

export function listTableStyles(doc: OpenDocument): Array<{ id: string; name: string }> {
  return [...doc.parsed.styles.values()]
    .filter((s) => s.type === 'table')
    .map((s) => ({ id: s.styleId, name: s.name }))
}

function parsedBlockOf(doc: OpenDocument, block: Editor['state']['doc']) {
  const docxIndex = block.attrs.docxIndex
  if (typeof docxIndex !== 'number') return null
  return doc.parsed.blocks[docxIndex] ?? null
}

function contentControlOf(
  doc: OpenDocument,
  block: Editor['state']['doc'],
): ContentControlSummary | null {
  const shell = parsedBlockOf(doc, block)?.sdtShell
  if (!shell) return null
  return { tag: shell.tag, title: shell.alias, lock: shell.lock, id: shell.id }
}

function contentControlsOf(
  doc: OpenDocument,
  block: Editor['state']['doc'],
): ContentControlSummary[] {
  const parsed = parsedBlockOf(doc, block)
  const chain = parsed?.sdtShells ?? (parsed?.sdtShell ? [parsed.sdtShell] : [])
  return chain.map((shell) => ({
    tag: shell.tag,
    title: shell.alias,
    lock: shell.lock,
    id: shell.id,
  }))
}

function inlineControlsOf(
  doc: OpenDocument,
  block: Editor['state']['doc'],
): InlineContentControlSummary[] {
  return parsedBlockOf(doc, block)?.inlineContentControls ?? []
}

function protectedKind(attrs: Record<string, unknown>): string {
  if (attrs.chartDisplay) return 'chart'
  return typeof attrs.blockType === 'string' ? attrs.blockType : 'protected'
}

export function blockRangeHtml(doc: OpenDocument, start: number, end: number): string {
  return doc.mods.protocol.serializeRangeToHtml(doc.editor, start, end)
}

export interface ExportHtml {
  html: string

  skipped: { images: number; fields: number }

  formulasAsText: number
}

export function documentHtml(doc: OpenDocument): ExportHtml {
  const top = doc.editor.state.doc
  const parts: string[] = []
  const skipped = { images: 0, fields: 0 }
  let formulasAsText = 0
  let runStart = -1
  const flush = (end: number) => {
    if (runStart >= 0) parts.push(blockRangeHtml(doc, runStart, end))
    runStart = -1
  }
  top.forEach((node, _offset, index) => {
    if (node.type.name !== 'docProtected') {
      if (runStart < 0) runStart = index
      return
    }
    flush(index - 1)

    if (doc.mods.protocol.isTrackedDeleted(node)) return
    const formula = node.attrs.formulaDisplay as { tokens?: string[]; latex?: string } | null
    if (formula?.latex) {
      parts.push(`<div data-type="block-math" data-latex="${escapeHtml(formula.latex)}"></div>`)
    } else if (formula?.tokens?.length) {
      formulasAsText++
      parts.push(`<p>${escapeHtml(formula.tokens.join(' '))}</p>`)
    } else if (node.attrs.blockType === 'image') {
      skipped.images++
    } else {
      const preview = String(node.attrs.previewText ?? '')
        .replace(/\s+/g, ' ')
        .trim()
      if (preview) parts.push(`<p>${escapeHtml(preview)}</p>`)
      else skipped.fields++
    }
  })
  flush(top.childCount - 1)
  const html = parts
    .join('\n')

    .replace(
      /<formula>([\s\S]*?)<\/formula>/g,
      (_m, latex: string) =>
        `<span data-type="inline-math" data-latex="${latex.replace(/"/g, '&quot;')}"></span>`,
    )
  return { html, skipped, formulasAsText }
}

function escapeHtml(s: string): string {
  return s.replace(
    /[&<>"]/g,
    (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!,
  )
}

export function fillFromHtml(doc: OpenDocument, html: string): number {
  const nodes = doc.mods.protocol.parseHtmlFragment(html, doc.numIds)
  if (nodes.length === 0) {
    throw new CliError(EXIT.usage, 'no content could be parsed from the HTML', undefined, {
      reason: 'invalid_argument',
    })
  }
  const last = doc.editor.state.doc.childCount - 1
  doc.mods.protocol.replaceBlockRange(doc.editor, 0, last, nodes)
  return nodes.length
}

export interface DocOpResult {
  index: number
  op: string
  output: string
}

export interface DocOpsOutcome {
  results: DocOpResult[]
  failures: OpFailure[]

  skipped: number
}

const HTML_TOOLS = new Set(['insert_content', 'replace_blocks'])

const SIDE_TOOLS = new Set([
  'insert_chart',
  'edit_chart',
  'set_header_footer',
  'set_page_setup',
  'insert_section_break',
  'reply_comment',
  'resolve_comment',
  'add_comment',
  'delete_comment',
  'read_comments',
  'read_revisions',
  'accept_changes',
  'reject_changes',
  'define_style',
  'list_styles',
  'set_watermark',
  'insert_text_box',
  'insert_footnote',
  'insert_endnote',
  'delete_note',
  'edit_note',
  'read_notes',
])

const CONTENT_CONTROL_OPS = ['wrap_content_control', 'unwrap_content_control'] as const

const CONTENT_CONTROL_SCHEMAS: Record<(typeof CONTENT_CONTROL_OPS)[number], JsonSchema> = {
  wrap_content_control: {
    type: 'object',
    properties: {
      startBlockIndex: {
        type: 'integer',
        description:
          'the first block of the range to wrap (0-based, as `neuprose docs read` numbers them)',
      },
      endBlockIndex: {
        type: 'integer',
        description: 'the last block of the range to wrap; defaults to startBlockIndex',
      },
      tag: {
        type: 'string',
        description: 'programmatic tag (w:sdtPr/w:tag): how a downstream check finds the control',
      },
      title: { type: 'string', description: 'human-visible title (w:sdtPr/w:alias)' },
      lock: {
        type: 'string',
        enum: ['none', 'sdtLocked', 'contentLocked', 'sdtContentLocked'],
        description: 'lock state; none writes no lock at all',
      },
    },
    required: ['startBlockIndex'],
  },
  unwrap_content_control: {
    type: 'object',
    properties: {
      tag: {
        type: 'string',
        description:
          'the tag of the control to unwrap (outermost or a nested inner control; the tag may repeat)',
      },
    },
    required: ['tag'],
  },
}

const CONTENT_CONTROL_NOTES: Record<(typeof CONTENT_CONTROL_OPS)[number], string> = {
  wrap_content_control:
    'put a block range into one block-level content control (w:sdt); the blocks stay editable and the control carries the tag/title/lock; `neuprose docs read` shows the control chain on every block in it (contentControls, outermost first) and run-level controls as inlineContentControls',
  unwrap_content_control:
    'remove every content control carrying that tag and leave its blocks as plain body blocks; nested controls unwrap level by level (unwrapping an inner tag keeps the outer shell around the content), inline/run-level controls are reported but not unwrapped',
}

const PACKAGE_OPS = ['remove_parts'] as const

const PACKAGE_SCHEMAS: Record<(typeof PACKAGE_OPS)[number], JsonSchema> = {
  remove_parts: {
    type: 'object',
    properties: {
      kinds: {
        type: 'array',
        items: { type: 'string', enum: ['customXml', 'webExtensions'] },
        description:
          'part families to remove: customXml (template/DMS data stores: customXml/item*.xml + itemProps*.xml) or webExtensions (task panes/add-ins under word/webextensions/)',
      },
      paths: {
        type: 'array',
        items: { type: 'string' },
        description:
          'explicit part paths relative to the package root (no leading slash), e.g. "word/activeX/activeX1.bin"; unknown paths are ignored and listed',
      },
      dataBinding: {
        type: 'string',
        enum: ['refuse', 'strip'],
        description:
          'a removed customXml store can back content controls through w:dataBinding: refuse (default) fails the batch and names the controls, strip removes the binding and keeps the control and its text',
      },
    },
  },
}

const PACKAGE_NOTES: Record<(typeof PACKAGE_OPS)[number], string> = {
  remove_parts:
    'drop metadata-carrying package parts for a pre-filing scrub (customXml stores, web-extension/add-in parts, or explicit package paths); their relationships, [Content_Types].xml entries and empty folders go with them and every other part keeps its bytes; content controls bound to a removed customXml store refuse the batch unless dataBinding: "strip" unbinds them',
}

export interface ApplyOptions {
  ctx?: PathContext

  baseDir?: string

  trackAuthor?: string
  mode?: BatchMode
}

export async function applyDocOps(
  doc: OpenDocument,
  ops: Record<string, unknown>[],
  opts: ApplyOptions = {},
): Promise<DocOpsOutcome> {
  const mode = opts.mode ?? 'atomic'
  const results: DocOpResult[] = []
  const failures: OpFailure[] = []
  const comments = commentsAccess(doc)
  const hf = headerFooterAccess(doc)
  const pageSetup = pageSetupAccess(doc)
  const extras = docExtras(doc)
  const notes = notesAccess(doc)
  for (const [index, op] of ops.entries()) {
    const name = typeof op.op === 'string' ? op.op : ''

    const rejected = (output: string): boolean => {
      const failure = classifyOpError(index, name, output)
      if (mode === 'atomic') {
        throw new CliError(
          EXIT.usage,
          `op ${index} (${name || '?'}) rejected: ${output}`,
          { failures: [failure] },
          { reason: failure.reason, suggestion: opSuggestion(failure, 'docs') },
        )
      }
      failures.push(failure)
      return true
    }
    let failed = false
    if (name === 'insert_image' || name === 'insert_picture') {
      const r = await insertImage(doc, op, opts, name === 'insert_picture')
      if (r.error) failed = rejected(r.error)
      else results.push({ index, op: name, output: r.output! })
    } else if (name === 'set_watermark' && typeof op.image === 'string') {
      const r = await setPictureWatermark(doc, op, opts)
      if (r.error) failed = rejected(r.error)
      else results.push({ index, op: name, output: r.output! })
    } else if (name === 'set_properties') {
      const r = setDocumentProperties(doc, op)
      if (r.error) failed = rejected(r.error)
      else results.push({ index, op: name, output: r.output! })
    } else if (name === 'remove_parts') {
      const r = await setRemoveParts(doc, op)
      if (r.error) failed = rejected(r.error)
      else results.push({ index, op: name, output: r.output! })
    } else if (name === 'wrap_content_control' || name === 'unwrap_content_control') {
      const r = setContentControl(doc, op, name)
      if (r.error) failed = rejected(r.error)
      else results.push({ index, op: name, output: r.output! })
    } else if (name === 'set_header_footer' && op.section !== undefined) {
      const r = setSectionHeaderFooter(doc, op)
      if (r.error) failed = rejected(r.error)
      else results.push({ index, op: name, output: r.output! })
    } else if (name === 'accept_changes' || name === 'reject_changes') {
      const r = await applyRevisionOp(doc, op, name === 'accept_changes' ? 'accept' : 'reject')
      if (r.error) failed = rejected(r.error)
      else results.push({ index, op: name, output: r.output! })
    } else {
      const call = HTML_TOOLS.has(name)
        ? { id: `neuprose-${index}`, name, input: htmlToolInput(doc, name, op) }
        : SIDE_TOOLS.has(name)
          ? { id: `neuprose-${index}`, name, input: sideToolInput(doc, name, op) }
          : { id: `neuprose-${index}`, name: 'apply_ops', input: { ops: [op] } }
      const exec = await doc.mods.tools.executeTool(
        doc.editor,
        call,
        doc.numIds,
        opts.trackAuthor ? { author: opts.trackAuthor } : undefined,
        undefined,
        null,
        comments,
        hf,
        undefined,
        pageSetup,
        extras,
        notes,
      )

      if (exec.isError || /^No matching blocks/i.test(exec.output)) failed = rejected(exec.output)
      else results.push({ index, op: name, output: exec.output })
    }
    if (failed && mode === 'stop_on_error') {
      return { results, failures, skipped: ops.length - index - 1 }
    }
  }
  return { results, failures, skipped: 0 }
}

function setDocumentProperties(
  doc: OpenDocument,
  op: Record<string, unknown>,
): { output?: string; error?: string } {
  let changes: PropertyChanges
  try {
    changes = parsePropertyChanges(op)
  } catch (err) {
    return { error: (err as Error).message }
  }
  doc.side.properties = mergePropertyChanges(doc.side.properties, changes)
  return { output: `set document properties: ${describePropertyChanges(changes)}` }
}

function mergePropertyChanges(
  current: PropertyChanges | undefined,
  next: PropertyChanges,
): PropertyChanges {
  if (!current || next.clear) return next
  const merged: PropertyChanges = { ...current }
  if (next.core) merged.core = { ...(current.core ?? {}), ...next.core }
  if (next.app) merged.app = { ...(current.app ?? {}), ...next.app }
  if (next.custom) merged.custom = { ...(current.custom ?? {}), ...next.custom }
  return merged
}

function describePropertyChanges(changes: PropertyChanges): string {
  const parts: string[] = []
  if (changes.clear === 'all') parts.push('clear all')
  for (const section of ['core', 'app', 'custom'] as const) {
    for (const [key, value] of Object.entries(changes[section] ?? {})) {
      parts.push(`${section}.${key}=${value === null ? 'null' : JSON.stringify(value)}`)
    }
  }
  return parts.join(', ')
}

const REMOVE_PARTS_KINDS = ['customXml', 'webExtensions'] as const

const REMOVE_PARTS_FIELDS = new Set(['op', 'paths', 'kinds', 'dataBinding'])

function parseRemovePartsOp(op: Record<string, unknown>): {
  options?: RemovePartsOptions
  error?: string
} {

  const unknownFields = Object.keys(op).filter((key) => !REMOVE_PARTS_FIELDS.has(key))
  if (unknownFields.length > 0)
    return {
      error: `remove_parts: unknown field(s) ${unknownFields.map((f) => JSON.stringify(f)).join(', ')} (op, paths, kinds, dataBinding)`,
    }
  const kinds: NonNullable<RemovePartsOptions['kinds']> = []
  if (op.kinds !== undefined) {
    if (!Array.isArray(op.kinds))
      return { error: 'remove_parts needs kinds as an array of customXml | webExtensions' }
    for (const kind of op.kinds) {
      if (!REMOVE_PARTS_KINDS.includes(kind as (typeof REMOVE_PARTS_KINDS)[number]))
        return {
          error: `remove_parts: unknown kind ${JSON.stringify(kind)} (customXml | webExtensions)`,
        }
      const known = kind as (typeof REMOVE_PARTS_KINDS)[number]
      if (!kinds.includes(known)) kinds.push(known)
    }
  }
  const paths: string[] = []
  if (op.paths !== undefined) {
    if (!Array.isArray(op.paths))
      return { error: 'remove_parts needs paths as an array of package paths' }
    for (const path of op.paths) {
      if (typeof path !== 'string' || !path.trim())
        return { error: 'remove_parts: every paths entry must be a non-empty package path' }
      const trimmed = path.trim()
      if (!paths.includes(trimmed)) paths.push(trimmed)
    }
  }
  if (kinds.length === 0 && paths.length === 0)
    return {
      error:
        'remove_parts needs kinds (customXml | webExtensions) or paths (package-relative part paths)',
    }
  if (op.dataBinding !== undefined && op.dataBinding !== 'refuse' && op.dataBinding !== 'strip')
    return { error: 'remove_parts: dataBinding must be "refuse" or "strip"' }
  const options: RemovePartsOptions = {}
  if (kinds.length > 0) options.kinds = kinds
  if (paths.length > 0) options.paths = paths
  if (op.dataBinding === 'refuse' || op.dataBinding === 'strip')
    options.dataBinding = op.dataBinding
  return { options }
}

function mergeRemoveParts(
  current: RemovePartsOptions | undefined,
  next: RemovePartsOptions,
): RemovePartsOptions {
  const kinds = [...(current?.kinds ?? [])]
  for (const kind of next.kinds ?? []) if (!kinds.includes(kind)) kinds.push(kind)
  const paths = [...(current?.paths ?? [])]
  for (const path of next.paths ?? []) if (!paths.includes(path)) paths.push(path)
  const merged: RemovePartsOptions = {}
  if (kinds.length > 0) merged.kinds = kinds
  if (paths.length > 0) merged.paths = paths
  const dataBinding = next.dataBinding ?? current?.dataBinding
  if (dataBinding) merged.dataBinding = dataBinding
  return merged
}

function describeControlBinding(binding: RemovedPartBinding): string {
  const label = binding.tag ? `"${binding.tag}"` : 'untagged control'
  const id = binding.controlId ? ` w:id ${binding.controlId}` : ''
  return `${label}${id} in ${binding.part}`
}

function describeRemovePartsPlan(plan: RemovePartsPlan, options: RemovePartsOptions): string {
  const families = options.kinds?.length ? ` [${options.kinds.join(', ')}]` : ''
  const paths =
    plan.removedPaths.length > 0 ? plan.removedPaths.join(', ') : 'nothing (already absent)'
  const action = options.dataBinding ?? 'refuse'
  const binding =
    plan.dataBindings.length > 0
      ? `; dataBinding: ${action} would unbind ${plan.dataBindings.length} control(s) (${plan.dataBindings.map(describeControlBinding).join(', ')})`
      : `; dataBinding: ${action} (no bound controls)`
  return `remove ${plan.removedPaths.length} package part(s)${families}: ${paths}${binding}`
}

async function setRemoveParts(
  doc: OpenDocument,
  op: Record<string, unknown>,
): Promise<{ output?: string; error?: string }> {
  const parsed = parseRemovePartsOp(op)
  if (!parsed.options) return { error: parsed.error! }
  const merged = mergeRemoveParts(doc.side.removeParts, parsed.options)
  const plan = await planRemoveParts(doc.parsed.internal.originalBytes, merged)
  if (plan.refusedPaths.length > 0)
    return { error: removePartsRefusalMessageFor(plan.refusedPaths) }
  if (plan.unknownPaths.length > 0)
    return {
      error: `remove_parts: no such package part(s): ${plan.unknownPaths.join(', ')} (paths are package-relative file paths; globs and folders are not supported)`,
    }
  const strip = merged.dataBinding === 'strip'
  if (plan.dataBindings.length > 0 && !strip)
    return { error: removePartsRefusalMessage(plan.dataBindings) }
  doc.side.removeParts = merged
  return { output: describeRemovePartsPlan(plan, merged) }
}

export function listProperties(doc: OpenDocument): DocumentProperties {
  return doc.parsed.properties
}

function htmlToolInput(
  doc: OpenDocument,
  name: string,
  op: Record<string, unknown>,
): Record<string, unknown> {
  const { op: _op, ...input } = op
  if (name === 'insert_content' && input.afterBlockIndex === undefined) {
    input.afterBlockIndex = doc.editor.state.doc.childCount - 1
  }
  return input
}

function sideToolInput(
  doc: OpenDocument,
  name: string,
  op: Record<string, unknown>,
): Record<string, unknown> {
  const { op: _op, ...input } = op
  if (name === 'insert_chart' && input.afterBlockIndex === undefined) {
    input.afterBlockIndex = doc.editor.state.doc.childCount - 1
  }
  return input
}

const CLI_COMMENT_AUTHOR = 'AI Assistant'

const commentDate = (): string => new Date().toISOString().replace(/\.\d{3}Z$/, 'Z')

function commentsAccess(doc: OpenDocument): AiCommentsAccess {
  const { side } = doc
  return {
    list: () => side.comments,
    add: (range, text, meta) => {
      const id = doc.mods.comments.nextCommentId(side.comments)
      if (!doc.mods.comments.addCommentToRange(doc.editor, range.from, range.to, id)) return null
      side.comments.push({
        id,
        author: meta.author ?? CLI_COMMENT_AUTHOR,
        ...(meta.initials ? { initials: meta.initials } : {}),
        date: commentDate(),
        text,
      })
      side.commentsDirty = true
      return id
    },
    remove: (id) => {
      const victims = new Set([
        id,
        ...side.comments.filter((c) => c.parentId === id).map((c) => c.id),
      ])
      if (!side.comments.some((c) => c.id === id)) return false
      for (const v of victims) doc.mods.comments.removeCommentFromDoc(doc.editor, v)
      side.comments = side.comments.filter((c) => !victims.has(c.id))
      side.commentsDirty = true
      return true
    },
    reply: (parentId, text) => {
      const id = doc.mods.comments.nextCommentId(side.comments)
      if (!doc.mods.comments.addReplyToCommentRange(doc.editor, parentId, id)) return false
      side.comments.push({ id, author: CLI_COMMENT_AUTHOR, date: commentDate(), text, parentId })
      side.commentsDirty = true
      return true
    },
    resolve: (id) => {
      if (!side.comments.some((c) => c.id === id)) return false
      side.comments = side.comments.map((c) =>
        c.id === id || c.parentId === id ? { ...c, done: true } : c,
      )
      side.commentsDirty = true
      return true
    },
  }
}

function notesAccess(doc: OpenDocument): AiNotesAccess {
  const { side } = doc
  const listOf = (kind: NoteKind) => (kind === 'footnote' ? side.footnotes : side.endnotes)
  const setList = (kind: NoteKind, next: NoteInfo[]) => {
    if (kind === 'footnote') side.footnotes = next
    else side.endnotes = next
    side.notesDirty = true
  }
  return {
    list: listOf,
    add: (kind, text) => {
      const id = nextNoteId(listOf(kind))
      setList(kind, [...listOf(kind), { id, text }])
      return id
    },
    remove: (kind, id) => {
      if (!listOf(kind).some((n) => n.id === id)) return false
      setList(
        kind,
        listOf(kind).filter((n) => n.id !== id),
      )
      return true
    },
    replace: (kind, id, next) => {
      if (!listOf(kind).some((n) => n.id === id)) return false
      setList(
        kind,
        listOf(kind).map((n) => (n.id === id ? next : n)),
      )
      return true
    },
    protectedMarkBlock: (kind, id) =>
      doc.mods.noteOps.protectedNoteMarkBlock(
        doc.editor.state.doc,
        (block) => protectedXml(doc, block),
        kind,
        id,
      ),
  }
}

export interface NoteSummary {
  kind: NoteKind
  id: string

  num?: number
  blockIndex?: number
  text: string
}

export function listNotes(doc: OpenDocument): NoteSummary[] {
  const anchors = doc.mods.noteOps.noteAnchors(doc.editor.state.doc)

  const inXml = new Map<string, number>()
  doc.editor.state.doc.forEach((block, _offset, blockIndex) => {
    if (block.type.name !== 'docProtected') return
    const xml = protectedXml(doc, block)
    for (const m of xml.matchAll(/<w:(footnote|endnote)Reference\b[^>]*\bw:id="([^"]+)"/g)) {
      inXml.set(`${m[1]}:${m[2]}`, blockIndex)
    }
  })
  const parsedNumbers = doc.parsed.noteNumbers as Record<string, number> | undefined
  const summarize = (kind: NoteKind, notes: NoteInfo[]) =>
    notes.map((n) => {
      const key = `${kind}:${n.id}`
      const a = anchors.get(key)
      const xmlBlock = inXml.get(key)
      const num = a?.num ?? parsedNumbers?.[key]
      const blockIndex = a?.blockIndex ?? xmlBlock
      return {
        kind,
        id: n.id,
        ...(num !== undefined ? { num } : {}),
        ...(blockIndex !== undefined ? { blockIndex } : {}),
        text: n.text,
      }
    })
  return [...summarize('footnote', doc.side.footnotes), ...summarize('endnote', doc.side.endnotes)]
}

export interface FieldSummary {
  blockIndex: number

  type: string

  instr: string

  result: string

  dirty: boolean

  protected?: true
}

const keywordOf = (instr: string) => /^\s*([A-Za-z]+)/.exec(instr)?.[1]?.toUpperCase() ?? ''

function xmlFields(xml: string): Array<Pick<FieldSummary, 'instr' | 'result' | 'dirty'>> {
  const out: Array<Pick<FieldSummary, 'instr' | 'result' | 'dirty'>> = []
  const decode = (t: string) =>
    t
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&amp;/g, '&')
  let depth = 0
  let instr = ''
  let result: string | null = null
  let dirty = false
  const simple: Array<{ instr: string; dirty: boolean; result: string }> = []
  const re =
    /<w:fldChar\b([^>]*)\/?>|<w:instrText\b[^>]*>([\s\S]*?)<\/w:instrText>|<w:t\b[^>]*>([^<]*)<\/w:t>|<w:fldSimple\b([^>]*)>|<\/w:fldSimple>/g
  for (const m of xml.matchAll(re)) {
    if (m[1] !== undefined) {
      const type = /w:fldCharType="(\w+)"/.exec(m[1])?.[1]
      if (type === 'begin') {
        depth++
        if (depth === 1) {
          instr = ''
          result = null
          dirty = /\bw:dirty="(?:true|1)"/.test(m[1])
        }
      } else if (type === 'separate') {
        if (depth === 1) result = ''
      } else if (type === 'end') {
        if (depth === 1)
          out.push({ instr: decode(instr).trim(), result: decode(result ?? ''), dirty })
        depth = Math.max(0, depth - 1)
      }
    } else if (m[2] !== undefined) {
      if (depth === 1 && result === null) instr += m[2]
    } else if (m[3] !== undefined) {
      if (depth === 1 && result !== null) result += m[3]
      else if (depth === 0 && simple.length) simple[simple.length - 1]!.result += m[3]
    } else if (m[4] !== undefined) {
      simple.push({
        instr: decode(/\bw:instr="([^"]*)"/.exec(m[4])?.[1] ?? '').trim(),
        dirty: /\bw:dirty="(?:true|1)"/.test(m[4]),
        result: '',
      })
    } else {
      const done = simple.pop()
      if (done) out.push({ instr: done.instr, result: decode(done.result), dirty: done.dirty })
    }
  }
  return out
}

function protectedXml(doc: OpenDocument, block: Editor['state']['doc']): string {
  if (typeof block.attrs.genXml === 'string') return block.attrs.genXml
  const docxIndex = block.attrs.docxIndex
  return (typeof docxIndex === 'number' ? doc.parsed.blocks[docxIndex]?.originalXml : null) ?? ''
}

export function listFields(doc: OpenDocument): FieldSummary[] {
  const out: FieldSummary[] = []
  doc.editor.state.doc.forEach((block, _offset, blockIndex) => {
    if (block.type.name === 'docProtected') {
      for (const f of xmlFields(protectedXml(doc, block))) {
        out.push({ blockIndex, type: keywordOf(f.instr), ...f, protected: true })
      }
      return
    }

    type FieldMark = Editor['state']['doc']['marks'][number]
    let prev: { mark: FieldMark; end: number; field: FieldSummary } | null = null
    block.descendants((node, pos) => {
      if (!node.isText) return true
      const instr = node.marks.find((m) => m.type.name === 'instrField')
      const ref = node.marks.find((m) => m.type.name === 'refField')
      const mark = instr ?? ref
      if (!mark) return true
      if (prev && prev.end === pos && prev.mark.eq(mark)) {
        prev.field.result += node.text ?? ''
        prev.end += node.nodeSize
        return true
      }
      const field: FieldSummary = instr
        ? {
            blockIndex,
            type: keywordOf(String(instr.attrs.instr)),
            instr: String(instr.attrs.instr),
            result: node.text ?? '',
            dirty: instr.attrs.dirty === true,
          }
        : {
            blockIndex,
            type: 'REF',
            instr: mark.attrs.instr
              ? String(mark.attrs.instr).trim()
              : `REF ${String(mark.attrs.name)} \\h`,
            result: node.text ?? '',
            dirty: mark.attrs.dirty === true,
          }
      out.push(field)
      prev = { mark, end: pos + node.nodeSize, field }
      return true
    })
  })
  return out
}

const slotOf = (kind: 'header' | 'footer', view: HfView): HfSlot =>
  view === 'default' ? kind : `${kind}${view === 'first' ? 'First' : 'Even'}`

export interface HeaderFooterSectionState {
  index: number
  firstBlock: number
  lastBlock: number
  header: string
  footer: string
  headerFirst: string | null
  footerFirst: string | null
  headerEven: string | null
  footerEven: string | null
}

export interface HeaderFooterState {
  header: string
  footer: string
  headerFirst: string | null
  footerFirst: string | null
  headerEven: string | null
  footerEven: string | null
  titlePg: boolean
  evenOddHf: boolean
  multiSection: boolean

  sections: HeaderFooterSectionState[]

  watermark: WatermarkState
}

export type WatermarkState =
  | { kind: 'none'; text: null }
  | { kind: 'text'; text: string }
  | { kind: 'picture'; text: null; widthPt: number; heightPt: number; washout: boolean }

function watermarkState(doc: OpenDocument): WatermarkState {
  const { side, parsed } = doc
  if (side.watermark !== undefined) {
    const wm = side.watermark
    if (wm === null) return { kind: 'none', text: null }
    if ('image' in wm) {

      const box = { widthPt: (wm.image.widthPx * 72) / 96, heightPt: (wm.image.heightPx * 72) / 96 }
      const f = wm.scale === undefined ? 1 : wm.scale / 100
      return {
        kind: 'picture',
        text: null,
        widthPt: Math.round(box.widthPt * f * 100) / 100,
        heightPt: Math.round(box.heightPt * f * 100) / 100,
        washout: wm.washout !== false,
      }
    }
    return { kind: 'text', text: wm.text }
  }
  if (side.watermarkText) return { kind: 'text', text: side.watermarkText }
  const pic = parsed.watermarkPicture
  if (pic)
    return {
      kind: 'picture',
      text: null,
      widthPt: pic.widthPt,
      heightPt: pic.heightPt,
      washout: pic.washout,
    }
  return { kind: 'none', text: null }
}

function sectionHfKey(lastBlockIndex: number, kind: 'header' | 'footer', variant: HfView): string {
  return variant === 'default'
    ? `${lastBlockIndex}:${kind}`
    : `${lastBlockIndex}:${kind}:${variant}`
}

function resolveSectionHf(
  doc: OpenDocument,
  sections: SectionInfo[],
  si: number,
  kind: 'header' | 'footer',
  variant: HfView,
): HeaderFooter | null {
  const { side, parsed } = doc
  const section = sections[si]!
  const own = side.hfSection.get(sectionHfKey(section.lastBlockIndex, kind, variant))
  if (own) return own.hf

  if (si === sections.length - 1) {
    const slot = slotOf(kind, variant)
    if (side.hfDirty.has(slot)) return side.hf[slot] ?? null
  }
  for (let i = si; i >= 0; i--) {
    const ref = (kind === 'header' ? sections[i]!.headerRefs : sections[i]!.footerRefs)[variant]
    if (!ref) continue
    for (let j = i; j >= 0; j--) {
      const pending = side.hfSection.get(sectionHfKey(sections[j]!.lastBlockIndex, kind, variant))
      if (pending) return pending.hf
    }
    const info = parsed.hfParts?.[ref]
    return info ? hfFromPart(info) : null
  }
  return side.hf[slotOf(kind, variant)] ?? null
}

function sectionHfText(
  doc: OpenDocument,
  sections: SectionInfo[],
  si: number,
  kind: 'header' | 'footer',
  variant: HfView,
): string {
  const value = resolveSectionHf(doc, sections, si, kind, variant)
  return value ? doc.mods.hfText.hfEditText(value) : ''
}

export function headerFooterState(doc: OpenDocument): HeaderFooterState {
  const { side } = doc
  const textOf = (slot: HfSlot) => {
    const v = side.hf[slot]
    return v ? doc.mods.hfText.hfEditText(v) : ''
  }
  const sections = readSections(doc.parsed)
  return {
    header: textOf('header'),
    footer: textOf('footer'),
    headerFirst: side.titlePg ? textOf('headerFirst') : null,
    footerFirst: side.titlePg ? textOf('footerFirst') : null,
    headerEven: side.evenOddHf ? textOf('headerEven') : null,
    footerEven: side.evenOddHf ? textOf('footerEven') : null,
    titlePg: side.titlePg,
    evenOddHf: side.evenOddHf,
    multiSection: sections.length > 1,
    sections: sections.map((section, index) => ({
      index,
      firstBlock: section.firstBlockIndex,
      lastBlock: section.lastBlockIndex,
      header: sectionHfText(doc, sections, index, 'header', 'default'),
      footer: sectionHfText(doc, sections, index, 'footer', 'default'),
      headerFirst: section.titlePg ? sectionHfText(doc, sections, index, 'header', 'first') : null,
      footerFirst: section.titlePg ? sectionHfText(doc, sections, index, 'footer', 'first') : null,
      headerEven: side.evenOddHf ? sectionHfText(doc, sections, index, 'header', 'even') : null,
      footerEven: side.evenOddHf ? sectionHfText(doc, sections, index, 'footer', 'even') : null,
    })),
    watermark: watermarkState(doc),
  }
}

function headerFooterAccess(doc: OpenDocument): {
  read(): HeaderFooterState
  set(kind: 'header' | 'footer', view: HfView, text: string): string | null
} {
  const { side } = doc
  return {
    read: () => headerFooterState(doc),
    set: (kind, view, text) => {
      if (view === 'first' && !side.titlePg) {
        side.titlePg = true
        side.titlePgDirty = true
      }
      if (view === 'even' && !side.evenOddHf) {
        side.evenOddHf = true
        side.evenOddHfDirty = true
      }
      const slot = slotOf(kind, view)
      side.hf[slot] = doc.mods.hfText.applyHfText(side.hf[slot] ?? null, text)
      side.hfDirty.add(slot)
      return null
    },
  }
}

function setSectionHeaderFooter(
  doc: OpenDocument,
  op: Record<string, unknown>,
): { output?: string; error?: string } {
  const kind = op.kind
  if (kind !== 'header' && kind !== 'footer') return { error: 'kind must be "header" or "footer"' }
  const view = op.view === undefined ? 'default' : op.view
  if (view !== 'default' && view !== 'first' && view !== 'even')
    return { error: 'view must be "default", "first" or "even"' }
  if (typeof op.text !== 'string') return { error: 'text must be a string' }

  const text = op.text.includes('\n') ? op.text : op.text.replace(/\\n/g, '\n')
  if (text.length > 2000)
    return { error: 'text is too long for a header/footer (2000 characters max)' }
  const sections = readSections(doc.parsed)
  if (sections.length === 0) return { error: 'the document has no sections yet' }
  const section = op.section
  if (
    typeof section !== 'number' ||
    !Number.isInteger(section) ||
    section < 0 ||
    section >= sections.length
  )
    return {
      error: `section must be an integer 0-${sections.length - 1} (the document has ${sections.length} section${sections.length === 1 ? '' : 's'})`,
    }
  const { side } = doc
  const pageSetup = pageSetupAccess(doc)

  if (pageSetup.list().length !== sections.length)
    return {
      error:
        'set_header_footer{section} addresses the saved sections; apply the section break in its own `neuprose docs apply` first, then edit the header/footer',
    }
  if (view === 'even' && !side.evenOddHf) {
    side.evenOddHf = true
    side.evenOddHfDirty = true
  }
  const next = doc.mods.hfText.applyHfText(
    resolveSectionHf(doc, sections, section, kind, view),
    text,
  )
  const slot = slotOf(kind, view)
  if (section === sections.length - 1) {
    if (view === 'first' && !side.titlePg) {
      side.titlePg = true
      side.titlePgDirty = true
    }
    side.hf[slot] = next
    side.hfDirty.add(slot)
  } else {
    if (view === 'first' && !sections[section]!.titlePg) {

      const current = pageSetup.current(section)
      if (!current) return { error: `section ${section} does not exist` }
      const failure = pageSetup.set(section, { settings: current.settings, titlePg: true })
      if (failure) return { error: failure }
    }
    side.hfSection.set(sectionHfKey(sections[section]!.lastBlockIndex, kind, view), {
      lastBlockIndex: sections[section]!.lastBlockIndex,
      kind,
      variant: view,
      hf: next,
    })
  }
  const where = sections.length > 1 ? ` of section ${section} (0-based)` : ''
  return {
    output: `Updated the ${kind}${view !== 'default' ? ` (${view}-page variant)` : ''}${where}.`,
  }
}

const IMAGE_MIMES = new Set(['image/png', 'image/jpeg', 'image/gif'])

async function insertImage(
  doc: OpenDocument,
  op: Record<string, unknown>,
  opts: ApplyOptions,
  picture = false,
): Promise<{ output?: string; error?: string }> {
  const url = typeof op.url === 'string' ? op.url.trim() : ''
  if (!url) return { error: 'url must be a local path, a data: URL or an http(s) URL' }
  if (!opts.ctx) return { error: 'image sources need a path context' }
  const source = await readImageSource(url, opts.ctx, opts.baseDir)
  if (!source) return { error: `image not found or not downloadable: ${url}` }
  const size = imageSize(source.bytes)
  if (!size || !source.mime || !IMAGE_MIMES.has(source.mime)) {
    return { error: 'unsupported image format (only png, jpg and gif can be embedded)' }
  }
  const at = doc.mods.floating.insertPosition(doc.editor, op.afterBlockIndex)
  if ('error' in at) return { error: at.error }
  const base64 = Buffer.from(source.bytes).toString('base64')
  const mime = source.mime as 'image/png' | 'image/jpeg' | 'image/gif'
  let float: FloatSpec | undefined
  if (picture && op.float !== undefined) {
    const r = doc.mods.floating.resolveFloat(op.float)
    if ('error' in r) return { error: r.error }
    float = r.float
  }
  const built = doc.mods.floating.pictureNode({
    base64,
    mime,
    naturalWidth: size.width,
    naturalHeight: size.height,
    label: picture ? 'Picture' : 'Image',
    ...(picture
      ? {
          width: op.width,
          height: op.height,
          float,
          ...(typeof op.altText === 'string' ? { altText: op.altText } : {}),
        }
      : { width: `${Math.min(size.width, Number(op.maxWidthPx) || 480)}px` }),
  })
  if ('error' in built) return { error: built.error }
  doc.editor.chain().insertContentAt(at.pos, built.node).run()
  doc.mods.tools.markDocSeen(doc.editor)
  return {
    output: `Inserted the ${float ? 'floating ' : ''}${picture ? 'picture' : 'image'} (${built.widthPx}x${built.heightPx}px) after block ${at.after}.`,
  }
}

async function setPictureWatermark(
  doc: OpenDocument,
  op: Record<string, unknown>,
  opts: ApplyOptions,
): Promise<{ output?: string; error?: string }> {
  const url = String(op.image).trim()
  if (!url) return { error: 'image must be a local path, a data: URL or an http(s) URL' }
  if (!opts.ctx) return { error: 'image sources need a path context' }
  const source = await readImageSource(url, opts.ctx, opts.baseDir)
  if (!source) return { error: `image not found or not downloadable: ${url}` }
  const size = imageSize(source.bytes)
  if (!size || !source.mime || !IMAGE_MIMES.has(source.mime)) {
    return { error: 'unsupported image format (only png, jpg and gif can be embedded)' }
  }
  const resolved = doc.mods.floating.resolvePictureWatermark(op, {
    base64: Buffer.from(source.bytes).toString('base64'),
    mime: source.mime as 'image/png' | 'image/jpeg' | 'image/gif',
    widthPx: size.width,
    heightPx: size.height,
  })
  if ('error' in resolved) return { error: resolved.error }
  doc.side.watermark = resolved.spec
  return { output: `Picture watermark set (${size.width}x${size.height}px source).` }
}

type DocExtras = NonNullable<Parameters<Modules['tools']['executeTool']>[10]>

function docExtras(doc: OpenDocument): DocExtras {
  return {
    styles: {
      list: () => listStyles(doc),
      upsert: (up) => {
        const prev = doc.side.styleUpserts.get(up.styleId)
        doc.side.styleUpserts.set(
          up.styleId,
          prev
            ? {
                ...prev,
                ...up,
                pPr: up.pPr || prev.pPr ? { ...prev.pPr, ...up.pPr } : undefined,
                rPr: up.rPr || prev.rPr ? { ...prev.rPr, ...up.rPr } : undefined,
              }
            : up,
        )
        return null
      },
    },
    watermark: {
      current: () => watermarkState(doc).text,
      set: (spec) => {
        doc.side.watermark = spec
        return null
      },
    },
  }
}

export interface StyleSummary {
  styleId: string
  name: string
  type: 'paragraph' | 'character' | 'table'
  basedOn?: string
  headingLevel?: number

  inUse: number

  pending?: boolean
}

export function listStyles(doc: OpenDocument): StyleSummary[] {
  const counts = new Map<string, number>()
  const headings = new Map<number, number>()
  const bump = (id: string) => counts.set(id, (counts.get(id) ?? 0) + 1)
  doc.editor.state.doc.descendants((node) => {
    if (typeof node.attrs?.styleId === 'string' && node.attrs.styleId) bump(node.attrs.styleId)
    else if (node.type.name === 'docHeading') {
      const level = Number(node.attrs.level) || 1
      headings.set(level, (headings.get(level) ?? 0) + 1)
    }
    for (const mark of node.marks) {
      if (typeof mark.attrs?.styleId === 'string' && mark.attrs.styleId) bump(mark.attrs.styleId)
    }
    return true
  })
  const out = new Map<string, StyleSummary>()
  for (const s of doc.parsed.styles.values()) {
    if (s.linkedCharShell) continue
    let inUse = counts.get(s.styleId) ?? 0
    if (s.headingLevel && /^Heading[1-9]$/.test(s.styleId))
      inUse += headings.get(s.headingLevel) ?? 0
    out.set(s.styleId, {
      styleId: s.styleId,
      name: s.name,
      type: s.type,
      ...(s.basedOn ? { basedOn: s.basedOn } : {}),
      ...(s.headingLevel ? { headingLevel: s.headingLevel } : {}),
      inUse,
    })
  }
  const parsed = (id: string) => doc.parsed.styles.get(id)
  for (const up of doc.side.styleUpserts.values()) {
    const cur = out.get(up.styleId)
    const basedOn = up.basedOn === undefined ? cur?.basedOn : (up.basedOn ?? undefined)
    const headingLevel = pendingHeadingLevel(
      up.styleId,
      (id) => doc.side.styleUpserts.get(id),
      parsed,
    )
    out.set(up.styleId, {
      styleId: up.styleId,
      name: up.name ?? cur?.name ?? up.styleId,
      type: cur?.type ?? up.type ?? 'paragraph',
      ...(basedOn ? { basedOn } : {}),
      ...(headingLevel ? { headingLevel } : {}),
      inUse: cur?.inUse ?? counts.get(up.styleId) ?? 0,
      pending: true,
    })
  }
  return [...out.values()]
}

export interface CommentSummary extends CommentInfo {
  blockIndex?: number
  anchorText?: string
}

export function listComments(doc: OpenDocument): CommentSummary[] {
  const anchors = doc.mods.protocol.commentAnchors(doc.editor)
  return doc.side.comments.map((c) => {
    const a = anchors.get(c.parentId ?? c.id)
    const base = { ...c, done: c.done === true }
    return a ? { ...base, blockIndex: a.blockIndex, anchorText: a.excerpt } : base
  })
}

export interface RevisionSummary {

  id: string
  type: 'insertion' | 'deletion' | 'formatting' | 'move'
  kind: string
  author: string
  date?: string
  blockIndex: number
  text: string

  change?: string
}

export function listRevisions(doc: OpenDocument): RevisionSummary[] {
  return doc.mods.revisionOps
    .listRevisionEntries(doc.editor.state.doc)
    .map(({ from: _from, to: _to, ...rest }) => rest)
}

const CONTENT_OPS = [
  'insert_content',
  'replace_blocks',
  'insert_image',
  'insert_picture',
  'insert_text_box',
  'insert_chart',
  'edit_chart',
  'set_header_footer',
  'set_page_setup',
  'insert_section_break',
  'set_watermark',
  'define_style',
  'add_comment',
  'reply_comment',
  'resolve_comment',
  'accept_changes',
  'reject_changes',
  'insert_footnote',
  'insert_endnote',
  'edit_note',
  'delete_note',
  'delete_comment',
  'set_properties',
] as const

const CONTENT_NOTES: Record<(typeof CONTENT_OPS)[number], string> = {
  insert_content: 'new blocks after an index (-1 = start of document; omitted = end of document)',
  replace_blocks:
    "rewrite a block range; the new blocks inherit the replaced blocks' paragraph and text formatting",
  insert_image:
    'url is a local path (absolute, or relative to the current directory then to the ops file), a data: URL or an http(s) URL; png/jpg/gif; scaled down to maxWidthPx; appended when afterBlockIndex is omitted',
  insert_picture:
    'sized / floating variant of insert_image (same url forms); width/height/float offsets take "2.54cm", "1in", "72pt", "96px" or points; float.anchor paragraph|page|margin, float.wrap square|tight|topAndBottom|behind|inFront',
  insert_text_box:
    'floating text box anchored after a block; x/y/width/height in cm/in/pt/px; anchor paragraph (default) or page; wrap topAndBottom (text resumes below) or none',
  set_watermark:
    'watermark behind every page, written into the page header (Word Design > Watermark): gray text (color "#RRGGBB", opacity 0-1, diagonal true/false) or a picture (image = local path / data: / http(s) URL; scale percent, default fits the margins; washout true/false); text null or image null removes it',
  define_style:
    'create or patch a style in styles.xml; only the given fields change; put it on paragraphs with the block op { op: "applyStyle", target, styleId }; `neuprose docs read --styles` lists ids',
  insert_chart:
    'native Word chart; values per series match the categories; appended when afterBlockIndex is omitted',
  edit_chart:
    'change the data of a chart block (`neuprose docs read` lists blocks with kind "chart"); counts must match the original, null keeps a position',
  set_header_footer:
    'plain text, \\n between lines, {PAGE} / {NUMPAGES} become page-number fields, "" clears; view first/even switches the different-first-page / odd-even setting on; section picks one section (0-based, `neuprose docs read --sections`; omitted = the trailing section); `neuprose docs read --header-footer` shows the text of every section',
  set_page_setup:
    'paper (A3/A4/A5/B5/Letter/Legal/Tabloid) or width/height, orientation, margins {top,right,bottom,left,header,footer,gutter}, columns {count,spacing}, titlePg, pageNumberStart/pageNumberFormat; lengths as "2.54cm" / "1in" / "72pt" or twips; section or blockIndex picks one section, neither = all; `neuprose docs read --sections` lists them',
  insert_section_break:
    'the blocks after afterBlockIndex become a new section (a copy of the current setup, then change it with set_page_setup section: N); type nextPage (default) / continuous / evenPage / oddPage',
  add_comment:
    'new thread on a block, or on an exact text span inside it (occurrence picks one of several matches); the document text is untouched; author defaults to "AI Assistant"',
  reply_comment: 'ids from `neuprose docs read --comments`; replies attach to the thread root',
  resolve_comment: 'ids from `neuprose docs read --comments`',
  accept_changes:
    'selector: all: true, ids from `neuprose docs read --revisions` (positional, re-read after every edit), or author / type / blockIndex / blockRange / before; insertions become plain text, deleted text goes, moved text stays at its destination; all / author / type / before also cover headers, footers, footnotes and endnotes',
  reject_changes:
    'same selector as accept_changes; inserted text goes, deleted text comes back, formatting reverts',
  insert_footnote:
    'a superscript reference mark goes into blockIndex (right after afterText, else at the block end) and the note text prints at the page bottom; `neuprose docs read --notes` lists notes',
  insert_endnote: 'like insert_footnote, but the note text collects at the end of the document',
  edit_note:
    'findReplace inside one footnote or endnote (id from `neuprose docs read --notes`; kind only when a footnote and an endnote share the id): every occurrence of find becomes replace, the note keeps its id, reference mark and formatting; matchCase defaults to true',
  delete_note:
    'kind footnote|endnote and an id from `neuprose docs read --notes`; removes the reference mark too',
  delete_comment:
    'removes the comment and its anchor; a thread root with replies needs withReplies: true, a reply id removes just that reply',
  set_properties:
    'the document properties of the file: core (title, subject, creator, keywords, description, lastModifiedBy, revision, created, modified, category, contentStatus, identifier, language, version), app (template, totalTime, pages, words, characters, application, docSecurity, lines, paragraphs, scaleCrop, company, linksUpToDate, charactersWithSpaces, sharedDoc, hyperlinksChanged, appVersion, manager) and custom (by name); a string sets a value, a number or boolean gives a typed custom value (i4/bool; an existing i4/i8/r8/bool/filetime/date property keeps its vt type when the value fits), null removes the property, clear: "all" empties all three parts; `neuprose docs read --properties` lists the current ones with their customTypes',
}

const AFTER_BLOCK_INDEX =
  'insert after this block index; -1 = start of document; omitted = end of document'

const INSERT_IMAGE_SCHEMA: JsonSchema = {
  type: 'object',
  properties: {
    url: { type: 'string', description: 'local path, data: URL or http(s) URL of a png/jpg/gif' },
    maxWidthPx: { type: 'integer', description: 'maximum width in px, default 480' },
    afterBlockIndex: { type: 'integer', description: AFTER_BLOCK_INDEX },
  },
  required: ['url'],
}

const PROPERTY_VALUES: JsonSchema = {
  type: 'object',
  additionalProperties: { type: ['string', 'null'] },
}

const CUSTOM_PROPERTY_VALUES: JsonSchema = {
  type: 'object',
  additionalProperties: { type: ['string', 'number', 'boolean', 'null'] },
}

const SET_PROPERTIES_SCHEMA: JsonSchema = {
  type: 'object',
  properties: {
    core: {
      ...PROPERTY_VALUES,
      description:
        'core properties by friendly key (title, subject, creator, keywords, description, lastModifiedBy, …); a string sets the value, null removes the element',
    },
    app: {
      ...PROPERTY_VALUES,
      description:
        'extended (app) properties by friendly key (company, template, application, manager, …); a string sets the value, null removes the element',
    },
    custom: {
      ...CUSTOM_PROPERTY_VALUES,
      description:
        'custom properties by name (MatterId, Reviewer, …): a string stores vt:lpwstr, a number vt:i4 (or i8/r8 when out of int32), a boolean vt:bool; an existing typed property keeps its vt type when the value fits it (i4/i8/r8/ui*/bool/filetime/date); null removes the property',
    },
    clear: {
      type: 'string',
      enum: ['all'],
      description: 'remove every property of all three parts',
    },
  },
}

function insertPictureSchema(tool: JsonSchema, key: 'url' | 'image' = 'url'): JsonSchema {
  const copy = cliToolSchema(tool)
  const src = copy.properties?.[key]
  if (src)
    src.description =
      key === 'url'
        ? 'local path, data: URL or http(s) URL of a png/jpg/gif'
        : 'picture watermark: local path, data: URL or http(s) URL of a png/jpg/gif, centered behind the body; null removes the watermark'
  return copy
}

function cliToolSchema(schema: JsonSchema): JsonSchema {
  const copy = JSON.parse(JSON.stringify(schema)) as JsonSchema
  const after = copy.properties?.afterBlockIndex
  if (after) after.description = AFTER_BLOCK_INDEX
  return copy
}

function headerFooterSchema(schema: JsonSchema): JsonSchema {
  const copy = cliToolSchema(schema)
  copy.properties = {
    ...copy.properties,
    section: {
      type: 'integer',
      description:
        'write this section instead of the trailing one: 0-based index from `neuprose docs read --sections`; a section break inserted in the same batch must be saved first',
    },
  }
  return copy
}

function splitSignature(signature: string): { signature: string; note?: string } {
  const [sig, note] = signature.split(/\s+\/\/\s+/, 2)
  const fields = sig!.replace(/^\{\s*op:\s*"[^"]+",\s*/, '{ ')
  return note ? { signature: fields, note } : { signature: fields }
}

export async function docsCatalog(): Promise<{ catalog: OpCatalog; htmlRules: string }> {
  const mods = await docsModules()
  const block: OpEntry[] = mods.ops.opCatalog().map((d) => ({
    op: d.name,
    group: 'block',
    ...splitSignature(d.signature),
    target: d.target,
    keys: [...d.keys],
  }))
  const tools = new Map(mods.tools.AGENT_TOOLS.map((t) => [t.name, t]))
  const content: OpEntry[] = CONTENT_OPS.map((op) => {
    const tool = tools.get(op)
    if (!tool && op !== 'insert_image' && op !== 'set_properties') {
      throw new Error(`docs op catalog: no tool named ${op}`)
    }
    const schema =
      op === 'insert_image'
        ? INSERT_IMAGE_SCHEMA
        : op === 'set_properties'
          ? SET_PROPERTIES_SCHEMA
          : op === 'insert_picture'
            ? insertPictureSchema(tool!.inputSchema as JsonSchema)
            : op === 'set_watermark'
              ? insertPictureSchema(tool!.inputSchema as JsonSchema, 'image')
              : op === 'set_header_footer'
                ? headerFooterSchema(tool!.inputSchema as JsonSchema)
                : cliToolSchema(tool!.inputSchema as JsonSchema)
    return {
      op,
      group: 'content',
      signature: signatureFromSchema(schema, []),
      note: CONTENT_NOTES[op],
      schema,
    }
  })
  const controls: OpEntry[] = CONTENT_CONTROL_OPS.map((op) => ({
    op,
    group: 'content-controls',
    signature: signatureFromSchema(CONTENT_CONTROL_SCHEMAS[op]),
    note: CONTENT_CONTROL_NOTES[op],
    schema: CONTENT_CONTROL_SCHEMAS[op],
  }))
  const packages: OpEntry[] = PACKAGE_OPS.map((op) => ({
    op,
    group: 'package',
    signature: signatureFromSchema(PACKAGE_SCHEMAS[op]),
    note: PACKAGE_NOTES[op],
    schema: PACKAGE_SCHEMAS[op],
  }))
  const groups = [
    {
      name: 'block',
      summary: 'edits of existing blocks, addressed by target',
      ops: block.map((o) => o.op),
    },
    {
      name: 'content',
      summary:
        'new content, pictures, text boxes, charts, header/footer, page setup, watermark, styles, comments, tracked changes, footnotes',
      ops: [...CONTENT_OPS],
    },
    {
      name: 'content-controls',
      summary: 'block-level content controls (w:sdt): wrap blocks in one, or unwrap it',
      ops: [...CONTENT_CONTROL_OPS],
    },
    {
      name: 'package',
      summary:
        'package parts: remove metadata-carrying custom XML / web-extension parts (pre-filing scrubs)',
      ops: [...PACKAGE_OPS],
    },
  ]
  return {
    catalog: withFingerprint({
      domain: 'docs',
      groups,
      ops: [...block, ...content, ...controls, ...packages],
    }),
    htmlRules: mods.protocol.HTML_RULES,
  }
}
