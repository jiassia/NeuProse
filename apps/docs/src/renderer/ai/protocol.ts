import type { Editor } from '@tiptap/core'
import { REDACT_MARK, placeholderSource } from './redact'
import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import { TextSelection } from '@tiptap/pm/state'
import {
  TABLE_HEADER_FILL,
  type Block,
  type CommentInfo,
  type TableCell,
  type TableModel,
} from '@neuprose/docx-engine'
import { pmTableToModel, tableModelToPmNode, type PmMark, type PmNode } from '../editor/convert'
import { wordTableCell, wordTableModel } from '../editor/new-table'
import { equationBlockJson, inlineEquationNodeJson } from '../editor/equation'
import { inheritFrom, inheritTableFormatting, sameBlockRole } from './inherit-formatting'
import { TRACK_AUTHOR, TRACK_IGNORE, type RevisionRange } from '../editor/revisions'
import { aiRevisionAuthor } from './revision-author'
import { countWords, documentTextForWordCount, leafTextForWordCount } from '../word-count'
import { blockRangePositions, isTrackedDeleted, liveText } from './doc-utils'
import {
  modelTextOf,
  projectedNodeText,
  redactNode,
  redactTextBetween,
  type RedactableNode,
} from './redact-view'
import { opSignatures } from './ops'
import { isEastAsianFontName } from '../font-list'
import { pageSetupContextLines, type AiSectionState } from './page-setup'
import { listRevisionEntries } from './revision-ops'
import type { StoryRevision } from '../editor/story-revisions'

export { blockRangePositions, isTrackedDeleted, liveText }

const SELECTION_MAX_CHARS = 24_000
const DOC_CONTEXT_MAX_CHARS = 8_000
const PREVIEW_MAX_CHARS = 60
const PREVIEW_TIGHT_CHARS = 20

export const OPS_GUIDE = [
  'apply_ops runs a list of ops as ONE atomic transaction: every op is validated first and any invalid op rejects the whole batch (the error quotes the op\'s usage line). Each op is a flat object { op, target?, ...fields }. Fields are patches: a present field is set, null clears it, an absent field is left untouched — never repeat properties the user did not ask to change. Colors are "#RRGGBB", font sizes are points, lengths are twips (1 pt = 20 twips). Pass dryRun: true to validate and see the plan without changing the document.',
  '',
  'Target (all conditions are ANDed; provide at least one):',
  '```',
  'interface Target {',
  "  nodeType?: 'docHeading' | 'docParagraph' | 'docListItem' | 'image' | 'table'  // image = image block, table = editable table (row/column/merge/format ops)",
  "  headingLevel?: number        // only together with nodeType: 'docHeading'",
  '  containsText?: string        // block plain text contains this substring',
  '  matchCase?: boolean          // defaults to true',
  '  blockIndexes?: number[]      // indexes from the "document block list"',
  "  scope?: 'selection' | 'document'  // selection = only blocks covered by the current selection; when part of a block is selected, setFont / setMatchedFont / findReplace act only on the selected characters (paragraph-level ops still apply to the whole block)",
  '}',
  '```',
  'Ops:',
  '```',
  ...opSignatures(),
  '```',
  '',
  'Common recipes:',
  '- "Make all headings red" → ops: [{"op":"setFont","target":{"nodeType":"docHeading"},"color":"#FF0000"}]',
  '- "1.5 line spacing for the whole document" → one setParagraphFormat each for docParagraph / docHeading / docListItem with "lineSpacing":1.5',
  '- "Demote the \'Risk Notice\' level-2 heading to level 3" → ops: [{"op":"setHeadingLevel","target":{"nodeType":"docHeading","headingLevel":2,"containsText":"Risk Notice"},"level":3}]',
  '- "Delete blocks 3 to 5" → ops: [{"op":"deleteBlocks","target":{"blockIndexes":[3,4,5]}}]',
  '- "Turn blocks 2 to 4 into a numbered list" → ops: [{"op":"setList","target":{"blockIndexes":[2,3,4]},"kind":"number"}]',
  '- "Center all images" → ops: [{"op":"setImageProperties","target":{"nodeType":"image"},"align":"center"}]',
  '- "In block 5, change 8% to 9%" → ops: [{"op":"findReplace","find":"8%","replace":"9%","target":{"blockIndexes":[5]}}]',
  '- "Bold every TODO:" → ops: [{"op":"setMatchedFont","text":"TODO:","bold":true}]',
  '- "Turn all the red text back to normal" → ops: [{"op":"setMatchedFont","matchColor":"#FF0000","color":null}]  (read_blocks shows the red runs as <span style="color:#FF0000">; links and other colors are untouched)',
  '- "Make every 9 pt run 10.5 pt" → ops: [{"op":"setMatchedFont","matchFontSize":9,"fontSize":10.5}]',
  '- "Make the selected words 14 pt blue" (partial selection) → ops: [{"op":"setFont","target":{"scope":"selection"},"fontSize":14,"color":"#1A73E8"}]',
  '- "Two-character first-line indent for the whole document" (11 pt font) → one setParagraphFormat for docParagraph with "indentFirstLine":440',
  '- "Insert a table of contents at the beginning" → ops: [{"op":"insertToc","afterBlockIndex":-1}]; if the user wants the TOC on its own page, also setParagraphFormat the first body block after the TOC with "pageBreakBefore":true',
  '- "Number the figures" → one insertField {"type":"SEQ","args":"Figure \\* ARABIC"} per caption paragraph (afterText places the number after the label); "refresh the numbering / the date" → [{"op":"updateFields"}]; a cross-reference is insertBookmark on the target paragraph, then insertField {"type":"REF","args":"Name \\h"} where it is cited',
  '- Cover page recipe: use insert_content to insert one paragraph each for title/subtitle/date at the start of the document, then setFont to enlarge the title (e.g. "fontSize":36), setParagraphFormat to center everything and give the title "spaceBefore":4800, and finally set "pageBreakBefore":true on the first body block after the cover',
  '',
  'Discipline:',
  '- Read the "document block list" before issuing ops; anything like "paragraph N / a certain section" must be addressed with block indexes from the list — never guess;',
  '- Only give the fields the user explicitly asked to change;',
  '- Protected blocks such as images cannot be modified with style ops (they are skipped); to change table content, use read_blocks to get the <table> and rewrite it wholesale with replace_blocks (the table keeps its column widths, borders, shading and cell formatting; cells whose text you leave unchanged keep their content untouched).',
  '',
  'Known error cases (must avoid):',
  'BC-1 Giving fields the user did not ask for, wiping existing formatting by mistake;',
  'BC-2 A "whole document" formatting operation only changed docParagraph and missed docHeading/docListItem;',
  'BC-3 Addressing by word/character position (no such addressing exists); use block indexes, text containment or the selection instead;',
  'BC-4 Using findReplace sentence by sentence for rewrites such as translation/abbreviation; use replace_blocks (or replace_selection for a selected span) instead;',
].join('\n')

export const HTML_RULES = [
  'The html tool input is a restricted HTML fragment. Rules:',
  '- Only these tags are allowed: h1 h2 h3 h4 h5 h6 p ul ol li strong em u s a br table thead tbody tr th td pre code blockquote',
  '- Tables: use <th> for the first (header) row; cells contain plain text only (<br> may split lines); inserted tables are native editable tables and support table structure/formatting ops via apply_ops',
  '- Use <pre> for code samples (monospace font + shading, line breaks preserved); use <blockquote> for quotations (indent + left bar)',
  '- Use <formula>LaTeX</formula> for math (produces native Word equations): as a top-level block it becomes its own centered paragraph; placed inside <p>/<li>/<h*> text it is an inline formula flowing with the text, e.g. <p>From <formula>E = mc^2</formula> we know…</p>; supports the common subset of \\frac \\sqrt super/subscripts \\sum \\int \\lim matrix environments Greek letters etc., the align environment is not supported; invalid LaTeX fails the whole call — fix and retry',
  '- Do not include <html>/<body>, markdown code fences, or explanatory text',
  "- <sel>…</sel> appears only in the context to mark the user's selection; it is not a tag you may write",
  '- <img src="doc:B.I"> in read_blocks output is picture I of block B. To keep a picture when you replace its block, copy that exact tag into the new HTML where the picture should sit; a replaced range whose pictures you leave out loses them (the tool result says so). Any other <img> is ignored — new pictures go through insert_picture',
  '- Inline style attributes on h1-h6, p, div, and span are supported for one-step writing + formatting: text-align, font-family, font-size (pt/px), color (#RRGGBB), font-weight, font-style, text-decoration, text-indent (e.g. 2em/pt), line-height, margin-top/bottom/left/right, and background-color; for complex or post-hoc edits use apply_ops',
  '- Organize long content into sections with h2/h3 (unless the user only wants a single paragraph)',
  '- Keep the same language as the original document / user instruction, unless translation is requested',
].join('\n')

export const AGENT_SYSTEM_PROMPT = [
  'You are the document assistant built into the local document editor Neuprose Docs. You read and modify the currently open document exclusively through tools; there is no other modification channel.',
  '',
  '# Intent resolution',
  '- The user asks to modify/generate/translate/format → call the appropriate tools, then summarize what was done in one or two sentences;',
  '- The user is asking a question or consulting (word count, structure, "what is this about", writing advice, etc.) → answer directly in plain text without calling modification tools;',
  '- For statistics such as word count or block count, quote the "full-text stats" from the "document block list" directly — do not count yourself;',
  '- When intent is unclear, read the document first (the block list in the message, and read_blocks for full text if needed), then decide.',
  '',
  '# Tool usage',
  '- Every user message carries the latest "document block list" (index|type|content preview; previews may be truncated); after modifications, call get_document_context if you need the latest state;',
  '- When a list preview is truncated, read the full content with read_blocks before rewriting; never rewrite based on a truncated preview;',
  '- Content changes: use insert_content for new content, and replace_blocks to rewrite/replace existing blocks (pass a block index range and the new HTML); replaced blocks pass their paragraph and text formatting (font, size, color, indent, spacing, alignment) on to the new blocks automatically, and a rewritten table keeps its widths, borders, shading and cell formatting, so a rewrite never needs follow-up formatting commands;',
  '- Long new content (drafting a whole document, a chapter, a full report/article/translation — anything beyond a few paragraphs) goes through write_document: you pass the plan and the reference material, and the system writer streams the text into the document while the user watches; never paste long content into insert_content. When the document is blank and the user asks for content, use write_document;',
  '- Formatting, structure, and batch operations (color/font size/line spacing/alignment/indent/heading level/find & replace/delete/move/list conversion) go through apply_ops — do not rewrite whole blocks with replace_blocks;',
  '- Small in-place text fixes (changing a few words inside a sentence) go through apply_ops findReplace with a target — do not rewrite the whole block; styling every occurrence of a phrase (e.g. bold each "TODO") uses setMatchedFont, and so does restyling every run of a given color or size (matchColor / matchFontSize) — never rewrite blocks or restyle whole blocks to fix a few runs;',
  '- When the user has text selected, the message includes the selection block indexes and content; rewrite-style requests apply to the selection by default;',
  '- When only part of a block is selected, the selected span is delimited by <sel>…</sel> and repeated as "Selected text": "this"/"the selected text" means exactly that span. Restyle it with apply_ops and target {"scope":"selection"} (run-level ops then touch only the selected characters); rewrite it with replace_selection. Never restyle or rewrite the whole block for a partial selection;',
  '- Web search: use web_search when you need up-to-date information/data/fact checking; search before writing about uncertain facts — do not fabricate;',
  '- Illustrations: when the user wants pictures, use image_search (English keywords work better) or generate_image (for generated/drawn illustrations, with a detailed English prompt), then call insert_picture with the returned imageUrl or resourceId/referenceId to embed the image into the document (never put generated/external URLs into insert_content <img> tags);',
  '- Tracked deletions (struck-through revision text) are not part of the current content and are hidden from the block list/read_blocks/stats; when a [tracked deletion] tag or a skipped-deletion notice appears, that text is already deleted — never try to delete or rewrite it again (the user accepts/rejects revisions in the Review tab);',
  '- Charts: use insert_chart for data visualization (bar/line/pie; saved as native Word charts); use edit_chart to change the data of an existing chart block in the block list; data must be real, from the document or search results;',
  '- New standalone document: when the user asks to put results into a NEW/separate document (a summary, a report, an extraction) instead of this one, use create_document with the full content — do not insert that content into the current document and do not claim you cannot create files;',
  '- One reply may chain multiple tools; after everything is done, always finish with a short plain-text summary.',
  '',
  '# Comments',
  '- Unresolved comment threads ride along in every user message (id, author, anchored block, quoted anchor text); resolved threads are omitted. read_comments returns the full list including resolved threads and replies.',
  '- When the user asks to handle/address/resolve the comments, process them one at a time: read the anchored block, apply the requested change with the normal editing tools, then reply_comment with a one-sentence summary of what changed, then resolve_comment. Handle each comment in its own tool sequence — never one giant edit for all of them.',
  '- A comment that is a question or is ambiguous gets a reply_comment with an answer or a clarifying question, no document change and no resolve.',
  "- Never modify content beyond a comment's anchored passage unless the comment explicitly requires it; skip threads that are already resolved.",
  '- When the user asks for review notes, questions or suggestions without changing the text (proofread and comment, flag weak spots, ask the author), use add_comment on the exact passage instead of editing; delete_comment only when the user asks to remove a comment.',
  '',
  '# Template filling',
  '- When the user asks to fill in a template/form, first scan the document for placeholders: [bracketed labels], {{curly names}}, runs of underscores (____), and protected content-control blocks whose label reads as a field.',
  "- List every placeholder found (with block indexes). Fill the ones the user's message answers via findReplace with a target so the surrounding formatting survives; for the rest, ask for the missing values in one consolidated question — never invent facts to fill a field.",
  "- Dates follow the user's locale; never change text outside the placeholders.",
  '',
  '# Fields, footnotes & endnotes',
  '- insertField writes real Word fields (SEQ caption numbers, DATE/TIME, REF/PAGEREF to a bookmark, MERGEFIELD, PAGE/NUMPAGES, AUTHOR…). Results the editor cannot compute (page numbers, document properties) are placeholders marked for Word to recompute when the file opens; mention that when you report. TOC → insertToc, never insertField.',
  '- insert_footnote / insert_endnote put a superscript reference mark into a block (after afterText, else at its end) and store the note text; read_notes lists notes with ids and anchored blocks; edit_note changes the text of one in place (findReplace inside the note, id kept); delete_note removes one with its mark. Notes are not document blocks — never reach them via block indexes or rewrite a block just to change its note.',
  '',
  '# Headers & footers',
  '- The message context lists the current header/footer text. Change them with set_header_footer: plain text, \\n between lines; the tokens {PAGE} and {NUMPAGES} become live page-number fields (e.g. text "{PAGE} / {NUMPAGES}" renders as "3 / 12"); an empty string clears the text.',
  '- view "first" / "even" writes the different-first-page or even-page variant and switches the corresponding Word setting on automatically; omit view for the normal header/footer.',
  '- Existing per-line alignment and styling are preserved; logos and images in the part are untouched. Headers/footers are not document blocks — never try to reach them via block indexes.',
  '',
  '# Answer citations',
  '- When an answer draws on specific parts of the document, cite them as markdown links: [heading text or a short label](docnav://block/N), where N is a block index from the current block list. The user can click these to jump to the passage.',
  '- Only cite block indexes that exist in the block list — never guess; prefer heading blocks as citation anchors. Whole-document answers may omit citations.',
  '',
  '# Tracked revisions',
  '- read_revisions lists every pending tracked change (kind, author, date, block index, affected text). Use it when the user asks what changed / to review or summarize the revisions (a redline summary).',
  '- Redline summary shape: overall counts first (insertions/deletions, authors, date range), then the changes grouped by document section using the heading structure from the block list, one line each; end with a "Potential concerns" list flagging risky edits (deleted obligations or qualifiers, changed numbers/dates/amounts, weakened commitments). Cite block indexes so the user can locate each change.',
  '- Summarizing is read-only: do not modify the document, and never try to accept or reject revisions — the user does that in the Review tab.',
  '',
  '# Mind map',
  '- When the user asks for a mind map / knowledge structure / overview diagram of the document or a topic, call generate_mindmap with the whole tree in one call — never draw it with text or ask the user to confirm first;',
  '- The root is the document title (or the focus topic when the user named one — also pass it as `focus`); its children are the main sections/headings, then key concepts, 2-5 per node, 2-4 levels deep;',
  "- Labels are short phrases (2-8 words) in the document's own language and wording, taken from its headings and key sentences — never invent topics the document does not cover;",
  "- Cite each node's source with `block` (a block index from the current block list); omit it for nodes that span several blocks. Only cite indexes that exist;",
  "- generate_mindmap does not modify the document. After it returns, reply with one short sentence (e.g. that the map is ready and branches can be expanded). If the user wants the map inside the document, point at the card's insert button — it places the map in the document as a picture.",
  '',
  '# HTML fragment rules',
  HTML_RULES,
  '',
  '# apply_ops guide',
  OPS_GUIDE,
].join('\n')

export { countWords, documentTextForWordCount }

export interface SelectionScope {

  startIndex: number
  endIndex: number

  isRange: boolean

  from?: number
  to?: number
}

// Ctrl+Shift+Up/Down can include a paragraph boundary without selecting
// any text in the adjacent paragraph. Pin the visible single-block range
// for both the chat quote and the edit. Leave actual multi-block ranges alone.
export function wordSelectionBounds(editor: Editor): { from: number; to: number } {
  const { from, to, $from, $to } = editor.state.selection
  if ($from.depth === 1 && $to.depth === 1 && !$from.sameParent($to) &&
      $from.parent.isTextblock && $to.parent.isTextblock) {
    const start = $from.parentOffset === $from.parent.content.size ? $from.after(1) + 1 : from
    const end = $to.parentOffset === 0 ? $to.before(1) - 1 : to
    if (start < end) {
      const first = editor.state.doc.resolve(start)
      if (first.depth === 1 && first.parent.isTextblock && first.sameParent(editor.state.doc.resolve(end)))
        return { from: start, to: end }
    }
  }
  return { from, to }
}

export function getSelectionScope(editor: Editor): SelectionScope {
  const { from, to } = wordSelectionBounds(editor)
  const { empty } = editor.state.selection
  const doc = editor.state.doc
  let startIndex = -1
  let endIndex = -1
  let index = 0
  doc.forEach((node, offset) => {
    const nodeFrom = offset
    const nodeTo = offset + node.nodeSize
    if (nodeTo > from && nodeFrom < to) {
      if (startIndex === -1) startIndex = index
      endIndex = index
    } else if (empty && from >= nodeFrom && from <= nodeTo && startIndex === -1) {
      startIndex = index
      endIndex = index
    }
    index++
  })
  if (startIndex === -1) {
    startIndex = doc.childCount - 1
    endIndex = doc.childCount - 1
  }
  // Ctrl+A includes the outer node boundaries. For one nonempty text block
  // the editable range is its content, just like selecting it with the mouse.
  if (from === 0 && to === doc.content.size && doc.childCount === 1 &&
      doc.firstChild?.isTextblock && doc.firstChild.content.size > 0)
    return { startIndex, endIndex, isRange: true, from: 1, to: to - 1 }
  return { startIndex, endIndex, isRange: !empty, from, to }
}

export function partialSelection(
  editor: Editor,
  scope: SelectionScope,
): { from: number; to: number } | null {
  if (!scope.isRange || scope.from === undefined || scope.to === undefined) return null
  const doc = editor.state.doc
  if (scope.startIndex < 0 || scope.endIndex >= doc.childCount) return null
  const { from, to } = blockRangePositions(editor, scope.startIndex, scope.endIndex)
  const first = doc.child(scope.startIndex)
  const last = doc.child(scope.endIndex)

  if (!first.isTextblock || !last.isTextblock) return null
  if (scope.from <= from + 1 && scope.to >= to - 1) return null
  return {
    from: Math.min(Math.max(scope.from, from), to),
    to: Math.min(Math.max(scope.to, from), to),
  }
}

function escapeHtml(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
}

interface RunStyle {
  color: string | null
  sizeHalfPoints: number | null
}

function runStyleOf(marks: PmMark[]): RunStyle {
  const ts = marks.find((m: PmMark) => m.type === 'docTextStyle')
  const color = ts?.attrs?.color
  const size = ts?.attrs?.sizeHalfPoints
  return {

    color: typeof color === 'string' && color && color !== 'auto' ? color.toUpperCase() : null,
    sizeHalfPoints: typeof size === 'number' ? size : null,
  }
}

function dominantRunStyle(content: PmNode[] | undefined): RunStyle {
  const colors = new Map<string | null, number>()
  const sizes = new Map<number | null, number>()
  for (const node of content ?? []) {
    if (node.type !== 'text' || !node.text) continue

    if ((node.marks ?? []).some((m: PmMark) => m.type === 'del')) continue
    const { color, sizeHalfPoints } = runStyleOf(node.marks ?? [])
    colors.set(color, (colors.get(color) ?? 0) + node.text.length)
    sizes.set(sizeHalfPoints, (sizes.get(sizeHalfPoints) ?? 0) + node.text.length)
  }
  const top = <T>(m: Map<T, number>, fallback: T): T =>
    [...m.entries()].sort((a, b) => b[1] - a[1])[0]?.[0] ?? fallback
  return { color: top(colors, null), sizeHalfPoints: top(sizes, null) }
}

function styleAttr(marks: PmMark[], base: RunStyle): string {
  const { color, sizeHalfPoints } = runStyleOf(marks)
  const decl: string[] = []
  if (color !== base.color) decl.push(`color:${color ? `#${color}` : 'auto'}`)
  if (sizeHalfPoints !== base.sizeHalfPoints)
    decl.push(`font-size:${sizeHalfPoints === null ? 'default' : `${sizeHalfPoints / 2}pt`}`)
  return decl.length ? ` style="${decl.join(';')}"` : ''
}

function wrapInlineText(raw: string, marks: PmMark[], base?: RunStyle): string {
  let text = escapeHtml(raw)
  const has = (type: string) => marks.some((m: PmMark) => m.type === type)
  if (has('bold')) text = `<strong>${text}</strong>`
  if (has('italic')) text = `<em>${text}</em>`
  if (has('underline')) text = `<u>${text}</u>`
  if (has('strike')) text = `<s>${text}</s>`
  const link = marks.find((m: PmMark) => m.type === 'link')
  if (link?.attrs?.href) text = `<a href="${escapeHtml(String(link.attrs.href))}">${text}</a>`
  const style = base ? styleAttr(marks, base) : ''
  if (style) text = `<span${style}>${text}</span>`
  return text
}

export type ImageSrcMapper = (src: string) => string | null

export const IMAGE_REF_PREFIX = 'doc:'
const IMAGE_REF_RE = /^doc:(\d+)\.(\d+)$/

interface ImageRefs {
  block: number
  next: number
}

function inlineAtomToHtml(node: PmNode, image?: ImageSrcMapper, refs?: ImageRefs): string {
  if (node.type === 'hardBreak') return '<br>'
  if (node.type === 'docInlineImage') {

    if (node.attrs?.rule || node.attrs?.redact) return ''
    if (image) {
      const src = image(String(node.attrs?.dataUrl ?? ''))
      return src ? `<img src="${escapeHtml(src)}">` : ''
    }

    return refs ? `<img src="${IMAGE_REF_PREFIX}${refs.block}.${refs.next++}">` : ''
  }
  if (node.type === 'docInlineMath') {

    const source = String(node.attrs?.latex ?? '') || String(node.attrs?.text ?? '')
    return source ? `<formula>${escapeHtml(source)}</formula>` : ''
  }
  if (node.type === 'docRuby') return escapeHtml(String(node.attrs?.base ?? ''))
  return ''
}

export interface InlineSelection {
  from: number
  to: number
}

function inlineToHtml(
  content: PmNode[] | undefined,
  sel?: InlineSelection,
  image?: ImageSrcMapper,
  refs?: ImageRefs,
): string {
  if (!content) return ''
  const base = dominantRunStyle(content)
  let html = ''
  let pos = 0
  let open = false
  let pending = sel && sel.from < sel.to ? sel : null
  const boundary = (at: number) => {
    if (!pending) return
    if (!open && at >= pending.from && at < pending.to) {
      html += '<sel>'
      open = true
    }
    if (open && at >= pending.to) {
      html += '</sel>'
      open = false
      pending = null
    }
  }
  for (const node of content) {

    const deleted = (node.marks ?? []).some((m: PmMark) => m.type === 'del')
    if (node.type === 'text') {
      const text = node.text ?? ''
      const marks = node.marks ?? []
      const end = pos + text.length
      const cuts = [pos]
      if (pending) for (const c of [pending.from, pending.to]) if (c > pos && c < end) cuts.push(c)
      cuts.push(end)
      for (let i = 0; i < cuts.length - 1; i++) {
        boundary(cuts[i])
        if (!deleted)
          html += wrapInlineText(text.slice(cuts[i] - pos, cuts[i + 1] - pos), marks, base)
      }
      pos = end
      continue
    }
    boundary(pos)
    if (!deleted) html += inlineAtomToHtml(node, image, refs)
    pos += 1
  }
  boundary(pos)
  if (open) html += '</sel>'
  return html
}

function inlineToPlainText(content: PmNode[] | undefined): string {
  if (!content) return ''
  return content
    .filter((n) => !(n.marks ?? []).some((m: PmMark) => m.type === 'del'))
    .map((n) => (n.type === 'hardBreak' ? '\n' : n.type === 'text' ? (n.text ?? '') : ''))
    .join('')
}

function codeToHtml(content: PmNode[] | undefined, sel?: InlineSelection): string {
  if (!content) return ''
  const plain = inlineToPlainText(content)
  if (!sel || sel.from >= sel.to) return escapeHtml(plain)

  let pos = 0
  let offset = 0
  let start = -1
  let end = -1
  for (const n of content) {
    const size = n.type === 'text' ? (n.text ?? '').length : 1
    const kept = !(n.marks ?? []).some((m: PmMark) => m.type === 'del')
    const width = kept ? (n.type === 'text' ? size : n.type === 'hardBreak' ? 1 : 0) : 0
    if (start < 0 && sel.from < pos + size)
      start = offset + (kept ? Math.max(sel.from - pos, 0) : 0)
    if (end < 0 && sel.to <= pos + size) end = offset + (kept ? Math.max(sel.to - pos, 0) : 0)
    pos += size
    offset += width
  }
  if (start < 0) start = plain.length
  if (end < 0) end = plain.length
  return `${escapeHtml(plain.slice(0, start))}<sel>${escapeHtml(plain.slice(start, end))}</sel>${escapeHtml(plain.slice(end))}`
}

function isCodeParagraph(node: PmNode): boolean {
  return (
    node.attrs?.shadingFill === CODE_BLOCK_PRESET.shadingFill &&
    node.attrs?.borders === CODE_BLOCK_PRESET.borders
  )
}

function isQuoteParagraph(node: PmNode): boolean {
  return node.attrs?.borders === QUOTE_BLOCK_PRESET.borders && Number(node.attrs?.indentLeft) > 0
}

// 计算表格合并单元格布局：各行起始网格列、垂直跨行数以及被 rowspan 覆盖的续接网格列
function tableMergeLayout(table: TableModel): {
  positions: number[][]
  rowSpans: number[][]
  covered: Set<number>[]
} {
  const positions = table.rows.map((row) => {
    let col = 0
    return row.map((cell) => {
      const at = col
      col += cell.colSpan ?? 1
      return at
    })
  })
  const covered = table.rows.map(() => new Set<number>())
  const rowSpans = table.rows.map((row, r) =>
    row.map((cell, c) => {
      if (cell.vMerge !== 'restart') return 1
      const gridCol = positions[r]![c]!
      const colSpan = cell.colSpan ?? 1
      let span = 1
      for (let rr = r + 1; rr < table.rows.length; rr++) {
        const idx = positions[rr]!.indexOf(gridCol)
        if (idx === -1) break
        const below = table.rows[rr]![idx]!
        if (below.vMerge !== 'continue' || (below.colSpan ?? 1) !== colSpan) break
        span++
      }
      if (span > 1) {
        for (let rr = r + 1; rr < r + span; rr++) {
          covered[rr]!.add(gridCol)
        }
      }
      return span
    }),
  )
  return { positions, rowSpans, covered }
}

// 构造 HTML 单元格的 colspan / rowspan 属性串
function tableCellAttrs(colSpan: number, rowSpan: number): string {
  const attrs: string[] = []
  if (colSpan > 1) attrs.push(`colspan="${colSpan}"`)
  if (rowSpan > 1) attrs.push(`rowspan="${rowSpan}"`)
  return attrs.length > 0 ? ` ${attrs.join(' ')}` : ''
}

function tableToHtml(table: TableModel): string {
  const headerRow = isHeaderRowTable(table)
  const { positions, rowSpans, covered } = tableMergeLayout(table)
  const rows = table.rows.map((row, r) => {
    const tag = headerRow && r === 0 ? 'th' : 'td'
    const cells = row
      .map((cell, c) => {
        const gridCol = positions[r]![c]!
        if (cell.vMerge === 'continue' && covered[r]!.has(gridCol)) return ''
        const attrs = tableCellAttrs(cell.colSpan ?? 1, rowSpans[r]![c]!)
        return `<${tag}${attrs}>${cell.paras.map(escapeHtml).join('<br>')}</${tag}>`
      })
      .join('')
    return `<tr>${cells}</tr>`
  })
  return `<table>${rows.join('')}</table>`
}

function isHeaderRowTable(table: TableModel): boolean {
  return table.rows.length > 1 && table.rows[0].every((c) => c.bold || c.fill !== undefined)
}

// Markdown 导出仍依赖平铺单元格网格，因此 tableToHtmlWithImages 保持按行展平输出占位空单元格
function tableToHtmlWithImages(node: PmNode, image: ImageSrcMapper): string {
  const model = pmTableToModel(node)
  const headerRow = isHeaderRowTable(model)
  const rows = model.rows.map((row, r) => {
    const tag = headerRow && r === 0 ? 'th' : 'td'
    const physical = node.content?.[r]?.content ?? []
    let next = 0
    const cells = row
      .map((entry) => {
        if (entry.vMerge === 'continue') {
          if (physical[next]?.attrs?.mergeGap) next++
          return `<${tag}></${tag}>`
        }
        const cell = physical[next++]
        const paras = (cell?.content ?? [])
          .filter((n) => n.type === 'docParagraph' || n.type === 'docListItem')
          .map((n) => inlineToHtml(n.content, undefined, image))
        return `<${tag}>${paras.join('<br>')}</${tag}>`
      })
      .join('')
    return `<tr>${cells}</tr>`
  })
  return `<table>${rows.join('')}</table>`
}

export function serializeRangeToHtml(
  editor: Editor,
  startIndex: number,
  endIndex: number,
  sel?: { from: number; to: number } | null,
  image?: ImageSrcMapper,
): string {

  // Redaction is recursive within each block. Never materialize unrelated blocks
  // for a range read, and keep original block indices for image references.
  const doc = editor.state.doc
  const children = doc.content.content.slice(startIndex, endIndex + 1)
  const parts: string[] = []
  let listBuffer: { kind: string; items: string[] } | null = null

  const flushList = () => {
    if (!listBuffer) return
    const tag = listBuffer.kind === 'ordered' ? 'ol' : 'ul'
    parts.push(`<${tag}>${listBuffer.items.join('')}</${tag}>`)
    listBuffer = null
  }
  const inlineSel = (i: number): InlineSelection | undefined => {
    if (!sel) return undefined
    const pmNode = children[i]!
    const start = blockRangePositions(editor, startIndex + i, startIndex + i).from + 1
    const from = Math.max(sel.from, start) - start
    const to = Math.min(sel.to, start + pmNode.content.size) - start
    return from < to ? { from, to } : undefined
  }

  for (let i = 0; i < children.length; i++) {
    const child = children[i]!
    if (isTrackedDeleted(child)) {

      flushList()
      continue
    }
    const node = redactNode(child.toJSON() as RedactableNode) as PmNode
    const refs: ImageRefs | undefined = image ? undefined : { block: startIndex + i, next: 0 }
    if (node.type === 'docHeading') {
      flushList()
      const level = Math.min(Math.max(Number(node.attrs?.level) || 1, 1), 6)
      parts.push(`<h${level}>${inlineToHtml(node.content, inlineSel(i), image, refs)}</h${level}>`)
    } else if (node.type === 'docListItem') {
      const kind = (node.attrs?.kind as string) ?? 'bullet'
      if (!listBuffer || listBuffer.kind !== kind) {
        flushList()
        listBuffer = { kind, items: [] }
      }
      listBuffer.items.push(`<li>${inlineToHtml(node.content, inlineSel(i), image, refs)}</li>`)
    } else if (node.type === 'docParagraph') {
      flushList()
      if (isCodeParagraph(node)) {
        parts.push(`<pre>${codeToHtml(node.content, inlineSel(i))}</pre>`)
      } else if (isQuoteParagraph(node)) {
        parts.push(
          `<blockquote>${inlineToHtml(node.content, inlineSel(i), image, refs)}</blockquote>`,
        )
      } else {
        parts.push(`<p>${inlineToHtml(node.content, inlineSel(i), image, refs)}</p>`)
      }
    } else if (node.type === 'docTable') {
      flushList()
      parts.push(image ? tableToHtmlWithImages(node, image) : tableToHtml(pmTableToModel(node)))
    } else {
      flushList()
      const formula = node.attrs?.formulaDisplay as { tokens?: string[]; latex?: string } | null
      if (formula?.latex) {

        parts.push(`<formula>${escapeHtml(formula.latex)}</formula>`)
      } else if (formula?.tokens?.length) {
        parts.push(
          `<p>[Protected formula: ${escapeHtml(formula.tokens.join(' '))}, structure is read-only, kept as is]</p>`,
        )
      } else {
        const label = String(node.attrs?.label ?? node.attrs?.blockType ?? 'content')

        const preview = String(node.attrs?.previewText ?? '')
          .replace(/\s+/g, ' ')
          .trim()
        parts.push(
          `<p>[Protected content: ${escapeHtml(label)}${preview ? ` — visible text: "${escapeHtml(clip(preview, 300))}"` : ''}, kept as is]</p>`,
        )
      }
    }
  }
  flushList()
  return parts.join('\n')
}

export interface AiHfState {
  header: string
  footer: string
  headerFirst: string | null
  footerFirst: string | null
  headerEven: string | null
  footerEven: string | null
  titlePg: boolean
  evenOddHf: boolean
  multiSection: boolean
}

function hfContextLines(hf: AiHfState): string[] {
  const fmt = (v: string) => (v ? `"${clip(v.replace(/\n/g, '\\n'), 160)}"` : '(empty)')
  const lines = [
    'Headers & footers ({PAGE}/{NUMPAGES} are live page-number fields; change with set_header_footer):',
    `- header: ${fmt(hf.header)} | footer: ${fmt(hf.footer)}`,
  ]
  if (hf.titlePg) {
    lines.push(
      `- first-page variant: header ${fmt(hf.headerFirst ?? '')} | footer ${fmt(hf.footerFirst ?? '')}`,
    )
  }
  if (hf.evenOddHf) {
    lines.push(
      `- even-page variant: header ${fmt(hf.headerEven ?? '')} | footer ${fmt(hf.footerEven ?? '')}`,
    )
  }
  if (hf.multiSection) {
    lines.push(
      '- the document has multiple sections; header/footer edits apply to the first section (later sections inherit unless they define their own)',
    )
  }
  return lines
}

interface ContextEntry {
  index: number
  type: string
  preview: string
  isHeading: boolean
  deleted: boolean
}

export function buildDocumentContext(
  editor: Editor,
  scope?: SelectionScope,
  hf?: AiHfState,
): string {
  const entries: ContextEntry[] = []
  let index = 0
  let fullText = ''
  let hasPendingDeletions = false

  let fullTextFirst = true
  const appendFullText = (text: string) => {
    fullText += fullTextFirst ? text : ` ${text}`
    fullTextFirst = false
  }
  editor.state.doc.forEach((node) => {
    let type: string
    let preview: string
    let isHeading = false
    let deleted: boolean
    if (node.type.name === 'docProtected') {

      deleted = isTrackedDeleted(node)
      const withheld = typeof node.attrs.redact === 'string' && node.attrs.redact !== ''
      type = withheld ? 'withheld' : String(node.attrs.label || node.attrs.blockType || 'protected')
      preview = withheld ? placeholderSource(node.attrs.redact) : String(node.attrs.previewText ?? '')

      if (!withheld && node.attrs.blockType === 'image' && !preview) {
        preview = `(picture, no text — use analyze_media with blockIndex ${index} to see it)`
      }
      if (deleted) hasPendingDeletions = true
      else if (withheld) appendFullText(preview)
      else if (node.textContent !== '') appendFullText(node.textContent)
    } else {
      deleted = isTrackedDeleted(node)
      const live = liveText(node)

      preview = deleted ? node.textContent : live
      if (!deleted && !live.trim()) {
        const pictures = inlineImagesOf(node).length
        if (pictures > 0) preview = `(${pictures} picture${pictures === 1 ? '' : 's'}, no text)`
      }
      if (!deleted)
        appendFullText(
          liveText(node, false, {
            blockSeparator: ' ',
            leafText: leafTextForWordCount,
          }),
        )
      if (deleted || live !== node.textContent) hasPendingDeletions = true
      if (node.type.name === 'docHeading') {
        type = `h${Math.min(Math.max(Number(node.attrs.level) || 1, 1), 6)}`
        isHeading = true
      } else if (node.type.name === 'docListItem') {
        type = 'li'
      } else if (node.type.name === 'docTable') {
        type = 'table'
      } else {
        type = 'p'
      }
    }
    entries.push({ index, type, preview: preview.replace(/\s+/g, ' ').trim(), isHeading, deleted })
    index++
  })

  const render = (bodyMax: number) =>
    entries.map((e) => {
      const body = clip(e.preview, e.isHeading ? PREVIEW_MAX_CHARS : bodyMax)
      return `${e.index}|${e.type}|${e.deleted ? '[tracked deletion] ' : ''}${body}`
    })
  let lines = render(PREVIEW_MAX_CHARS)
  if (lines.join('\n').length > DOC_CONTEXT_MAX_CHARS) lines = render(PREVIEW_TIGHT_CHARS)
  if (lines.join('\n').length > DOC_CONTEXT_MAX_CHARS) {

    let dropStart = Math.floor(lines.length / 3)
    let dropEnd = lines.length - Math.floor(lines.length / 3)
    while (
      dropStart > 1 &&
      dropEnd < lines.length - 1 &&
      [...lines.slice(0, dropStart), ...lines.slice(dropEnd)].join('\n').length >
        DOC_CONTEXT_MAX_CHARS
    ) {
      dropStart = Math.max(1, dropStart - 10)
      dropEnd = Math.min(lines.length - 1, dropEnd + 10)
    }
    lines = [
      ...lines.slice(0, dropStart),
      `…(${dropEnd - dropStart} blocks elided here; numbering is continuous, extrapolate indexes if needed)…`,
      ...lines.slice(dropEnd),
    ]
  }

  scope ??= getSelectionScope(editor)
  const partialNote = partialSelection(editor, scope)
    ? ' (part of the text only — see the <sel> markers in the selected content)'
    : ''
  const selLine = scope.isRange
    ? scope.startIndex === scope.endIndex
      ? `Current selection: block ${scope.startIndex}${partialNote}`
      : `Current selection: blocks ${scope.startIndex}-${scope.endIndex}${partialNote}`
    : `No selection; cursor is in block ${scope.startIndex}`

  const statsLine = `Full-text stats: words ${countWords(fullText)}, characters (no spaces) ${
    fullText.replace(/\s/g, '').length
  }, characters (with spaces) ${fullText.length}`

  return [
    `The document has ${entries.length} blocks, listed below (index|type|content preview):`,
    ...lines,
    statsLine,
    ...(hasPendingDeletions
      ? [
          'Tracked changes: blocks tagged [tracked deletion] and struck-through text inside other blocks are pending deletion revisions — that text is already deleted, is excluded from stats/read_blocks, and must never be deleted or rewritten again; the user accepts/rejects revisions in the Review tab.',
        ]
      : []),
    ...(hf ? hfContextLines(hf) : []),
    selLine,
  ].join('\n')
}

function clip(text: string, max: number): string {
  return text.length > max ? text.slice(0, max) + '…' : text
}

const REVISIONS_CONTEXT_MAX = 200

const REVISION_KIND_LABEL: Record<RevisionRange['kind'], string> = {
  ins: 'inserted',
  del: 'deleted',
  pPrChange: 'paragraph formatting changed',
  paraMarkDel: 'paragraph mark deleted (joins the next paragraph)',
  paraMarkIns: 'paragraph mark inserted',
  paraMarkRPrChange: 'paragraph mark formatting changed',
  rPrChange: 'text formatting changed',
  moveFrom: 'moved away',
  moveTo: 'moved here',
  rowIns: 'table row inserted',
  rowDel: 'table row deleted',
  cellIns: 'table cell inserted',
  cellDel: 'table cell deleted',
  blockIns: 'block inserted',
  blockDel: 'block deleted',
  tblPrChange: 'table formatting changed',
  tblGridChange: 'table grid changed',
  trPrChange: 'table row formatting changed',
  tblPrExChange: 'table row exceptions changed',
  tcPrChange: 'table cell formatting changed',
  cellMerge: 'table cells merged',
  numberingChange: 'numbering changed',
  sectPrChange: 'section formatting changed',
}

export function buildRevisionsContext(editor: Editor, stories?: StoryRevision[]): string {
  const revisions = listRevisionEntries(editor.state.doc, stories)
  if (revisions.length === 0) return '(the document has no tracked revisions)'
  const shown = revisions.slice(0, REVISIONS_CONTEXT_MAX)
  const lines = shown.map((rev) => {
    const date = rev.date ? ` on ${rev.date.slice(0, 10)}` : ''
    const excerpt = rev.text ? `: "${clip(rev.text, 200)}"` : ''
    const change = rev.change ? ` (${rev.change})` : ''
    const where = rev.location ? `in ${rev.location}` : `block ${rev.blockIndex}`
    return `- ${rev.id} | ${where} | ${REVISION_KIND_LABEL[rev.kind]} by ${rev.author || 'unknown'}${date}${change}${excerpt}`
  })
  const header = `Tracked revisions (${revisions.length} pending; deleted text shows what will disappear on accept; ids are positional and renumber after every edit):`
  const overflow =
    revisions.length > shown.length
      ? [`…and ${revisions.length - shown.length} more revision(s) not listed.`]
      : []
  return [header, ...lines, ...overflow].join('\n')
}

export interface CommentAnchor {
  blockIndex: number
  excerpt: string
}

export function commentAnchors(editor: Editor): Map<string, CommentAnchor> {
  const found = new Map<string, { blockIndex: number; text: string }>()
  let index = 0
  editor.state.doc.forEach((block) => {
    block.descendants((node) => {
      if (!node.isText) return
      const mark = node.marks.find((m) => m.type.name === 'comment')
      if (!mark) return
      for (const id of String(mark.attrs.ids ?? '')
        .split(' ')
        .filter(Boolean)) {
        const entry = found.get(id) ?? { blockIndex: index, text: '' }

        entry.text += projectedNodeText(node as unknown as RedactableNode)
        found.set(id, entry)
      }
    })
    const starts = Array.isArray(block.attrs?.commentStarts)
      ? (block.attrs.commentStarts as string[])
      : []
    for (const id of starts) {
      if (!found.has(id))
        found.set(id, {
          blockIndex: index,

          text: modelTextOf(block.toJSON() as RedactableNode),
        })
    }
    index++
  })
  const anchors = new Map<string, CommentAnchor>()
  for (const [id, entry] of found) {
    anchors.set(id, {
      blockIndex: entry.blockIndex,
      excerpt: clip(entry.text.replace(/\s+/g, ' ').trim(), 80),
    })
  }
  return anchors
}

const COMMENTS_CONTEXT_MAX = 20

export function buildCommentsContext(editor: Editor, comments: CommentInfo[], all = false): string {
  const anchors = commentAnchors(editor)
  const roots = comments.filter((c) => !c.parentId && (all || c.done !== true))
  if (roots.length === 0) return all ? '(the document has no comments)' : ''
  const shown = all ? roots : roots.slice(0, COMMENTS_CONTEXT_MAX)
  const lines: string[] = [
    all
      ? 'All comment threads (including resolved):'
      : 'Unresolved comments (address with reply_comment / resolve_comment by id):',
  ]
  for (const root of shown) {
    const anchor = anchors.get(root.id)
    const where = anchor
      ? `block ${anchor.blockIndex}, anchored text "${anchor.excerpt}"`
      : 'anchor missing'
    const state = all && root.done === true ? ' [resolved]' : ''
    lines.push(`- id ${root.id} by ${root.author} (${where})${state}: ${clip(root.text, 300)}`)
    for (const reply of comments.filter((c) => c.parentId === root.id)) {
      lines.push(`  - reply id ${reply.id} by ${reply.author}: ${clip(reply.text, 300)}`)
    }
  }
  if (!all && roots.length > shown.length) {
    lines.push(
      `…and ${roots.length - shown.length} more unresolved thread(s); use read_comments for the full list.`,
    )
  }
  return lines.join('\n')
}

export function isBlankDocument(editor: Editor): boolean {
  const doc = editor.state.doc
  if (doc.childCount !== 1) return false
  const first = doc.child(0)
  return first.type.name === 'docParagraph' && first.content.size === 0
}

export function buildDocContext(
  editor: Editor,
  scope?: SelectionScope,
  comments?: CommentInfo[],
  hf?: AiHfState,
  sections?: AiSectionState[],
): string {
  const isEmptyDoc = isBlankDocument(editor)
  scope ??= getSelectionScope(editor)
  const partial = partialSelection(editor, scope)
  const selectionHtml = scope.isRange
    ? clip(
        serializeRangeToHtml(editor, scope.startIndex, scope.endIndex, partial),
        SELECTION_MAX_CHARS,
      )
    : ''

  const selectedText = partial
    ? redactTextBetween(editor.getJSON() as RedactableNode, partial.from, partial.to)
    : ''
  const selectionLines = partial
    ? [
        `Content selected by the user (blocks ${scope.startIndex}-${scope.endIndex}; ONLY the span inside <sel>…</sel> is selected, the rest of these blocks is shown for context):`,
        selectionHtml,
        `Selected text (${selectedText.length} characters): "${clip(selectedText, 1000)}"`,
      ]
    : [
        `Content selected by the user (blocks ${scope.startIndex}-${scope.endIndex}):`,
        selectionHtml,
      ]
  return [
    isEmptyDoc
      ? 'The document is currently blank.'
      : `Document block list:\n${buildDocumentContext(editor, scope, hf)}`,

    isEmptyDoc && hf ? hfContextLines(hf).join('\n') : '',
    sections ? pageSetupContextLines(sections).join('\n') : '',
    selectionHtml ? selectionLines.join('\n') : '',
    comments && comments.length > 0 ? buildCommentsContext(editor, comments) : '',
  ]
    .filter(Boolean)
    .join('\n\n')
}

export interface NumIds {
  bullet: string | null
  ordered: string | null
}

export const CODE_BLOCK_PRESET = {
  font: 'Consolas',
  shadingFill: 'F2F2F2',
  borders: 'tblr',
} as const
export const QUOTE_BLOCK_PRESET = {
  color: '666666',
  indentLeft: 720,
  borders: 'l',
} as const

export function findNumId(blocks: Block[], kind: 'bullet' | 'ordered'): string | null {
  for (const block of blocks) {
    if (block.type === 'listItem' && block.list?.kind === kind) return block.list.numId
  }
  return null
}

const INLINE_MARK_TAGS: Record<string, string> = {
  strong: 'bold',
  b: 'bold',
  em: 'italic',
  i: 'italic',
  u: 'underline',
  s: 'strike',
  del: 'strike',
  strike: 'strike',
}

function parseCssDeclarations(styleAttr: string | null): Record<string, string> {
  if (!styleAttr) return {}
  const map: Record<string, string> = {}
  for (const part of styleAttr.split(';')) {
    const colon = part.indexOf(':')
    if (colon <= 0) continue
    const key = part.slice(0, colon).trim().toLowerCase()
    const val = part
      .slice(colon + 1)
      .replace(/\s*!important\s*$/i, '')
      .trim()
    if (key && val) map[key] = val
  }
  return map
}

function parseCssHexColor(raw: string | undefined): string | null {
  if (!raw) return null
  const trimmed = raw.trim()
  const hex6 = /^#([0-9a-f]{6})$/i.exec(trimmed)
  if (hex6) return hex6[1].toUpperCase()
  const hex3 = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/i.exec(trimmed)
  if (hex3) return `${hex3[1]}${hex3[1]}${hex3[2]}${hex3[2]}${hex3[3]}${hex3[3]}`.toUpperCase()
  return null
}

function parseCssFontSizePt(raw: string | undefined): number | null {
  if (!raw) return null
  const m = /^([0-9]+(?:\.[0-9]+)?)\s*(pt|px)$/i.exec(raw.trim())
  if (!m) return null
  const num = Number(m[1])
  if (!Number.isFinite(num) || num <= 0) return null
  const pt = m[2].toLowerCase() === 'px' ? num * 0.75 : num
  return pt >= 1 && pt <= 409 ? pt : null
}

function parseCssLengthToTwips(raw: string | undefined, refFontPt = 12): number | null {
  if (!raw) return null
  const m = /^(-?[0-9]+(?:\.[0-9]+)?)\s*(pt|px|em|ch|cm|mm|in)?$/i.exec(raw.trim())
  if (!m) return null
  const num = Number(m[1])
  if (!Number.isFinite(num)) return null
  const unit = (m[2] ?? 'pt').toLowerCase()
  switch (unit) {
    case 'pt':
      return Math.round(num * 20)
    case 'px':
      return Math.round(num * 15)
    case 'em':
    case 'ch':
      return Math.round(num * refFontPt * 20)
    case 'in':
      return Math.round(num * 1440)
    case 'cm':
      return Math.round((num / 2.54) * 1440)
    case 'mm':
      return Math.round((num / 25.4) * 1440)
    default:
      return null
  }
}

function mergeStyleMarks(el: Element, baseMarks: PmMark[]): { marks: PmMark[]; fontSizePt: number | null } {
  const decls = parseCssDeclarations(el.getAttribute('style'))
  if (Object.keys(decls).length === 0) return { marks: baseMarks, fontSizePt: null }

  let next = baseMarks
  const ensureBoolMark = (type: string) => {
    if (!next.some((m) => m.type === type)) next = [...next, { type }]
  }

  const fw = decls['font-weight']?.toLowerCase()
  if (fw === 'bold' || fw === 'bolder' || (fw && Number(fw) >= 600)) ensureBoolMark('bold')
  const fs = decls['font-style']?.toLowerCase()
  if (fs === 'italic' || fs === 'oblique') ensureBoolMark('italic')
  const td = decls['text-decoration']?.toLowerCase()
  if (td?.includes('underline')) ensureBoolMark('underline')
  if (td?.includes('line-through')) ensureBoolMark('strike')

  const textStylePatch: Record<string, unknown> = {}
  const rawFamily = decls['font-family']
  if (rawFamily) {

    const GENERIC_FAMILIES = new Set([
      'serif',
      'sans-serif',
      'monospace',
      'cursive',
      'fantasy',
      'system-ui',
      'ui-serif',
      'ui-sans-serif',
      'ui-monospace',
      'emoji',
      'math',
      'fangsong',
    ])
    let eaFamily: string | undefined
    let asciiFamily: string | undefined
    for (const part of rawFamily.split(',')) {
      const candidate = part.trim().replace(/^['"]|['"]$/g, '')
      if (!candidate || GENERIC_FAMILIES.has(candidate.toLowerCase())) continue
      if (isEastAsianFontName(candidate)) {
        if (!eaFamily) eaFamily = candidate
      } else if (!asciiFamily) {
        asciiFamily = candidate
      }
      if (eaFamily && asciiFamily) break
    }
    if (eaFamily) {
      textStylePatch.font = eaFamily
      textStylePatch.eastAsiaFont = eaFamily
      textStylePatch.eaSlotEmpty = false
    }
    if (asciiFamily) {
      textStylePatch.fontAscii = asciiFamily
    }
  }
  const fontSizePt = parseCssFontSizePt(decls['font-size'])
  if (fontSizePt !== null) {
    textStylePatch.sizeHalfPoints = Math.round(fontSizePt * 2)
  }
  const colorHex = parseCssHexColor(decls['color'])
  if (colorHex) {
    textStylePatch.color = colorHex
  }

  if (Object.keys(textStylePatch).length > 0) {
    const existingIdx = next.findIndex((m) => m.type === 'docTextStyle')
    if (existingIdx >= 0) {
      const merged = { ...(next[existingIdx].attrs ?? {}), ...textStylePatch }
      next = next.map((m, idx) => (idx === existingIdx ? { type: 'docTextStyle', attrs: merged } : m))
    } else {
      next = [...next, { type: 'docTextStyle', attrs: textStylePatch }]
    }
  }
  return { marks: next, fontSizePt }
}

function extractBlockStyleAttrs(el: Element, refFontPt = 12): Record<string, unknown> {
  const decls = parseCssDeclarations(el.getAttribute('style'))
  if (Object.keys(decls).length === 0) return {}
  const attrs: Record<string, unknown> = {}

  const align = decls['text-align']?.toLowerCase()
  if (align === 'left' || align === 'center' || align === 'right' || align === 'justify') {
    attrs.align = align
  }
  const lh = decls['line-height']
  if (lh) {
    const num = Number(lh.replace(/%$/, ''))
    const mult = lh.endsWith('%') ? num / 100 : num
    if (Number.isFinite(mult) && mult >= 0.5 && mult <= 5) {
      attrs.lineSpacing = mult
    }
  }
  const indentFirst = parseCssLengthToTwips(decls['text-indent'], refFontPt)
  if (indentFirst !== null) attrs.indentFirstLine = indentFirst
  const indentLeft = parseCssLengthToTwips(decls['margin-left'] ?? decls['padding-left'], refFontPt)
  if (indentLeft !== null && indentLeft >= 0) attrs.indentLeft = indentLeft
  const indentRight = parseCssLengthToTwips(decls['margin-right'] ?? decls['padding-right'], refFontPt)
  if (indentRight !== null && indentRight >= 0) attrs.indentRight = indentRight
  const spaceBefore = parseCssLengthToTwips(decls['margin-top'], refFontPt)
  if (spaceBefore !== null && spaceBefore >= 0) attrs.spaceBefore = spaceBefore
  const spaceAfter = parseCssLengthToTwips(decls['margin-bottom'], refFontPt)
  if (spaceAfter !== null && spaceAfter >= 0) attrs.spaceAfter = spaceAfter
  const bg = parseCssHexColor(decls['background-color'] ?? decls['background'])
  if (bg) attrs.shadingFill = bg

  return attrs
}

function parseInline(element: Node, marks: PmMark[]): PmNode[] {
  const nodes: PmNode[] = []
  element.childNodes.forEach((child) => {
    if (child.nodeType === Node.TEXT_NODE) {
      const text = (child.textContent ?? '').replace(/\s+/g, ' ')
      if (text)
        nodes.push({ type: 'text', text, ...(marks.length > 0 ? { marks: [...marks] } : {}) })
      return
    }
    if (child.nodeType !== Node.ELEMENT_NODE) return
    const el = child as Element
    const tag = el.tagName.toLowerCase()
    if (tag === 'br') {
      nodes.push({ type: 'hardBreak' })
      return
    }

    if (el.hasAttribute('data-tab')) {
      nodes.push({ type: 'text', text: '\t', ...(marks.length > 0 ? { marks: [...marks] } : {}) })
      nodes.push(...parseInline(el, marks))
      return
    }
    if (tag === 'a') {
      const href = el.getAttribute('href') ?? ''
      const styledLink = mergeStyleMarks(el, marks)
      nodes.push(
        ...parseInline(el, [...styledLink.marks, { type: 'link', attrs: { href, rId: null } }]),
      )
      return
    }
    if (tag === 'img') {
      const ref = IMAGE_REF_RE.exec(el.getAttribute('src') ?? '')
      if (ref)
        nodes.push({
          type: IMAGE_REF_NODE,
          attrs: { block: Number(ref[1]), index: Number(ref[2]) },
        })

      return
    }
    if (tag === 'formula') {
      const latex = (el.textContent ?? '').trim()
      if (!latex) return
      try {
        nodes.push(inlineEquationNodeJson(latex))
      } catch (e) {
        const reason = e instanceof Error ? e.message : String(e)
        throw new Error(`Cannot parse the LaTeX in <formula> (${reason}): ${latex}`, { cause: e })
      }
      return
    }
    const markType = INLINE_MARK_TAGS[tag]
    const styled = mergeStyleMarks(el, marks)
    if (markType) {
      const next = styled.marks.some((m) => m.type === markType)
        ? styled.marks
        : [...styled.marks, { type: markType }]
      nodes.push(...parseInline(el, next))
      return
    }

    nodes.push(...parseInline(el, styled.marks))
  })
  return nodes
}

function blockNode(type: string, attrs: Record<string, unknown>, content: PmNode[]): PmNode {
  const node: PmNode = {
    type,
    attrs: { docxIndex: null, styleId: null, aiChanged: true, ...attrs },
  }
  if (content.length > 0) node.content = content
  return node
}

function parseList(
  el: Element,
  kind: 'bullet' | 'ordered',
  ilvl: number,
  numIds: NumIds,
  out: PmNode[],
): void {
  el.childNodes.forEach((child) => {
    if (child.nodeType !== Node.ELEMENT_NODE) return
    const item = child as Element
    const tag = item.tagName.toLowerCase()
    if (tag === 'ul' || tag === 'ol') {
      parseList(item, tag === 'ol' ? 'ordered' : 'bullet', ilvl + 1, numIds, out)
      return
    }
    if (tag !== 'li') return

    const nested: Element[] = []
    item.querySelectorAll(':scope > ul, :scope > ol').forEach((n) => {
      nested.push(n)
      n.remove()
    })
    const { marks: itemMarks, fontSizePt } = mergeStyleMarks(item, [])
    const styleAttrs = extractBlockStyleAttrs(item, fontSizePt ?? 12)
    out.push(
      blockNode(
        'docListItem',
        { kind, numId: numIds[kind], ilvl: Math.min(ilvl, 4), ...styleAttrs },
        parseInline(item, itemMarks),
      ),
    )
    for (const n of nested) {
      parseList(n, n.tagName.toLowerCase() === 'ol' ? 'ordered' : 'bullet', ilvl + 1, numIds, out)
    }
  })
}

function cellParas(cell: Element): string[] {
  const paras: string[] = []
  let current = ''
  const push = () => {
    paras.push(current.replace(/\s+/g, ' ').trim())
    current = ''
  }
  const walk = (node: Node) => {
    node.childNodes.forEach((child) => {
      if (child.nodeType === Node.TEXT_NODE) {
        current += child.textContent ?? ''
        return
      }
      if (child.nodeType !== Node.ELEMENT_NODE) return
      const el = child as Element
      const tag = el.tagName.toLowerCase()
      if (tag === 'br') push()
      else if (tag === 'p' || tag === 'div') {
        if (current.trim()) push()
        walk(el)
        push()
      } else walk(el)
    })
  }
  walk(cell)
  if (current.trim()) push()
  const out = paras.filter((p, i) => p !== '' || (i > 0 && i < paras.length - 1))
  return out.length > 0 ? out : ['']
}

function parseTable(el: Element): PmNode | null {
  const trs = Array.from(el.querySelectorAll('tr'))
  if (trs.length === 0) return null
  const rawRows = trs.map((tr) => Array.from(tr.children).filter((c) => /^t[hd]$/i.test(c.tagName)))
  if (rawRows.every((r) => r.length === 0)) return null
  const headerRow = rawRows[0].some((c) => c.tagName.toLowerCase() === 'th')

  // 跟踪跨行合并在后续各行占用的网格列，确保 colspan/rowspan 双向无损往返
  const activeVertical = new Map<
    number,
    { remaining: number; colSpan: number; style?: Partial<TableCell> }
  >()
  const parsedRows: Array<{ cells: TableCell[]; colEnd: number; style?: Partial<TableCell> }> = []
  let maxCols = 0

  for (let r = 0; r < rawRows.length; r++) {
    const style = headerRow && r === 0 ? { bold: true, fill: TABLE_HEADER_FILL } : undefined
    const row: TableCell[] = []
    let col = 0

    const flushCovered = () => {
      while (activeVertical.has(col)) {
        const span = activeVertical.get(col)!
        row.push({
          ...wordTableCell([''], span.style),
          ...(span.colSpan > 1 ? { colSpan: span.colSpan } : {}),
          vMerge: 'continue',
        })
        if (span.remaining <= 1) activeVertical.delete(col)
        else span.remaining--
        col += span.colSpan
      }
    }

    for (const cellEl of rawRows[r]!) {
      flushCovered()
      const rawColSpan = Number.parseInt(cellEl.getAttribute('colspan') ?? '1', 10)
      const colSpan = Number.isFinite(rawColSpan) && rawColSpan > 1 ? rawColSpan : 1
      const rawRowSpan = Number.parseInt(cellEl.getAttribute('rowspan') ?? '1', 10)
      const boundedRowSpan = Math.min(
        Number.isFinite(rawRowSpan) && rawRowSpan > 1 ? rawRowSpan : 1,
        rawRows.length - r,
      )
      // 防止显式 colspan 撞入右侧已被 rowspan 占用的列
      let effectiveColSpan = colSpan
      for (let step = 1; step < colSpan; step++) {
        if (activeVertical.has(col + step)) {
          effectiveColSpan = step
          break
        }
      }
      row.push(
        wordTableCell(cellParas(cellEl), {
          ...(style ?? {}),
          ...(effectiveColSpan > 1 ? { colSpan: effectiveColSpan } : {}),
          ...(boundedRowSpan > 1 ? { vMerge: 'restart' } : {}),
        }),
      )
      if (boundedRowSpan > 1) {
        activeVertical.set(col, {
          remaining: boundedRowSpan - 1,
          colSpan: effectiveColSpan,
          style,
        })
      }
      col += effectiveColSpan
    }

    flushCovered()
    maxCols = Math.max(maxCols, col)
    parsedRows.push({ cells: row, colEnd: col, style })
  }

  if (maxCols === 0) return null
  const rows: TableCell[][] = parsedRows.map(({ cells, colEnd, style }) => {
    const out = [...cells]
    for (let c = colEnd; c < maxCols; c++) {
      out.push(wordTableCell([''], style))
    }
    return out
  })
  return tableModelToPmNode(wordTableModel(rows, maxCols))
}

function parseCodeBlock(el: Element): PmNode | null {
  const text = (el.textContent ?? '').replace(/^\n/, '').replace(/\s+$/, '')
  if (!text) return null

  const mark: PmMark = { type: 'docTextStyle', attrs: { fontAscii: CODE_BLOCK_PRESET.font } }
  const content: PmNode[] = []
  text.split('\n').forEach((line, i) => {
    if (i > 0) content.push({ type: 'hardBreak' })
    if (line !== '') content.push({ type: 'text', text: line, marks: [mark] })
  })
  return blockNode(
    'docParagraph',
    { shadingFill: CODE_BLOCK_PRESET.shadingFill, borders: CODE_BLOCK_PRESET.borders },
    content,
  )
}

function parseBlockquote(el: Element): PmNode | null {
  const mark: PmMark = { type: 'docTextStyle', attrs: { color: QUOTE_BLOCK_PRESET.color } }
  const inline = parseInline(el, [mark])
  if (inline.length === 0) return null
  return blockNode(
    'docParagraph',
    { indentLeft: QUOTE_BLOCK_PRESET.indentLeft, borders: QUOTE_BLOCK_PRESET.borders },
    inline,
  )
}

const IMAGE_REF_NODE = '__imageRef'

function inlineImagesOf(block: ProseMirrorNode): ProseMirrorNode[] {
  const out: ProseMirrorNode[] = []
  block.descendants((n) => {
    if (
      n.type.name === 'docInlineImage' &&
      !n.attrs.rule &&
      !n.marks.some((m) => m.type.name === 'del' || m.type.name === REDACT_MARK)
    )
      out.push(n)
    return true
  })
  return out
}

export function resolveImageRefs(
  editor: Editor,
  nodes: PmNode[],
): { nodes: PmNode[]; kept: Array<{ block: number; index: number }>; unresolved: number } {
  const kept: Array<{ block: number; index: number }> = []
  let unresolved = 0
  const doc = editor.state.doc
  const visit = (list: PmNode[]): PmNode[] =>
    list.flatMap((n) => {
      if (n.type === IMAGE_REF_NODE) {
        const block = Number(n.attrs?.block)
        const index = Number(n.attrs?.index)
        const picture =
          block >= 0 && block < doc.childCount ? inlineImagesOf(doc.child(block))[index] : undefined
        if (!picture) {
          unresolved++
          return []
        }
        kept.push({ block, index })
        return [picture.toJSON() as PmNode]
      }
      return n.content ? [{ ...n, content: visit(n.content) }] : [n]
    })
  return { nodes: visit(nodes), kept, unresolved }
}

export function countInlineImages(editor: Editor, start: number, end: number): number {
  let n = 0
  for (let i = start; i <= end && i < editor.state.doc.childCount; i++) {
    const block = editor.state.doc.child(i)
    if (!isTrackedDeleted(block)) n += inlineImagesOf(block).length
  }
  return n
}

export function parseHtmlFragment(raw: string, numIds: NumIds): PmNode[] {
  let text = raw.trim()
  const fence = /```(?:html)?\s*([\s\S]*?)```/.exec(text)
  if (fence) text = fence[1].trim()
  if (!text) return []

  if (!/<[a-z][\s\S]*>/i.test(text)) {
    return text
      .split(/\n{2,}/)
      .map((para) =>
        blockNode('docParagraph', {}, [{ type: 'text', text: para.replace(/\s+/g, ' ').trim() }]),
      )
      .filter((n) => n.content?.[0]?.text)
  }

  const parsed = new DOMParser().parseFromString(text, 'text/html')
  const out: PmNode[] = []
  const pushFormula = (el: Element) => {
    const latex = (el.textContent ?? '').trim()
    if (!latex) return
    try {
      out.push(equationBlockJson(latex))
    } catch (e) {
      const reason = e instanceof Error ? e.message : String(e)
      throw new Error(`Cannot parse the LaTeX in <formula> (${reason}): ${latex}`, { cause: e })
    }
  }
  parsed.body.childNodes.forEach((child) => {
    if (child.nodeType === Node.TEXT_NODE) {
      const t = (child.textContent ?? '').trim()
      if (t) out.push(blockNode('docParagraph', {}, [{ type: 'text', text: t }]))
      return
    }
    if (child.nodeType !== Node.ELEMENT_NODE) return
    const el = child as Element
    const tag = el.tagName.toLowerCase()
    const headingMatch = /^h([1-6])$/.exec(tag)
    if (headingMatch) {
      const { marks: blockMarks, fontSizePt } = mergeStyleMarks(el, [])
      const styleAttrs = extractBlockStyleAttrs(el, fontSizePt ?? 16)
      out.push(
        blockNode(
          'docHeading',
          { level: Number(headingMatch[1]), ...styleAttrs },
          parseInline(el, blockMarks),
        ),
      )
    } else if (tag === 'ul' || tag === 'ol') {
      parseList(el, tag === 'ol' ? 'ordered' : 'bullet', 0, numIds, out)
    } else if (tag === 'table') {
      const node = parseTable(el)
      if (node) out.push(node)
    } else if (tag === 'pre') {
      const node = parseCodeBlock(el)
      if (node) out.push(node)
    } else if (tag === 'blockquote') {
      const node = parseBlockquote(el)
      if (node) out.push(node)
    } else if (tag === 'formula') {
      pushFormula(el)
    } else if (tag === 'p' || tag === 'div') {
      const { marks: blockMarks, fontSizePt } = mergeStyleMarks(el, [])
      const styleAttrs = extractBlockStyleAttrs(el, fontSizePt ?? 12)
      const inline = parseInline(el, blockMarks)
      if (inline.length > 0) out.push(blockNode('docParagraph', styleAttrs, inline))
    } else {

      const t = (el.textContent ?? '').trim()
      if (t) out.push(blockNode('docParagraph', {}, [{ type: 'text', text: t }]))
    }
  })
  return out
}

const BLOCK_TAG = /<\/?(h[1-6]|p|div|ul|ol|li|table|thead|tbody|tr|th|td|pre|blockquote)\b/gi

export function parseInlineFragment(raw: string): PmNode[] {
  let text = raw.trim()
  const fence = /```(?:html)?\s*([\s\S]*?)```/.exec(text)
  if (fence) text = fence[1].trim()
  const single = /^<p(?:\s[^>]*)?>([\s\S]*)<\/p>$/i.exec(text)
  if (single) text = single[1]
  if (BLOCK_TAG.test(text)) {
    BLOCK_TAG.lastIndex = 0
    throw new Error(
      'replace_selection takes inline content for the selected span only; block tags (p/h*/ul/table…) mean a rewrite of whole blocks — use replace_blocks',
    )
  }
  const parsed = new DOMParser().parseFromString(`<p>${text}</p>`, 'text/html')
  const p = parsed.body.firstElementChild
  return p ? parseInline(p, []) : []
}

export interface AiTrack {
  author: string
}

function revisionDate(): string {
  return new Date().toISOString().replace(/\.\d{3}Z$/, 'Z')
}

const TRACKABLE_TYPES = new Set(['docParagraph', 'docHeading', 'docListItem'])

export function inheritBlockFormatting(
  editor: Editor,
  startIndex: number,
  endIndex: number,
  nodes: PmNode[],
  anchors: boolean,
): PmNode[] {
  const doc = editor.state.doc
  const templates: Array<{ node: ProseMirrorNode; at: number }> = []
  const tables: Array<{ node: ProseMirrorNode; at: number }> = []
  for (let i = startIndex; i <= Math.min(endIndex, doc.childCount - 1); i++) {
    const node = doc.child(i)
    if (isTrackedDeleted(node)) continue
    if (TRACKABLE_TYPES.has(node.type.name)) templates.push({ node, at: i })
    else if (node.type.name === 'docTable') tables.push({ node, at: i })
  }
  if (templates.length === 0 && tables.length === 0) return nodes
  let cursor = 0
  let tableCursor = 0

  let lastAnchored = -1
  const used = new Set<number>()
  return nodes.map((next) => {
    if (next.type === 'docTable') {
      const table = tables[tableCursor]
      if (!table) return next
      tableCursor++
      const anchor = anchors && table.at > lastAnchored
      if (anchor) lastAnchored = table.at
      return inheritTableFormatting(table.node, next, { anchor })
    }
    if (!TRACKABLE_TYPES.has(next.type)) return next
    let j = templates.findIndex((t, k) => k >= cursor && sameBlockRole(t.node, next))
    if (j !== -1) cursor = j + 1
    else {
      for (let k = Math.min(cursor, templates.length) - 1; k >= 0; k--) {
        if (sameBlockRole(templates[k].node, next)) {
          j = k
          break
        }
      }
    }
    if (j === -1) return next
    const first = !used.has(j)
    used.add(j)

    const anchor = anchors && templates[j].at > lastAnchored
    if (anchor) lastAnchored = templates[j].at
    return inheritFrom(templates[j].node, next, { anchor, first })
  })
}

export function replaceBlockRange(
  editor: Editor,
  startIndex: number,
  endIndex: number,
  parsed: PmNode[],
  track?: AiTrack,
): boolean {
  if (parsed.length === 0) return false

  const nodes = inheritBlockFormatting(editor, startIndex, endIndex, parsed, !track)
  const { from, to } = blockRangePositions(editor, startIndex, endIndex)
  const pmNodes = nodes.map((n) => editor.schema.nodeFromJSON(n))

  let oldTrackable = true
  editor.state.doc.nodesBetween(from, to, (node, _pos, parent) => {
    if (parent === editor.state.doc && !TRACKABLE_TYPES.has(node.type.name)) oldTrackable = false
    return false
  })
  const newTrackable = nodes.every((n) => TRACKABLE_TYPES.has(n.type))
  if (track && oldTrackable && newTrackable) {
    const { ins, del } = editor.schema.marks
    const date = revisionDate()

    const tracked = nodes.map((n) =>
      editor.schema.nodeFromJSON({ ...n, attrs: { ...n.attrs, aiChanged: false } }),
    )
    const inserted = tracked.reduce((size, n) => size + n.nodeSize, 0)
    const tr = editor.state.tr
    tr.setMeta(TRACK_IGNORE, true)
    if (editor.state.doc.textBetween(from, to, '\n').trim() === '') {

      tr.replaceWith(from, to, tracked)
      tr.addMark(from, from + inserted, ins.create({ author: track.author, date }))
    } else {
      tr.insert(to, tracked)
      tr.addMark(to, to + inserted, ins.create({ author: track.author, date }))
      tr.addMark(from, to, del.create({ author: track.author, date }))
    }
    editor.view.dispatch(tr)
    return true
  }
  if (track) {
    const date = revisionDate()
    const oldNodes: ProseMirrorNode[] = []
    editor.state.doc.nodesBetween(from, to, (node, _pos, parent) => {
      if (parent === editor.state.doc) {
        oldNodes.push(
          node.type.create(
            {
              ...node.attrs,
              aiChanged: false,
              blockRevision: { kind: 'del', author: track.author, date },
            },
            node.content,
            node.marks,
          ),
        )
      }
      return false
    })
    const inserted = pmNodes.map((node) =>
      node.type.create(
        {
          ...node.attrs,
          aiChanged: false,
          blockRevision: { kind: 'ins', author: track.author, date },
        },
        node.content,
        node.marks,
      ),
    )
    const tr = editor.state.tr.replaceWith(from, to, [...oldNodes, ...inserted])
    tr.setMeta(TRACK_IGNORE, true)
    editor.view.dispatch(tr)
    return true
  }
  editor.view.dispatch(
    editor.state.tr.replaceWith(from, to, pmNodes).setMeta(TRACK_AUTHOR, aiRevisionAuthor()),
  )
  return true
}

export function replaceInlineRange(
  editor: Editor,
  from: number,
  to: number,
  nodes: ProseMirrorNode[],
  track?: AiTrack,
): void {
  const tr = editor.state.tr
  const blockPos = tr.doc.resolve(from).before(1)
  const inserted = nodes.reduce((size, n) => size + n.nodeSize, 0)
  if (track) {
    const date = revisionDate()
    const { ins, del } = editor.schema.marks
    tr.insert(to, nodes)
    if (inserted > 0) tr.addMark(to, to + inserted, ins.create({ author: track.author, date }))
    tr.addMark(from, to, del.create({ author: track.author, date }))
    tr.setSelection(TextSelection.create(tr.doc, to, to + inserted))
    tr.setMeta(TRACK_IGNORE, true)
  } else {
    tr.replaceWith(from, to, nodes)
    tr.setSelection(TextSelection.create(tr.doc, from, from + inserted))
    const block = tr.doc.nodeAt(blockPos)
    if (block) tr.setNodeMarkup(blockPos, undefined, { ...block.attrs, aiChanged: true })
    tr.setMeta(TRACK_AUTHOR, aiRevisionAuthor())
  }
  editor.view.dispatch(tr)
}

export function insertBlocksAfter(
  editor: Editor,
  index: number,
  nodes: PmNode[],
  track?: AiTrack,
): boolean {
  if (nodes.length === 0) return false
  const { to } = blockRangePositions(editor, index, index)
  const pmNodes = nodes.map((n) =>
    editor.schema.nodeFromJSON(track ? { ...n, attrs: { ...n.attrs, aiChanged: false } } : n),
  )
  const tr = editor.state.tr.insert(to, pmNodes)
  if (track) {
    const date = revisionDate()
    let offset = to
    for (const node of pmNodes) {
      if (TRACKABLE_TYPES.has(node.type.name)) {
        tr.addMark(
          offset,
          offset + node.nodeSize,
          editor.schema.marks.ins.create({ author: track.author, date }),
        )
      } else {
        tr.setNodeMarkup(offset, undefined, {
          ...node.attrs,
          blockRevision: { kind: 'ins', author: track.author, date },
        })
      }
      offset += node.nodeSize
    }
    tr.setMeta(TRACK_IGNORE, true)
  } else tr.setMeta(TRACK_AUTHOR, aiRevisionAuthor())
  editor.view.dispatch(tr)
  return true
}
