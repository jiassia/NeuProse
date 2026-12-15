import type { Editor } from '@tiptap/core'
import type { Mark, Node as ProseMirrorNode } from '@tiptap/pm/model'
import type { ChartDisplay, CommentInfo, NewChart, NoteInfo } from '@neuprose/docx-engine'
import type { ToolDisplay } from '@neuprose/agent-core'
import type { AgentToolCall, AgentToolDef, CreateDocumentType } from '../../shared/ipc'
import { t } from '../i18n/locale'
import { MIND_MAP_LIMITS, MIND_MAP_TOOL, parseMindMapTree } from '@neuprose/agent-core/mind-map'
import { executeOps, opNames, type Op } from './ops'
import { clipExcerpt, repliesOf, resolveCommentAnchor } from './comment-ops'
import { redactTextBetween } from './redact-view'
import { insertPictureAtSelection } from '../editor/insert-picture'
import { hasCommentRange } from '../editor/comments'
import {
  PAGE_SETUP_TOOL,
  SECTION_BREAK_TOOL,
  SECTION_BREAK_TYPES,
  resolvePageSetup,
  sectionIndexOfBlock,
  pageSetupContextLines,
  sectionLine,
  type AiPageSetupAccess,
  type ResolvedPageSetup,
  type SectionBreakType,
} from './page-setup'
import {
  INSERT_PICTURE_TOOL,
  INSERT_TEXT_BOX_TOOL,
  SET_WATERMARK_TOOL,
  insertPosition,
  pictureNode,
  resolveFloat,
  resolvePictureWatermark,
  resolveWatermark,
  textBoxNode,
  type AiWatermarkAccess,
  type FloatSpec,
} from './floating-ops'
import {
  DEFINE_STYLE_TOOL,
  LIST_STYLES_TOOL,
  describeStyles,
  resolveStyleDefinition,
  type AiStyleAccess,
} from './style-ops'
import {
  applyRevisionSelection,
  describePending,
  listRevisionEntries,
  selectRevisions,
  validateSelector,
  type StoryRevisionAccess,
} from './revision-ops'
import {
  buildNotesContext,
  editNoteText,
  insertNoteRef,
  noteInsertPos,
  removeNoteRefs,
  type AiNotesAccess,
  type NoteKind,
} from './note-ops'
import {
  DraftLanding,
  type AiDocWriter,
  type DocWriteResult,
  type WritePosition,
} from './doc-writer'
import {
  blockRangePositions,
  buildCommentsContext,
  buildDocumentContext,
  buildRevisionsContext,
  insertBlocksAfter,
  isBlankDocument,
  isTrackedDeleted,
  liveText,
  parseHtmlFragment,
  resolveImageRefs,
  countInlineImages,
  parseInlineFragment,
  replaceBlockRange,
  replaceInlineRange,
  serializeRangeToHtml,
  type AiHfState,
  type AiTrack,
  type NumIds,
  type SelectionScope,
} from './protocol'
import {
  asianCharCount,
  countWords,
  leafTextForWordCount,
  nonAsianWordCount,
} from '../word-count'

const READ_MAX_CHARS = 24_000

export const AGENT_TOOLS: AgentToolDef[] = [
  {
    name: 'get_document_context',
    description:
      'Get the latest state of the current document: block list (index|type|content preview), full-text stats (word/character counts) and the current selection. Block indexes change after modifications; call this when you need up-to-date indexes.',
    inputSchema: { type: 'object', properties: {}, required: [] },
  },
  {
    name: 'read_blocks',
    description:
      'Read the full content of a block range (restricted HTML). Previews in the block list are truncated; you must read the full original text with this tool before rewriting. ' +
      'Long ranges are paged: a truncated result says which offset to continue from; concatenate the slices in order to get the full HTML.',
    inputSchema: {
      type: 'object',
      properties: {
        startBlockIndex: { type: 'integer', description: 'start block index (0-based, inclusive)' },
        endBlockIndex: { type: 'integer', description: 'end block index (inclusive)' },
        offset: {
          type: 'integer',
          description:
            'character offset to continue a truncated read (default 0); use the offset given in the previous truncation notice',
        },
      },
      required: ['startBlockIndex', 'endBlockIndex'],
    },
  },
  {
    name: 'insert_content',
    description:
      'Insert new content at a given position (restricted HTML, may contain multiple blocks) with optional inline CSS formatting on h1-h6/p/span (text-align, font-family, font-size in pt/px, color #RRGGBB, font-weight, font-style, text-indent e.g. 2em, line-height, margin-top/margin-bottom/margin-left/margin-right, background-color) so writing and formatting complete in ONE atomic call. Returns the exact inserted block index range.',
    inputSchema: {
      type: 'object',
      properties: {
        afterBlockIndex: {
          type: 'integer',
          description:
            'insert after this block index; -1 = start of document; omitted = after the block containing the cursor',
        },
        html: {
          type: 'string',
          description:
            'HTML fragment with optional inline style attributes for one-step formatted insertion; <span data-tab></span> is a tab character',
        },
      },
      required: ['html'],
    },
  },
  {
    name: 'write_document',
    description:
      '[For long new content: a whole document, a chapter, a full report, article or translation] Hands the writing to the system writer, which streams restricted HTML straight into the document while the user watches; you never write the text yourself. Give a concrete plan (title, section outline with the key points of each, tone, target length) and put every fact, figure, name and quote the text must use into context — the writer sees only the plan and context, not the conversation. Omit afterBlockIndex on a blank document; on a document with content, pass afterBlockIndex to insert after that block, or replaceDocument=true when the user asked to rewrite everything. Short additions (a paragraph or two) use insert_content instead.',
    inputSchema: {
      type: 'object',
      properties: {
        plan: {
          type: 'string',
          description: 'title, section outline with key points per section, tone, target length',
        },
        title: { type: 'string', description: 'document/chapter title, when there is one' },
        context: {
          type: 'string',
          description:
            'reference material: facts, figures, quotes, sources gathered from the conversation, attachments and web_search',
        },
        afterBlockIndex: {
          type: 'integer',
          description:
            'insert after this block index (-1 = document start); omitted = whole document',
        },
        replaceDocument: {
          type: 'boolean',
          description:
            'true replaces all existing content (only when the user asked for a rewrite)',
        },
      },
      required: ['plan'],
    },
  },
  {
    name: 'replace_blocks',
    description:
      "Replace a block range with new content (restricted HTML). For rewriting/translating/condensing/expanding existing content; the new block count may differ from the old. New blocks inherit the replaced blocks' paragraph and text formatting (font, size, color, indent, spacing, alignment) automatically, and a rewritten <table> keeps the old table's column widths, borders, shading and cell formatting (unchanged cells keep their content); never try to restore formatting afterwards.",
    inputSchema: {
      type: 'object',
      properties: {
        startBlockIndex: { type: 'integer', description: 'start block index (0-based, inclusive)' },
        endBlockIndex: { type: 'integer', description: 'end block index (inclusive)' },
        html: {
          type: 'string',
          description:
            'replacement restricted HTML fragment; <span data-tab></span> is a tab character',
        },
      },
      required: ['startBlockIndex', 'endBlockIndex', 'html'],
    },
  },
  {
    name: 'replace_selection',
    description:
      "Replace exactly the user's selected text (the <sel>…</sel> span in the context) with new inline content, leaving the rest of the block untouched. For rewording/translating/correcting a selected phrase or sentence inside a paragraph. The new text inherits the selection's formatting unless the fragment styles it. Requires a range selection inside one paragraph/heading/list item; for whole blocks or several blocks use replace_blocks.",
    inputSchema: {
      type: 'object',
      properties: {
        html: {
          type: 'string',
          description:
            'replacement inline content: plain text or restricted inline HTML (strong em u s a br formula)',
        },
      },
      required: ['html'],
    },
  },
  {
    name: 'apply_ops',
    description:
      `Run a list of formatting/structure ops as one atomic transaction: ${opNames().join(', ')}. ` +
      'Each op is a flat { op, target?, ...fields } object (present = set, null = clear, absent = untouched). ' +
      'Target: { scope?: "document"|"selection", blockIndexes?: number[], nodeType?: "docHeading"|"docParagraph"|"docListItem"|"table"|"image", headingLevel?: 1-6, containsText?: string } (never use nodeId). ' +
      'Common ops: setFont { target, fontFamily?, fontSize? (pt), bold?, italic?, underline?, color?: "#RRGGBB" }; ' +
      'setParagraphFormat { target, align?: "left"|"center"|"right"|"justify", lineSpacing? (multiple), indentFirstLine? (twips, 1pt=20twips, 2 CJK chars≈fontSize*40), indentLeft?, indentRight?, spaceBefore? (twips), spaceAfter? (twips) }; ' +
      'applyStyle { target, styleId }. Any invalid op rejects the whole batch with its exact usage line.',
    inputSchema: {
      type: 'object',
      properties: {
        ops: {
          type: 'array',
          description:
            'ops executed in order, e.g. [{"op":"setFont","target":{"scope":"document"},"fontFamily":"楷体","fontSize":14},{"op":"setParagraphFormat","target":{"nodeType":"docParagraph"},"indentFirstLine":560,"lineSpacing":1.75,"align":"justify"}]',
          items: { type: 'object' },
        },
        dryRun: {
          type: 'boolean',
          description: 'validate and return the plan without changing the document',
        },
      },
      required: ['ops'],
    },
  },
  {
    name: 'docs_set_font',
    description:
      'Set character formatting (font family, size in pt, bold, italic, underline, strike, color, highlight) on the targeted blocks, or only on the selected characters when the target is the selection. Present fields are set, null clears, absent fields are untouched.',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      properties: {
        target: {
          type: 'object',
          description:
            'Blocks to change: { scope?: "selection"|"document", nodeType?: "docHeading"|"docParagraph"|"docListItem"|"table", headingLevel?, containsText?, blockIndexes?: number[] }. Defaults to the current selection.',
        },
        fontFamily: { type: ['string', 'null'], maxLength: 128 },
        fontSize: { type: ['number', 'null'], minimum: 1, maximum: 409 },
        bold: { type: 'boolean' },
        italic: { type: 'boolean' },
        underline: { type: 'boolean' },
        strike: { type: 'boolean' },
        color: { type: ['string', 'null'], pattern: '^#[0-9A-Fa-f]{6}$' },
        highlight: { type: ['string', 'null'] },
      },
      required: [],
    },
  },
  {
    name: 'docs_set_paragraph',
    description:
      'Set paragraph formatting on the targeted blocks: alignment, line spacing (multiple), space before/after in pt, first-line indent in characters (negative = hanging), and page break before.',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      properties: {
        target: {
          type: 'object',
          description:
            'Blocks to change: { scope?: "selection"|"document", nodeType?: "docHeading"|"docParagraph"|"docListItem"|"table", headingLevel?, containsText?, blockIndexes?: number[] }. Defaults to the current selection.',
        },
        align: { type: ['string', 'null'], enum: ['left', 'center', 'right', 'justify', null] },
        lineSpacing: { type: ['number', 'null'], minimum: 0.5, maximum: 5 },
        spaceBeforePt: { type: ['number', 'null'], minimum: 0, maximum: 200 },
        spaceAfterPt: { type: ['number', 'null'], minimum: 0, maximum: 200 },
        firstLineIndentChars: { type: ['number', 'null'], minimum: -10, maximum: 10 },
        fontSizePt: {
          type: 'number',
          minimum: 1,
          maximum: 72,
          description: 'Body font size used to convert characters to an indent (default 12).',
        },
        pageBreakBefore: { type: 'boolean' },
      },
      required: [],
    },
  },
  {
    name: 'docs_set_heading',
    description: 'Turn the targeted paragraphs into headings of the given level (1-6), or back into body text with level 0.',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      properties: {
        target: {
          type: 'object',
          description:
            'Blocks to change: { scope?: "selection"|"document", nodeType?: "docHeading"|"docParagraph"|"docListItem"|"table", headingLevel?, containsText?, blockIndexes?: number[] }. Defaults to the current selection.',
        },
        level: { type: 'integer', minimum: 0, maximum: 6 },
      },
      required: ['level'],
    },
  },
  {
    name: 'docs_set_list',
    description: 'Turn the targeted paragraphs into a bulleted or numbered list, or back into body paragraphs with kind "none".',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      properties: {
        target: {
          type: 'object',
          description:
            'Blocks to change: { scope?: "selection"|"document", nodeType?: "docHeading"|"docParagraph"|"docListItem"|"table", headingLevel?, containsText?, blockIndexes?: number[] }. Defaults to the current selection.',
        },
        kind: { type: 'string', enum: ['bullet', 'number', 'none'] },
      },
      required: ['kind'],
    },
  },
  {
    name: 'docs_insert_table',
    description:
      'Insert a table of plain-text cells. rows is a list of rows, each a list of cell strings; with headerRow the first row becomes the header. Inserted after afterBlockIndex (-1 = document start), or after the block with the cursor when omitted.',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      properties: {
        rows: {
          type: 'array',
          minItems: 1,
          maxItems: 200,
          items: { type: 'array', minItems: 1, maxItems: 30, items: { type: 'string', maxLength: 4000 } },
        },
        headerRow: { type: 'boolean', description: 'Use the first row as the header (default true).' },
        afterBlockIndex: { type: 'integer', minimum: -1 },
      },
      required: ['rows'],
    },
  },
  {
    name: 'docs_delete_blocks',
    description: 'Delete the targeted blocks (paragraphs, headings, list items, tables). A target is required; the selection is used when scope is "selection".',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      properties: { target: {
          type: 'object',
          description:
            'Blocks to change: { scope?: "selection"|"document", nodeType?: "docHeading"|"docParagraph"|"docListItem"|"table", headingLevel?, containsText?, blockIndexes?: number[] }. Defaults to the current selection.',
        } },
      required: ['target'],
    },
  },
  {
    name: 'docs_word_count',
    description:
      'Compute exact document statistics excluding pending tracked deletions: total words, Asian characters, non-Asian words, characters (with/without spaces), paragraphs, headings, tables, and total blocks.',
    inputSchema: { type: 'object', additionalProperties: false, properties: {}, required: [] },
  },
  {
    name: 'docs_read_header_footer',
    description:
      'Read the complete untruncated header and footer text across all document sections (or one specified section), including default, first-page, and even-page variants.',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      properties: {
        section: {
          type: 'integer',
          minimum: 0,
          description: 'Optional 0-based section index; omit to read every section.',
        },
      },
      required: [],
    },
  },
  {
    name: 'docs_get_pagination',
    description:
      'Inspect document pagination: estimated or measured total page count, section paper size and margins, and approximate page numbers for block ranges.',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      properties: {
        startIndex: {
          type: 'integer',
          minimum: 0,
          description: 'Optional 0-based starting block index.',
        },
        endIndex: {
          type: 'integer',
          minimum: 0,
          description: 'Optional 0-based ending block index (inclusive).',
        },
      },
      required: [],
    },
  },
  {
    name: 'docs_insert_toc',
    description:
      'Insert a native Word Table of Contents (TOC) field from current document headings (levels 1-6). Fails if the document has no headings.',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      properties: {
        afterBlockIndex: {
          type: 'integer',
          minimum: -1,
          description: 'Block index to insert after (-1 = start of document, default -1).',
        },
      },
      required: [],
    },
  },
  {
    name: 'docs_batch_replace',
    description:
      'Atomically perform multiple plain-text find-and-replace pairs across the document or target blocks while preserving run formatting and tracked-changes semantics.',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      properties: {
        replacements: {
          type: 'array',
          minItems: 1,
          maxItems: 50,
          items: {
            type: 'object',
            additionalProperties: false,
            required: ['find', 'replace'],
            properties: {
              find: { type: 'string', minLength: 1 },
              replace: { type: 'string' },
              matchCase: { type: 'boolean' },
            },
          },
        },
        target: {
          type: 'object',
          description: 'Optional ops.ts target filter (e.g. blockIndexes, scope:"selection", nodeType).',
        },
      },
      required: ['replacements'],
    },
  },
  {
    name: 'read_revisions',
    description:
      'List every pending tracked revision (insertions, deletions, formatting/move/table changes) with its id, type, author, date, block index, the affected text and, for formatting changes, what changed. Ids are positional (r1 = first in document order) and renumber after every edit, so read again before accept_changes / reject_changes.',
    inputSchema: { type: 'object', properties: {}, required: [] },
  },
  {
    name: 'accept_changes',
    description:
      'Accept pending tracked changes: insertions become plain text, deleted text disappears, new formatting stays. Select with all: true, ids from read_revisions, or any combination of author / type / blockIndex / blockRange / before. Only when the user asks to accept changes.',
    inputSchema: {
      type: 'object',
      properties: {
        all: { type: 'boolean', description: 'true = every pending change' },
        ids: {
          type: 'array',
          items: { type: 'string' },
          description:
            'revision ids from read_revisions (r1, r2, …); positional, so re-read after any edit',
        },
        author: { type: 'string', description: 'only changes by this author (case-insensitive)' },
        type: {
          type: 'string',
          enum: ['insertion', 'deletion', 'formatting', 'move'],
          description: 'only changes of this type',
        },
        blockIndex: { type: 'integer', description: 'only changes inside this block' },
        blockRange: {
          type: 'array',
          items: { type: 'integer' },
          minItems: 2,
          maxItems: 2,
          description: '[from, to] block indexes, inclusive',
        },
        before: { type: 'string', description: 'ISO date; only changes recorded before it' },
      },
      required: [],
    },
  },
  {
    name: 'reject_changes',
    description:
      'Reject pending tracked changes: inserted text disappears, deleted text is restored, formatting goes back to what it was. Same selector as accept_changes. Only when the user asks to reject changes.',
    inputSchema: {
      type: 'object',
      properties: {
        all: { type: 'boolean', description: 'true = every pending change' },
        ids: {
          type: 'array',
          items: { type: 'string' },
          description:
            'revision ids from read_revisions (r1, r2, …); positional, so re-read after any edit',
        },
        author: { type: 'string', description: 'only changes by this author (case-insensitive)' },
        type: {
          type: 'string',
          enum: ['insertion', 'deletion', 'formatting', 'move'],
          description: 'only changes of this type',
        },
        blockIndex: { type: 'integer', description: 'only changes inside this block' },
        blockRange: {
          type: 'array',
          items: { type: 'integer' },
          minItems: 2,
          maxItems: 2,
          description: '[from, to] block indexes, inclusive',
        },
        before: { type: 'string', description: 'ISO date; only changes recorded before it' },
      },
      required: [],
    },
  },
  {
    name: 'read_comments',
    description:
      'List all comment threads (including resolved ones) with ids, authors, anchored block indexes and anchor text. Unresolved threads already ride along in the message context; use this for the full picture.',
    inputSchema: { type: 'object', properties: {}, required: [] },
  },
  {
    name: 'reply_comment',
    description:
      'Add a reply to a comment thread: after completing a requested change (summarize what changed), or to answer/ask back when the comment is a question or is ambiguous.',
    inputSchema: {
      type: 'object',
      properties: {
        parentId: { type: 'string', description: 'id of the comment thread to reply to' },
        text: { type: 'string', description: 'reply text' },
      },
      required: ['parentId', 'text'],
    },
  },
  {
    name: 'resolve_comment',
    description:
      'Mark a comment thread as resolved. Only after the requested change was applied (reply first), or when the user explicitly asked to resolve.',
    inputSchema: {
      type: 'object',
      properties: {
        id: { type: 'string', description: 'id of the comment thread to resolve' },
      },
      required: ['id'],
    },
  },
  {
    name: 'insert_footnote',
    description:
      'Add a footnote: a superscript reference mark goes into the block (right after afterText, else at its end) and the note text prints at the bottom of that page. Use for sources, asides and clarifications the user asks to footnote.',
    inputSchema: {
      type: 'object',
      properties: {
        blockIndex: { type: 'integer', description: 'block that gets the reference mark' },
        afterText: {
          type: 'string',
          description: 'exact text in that block the mark follows; omitted = end of the block',
        },
        text: { type: 'string', description: 'the note text (\\n separates paragraphs)' },
      },
      required: ['blockIndex', 'text'],
    },
  },
  {
    name: 'insert_endnote',
    description:
      'Add an endnote (same as insert_footnote, but the text collects at the end of the document). Use when the document already uses endnotes or the user asks for them.',
    inputSchema: {
      type: 'object',
      properties: {
        blockIndex: { type: 'integer', description: 'block that gets the reference mark' },
        afterText: {
          type: 'string',
          description: 'exact text in that block the mark follows; omitted = end of the block',
        },
        text: { type: 'string', description: 'the note text (\\n separates paragraphs)' },
      },
      required: ['blockIndex', 'text'],
    },
  },
  {
    name: 'delete_note',
    description:
      'Remove a footnote or endnote together with its reference mark; ids from read_notes.',
    inputSchema: {
      type: 'object',
      properties: {
        kind: { type: 'string', enum: ['footnote', 'endnote'] },
        id: { type: 'string', description: 'note id from read_notes' },
      },
      required: ['kind', 'id'],
    },
  },
  {
    name: 'edit_note',
    description:
      'Change the text of an existing footnote or endnote in place (findReplace inside the note): the note keeps its id, reference mark and formatting. Use for a typo or a citation fix instead of delete_note + insert_footnote.',
    inputSchema: {
      type: 'object',
      properties: {
        kind: {
          type: 'string',
          enum: ['footnote', 'endnote'],
          description: 'omit when the id is unambiguous across footnotes and endnotes',
        },
        id: { type: 'string', description: 'note id from read_notes' },
        find: { type: 'string', description: 'exact text inside the note to replace' },
        replace: { type: 'string', description: 'replacement text ("" deletes the match)' },
        matchCase: { type: 'boolean', description: 'defaults to true' },
      },
      required: ['id', 'find', 'replace'],
    },
  },
  {
    name: 'read_notes',
    description:
      'List every footnote and endnote with its id, number, the block holding its reference mark and its text.',
    inputSchema: { type: 'object', properties: {}, required: [] },
  },
  {
    name: 'add_comment',
    description:
      'Start a new comment thread on a block or on an exact text span inside it, without changing the document: review notes, questions, suggestions the user should decide on.',
    inputSchema: {
      type: 'object',
      properties: {
        blockIndex: { type: 'integer', description: 'block to annotate' },
        text: {
          type: 'string',
          description:
            'exact text inside the block to anchor the comment to; omitted = the whole block',
        },
        occurrence: {
          type: 'integer',
          description: 'which match to anchor when text occurs more than once (1 = first)',
        },
        comment: { type: 'string', description: 'comment body; \\n starts a new paragraph' },
        author: { type: 'string', description: 'author name; default: the AI author' },
        initials: { type: 'string', description: 'author initials shown in the margin' },
      },
      required: ['blockIndex', 'comment'],
    },
  },
  {
    name: 'delete_comment',
    description:
      'Delete a comment. A thread root with replies is refused unless withReplies is true; a reply id deletes just that reply.',
    inputSchema: {
      type: 'object',
      properties: {
        id: { type: 'string', description: 'id of the comment to delete' },
        withReplies: {
          type: 'boolean',
          description: 'also delete the replies of a thread root (default false)',
        },
      },
      required: ['id'],
    },
  },
  {
    name: 'web_search',
    description:
      'Search the web for textual information (references/data/facts). Use when you need up-to-date information or are unsure about a fact. Returns titles/links/snippets.',
    inputSchema: {
      type: 'object',
      properties: {
        query: { type: 'string', description: 'search keywords' },
        maxResults: { type: 'integer', description: 'maximum number of results, default 6' },
      },
      required: ['query'],
    },
  },
  {
    name: 'image_search',
    description:
      'Search for images. Returns a list of image imageUrl entries; after picking one, insert it into the document with insert_image.',
    inputSchema: {
      type: 'object',
      properties: {
        query: { type: 'string', description: 'image search keywords (English works better)' },
        maxResults: { type: 'integer', description: 'maximum number of results, default 8' },
      },
      required: ['query'],
    },
  },
  {
    name: 'analyze_media',
    description:
      'Look at a picture in the document or analyze images given by URL or local file path; returns the analysis as text. An image block carries no text of its own. Pass blockIndex for an image block listed by get_document_context, and/or mediaUrls.',
    inputSchema: {
      type: 'object',
      properties: {
        blockIndex: {
          type: 'integer',
          description:
            'block index of an image block of the document, as listed by get_document_context',
        },
        mediaUrls: {
          type: 'array',
          items: { type: 'string' },
          description:
            'image URLs or local file paths; optional when blockIndex is given',
        },
        requirements: {
          type: 'string',
          description:
            'analysis requirements (English): what to extract, or the question to answer about the media',
        },
      },
      required: ['requirements'],
    },
  },
  {
    name: 'insert_image',
    description:
      'Download a direct image link (an imageUrl from image_search) and insert it into the document (at the cursor / end of document).',
    inputSchema: {
      type: 'object',
      properties: {
        url: { type: 'string', description: 'direct image link' },
        maxWidthPx: { type: 'integer', description: 'maximum width (px), default 480' },
      },
      required: ['url'],
    },
  },
  {
    name: 'generate_image',
    description:
      'Generate an illustration with AI from a text prompt and insert it into the document (at the cursor / end of document). For illustration/diagram-style art that image_search cannot find, or when the user asks to generate/draw a picture.',
    inputSchema: {
      type: 'object',
      properties: {
        prompt: {
          type: 'string',
          description: 'detailed English description of the image to generate',
        },
        aspectRatio: {
          type: 'string',
          description: 'e.g. "1:1", "16:9", "4:3"; omit for the default',
        },
        maxWidthPx: { type: 'integer', description: 'maximum width (px), default 480' },
      },
      required: ['prompt'],
    },
  },
  {
    name: 'insert_chart',
    description:
      'Insert a chart (saved as a native Word chart). Data must be real: from the document content or web_search results — do not make up numbers.',
    inputSchema: {
      type: 'object',
      properties: {
        kind: { type: 'string', enum: ['bar', 'line', 'pie'], description: 'chart type' },
        title: { type: 'string', description: 'chart title' },
        categories: {
          type: 'array',
          items: { type: 'string' },
          description: 'category (x axis / sector) labels',
        },
        series: {
          type: 'array',
          description:
            'data series; values has the same length as categories, use null for missing data. Pie charts use only the first series',
          items: {
            type: 'object',
            properties: {
              name: { type: 'string' },
              values: { type: 'array', items: { type: ['number', 'null'] } },
            },
            required: ['values'],
          },
        },
        afterBlockIndex: {
          type: 'integer',
          description:
            'insert after this block index; -1 = start of document; omitted = after the block containing the cursor',
        },
      },
      required: ['kind', 'categories', 'series'],
    },
  },
  {
    name: 'edit_chart',
    description:
      'Edit the data of an existing chart in the document (title/category labels/series names/values). Chart blocks in the block list can be edited; ' +
      'the category count and the number of values per series must match the original chart (data points cannot be added or removed).',
    inputSchema: {
      type: 'object',
      properties: {
        blockIndex: { type: 'integer', description: 'block index of the chart' },
        title: { type: 'string', description: 'new title (omit to keep)' },
        categories: {
          type: 'array',
          items: { type: ['string', 'null'] },
          description:
            'new category labels, same length as the original; pass null for positions to keep',
        },
        series: {
          type: 'array',
          description: 'series to change',
          items: {
            type: 'object',
            properties: {
              index: { type: 'integer', description: 'series index (0-based)' },
              name: { type: 'string', description: 'new series name (omit to keep)' },
              values: {
                type: 'array',
                items: { type: ['number', 'null'] },
                description:
                  'new values, same length as the original series; pass null for positions to keep',
              },
            },
            required: ['index'],
          },
        },
      },
      required: ['blockIndex'],
    },
  },
  {
    name: 'set_header_footer',
    description:
      'Set the page header or footer text (the current contents are listed in the message context). Plain text; \\n separates lines; the tokens {PAGE} and {NUMPAGES} become live page-number fields; an empty string clears the text. ' +
      'Per-line alignment/styling of the existing header/footer is preserved; images in it are untouched. view "first"/"even" writes the different-first-page / even-page variant (enabling that setting if needed).',
    inputSchema: {
      type: 'object',
      properties: {
        kind: { type: 'string', enum: ['header', 'footer'] },
        text: {
          type: 'string',
          description: 'new text; \\n between lines; may contain {PAGE} / {NUMPAGES}; "" clears',
        },
        view: {
          type: 'string',
          enum: ['default', 'first', 'even'],
          description: 'which variant to write (default when omitted)',
        },
      },
      required: ['kind', 'text'],
    },
  },
  PAGE_SETUP_TOOL,
  SECTION_BREAK_TOOL,
  DEFINE_STYLE_TOOL,
  LIST_STYLES_TOOL,
  SET_WATERMARK_TOOL,
  INSERT_TEXT_BOX_TOOL,
  INSERT_PICTURE_TOOL,
  {
    name: 'create_document',
    description:
      'Create a NEW standalone file in the default save folder and open it in a new tab; the current document is not modified. Use when the user asks to put content into a new/separate document instead of this one. ' +
      "type 'docx' (default) and 'pdf' take the same restricted HTML as insert_content in content; type 'md' takes Markdown source; type 'html' takes a complete standalone HTML page (opens in the HTML editor). Images and charts are not supported in the new file's initial content.",
    inputSchema: {
      type: 'object',
      properties: {
        type: {
          type: 'string',
          enum: ['docx', 'pdf', 'md', 'html'],
          description: "target file type (default 'docx')",
        },
        title: { type: 'string', description: 'document title, used as the file name' },
        content: {
          type: 'string',
          description:
            'full document content: restricted HTML for docx/pdf, Markdown for md, a complete HTML page for html',
        },
      },
      required: ['title', 'content'],
    },
  },
  MIND_MAP_TOOL,
]

// 单节完整页眉页脚视图（不截断）
export interface AiHfSectionState extends AiHfState {
  section: number
  linkedFromPrevious?: {
    headerDefault?: boolean | null
    footerDefault?: boolean | null
    headerFirst?: boolean | null
    footerFirst?: boolean | null
    headerEven?: boolean | null
    footerEven?: boolean | null
  }
}

export interface AiHeaderFooterAccess {
  read(): AiHfState

  // 读取全部节的完整页眉页脚文本
  readAll?(): AiHfSectionState[]

  // 提交前预校验是否可写入页眉页脚（如只读保护检查）
  canSet?(kind: 'header' | 'footer', view: 'default' | 'first' | 'even', text: string): string | null

  set(kind: 'header' | 'footer', view: 'default' | 'first' | 'even', text: string): string | null
}

// 块区间对应页码摘要
export interface AiPaginationBlockPage {
  blockIndex: number
  type: string
  startPage: number
  endPage: number
  displayStartPage?: number
  displayEndPage?: number
}

// 分页信息结构
export interface AiPaginationInfo {
  totalPages: number
  estimated: boolean
  sections: Array<{
    section: number
    startBlock: number
    endBlock: number
    paper: string
    orientation: 'portrait' | 'landscape'
    pageWidthTwips: number
    pageHeightTwips: number
    marginsTwips: {
      top: number
      right: number
      bottom: number
      left: number
      header?: number
      footer?: number
    }
  }>
  blocks: AiPaginationBlockPage[]
}

export interface AiPaginationAccess {
  inspect(range?: { startIndex?: number; endIndex?: number }): AiPaginationInfo
}

export interface AiDocExtras {
  styles?: AiStyleAccess
  watermark?: AiWatermarkAccess

  revisionsLocked?: boolean

  storyRevisions?: StoryRevisionAccess

  // 分页布局访问器（用于 docs_get_pagination）
  pagination?: AiPaginationAccess

  // 可选：当前权威文档修订版本读取器
  revision?: () => string
}

export interface AiCommentsAccess {
  list(): CommentInfo[]

  reply(parentId: string, text: string): boolean

  // 提交前预校验批注是否可解决（无副作用）
  canResolve?(id: string): boolean

  resolve(id: string): boolean

  add?(range: { from: number; to: number }, text: string, meta: CommentAuthorMeta): string | null

  remove?(id: string): boolean
}

export interface CommentAuthorMeta {
  author?: string
  initials?: string
}

export interface FrozenSelection {
  scope: SelectionScope
  doc: ProseMirrorNode
}

export interface ToolExecution {

  output: string
  isError?: boolean

  mutated: boolean

  summary: string

  display?: ToolDisplay

  // 可选结构化数据字段（供只读工作区工具返回丰富元数据）
  data?: Record<string, unknown>
}

const fail = (summary: string, output: string): ToolExecution => ({
  output,
  isError: true,
  mutated: false,
  summary,
})

const clipText = (text: string, max: number): string =>
  text.length > max ? `${text.slice(0, max)}…` : text

function toolEchoError(html: string): string | null {
  if (/<\/?tool_response>/i.test(html)) {
    return 'html contains a literal <tool_response> tag — that is tool-protocol output, not document content; retry with the actual restricted-HTML fragment'
  }

  if (/"index"\s*:\s*\d+\s*,\s*"type"\s*:\s*"/.test(html)) {
    return 'html contains a raw JSON block dump, not an HTML fragment; retry with restricted HTML (e.g. <p>…</p>)'
  }

  let candidate = html.trim()
  const fence = /^```[a-z]*\s*([\s\S]*?)```\s*$/i.exec(candidate)
  if (fence) candidate = fence[1].trim()
  if (!/^[[{]/.test(candidate)) return null
  try {
    JSON.parse(candidate)
    return 'html is raw JSON, not an HTML fragment; retry with restricted HTML (e.g. <p>…</p>)'
  } catch {
    return null
  }
}

function contextMarkerError(html: string): string | null {
  return /<\/?sel\s*>/i.test(html)
    ? 'html contains <sel>: that marker only delimits the selection in the context and is not document content; retry without it'
    : null
}

function selectionRange(
  editor: Editor,
  scope?: SelectionScope | null,
): { from: number; to: number } | null {
  if (scope) {
    if (!scope.isRange) return null
    if (scope.from !== undefined && scope.to !== undefined && scope.from < scope.to)
      return { from: scope.from, to: scope.to }
  }
  const { from, to, empty } = editor.state.selection
  return empty ? null : { from, to }
}

const FRAGMENT_MARK_TYPES = new Set(['bold', 'italic', 'underline', 'strike', 'link'])
const REVISION_MARK_TYPES = new Set(['ins', 'del'])

const docBaseline = new WeakMap<Editor, ProseMirrorNode>()

export function markDocSeen(editor: Editor): void {
  docBaseline.set(editor, editor.state.doc)
}

export function carryDocSeen(editor: Editor, before: ProseMirrorNode): void {
  if (docBaseline.get(editor) === before) docBaseline.set(editor, editor.state.doc)
}

function editedExternally(editor: Editor): boolean {
  const seen = docBaseline.get(editor)
  return seen !== undefined && seen !== editor.state.doc
}

const INDEX_WRITE_SUMMARIES: Record<string, () => string> = {
  insert_content: () => t('aiSumInsertContent'),
  write_document: () => t('aiSumWriteDocument'),
  replace_blocks: () => t('aiSumReplaceContent'),
  replace_selection: () => t('aiSumReplaceSelection'),
  apply_ops: () => t('aiSumApplyCommands'),
  insert_chart: () => t('aiSumInsertChart'),
  edit_chart: () => t('aiSumEditChart'),
  insert_section_break: () => t('aiSumInsertSectionBreak'),
  accept_changes: () => t('aiSumAcceptChanges'),
  reject_changes: () => t('aiSumRejectChanges'),
  insert_text_box: () => t('aiSumInsertTextBox'),
  insert_picture: () => t('aiSumInsertPicture'),
  insert_footnote: () => t('aiSumInsertFootnote'),
  insert_endnote: () => t('aiSumInsertEndnote'),
  add_comment: () => t('aiSumAddComment'),
}

function staleSummaryOf(call: AgentToolCall): (() => string) | undefined {
  if (call.name === 'set_page_setup') {
    const { blockIndex } = call.input
    return blockIndex === undefined || blockIndex === null
      ? undefined
      : () => t('aiSumSetPageSetup')
  }
  return INDEX_WRITE_SUMMARIES[call.name]
}

const STALE_DOC_ERROR =
  'The document was edited by the user since it was last read; block indexes may be stale. ' +
  'Call get_document_context (or read_blocks) to get the current state, then retry.'

// 格式化当前文档选区或光标所属块范围摘要，供越界错误诊断使用
function currentSelectionSummary(editor: Editor): string {
  const count = editor.state.doc.childCount
  if (count === 0) return 'none (empty document)'
  const { from, to, $from, $to } = editor.state.selection
  const start = $from.depth > 0 ? Math.min($from.index(0), count - 1) : 0
  const end = $to.depth > 0 ? Math.min($to.index(0), count - 1) : start
  const blockSpan = start === end ? `block ${start}` : `blocks ${start}-${end}`
  return from === to ? `${blockSpan} (caret pos ${from})` : `${blockSpan} (pos ${from}-${to})`
}

function rangeError(editor: Editor, revision?: string): string {
  const count = editor.state.doc.childCount
  const valid = count > 0 ? `0..${count - 1}` : 'none'
  const rev = revision ? `, revision ${revision}` : ''
  return `block index invalid or out of range (the document has ${count} blocks; valid: ${valid}, selection: ${currentSelectionSummary(editor)}${rev}); call get_document_context for fresh indexes`
}

function imageBlockSource(
  editor: Editor,
  index: unknown,
): { src: string; label: string | undefined } | null {
  if (!Number.isInteger(index)) return null
  const i = Number(index)
  const doc = editor.state.doc
  if (i < 0 || i >= doc.childCount) return null
  const node = doc.child(i)
  if (node.type.name !== 'docProtected' || node.attrs.blockType !== 'image' || node.attrs.redact || node.marks.some((mark) => mark.type.name === 'redaction')) return null
  const src = typeof node.attrs.imageDataUrl === 'string' ? node.attrs.imageDataUrl : ''
  if (!src) return null
  return { src, label: typeof node.attrs.label === 'string' ? node.attrs.label : undefined }
}

function validRange(
  editor: Editor,
  start: unknown,
  end: unknown,
): { start: number; end: number } | null {
  const count = editor.state.doc.childCount
  if (!Number.isInteger(start) || !Number.isInteger(end)) return null
  const s = Number(start)
  const e = Number(end)

  if (s < 0 || e < s || e >= count) return null
  return { start: s, end: e }
}

function imageSizeOf(dataUrl: string): Promise<{ width: number; height: number }> {
  return new Promise((resolve, reject) => {
    const img = new Image()
    img.onload = () => resolve({ width: img.naturalWidth || 1, height: img.naturalHeight || 1 })
    img.onerror = () => reject(new Error('image load failed'))
    img.src = dataUrl
  })
}

async function executeAsyncTool(
  editor: Editor,
  call: AgentToolCall,
  signal?: AbortSignal,
): Promise<ToolExecution> {
  switch (call.name) {
    case 'web_search': {
      const query = String(call.input.query ?? '').trim()
      if (!query) return fail(t('aiSumWebSearch'), 'query must not be empty')
      const r = await window.desktop.webSearch(query, Number(call.input.maxResults) || 6)

      if (r.method === 'error') {
        return fail(
          t('aiSumWebSearch'),
          `web search failed (service error, not an empty result — you may retry): ${r.error ?? 'unknown error'}`,
        )
      }
      const lines: string[] = []
      if (r.answer) lines.push(`Direct answer: ${r.answer}\n`)
      r.results.forEach((it, i) =>
        lines.push(`${i + 1}. ${it.title}\n   ${it.url}\n   ${it.snippet}`),
      )
      return {
        output: lines.join('\n') || '(no results)',
        mutated: false,
        summary: t('aiSumWebSearchDone', { query, count: r.results.length }),
      }
    }
    case 'image_search': {
      const query = String(call.input.query ?? '').trim()
      if (!query) return fail(t('aiSumImageSearch'), 'query must not be empty')
      const r = await window.desktop.imageSearch(query, Number(call.input.maxResults) || 8)

      if (r.method === 'error') {
        return fail(
          t('aiSumImageSearch'),
          `image search failed (service error, not an empty result — you may retry): ${r.error ?? 'unknown error'}`,
        )
      }
      const lines = r.images.map(
        (im, i) =>
          `${i + 1}. ${im.title || '(untitled)'} [${im.width ?? '?'}x${im.height ?? '?'}]\n   ${im.imageUrl}`,
      )
      return {
        output: lines.join('\n') || '(no images)',
        mutated: false,
        summary: t('aiSumImageSearchDone', { query, count: r.images.length }),
      }
    }
    case 'analyze_media': {
      const requirements = String(call.input.requirements ?? '').trim()
      if (!requirements) return fail(t('aiSumAnalyzeMedia'), 'requirements must not be empty')
      const urls: string[] = Array.isArray(call.input.mediaUrls)
        ? (call.input.mediaUrls as unknown[]).map(String).filter(Boolean)
        : []
      if (call.input.blockIndex !== undefined) {
        const image = imageBlockSource(editor, call.input.blockIndex)
        if (!image) {
          return fail(
            t('aiSumAnalyzeMedia'),
            `block ${String(call.input.blockIndex)} is not an image block of the document; call get_document_context for the current block list`,
          )
        }
        urls.unshift(image.src)
      }
      if (!urls.length) {
        return fail(
          t('aiSumAnalyzeMedia'),
          'give blockIndex (an image block of the document) or mediaUrls (URLs / local file paths)',
        )
      }
      const r = await window.desktop.analyzeMedia({ mediaUrls: urls, requirements })
      if (!r.text) return fail(t('aiSumAnalyzeMedia'), r.error ?? 'media analysis failed')

      const MAX_ANALYSIS_CHARS = 6000
      const text =
        r.text.length > MAX_ANALYSIS_CHARS
          ? `${r.text.slice(0, MAX_ANALYSIS_CHARS)}\n…(truncated)`
          : r.text
      return { output: text, mutated: false, summary: t('aiSumAnalyzeMediaDone') }
    }
    case 'insert_picture':
      return insertPicture(editor, call, signal)
    case 'insert_image': {
      const url = String(call.input.url ?? '')
      if (!/^https?:\/\//.test(url)) return fail(t('aiSumInsertImage'), 'invalid url')
      return insertImageFromUrl(editor, url, Number(call.input.maxWidthPx) || 480, signal, {
        failLabel: t('aiSumInsertImage'),
        doneLabel: t('aiSumInsertWebImage'),
        blockLabel: 'Image (web)',
      })
    }
    case 'generate_image': {
      const prompt = String(call.input.prompt ?? '').trim()
      if (!prompt) return fail(t('aiSumGenerateImage'), 'prompt must not be empty')
      const aspectRatio = String(call.input.aspectRatio ?? '').trim()
      const generated = await window.desktop.aiGenerateImage({
        prompt,
        ...(aspectRatio ? { aspectRatio } : {}),
      })
      if (signal?.aborted)
        return fail(t('aiSumGenerateImage'), 'stopped by the user; the image was not inserted')
      if (!generated.url) {
        return fail(t('aiSumGenerateImage'), generated.error ?? 'image generation failed')
      }
      return insertImageFromUrl(
        editor,
        generated.url,
        Number(call.input.maxWidthPx) || 480,
        signal,
        {
          failLabel: t('aiSumGenerateImage'),
          doneLabel: t('aiSumInsertedGenImage'),
          blockLabel: 'Image (AI)',
        },
      )
    }
    case 'create_document': {
      const typeRaw = call.input.type === undefined ? 'docx' : String(call.input.type)
      if (typeRaw !== 'docx' && typeRaw !== 'pdf' && typeRaw !== 'md' && typeRaw !== 'html')
        return fail(t('aiSumCreateDocument'), 'type must be one of docx/pdf/md/html')
      const type: CreateDocumentType = typeRaw
      const title = String(call.input.title ?? '').trim()
      if (!title) return fail(t('aiSumCreateDocument'), 'title must not be empty')
      const content = String(call.input.content ?? '')
      if (!content.trim()) return fail(t('aiSumCreateDocument'), 'content must not be empty')
      if (type !== 'md') {
        const echo = toolEchoError(content)
        if (echo) return fail(t('aiSumCreateDocument'), echo)
      }
      if (type === 'docx' || type === 'pdf') {

        try {
          if (parseHtmlFragment(content, { bullet: null, ordered: null }).length === 0)
            return fail(t('aiSumCreateDocument'), 'content did not parse into any content blocks')
        } catch (e) {
          return fail(t('aiSumCreateDocument'), e instanceof Error ? e.message : String(e))
        }
      }
      const r = await window.desktop.createDocument({ type, title, content })
      if (!r.ok) return fail(t('aiSumCreateDocument'), r.error ?? 'creating the document failed')
      const name = `${title}.${type}`
      return {
        output: r.path
          ? `Created the new document at ${r.path} and opened it in a new tab.`
          : `Created the new document "${name}" in a new tab; it saves itself into the default folder.`,
        mutated: false,
        summary: t('aiSumCreatedDocument', { name }),
      }
    }
    default:
      return fail(t('aiSumUnknownTool'), call.name)
  }
}

export function sniffImageMime(base64: string): 'image/png' | 'image/jpeg' | 'image/gif' | null {
  let head: string
  try {
    head = atob(base64.slice(0, 12))
  } catch {
    return null
  }
  if (head.startsWith('\x89PNG')) return 'image/png'
  if (head.startsWith('GIF8')) return 'image/gif'
  if (head.charCodeAt(0) === 0xff && head.charCodeAt(1) === 0xd8) return 'image/jpeg'
  return null
}

async function setPictureWatermark(
  call: AgentToolCall,
  signal: AbortSignal | undefined,
  extras: AiDocExtras | undefined,
): Promise<ToolExecution> {
  const summary = t('aiSumSetWatermark')
  if (!extras?.watermark) return fail(summary, 'the watermark is not available here')
  const url = String(call.input.image).trim()
  if (!/^https?:\/\/|^data:image\//.test(url))
    return fail(summary, 'image must be an http(s) or data: image URL')
  const fetched = url.startsWith('data:')
    ? { base64: url.slice(url.indexOf(',') + 1) }
    : await window.desktop.fetchImage(url)
  if (signal?.aborted) return fail(summary, 'stopped by the user; the watermark was not set')
  if (!fetched)
    return fail(
      summary,
      'download failed (the image host refused or the link expired); do not retry this URL — pick a different result from the image search or search again',
    )
  const mime = sniffImageMime(fetched.base64)
  if (!mime) return fail(summary, 'unsupported image format (only png/jpg/gif can be embedded)')
  let natural: { width: number; height: number }
  try {
    natural = await imageSizeOf(`data:${mime};base64,${fetched.base64}`)
  } catch {
    return fail(summary, 'the image could not be decoded')
  }
  const resolved = resolvePictureWatermark(call.input, {
    base64: fetched.base64,
    mime,
    widthPx: natural.width,
    heightPx: natural.height,
  })
  if ('error' in resolved) return fail(summary, resolved.error)
  const error = extras.watermark.set(resolved.spec)
  if (error) return fail(summary, error)
  return {
    output: `Picture watermark set (${natural.width}x${natural.height}px source).`,
    mutated: false,
    summary,
  }
}

export interface PreparedPictureInsert {
  node: ReturnType<typeof pictureNode> extends infer R ? (R extends { node: infer N } ? N : never) : never
  widthPx: number
  heightPx: number
  afterBlockIndex: unknown
  float: FloatSpec | undefined
  after: number
}

export async function prepareInsertPicture(
  editor: Editor,
  input: Record<string, unknown>,
  signal?: AbortSignal,
): Promise<{ ok: true; prepared: PreparedPictureInsert } | { ok: false; result: ToolExecution }> {
  const summary = t('aiSumInsertPicture')
  const url = String(input.url ?? '')
  if (!/^https?:\/\/|^data:image\//.test(url))
    return { ok: false, result: fail(summary, 'url must be an http(s) or data: image URL') }
  let float: FloatSpec | undefined
  if (input.float !== undefined) {
    const r = resolveFloat(input.float)
    if ('error' in r) return { ok: false, result: fail(summary, r.error) }
    float = r.float
  }
  const at = insertPosition(editor, input.afterBlockIndex)
  if ('error' in at) return { ok: false, result: fail(summary, at.error) }
  const fetched = url.startsWith('data:')
    ? { base64: url.slice(url.indexOf(',') + 1) }
    : await window.desktop.fetchImage(url)
  if (signal?.aborted)
    return { ok: false, result: fail(summary, 'stopped by the user; the picture was not inserted') }
  if (!fetched)
    return {
      ok: false,
      result: fail(
        summary,
        'download failed (the image host refused or the link expired); do not retry this URL — pick a different result from the image search or search again',
      ),
    }
  const mime = sniffImageMime(fetched.base64)
  if (!mime)
    return {
      ok: false,
      result: fail(summary, 'unsupported image format (only png/jpg/gif can be embedded)'),
    }
  let natural: { width: number; height: number }
  try {
    natural = await imageSizeOf(`data:${mime};base64,${fetched.base64}`)
  } catch {
    return { ok: false, result: fail(summary, 'the image could not be decoded') }
  }
  if (signal?.aborted)
    return { ok: false, result: fail(summary, 'stopped by the user; the picture was not inserted') }
  const built = pictureNode({
    base64: fetched.base64,
    mime,
    naturalWidth: natural.width,
    naturalHeight: natural.height,
    width: input.width,
    height: input.height,
    float,
    ...(typeof input.altText === 'string' ? { altText: input.altText } : {}),
  })
  if ('error' in built) return { ok: false, result: fail(summary, built.error) }
  return {
    ok: true,
    prepared: {
      node: built.node,
      widthPx: built.widthPx,
      heightPx: built.heightPx,
      afterBlockIndex: input.afterBlockIndex,
      float,
      after: at.after,
    },
  }
}

export function commitInsertPicture(editor: Editor, prepared: PreparedPictureInsert): ToolExecution {
  const summary = t('aiSumInsertPicture')
  if (editedExternally(editor)) return fail(summary, STALE_DOC_ERROR)
  const pos = insertPosition(editor, prepared.afterBlockIndex)
  if ('error' in pos) return fail(summary, pos.error)
  editor.chain().insertContentAt(pos.pos, prepared.node).run()
  markDocSeen(editor)
  return {
    output: `Inserted the ${prepared.float ? 'floating ' : ''}picture (${prepared.widthPx}x${prepared.heightPx}px) after block ${prepared.after}.`,
    mutated: true,
    summary,
  }
}

async function insertPicture(
  editor: Editor,
  call: AgentToolCall,
  signal: AbortSignal | undefined,
): Promise<ToolExecution> {
  const prep = await prepareInsertPicture(editor, call.input, signal)
  if (!prep.ok) return prep.result
  return commitInsertPicture(editor, prep.prepared)
}

async function insertImageFromUrl(
  editor: Editor,
  url: string,
  maxW: number,
  signal: AbortSignal | undefined,
  labels: { failLabel: string; doneLabel: string; blockLabel: string },
): Promise<ToolExecution> {
  const fetched = await window.desktop.fetchImage(url)

  if (signal?.aborted)
    return fail(labels.failLabel, 'stopped by the user; the image was not inserted')
  if (!fetched)
    return fail(
      labels.failLabel,
      'download failed (the image host refused or the link expired); do not retry this URL — pick a different result from the image search or search again',
    )
  const mime = sniffImageMime(fetched.base64)
  if (!mime) {
    return fail(
      labels.failLabel,
      'unsupported image format (only png/jpg/gif can be embedded) — pick a different image',
    )
  }
  const dataUrl = `data:${mime};base64,${fetched.base64}`
  try {
    const natural = await imageSizeOf(dataUrl)
    if (signal?.aborted)
      return fail(labels.failLabel, 'stopped by the user; the image was not inserted')
    const scale = Math.min(1, maxW / natural.width)
    const w = Math.round(natural.width * scale)
    const h = Math.round(natural.height * scale)

    const userEditedDuringFetch = editedExternally(editor)
    insertPictureAtSelection(editor, {
      dataUrl,
      base64: fetched.base64,
      mime,
      widthPx: w,
      heightPx: h,
      label: labels.blockLabel,
    })
    if (!userEditedDuringFetch) markDocSeen(editor)
    return {
      output: `Inserted the image (${w}×${h}px).`,
      mutated: true,
      summary: labels.doneLabel,
    }
  } catch {
    return fail(labels.failLabel, 'the image could not be decoded')
  }
}

export function executeTool(
  editor: Editor,
  call: AgentToolCall,
  numIds: NumIds,
  track?: AiTrack,
  signal?: AbortSignal,
  frozen?: FrozenSelection | null,
  comments?: AiCommentsAccess,
  hf?: AiHeaderFooterAccess,
  writer?: AiDocWriter,
  pageSetup?: AiPageSetupAccess,
  extras?: AiDocExtras,
  notes?: AiNotesAccess,
): ToolExecution | Promise<ToolExecution> {
  const scope = frozen && frozen.doc === editor.state.doc ? frozen.scope : null
  const staleSummary = staleSummaryOf(call)
  if (staleSummary && editedExternally(editor)) return fail(staleSummary(), STALE_DOC_ERROR)
  const settle = (exec: ToolExecution): ToolExecution => {
    const readsDoc = call.name === 'get_document_context' || call.name === 'read_blocks'
    if (exec.mutated || (readsDoc && !exec.isError)) markDocSeen(editor)
    return exec
  }

  if (
    call.name === 'web_search' ||
    call.name === 'image_search' ||
    call.name === 'insert_image' ||
    call.name === 'insert_picture' ||
    call.name === 'generate_image' ||
    call.name === 'analyze_media' ||
    call.name === 'create_document'
  ) {
    return executeAsyncTool(editor, call, signal)
  }
  if (call.name === 'write_document')
    return writeDocument(editor, call, numIds, track, signal, writer)
  if (call.name === 'set_watermark' && typeof call.input.image === 'string')
    return setPictureWatermark(call, signal, extras)
  return settle(
    executeSyncTool(editor, call, numIds, track, scope, comments, hf, pageSetup, extras, notes),
  )
}

async function writeDocument(
  editor: Editor,
  call: AgentToolCall,
  numIds: NumIds,
  track: AiTrack | undefined,
  signal: AbortSignal | undefined,
  writer: AiDocWriter | undefined,
): Promise<ToolExecution> {
  const summary = t('aiSumWriteDocument')
  const plan = String(call.input.plan ?? '').trim()
  if (!plan) return fail(summary, 'plan must not be empty')
  if (!writer) return fail(summary, 'document writing is not available here')
  const count = editor.state.doc.childCount
  const afterRaw = call.input.afterBlockIndex
  let position: WritePosition
  if (afterRaw !== undefined && afterRaw !== null) {
    if (!Number.isInteger(afterRaw) || Number(afterRaw) < -1 || Number(afterRaw) >= count)
      return fail(summary, rangeError(editor))
    position = { kind: 'after', index: Number(afterRaw) }
  } else if (isBlankDocument(editor) || call.input.replaceDocument === true) {
    position = { kind: 'whole' }
  } else {
    return fail(
      summary,
      'the document is not blank: pass afterBlockIndex to insert the new content after a block, or replaceDocument=true when the user asked to rewrite the whole document',
    )
  }
  const str = (v: unknown) => (v === undefined || v === null ? undefined : String(v))
  const draft = new DraftLanding(editor, numIds, position)
  let result: DocWriteResult
  let rendered: string | null
  try {
    result = await writer.write(
      {
        plan,
        title: str(call.input.title),
        context: str(call.input.context),
        instruction: '',
      },
      (html) => draft.update(html),
      signal,
    )
  } finally {
    rendered = draft.finish()
  }
  if (editor.isDestroyed) return fail(summary, 'the document was closed')
  if (!result.ok || !result.html) {
    return fail(
      t('aiSumWriteDocumentFailed'),
      `The writer produced nothing (${result.error ?? 'no output'}); the document is unchanged. Tell the user briefly and offer to try again.`,
    )
  }
  let nodes: ReturnType<typeof parseHtmlFragment>
  try {
    nodes = parseHtmlFragment(result.html, numIds)
  } catch (e) {

    if (!result.truncated || !rendered)
      return fail(t('aiSumWriteDocumentFailed'), e instanceof Error ? e.message : String(e))
    nodes = parseHtmlFragment(rendered, numIds)
  }
  nodes = resolveImageRefs(editor, nodes).nodes
  if (nodes.length === 0)
    return fail(
      t('aiSumWriteDocumentFailed'),
      'the writer output did not parse into any content blocks',
    )

  if (
    position.kind === 'whole' &&
    (isBlankDocument(editor) || call.input.replaceDocument === true)
  ) {
    replaceBlockRange(editor, 0, editor.state.doc.childCount - 1, nodes, track)
  } else {
    insertBlocksAfter(editor, draft.indexBefore(), nodes, track)
  }
  markDocSeen(editor)
  const note = result.truncated
    ? ' The stream ended early, so the content is INCOMPLETE (the user chose to keep it): the tail is missing. Say so and offer to finish the missing sections with write_document (afterBlockIndex at the end) or insert_content.'
    : ''
  return {
    output: `Content written by the system (${nodes.length} block(s), ${result.html.length} chars). Block indexes have changed; use get_document_context if needed.${note}\nReply with one or two sentences describing what was written; do not paste the content.`,
    mutated: true,
    summary: result.truncated ? t('aiSumWriteDocumentPartial') : summary,
  }
}

// 无副作用预校验写工具请求：校验参数、范围、节索引、样式与选区约束，不在 prepare 阶段修改文档或 side-store
export function prepareDocsWriteTool(
  editor: Editor,
  call: AgentToolCall,
  numIds: NumIds,
  track?: AiTrack,
  scope?: SelectionScope | null,
  comments?: AiCommentsAccess,
  hf?: AiHeaderFooterAccess,
  pageSetup?: AiPageSetupAccess,
  extras?: AiDocExtras,
  notes?: AiNotesAccess,
  revision?: string,
): ToolExecution {
  return runSyncTool(
    editor,
    call,
    numIds,
    track,
    scope,
    comments,
    hf,
    pageSetup,
    extras,
    notes,
    { dryRun: true, revision: revision ?? extras?.revision?.() },
  )
}

export function executeSyncTool(
  editor: Editor,
  call: AgentToolCall,
  numIds: NumIds,
  track?: AiTrack,
  scope?: SelectionScope | null,
  comments?: AiCommentsAccess,
  hf?: AiHeaderFooterAccess,
  pageSetup?: AiPageSetupAccess,
  extras?: AiDocExtras,
  notes?: AiNotesAccess,
): ToolExecution {
  return runSyncTool(editor, call, numIds, track, scope, comments, hf, pageSetup, extras, notes, {
    dryRun: false,
    revision: extras?.revision?.(),
  })
}

function runSyncTool(
  editor: Editor,
  call: AgentToolCall,
  numIds: NumIds,
  track: AiTrack | undefined,
  scope: SelectionScope | null | undefined,
  comments: AiCommentsAccess | undefined,
  hf: AiHeaderFooterAccess | undefined,
  pageSetup: AiPageSetupAccess | undefined,
  extras: AiDocExtras | undefined,
  notes: AiNotesAccess | undefined,
  opts: { dryRun: boolean; revision?: string },
): ToolExecution {
  const dryRunMode = opts.dryRun
  const currentRev = opts.revision
  switch (call.name) {
    case 'get_document_context': {
      const body = [
        buildDocumentContext(editor, scope ?? undefined, hf?.read()),
        ...(pageSetup ? pageSetupContextLines(pageSetup.list()) : []),
      ].join('\n')
      return {
        output: currentRev ? `Revision: ${currentRev}\n${body}` : body,
        mutated: false,
        summary: t('aiSumReadDocContext'),
        ...(currentRev ? { data: { revision: currentRev } } : {}),
      }
    }

    case 'generate_mindmap': {
      const summary = t('aiSumMindMap')
      const parsed = parseMindMapTree(call.input, editor.state.doc.childCount)
      if (!parsed.ok) return fail(summary, parsed.error)
      const focus = typeof call.input.focus === 'string' ? call.input.focus.trim() : ''
      const trimmedNote = parsed.trimmed
        ? ` (trimmed to the ${MIND_MAP_LIMITS.maxNodes}-node / depth-${MIND_MAP_LIMITS.maxDepth} limit)`
        : ''
      return {
        output:
          `Mind map rendered as an interactive card in the chat: ${parsed.nodeCount} nodes, depth ${parsed.depth}` +
          `${focus ? `, focused on "${focus.slice(0, MIND_MAP_LIMITS.maxFocusChars)}"` : ''}${trimmedNote}. ` +
          'The user can expand branches, click a node to ask about it, jump to the cited block, or export the map. ' +
          'Do not repeat the map content; reply with one short sentence.',
        mutated: false,
        summary,
        display: { kind: 'mindmap', tree: parsed.tree },
      }
    }

    case 'read_blocks': {
      const range = validRange(editor, call.input.startBlockIndex, call.input.endBlockIndex)
      if (!range) return fail(t('aiSumReadBlocks'), rangeError(editor, currentRev))
      const html = serializeRangeToHtml(editor, range.start, range.end)
      const offset = Math.max(0, Math.trunc(Number(call.input.offset)) || 0)
      if (offset > 0 && offset >= html.length) {
        return fail(
          t('aiSumReadBlocks'),
          `offset ${offset} is beyond the content (${html.length} characters in total)`,
        )
      }
      const slice = html.slice(offset, offset + READ_MAX_CHARS)
      const end = offset + slice.length
      const note =
        end < html.length
          ? `\n…(truncated: ${html.length} characters in total, call read_blocks again with offset=${end} to continue)`
          : offset > 0
            ? `\n(end of range: ${html.length} characters in total)`
            : ''
      let empty = '(range is empty)'
      if (!slice) {
        let deletedBlocks = 0
        for (let i = range.start; i <= range.end; i++) {
          if (isTrackedDeleted(editor.state.doc.child(i))) deletedBlocks++
        }
        if (deletedBlocks > 0) {
          empty = `(the ${deletedBlocks} block(s) in this range are pending tracked deletions — that text is already deleted and hidden from reads; do not delete or rewrite it again)`
        }
      }
      return {
        output: slice ? slice + note : empty,
        mutated: false,
        summary: t('aiSumReadBlocksRange', { start: range.start, end: range.end }),
      }
    }

    case 'insert_content': {
      const html = String(call.input.html ?? '')
      const echo = toolEchoError(html) ?? contextMarkerError(html)
      if (echo) return fail(t('aiSumInsertContent'), echo)
      let nodes: ReturnType<typeof parseHtmlFragment>
      try {
        nodes = parseHtmlFragment(html, numIds)
      } catch (e) {
        return fail(t('aiSumInsertContent'), e instanceof Error ? e.message : String(e))
      }
      nodes = resolveImageRefs(editor, nodes).nodes
      if (nodes.length === 0)
        return fail(t('aiSumInsertContent'), 'html did not parse into any content blocks')
      const count = editor.state.doc.childCount
      if (call.input.afterBlockIndex !== undefined) {
        const rawAfter = Number(call.input.afterBlockIndex)
        if (!Number.isInteger(rawAfter) || rawAfter < -1 || rawAfter >= count) {
          return fail(
            t('aiSumInsertContent'),
            `invalid afterBlockIndex ${String(call.input.afterBlockIndex)}; valid range is -1..${count - 1} (totalBlocks: ${count}, selection: ${currentSelectionSummary(editor)}${currentRev ? `, revision ${currentRev}` : ''})`,
          )
        }
      }
      if (isBlankDocument(editor)) {
        if (dryRunMode) {
          return {
            output: `Dry run: valid insertion of ${nodes.length} block(s) into blank document.`,
            mutated: false,
            summary: t('aiSumInsertedBlocks', { count: nodes.length }),
          }
        }
        replaceBlockRange(editor, 0, count - 1, nodes, track)
        const endIdx = nodes.length - 1
        return {
          output: `Inserted ${nodes.length} block(s) at blockIndexes [0..${endIdx}] (total blocks: ${editor.state.doc.childCount}).`,
          mutated: true,
          summary: t('aiSumInsertedBlocks', { count: nodes.length }),
        }
      }
      const cursorScope = call.input.afterBlockIndex === undefined
      const after = cursorScope
        ? getCursorBlockIndex(editor, scope)
        : Number(call.input.afterBlockIndex)
      if (!Number.isInteger(after) || after < -1 || after >= count) {
        return fail(
          t('aiSumInsertContent'),
          `invalid afterBlockIndex ${String(after)}; valid range is -1..${count - 1}`,
        )
      }
      if (dryRunMode) {
        return {
          output: `Dry run: valid insertion of ${nodes.length} block(s) after block ${after}.`,
          mutated: false,
          summary: t('aiSumInsertedBlocks', { count: nodes.length }),
        }
      }

      insertBlocksAfter(editor, after, nodes, track)
      const startIdx = after + 1
      const endIdx = startIdx + nodes.length - 1
      return {
        output: `Inserted ${nodes.length} block(s) at blockIndexes [${startIdx}..${endIdx}] after block ${after} (total blocks: ${editor.state.doc.childCount}).`,
        mutated: true,
        summary: t('aiSumInsertedBlocks', { count: nodes.length }),
      }
    }

    case 'replace_blocks': {
      const range = validRange(editor, call.input.startBlockIndex, call.input.endBlockIndex)
      if (!range) return fail(t('aiSumReplaceContent'), rangeError(editor, currentRev))
      const html = String(call.input.html ?? '')
      const echo = toolEchoError(html) ?? contextMarkerError(html)
      if (echo) return fail(t('aiSumReplaceContent'), echo)
      let nodes: ReturnType<typeof parseHtmlFragment>
      try {
        nodes = parseHtmlFragment(html, numIds)
      } catch (e) {
        return fail(t('aiSumReplaceContent'), e instanceof Error ? e.message : String(e))
      }
      const resolved = resolveImageRefs(editor, nodes)
      nodes = resolved.nodes
      if (nodes.length === 0)
        return fail(t('aiSumReplaceContent'), 'html did not parse into any content blocks')
      const had = countInlineImages(editor, range.start, range.end)
      const keptInRange = new Set(
        resolved.kept
          .filter((k) => k.block >= range.start && k.block <= range.end)
          .map((k) => `${k.block}.${k.index}`),
      ).size
      const lost = had - keptInRange
      if (dryRunMode) {
        return {
          output: `Dry run: valid replacement of blocks ${range.start}-${range.end} with ${nodes.length} block(s).`,
          mutated: false,
          summary: t('aiSumReplaceContent'),
        }
      }
      replaceBlockRange(editor, range.start, range.end, nodes, track)
      const pictureNote =
        lost > 0
          ? ` ${lost} picture(s) that were in the replaced range are not in the new content and have been deleted${track ? ' (as a tracked change the user can reject)' : ' (the user can undo this)'}; tell the user if that was not intended. To keep pictures, include their <img src="doc:B.I"> tags from read_blocks in the new HTML.`
          : ''
      return {
        output: `Replaced blocks ${range.start}-${range.end} with ${nodes.length} block(s); the new blocks kept the replaced blocks' formatting.${pictureNote} Block indexes have changed; use get_document_context if needed.`,
        mutated: true,
        summary: t('aiSumReplacedBlocks', { start: range.start, end: range.end }),
      }
    }

    case 'replace_selection': {
      const html = String(call.input.html ?? '')
      const echo = toolEchoError(html) ?? contextMarkerError(html)
      if (echo) return fail(t('aiSumReplaceSelection'), echo)
      const range = selectionRange(editor, scope)
      if (!range) {
        return fail(
          t('aiSumReplaceSelection'),
          'nothing is selected: replace_selection needs a range selection (the <sel>…</sel> span in the context); to rewrite whole blocks use replace_blocks',
        )
      }
      const doc = editor.state.doc
      const $from = doc.resolve(range.from)
      const $to = doc.resolve(range.to)
      if ($from.depth !== 1 || !$from.sameParent($to) || !$from.parent.isTextblock) {
        return fail(
          t('aiSumReplaceSelection'),
          'the selection spans several blocks or sits in protected content (table, image, field); replace_selection only edits text inside one paragraph/heading/list item — use replace_blocks for that range',
        )
      }
      let inline: ReturnType<typeof parseInlineFragment>
      try {
        inline = parseInlineFragment(html)
      } catch (e) {
        return fail(t('aiSumReplaceSelection'), e instanceof Error ? e.message : String(e))
      }
      inline = resolveImageRefs(editor, inline).nodes
      if (inline.length === 0) {
        return fail(t('aiSumReplaceSelection'), 'html did not parse into any text')
      }
      const schema = editor.schema

      const fragmentStyled = inline.some((n) => n.type === 'text' && (n.marks ?? []).length > 0)
      const anchor = $from.parent.childAfter($from.parentOffset).node
      const inherited = (anchor?.marks ?? []).filter(
        (m) =>
          !REVISION_MARK_TYPES.has(m.type.name) &&
          !(fragmentStyled && FRAGMENT_MARK_TYPES.has(m.type.name)),
      )
      const nodes = inline.map((n) => {
        if (n.type !== 'text') return schema.nodeFromJSON(n)
        let marks: readonly Mark[] = inherited
        for (const m of n.marks ?? []) marks = schema.markFromJSON(m).addToSet(marks)
        return schema.text(n.text ?? '', marks)
      })
      const blockIndex = $from.index(0)

      const oldText = redactTextBetween(editor.getJSON(), range.from, range.to, ' ')
      if (dryRunMode) {
        return {
          output: `Dry run: valid inline replacement in block ${blockIndex}.`,
          mutated: false,
          summary: t('aiSumReplaceSelection'),
        }
      }
      replaceInlineRange(editor, range.from, range.to, nodes, track)
      const newText = nodes.map((n) => n.textContent).join('')
      return {
        output: `Replaced the selected text in block ${blockIndex}: "${clipText(oldText, 200)}" → "${clipText(newText, 200)}". The rest of the block is unchanged; the new text is now selected.`,
        mutated: true,
        summary: t('aiSumReplaceSelection'),
        data: {
          replacementChanged: oldText !== newText,
          ...(nodes.every(node => node.isText && node.marks.some(mark => mark.attrs.fontAscii === 'Times New Roman'))
            ? { replacementFont: 'Times New Roman' } : {}),
          liveEditNotice: t('aiSelectionUpdated'),
        },
      }
    }

    case 'insert_chart': {
      const kind = String(call.input.kind ?? '') as NewChart['kind']
      if (!['bar', 'line', 'pie'].includes(kind))
        return fail(t('aiSumInsertChart'), 'kind must be one of bar/line/pie')
      const categories = Array.isArray(call.input.categories)
        ? (call.input.categories as unknown[]).map((c) => String(c ?? ''))
        : []
      const seriesIn = Array.isArray(call.input.series)
        ? (call.input.series as ReadonlyArray<{ name?: unknown; values?: unknown } | null>)
        : []
      if (!categories.length || !seriesIn.length)
        return fail(t('aiSumInsertChart'), 'categories and series must not be empty')
      const series = seriesIn.map((s, i) => {
        const values: unknown[] = Array.isArray(s?.values) ? s.values : []
        return {
          name: String(s?.name ?? `Series ${i + 1}`),
          values: categories.map((_, j) => {
            const v = values[j] ?? null
            const n = Number(v)
            return v != null && Number.isFinite(n) ? n : null
          }),
        }
      })
      const title = String(call.input.title ?? '').trim() || 'Chart title'
      const spec: NewChart = { kind, title, categories, series }
      const display: ChartDisplay = { partPath: '', kind, title, categories, series }
      const count = editor.state.doc.childCount
      if (call.input.afterBlockIndex !== undefined) {
        const rawAfter = Number(call.input.afterBlockIndex)
        if (!Number.isInteger(rawAfter) || rawAfter < -1 || rawAfter >= count) {
          return fail(
            t('aiSumInsertChart'),
            `invalid afterBlockIndex ${String(call.input.afterBlockIndex)}; valid range is -1..${count - 1} (totalBlocks: ${count}, selection: ${currentSelectionSummary(editor)}${currentRev ? `, revision ${currentRev}` : ''})`,
          )
        }
      }
      const after =
        call.input.afterBlockIndex === undefined
          ? getCursorBlockIndex(editor, scope)
          : Number(call.input.afterBlockIndex)
      if (!Number.isInteger(after) || after < -1 || after >= count) {
        return fail(
          t('aiSumInsertChart'),
          `invalid afterBlockIndex ${String(after)}; valid range is -1..${count - 1}`,
        )
      }
      if (dryRunMode) {
        return {
          output: `Dry run: valid ${kind} chart insertion after block ${after}.`,
          mutated: false,
          summary: t('aiSumInsertedChart', { title }),
        }
      }
      const { to } = blockRangePositions(editor, after, after)
      editor
        .chain()
        .insertContentAt(to, {
          type: 'docProtected',
          attrs: {
            docxIndex: null,
            blockType: 'chart',
            label: 'Chart',
            genChart: spec,
            chartDisplay: display,
          },
        })
        .run()
      return {
        output: `Inserted a ${kind} chart "${title}" (${categories.length} categories × ${series.length} series).`,
        mutated: true,
        summary: t('aiSumInsertedChart', { title }),
      }
    }

    case 'edit_chart': {
      const idx = Number(call.input.blockIndex)
      if (!Number.isInteger(idx) || idx < 0 || idx >= editor.state.doc.childCount) {
        return fail(t('aiSumEditChart'), 'blockIndex invalid or out of range')
      }
      const node = editor.state.doc.child(idx)

      const display =
        node.type.name === 'docProtected' ? (node.attrs.chartDisplay as ChartDisplay | null) : null
      if (!display)
        return fail(
          t('aiSumEditChart'),
          `block ${idx} is not a chart (or the chart has no editable data cache)`,
        )
      const isNative = display.partPath !== ''
      const next: ChartDisplay = {
        ...display,
        categories: [...display.categories],
        series: display.series.map((s) => ({ ...s, values: [...s.values] })),
      }
      if (call.input.title !== undefined) next.title = String(call.input.title)
      if (call.input.categories !== undefined) {
        const cats = call.input.categories
        if (!Array.isArray(cats) || cats.length !== display.categories.length) {
          return fail(
            t('aiSumEditChart'),
            `categories must match the original category count (${display.categories.length})`,
          )
        }
        cats.forEach((c, i) => {
          if (c != null) next.categories[i] = String(c)
        })
      }
      const serIn = Array.isArray(call.input.series)
        ? (call.input.series as ReadonlyArray<{
            index?: unknown
            name?: unknown
            values?: unknown
          } | null>)
        : []
      for (const s of serIn) {
        const si = Number(s?.index)
        const orig = display.series[si]
        if (!Number.isInteger(si) || !orig)
          return fail(
            t('aiSumEditChart'),
            `series index ${s?.index} is invalid (${display.series.length} series in total)`,
          )
        if (s?.name !== undefined) next.series[si]!.name = String(s.name)
        if (s?.values !== undefined) {
          const values: unknown[] | null = Array.isArray(s.values) ? s.values : null
          if (!values || values.length !== orig.values.length) {
            return fail(
              t('aiSumEditChart'),
              `values of series ${si} must match the original series length (${orig.values.length})`,
            )
          }
          for (let j = 0; j < values.length; j++) {
            const v = values[j]
            if (v == null) continue
            const n = Number(v)
            if (!Number.isFinite(n))
              return fail(t('aiSumEditChart'), `value ${j} of series ${si} is not a number`)
            if (isNative && orig.values[j] == null) {
              return fail(
                t('aiSumEditChart'),
                `data point ${j} of series ${si} is empty in the original chart; empty points of a native chart cannot be written`,
              )
            }
            next.series[si]!.values[j] = n
          }
        }
      }

      const gen = node.attrs.genChart as NewChart | null
      const nextGen: NewChart | null = gen
        ? {
            ...gen,
            title: next.title ?? gen.title,
            categories: [...next.categories],
            series: next.series.map((s) => ({ name: s.name ?? '', values: [...s.values] })),
          }
        : null
      const { from } = blockRangePositions(editor, idx, idx)
      if (dryRunMode) {
        return {
          output: `Dry run: valid edit for chart at block ${idx}.`,
          mutated: false,
          summary: t('aiSumEditedChart', { index: idx }),
        }
      }
      editor.view.dispatch(
        editor.state.tr.setNodeMarkup(from, undefined, {
          ...node.attrs,
          chartDisplay: next,
          genChart: nextGen,
        }),
      )
      return {
        output: `Updated the data of chart "${next.title ?? ''}" (changes are written back to the chart on save).`,
        mutated: true,
        summary: t('aiSumEditedChart', { index: idx }),
      }
    }

    case 'read_revisions':
      return {
        output: buildRevisionsContext(editor, extras?.storyRevisions?.list()),
        mutated: false,
        summary: t('aiSumReadRevisions'),
      }

    case 'accept_changes':
    case 'reject_changes': {
      const mode = call.name === 'accept_changes' ? 'accept' : 'reject'
      const summary = t(mode === 'accept' ? 'aiSumAcceptChanges' : 'aiSumRejectChanges')
      if (extras?.revisionsLocked)
        return fail(
          summary,
          'document protection enforces tracked changes (or read-only editing): revisions cannot be accepted or rejected until the protection is removed',
        )
      const sel = validateSelector(call.input)
      if ('error' in sel) return fail(summary, sel.error)
      if (dryRunMode) {
        const picked = selectRevisions(editor.state.doc, sel, extras?.storyRevisions?.list() ?? [])
        if ('error' in picked) return fail(summary, picked.error)
        return {
          output: `Dry run: valid ${mode} for ${picked.entries.length} revision(s).`,
          mutated: false,
          summary,
        }
      }
      const r = applyRevisionSelection(editor, sel, mode, extras?.storyRevisions)
      if ('error' in r) return fail(summary, r.error)
      const left = listRevisionEntries(editor.state.doc, extras?.storyRevisions?.list())
      const verb = mode === 'accept' ? 'Accepted' : 'Rejected'
      return {
        output: `${verb} ${r.entries.length} tracked change(s) (${r.entries.map((e) => e.id).join(', ')}). ${left.length ? `Still ${describePending(left)}.` : 'No tracked changes remain.'}`,
        mutated: true,
        summary,
      }
    }

    case 'read_comments': {
      if (!comments) return fail(t('aiSumReadComments'), 'comments are not available here')
      return {
        output: buildCommentsContext(editor, comments.list(), true),
        mutated: false,
        summary: t('aiSumReadComments'),
      }
    }

    case 'reply_comment': {
      if (!comments) return fail(t('aiSumReplyComment'), 'comments are not available here')
      const parentId = String(call.input.parentId ?? '').trim()
      const text = String(call.input.text ?? '').trim()
      if (!parentId || !text) {
        return fail(t('aiSumReplyComment'), 'parentId and text must not be empty')
      }
      const target = comments.list().find((c) => c.id === parentId)
      if (!target) {
        return fail(
          t('aiSumReplyComment'),
          `no comment with id ${parentId}; call read_comments for the current ids`,
        )
      }
      const rootId = target.parentId ?? target.id
      if (!hasCommentRange(editor, rootId)) {
        return fail(
          t('aiSumReplyComment'),
          'the comment anchor no longer exists in the document; the reply was not added',
        )
      }
      if (dryRunMode) {
        return {
          output: `Dry run: valid reply to comment thread ${rootId}.`,
          mutated: false,
          summary: t('aiSumReplyComment'),
        }
      }
      if (!comments.reply(rootId, text)) {
        return fail(
          t('aiSumReplyComment'),
          'the comment anchor no longer exists in the document; the reply was not added',
        )
      }
      return {
        output: `Replied to comment ${rootId}.`,
        mutated: true,
        summary: t('aiSumReplyComment'),
      }
    }

    case 'resolve_comment': {
      if (!comments) return fail(t('aiSumResolveComment'), 'comments are not available here')
      const id = String(call.input.id ?? '').trim()
      if (!id) return fail(t('aiSumResolveComment'), 'id must not be empty')
      const target = comments.list().find((c) => c.id === id)
      if (!target) {
        return fail(
          t('aiSumResolveComment'),
          `no comment with id ${id}; call read_comments for the current ids`,
        )
      }
      const rootId = target.parentId ?? target.id
      if (comments.canResolve && !comments.canResolve(rootId)) {
        return fail(t('aiSumResolveComment'), `comment ${rootId} could not be resolved`)
      }
      if (dryRunMode) {
        return {
          output: `Dry run: valid resolve for comment ${rootId}.`,
          mutated: false,
          summary: t('aiSumResolveComment'),
        }
      }
      if (!comments.resolve(rootId)) {
        return fail(t('aiSumResolveComment'), `comment ${rootId} could not be resolved`)
      }
      return {
        output: `Comment ${rootId} marked as resolved.`,
        mutated: false,
        summary: t('aiSumResolveComment'),
      }
    }

    case 'insert_footnote':
    case 'insert_endnote': {
      const kind: NoteKind = call.name === 'insert_footnote' ? 'footnote' : 'endnote'
      const summary = t(kind === 'footnote' ? 'aiSumInsertFootnote' : 'aiSumInsertEndnote')
      if (!notes) return fail(summary, 'footnotes and endnotes are not available here')
      const text = String(call.input.text ?? '').trim()
      if (!text) return fail(summary, 'text must not be empty')
      const afterText =
        call.input.afterText === undefined || call.input.afterText === null
          ? undefined
          : String(call.input.afterText)
      if (afterText === '') return fail(summary, 'afterText must not be empty when given')
      const where = noteInsertPos(editor.state.doc, Number(call.input.blockIndex), afterText)
      if ('error' in where) return fail(summary, where.error)
      if (dryRunMode) {
        return {
          output: `Dry run: valid ${kind} insertion in block ${call.input.blockIndex}.`,
          mutated: false,
          summary,
        }
      }
      const id = notes.add(kind, text)
      insertNoteRef(editor, kind, id, where.pos)
      return {
        output: `Inserted ${kind} ${id} in block ${call.input.blockIndex}.`,
        mutated: true,
        summary,
      }
    }

    case 'delete_note': {
      const summary = t('aiSumDeleteNote')
      if (!notes) return fail(summary, 'footnotes and endnotes are not available here')
      const kind = call.input.kind
      if (kind !== 'footnote' && kind !== 'endnote')
        return fail(summary, 'kind must be "footnote" or "endnote"')
      const id = String(call.input.id ?? '').trim()
      if (!notes.list(kind).some((n) => n.id === id))
        return fail(summary, `no ${kind} with id ${id}; call read_notes for the current ids`)
      const locked = notes.protectedMarkBlock?.(kind, id)
      if (locked !== null && locked !== undefined) {
        return fail(
          summary,
          `the reference mark of ${kind} ${id} sits in protected block ${locked} (a paragraph the editor cannot rewrite); the note was left in place`,
        )
      }
      if (dryRunMode) {
        return {
          output: `Dry run: valid deletion of ${kind} ${id}.`,
          mutated: false,
          summary,
        }
      }
      const removed = removeNoteRefs(editor, kind, id)
      notes.remove(kind, id)
      return {
        output: `Deleted ${kind} ${id}${removed ? ' and its reference mark' : ' (it had no reference mark in the text)'}.`,
        mutated: true,
        summary,
      }
    }

    case 'edit_note': {
      const summary = t('aiSumEditNote')
      if (!notes) return fail(summary, 'footnotes and endnotes are not available here')
      const id = String(call.input.id ?? '').trim()
      if (!id) return fail(summary, 'id must not be empty')
      const kinds: NoteKind[] =
        call.input.kind === undefined || call.input.kind === null
          ? ['footnote', 'endnote']
          : call.input.kind === 'footnote' || call.input.kind === 'endnote'
            ? [call.input.kind]
            : []
      if (kinds.length === 0) return fail(summary, 'kind must be "footnote" or "endnote"')
      const found = kinds
        .map((kind) => ({ kind, note: notes.list(kind).find((n) => n.id === id) }))
        .filter((hit): hit is { kind: NoteKind; note: NoteInfo } => hit.note !== undefined)
      if (found.length === 0)
        return fail(summary, `no note with id ${id}; call read_notes for the current ids`)
      if (found.length > 1)
        return fail(summary, `both a footnote and an endnote have id ${id}; pass kind`)
      const { kind, note } = found[0]!
      const find = typeof call.input.find === 'string' ? call.input.find : ''
      if (!find) return fail(summary, 'find must not be empty')
      const replace = call.input.replace == null ? '' : String(call.input.replace)
      const edited = editNoteText(note, find, replace, call.input.matchCase !== false)
      if (edited.count === 0)
        return fail(
          summary,
          `${kind} ${id} does not contain "${clipExcerpt(find)}"; the note was left as is`,
        )
      if (dryRunMode) {
        return {
          output: `Dry run: valid edit for ${kind} ${id}.`,
          mutated: false,
          summary,
        }
      }
      notes.replace(kind, id, edited.note)
      return {
        output: `Edited ${kind} ${id}: ${edited.count} occurrence${edited.count === 1 ? '' : 's'} of "${clipExcerpt(find)}" replaced.`,
        mutated: true,
        summary,
      }
    }

    case 'read_notes': {
      const summary = t('aiSumReadNotes')
      if (!notes) return fail(summary, 'footnotes and endnotes are not available here')
      return {
        output: buildNotesContext(
          editor.state.doc,
          notes.list('footnote'),
          notes.list('endnote'),
          (kind, id) => notes.protectedMarkBlock?.(kind, id) ?? null,
        ),
        mutated: false,
        summary,
      }
    }

    case 'add_comment': {
      if (!comments?.add) return fail(t('aiSumAddComment'), 'comments are not available here')
      const body = typeof call.input.comment === 'string' ? call.input.comment.trim() : ''
      if (!body) return fail(t('aiSumAddComment'), 'comment must not be empty')
      const anchor = resolveCommentAnchor(editor, {
        blockIndex: call.input.blockIndex,
        text: call.input.text,
        occurrence: call.input.occurrence,
      })
      if ('error' in anchor) return fail(t('aiSumAddComment'), anchor.error)
      const meta: CommentAuthorMeta = {}
      if (typeof call.input.author === 'string' && call.input.author.trim()) {
        meta.author = call.input.author.trim()
      }
      if (typeof call.input.initials === 'string' && call.input.initials.trim()) {
        meta.initials = call.input.initials.trim()
      }
      let hasTextInAnchor = false
      if (anchor.from < anchor.to) {
        editor.state.doc.nodesBetween(anchor.from, anchor.to, (node, pos) => {
          if (hasTextInAnchor) return false
          if (node.isText && Math.max(pos, anchor.from) < Math.min(pos + node.nodeSize, anchor.to)) {
            hasTextInAnchor = true
          }
        })
      }
      if (!hasTextInAnchor) {
        return fail(t('aiSumAddComment'), 'the range holds no text to anchor a comment to')
      }
      if (dryRunMode) {
        return {
          output: `Dry run: valid comment anchor on block ${call.input.blockIndex}.`,
          mutated: false,
          summary: t('aiSumAddComment'),
        }
      }
      const id = comments.add({ from: anchor.from, to: anchor.to }, body, meta)
      if (!id) return fail(t('aiSumAddComment'), 'the range holds no text to anchor a comment to')
      return {
        output: `Added comment ${id} on block ${call.input.blockIndex}, anchored to "${clipExcerpt(anchor.excerpt)}".`,
        mutated: true,
        summary: t('aiSumAddComment'),
      }
    }

    case 'delete_comment': {
      if (!comments?.remove) return fail(t('aiSumDeleteComment'), 'comments are not available here')
      const id = String(call.input.id ?? '').trim()
      const list = comments.list()
      const target = list.find((c) => c.id === id)
      if (!target) {
        return fail(
          t('aiSumDeleteComment'),
          `no comment with id ${id}; call read_comments for the current ids`,
        )
      }
      const replies = repliesOf(list, id)
      if (replies.length > 0 && call.input.withReplies !== true) {
        return fail(
          t('aiSumDeleteComment'),
          `comment ${id} has ${replies.length} repl${replies.length === 1 ? 'y' : 'ies'} (${replies.map((r) => r.id).join(', ')}); set withReplies: true to delete the whole thread`,
        )
      }
      if (dryRunMode) {
        return {
          output: `Dry run: valid deletion of comment ${id}.`,
          mutated: false,
          summary: t('aiSumDeleteComment'),
        }
      }
      if (!comments.remove(id))
        return fail(t('aiSumDeleteComment'), `comment ${id} could not be deleted`)
      const gone = [id, ...replies.map((r) => r.id)]
      return {
        output: `Deleted comment${gone.length > 1 ? 's' : ''} ${gone.join(', ')}.`,
        mutated: true,
        summary: t('aiSumDeleteComment'),
      }
    }

    case 'set_header_footer': {
      const kind = String(call.input.kind ?? '')
      const summaryOf = () => t(kind === 'footer' ? 'aiSumSetFooter' : 'aiSumSetHeader')
      if (!hf) return fail(summaryOf(), 'header/footer editing is not available here')
      if (kind !== 'header' && kind !== 'footer') {
        return fail(summaryOf(), 'kind must be "header" or "footer"')
      }
      const view = call.input.view === undefined ? 'default' : String(call.input.view)
      if (view !== 'default' && view !== 'first' && view !== 'even') {
        return fail(summaryOf(), 'view must be "default", "first" or "even"')
      }
      if (typeof call.input.text !== 'string') return fail(summaryOf(), 'text must be a string')

      const text = call.input.text.includes('\n')
        ? call.input.text
        : call.input.text.replace(/\\n/g, '\n')
      if (text.length > 2000) {
        return fail(summaryOf(), 'text is too long for a header/footer (2000 characters max)')
      }
      const precheck = hf.canSet?.(kind, view, text)
      if (precheck) return fail(summaryOf(), precheck)
      if (dryRunMode) {
        return {
          output: `Dry run: valid ${kind} (${view}) update.`,
          mutated: false,
          summary: summaryOf(),
        }
      }
      const error = hf.set(kind, view, text)
      if (error) return fail(summaryOf(), error)
      return {
        output: `Updated the ${kind}${view !== 'default' ? ` (${view}-page variant)` : ''}.`,
        mutated: false,
        summary: summaryOf(),
      }
    }

    case 'set_page_setup': {
      const summary = t('aiSumSetPageSetup')
      if (!pageSetup) return fail(summary, 'page setup is not available here')
      const sections = pageSetup.list()
      if (sections.length === 0) return fail(summary, 'the document has no sections yet')
      const { section, blockIndex, ...fields } = call.input
      let targets: number[]
      if (section !== undefined && section !== null) {
        if (!Number.isInteger(section) || Number(section) < 0 || Number(section) >= sections.length)
          return fail(summary, `section must be 0-${sections.length - 1}`)
        targets = [Number(section)]
      } else if (blockIndex !== undefined && blockIndex !== null) {
        if (
          !Number.isInteger(blockIndex) ||
          Number(blockIndex) < 0 ||
          Number(blockIndex) >= editor.state.doc.childCount
        )
          return fail(summary, rangeError(editor, currentRev))
        targets = [sectionIndexOfBlock(sections, Number(blockIndex))]
      } else {
        targets = sections.map((s) => s.index)
      }
      // 先完成全部目标节的参数、属性解析与可写预校验，禁止改完第 1 节才在第 2 节失败
      const planned: Array<{ index: number; resolved: ResolvedPageSetup }> = []
      for (const index of targets) {
        const current = pageSetup.current(index)
        if (!current) return fail(summary, `section ${index} is not available`)
        const resolved = resolvePageSetup(fields, current)
        if ('error' in resolved) return fail(summary, resolved.error)
        const precheck = pageSetup.canSet?.(index, resolved)
        if (precheck) return fail(summary, precheck)
        planned.push({ index, resolved })
      }
      if (dryRunMode) {
        return {
          output: `Dry run: valid page setup for ${planned.length} section(s).`,
          mutated: false,
          summary,
        }
      }
      const lines: string[] = []
      for (const { index, resolved } of planned) {
        const error = pageSetup.set(index, resolved)
        if (error) return fail(summary, error)
      }
      for (const s of pageSetup.list()) {
        if (targets.includes(s.index))
          lines.push(
            `section ${s.index} (blocks ${s.firstBlock}-${s.lastBlock}): ${sectionLine(s)}`,
          )
      }
      return {
        output: `Page setup updated.\n${lines.join('\n')}`,
        mutated: false,
        summary,
      }
    }

    case 'insert_section_break': {
      const summary = t('aiSumInsertSectionBreak')
      if (!pageSetup) return fail(summary, 'section breaks are not available here')
      const after = call.input.afterBlockIndex
      const count = editor.state.doc.childCount
      if (!Number.isInteger(after) || Number(after) < -1 || Number(after) >= count)
        return fail(summary, rangeError(editor, currentRev))
      const type = call.input.type === undefined ? 'nextPage' : call.input.type
      if (!SECTION_BREAK_TYPES.includes(type as SectionBreakType))
        return fail(summary, `type must be one of ${SECTION_BREAK_TYPES.join(', ')}`)
      const precheck = pageSetup.canInsertBreak?.(type as SectionBreakType, Number(after))
      if (precheck) return fail(summary, precheck)
      if (dryRunMode) {
        return {
          output: `Dry run: valid ${type} section break after block ${after}.`,
          mutated: false,
          summary,
        }
      }
      const error = pageSetup.insertBreak(type as SectionBreakType, Number(after))
      if (error) return fail(summary, error)
      return {
        output: `Inserted a ${type} section break after block ${after}; the break is block ${Number(after) + 1} and later indexes shifted by one. Sections now:\n${pageSetup
          .list()
          .map(
            (s) =>
              `- section ${s.index} (blocks ${s.firstBlock}-${s.lastBlock}): ${sectionLine(s)}`,
          )
          .join('\n')}`,
        mutated: true,
        summary,
      }
    }

    case 'list_styles': {
      const summary = t('aiSumListStyles')
      if (!extras?.styles) return fail(summary, 'the style catalog is not available here')
      return { output: describeStyles(extras.styles.list()), mutated: false, summary }
    }

    case 'define_style': {
      const summary = t('aiSumDefineStyle')
      if (!extras?.styles) return fail(summary, 'style definitions are not available here')
      const resolved = resolveStyleDefinition(call.input, extras.styles.list())
      if ('error' in resolved) return fail(summary, resolved.error)
      const precheck = extras.styles.canUpsert?.(resolved.value.upsert)
      if (precheck) return fail(summary, precheck)
      if (dryRunMode) {
        return {
          output: `Dry run: valid style definition ${resolved.value.upsert.styleId}.`,
          mutated: false,
          summary,
        }
      }
      const error = extras.styles.upsert(resolved.value.upsert)
      if (error) return fail(summary, error)
      const { styleId } = resolved.value.upsert
      return {
        output: `${resolved.value.existing ? 'Updated' : 'Created'} style ${styleId}; apply it with the applyStyle op { op: "applyStyle", target, styleId: "${styleId}" }.`,
        mutated: false,
        summary,
      }
    }

    case 'set_watermark': {
      const summary = t('aiSumSetWatermark')
      if (!extras?.watermark) return fail(summary, 'the watermark is not available here')
      const resolved = resolveWatermark(call.input)
      if ('error' in resolved) return fail(summary, resolved.error)
      const precheck = extras.watermark.canSet?.(resolved.spec)
      if (precheck) return fail(summary, precheck)
      if (dryRunMode) {
        return {
          output: resolved.spec ? `Dry run: valid watermark "${resolved.spec.text}".` : 'Dry run: valid watermark clear.',
          mutated: false,
          summary,
        }
      }
      const error = extras.watermark.set(resolved.spec)
      if (error) return fail(summary, error)
      return {
        output: resolved.spec ? `Watermark set to "${resolved.spec.text}".` : 'Watermark removed.',
        mutated: false,
        summary,
      }
    }

    case 'insert_text_box': {
      const summary = t('aiSumInsertTextBox')
      const at = insertPosition(editor, call.input.afterBlockIndex)
      if ('error' in at) return fail(summary, at.error)
      const built = textBoxNode(call.input)
      if ('error' in built) return fail(summary, built.error)
      if (dryRunMode) {
        return {
          output: `Dry run: valid ${built.widthPx}x${built.heightPx}px text box insertion after block ${at.after}.`,
          mutated: false,
          summary,
        }
      }
      editor.chain().insertContentAt(at.pos, built.node).run()
      return {
        output: `Inserted a ${built.widthPx}x${built.heightPx}px text box after block ${at.after} (it is block ${at.after + 1}; later indexes shifted by one).`,
        mutated: true,
        summary,
      }
    }

    case 'apply_ops': {
      const dryRun = call.input.dryRun === true
      const outcome = executeOps(editor, call.input.ops, {
        numIds,
        track,
        selection: scope,
        dryRun,
        dryRunApply: dryRunMode,
        revision: currentRev,
        styles: extras?.styles,
      })
      if (!outcome.ok) return fail(t('aiSumApplyCommands'), outcome.error ?? 'op execution failed')
      if (dryRun || dryRunMode) {
        return {
          output: `Dry run: ${outcome.plan?.length ?? 0} op(s) valid, nothing applied.\n${(outcome.plan ?? []).join('\n')}`,
          mutated: false,
          summary: t('aiSumApplyCommands'),
        }
      }
      const changed = outcome.results.reduce((sum, r) => sum + r.changed, 0)
      const skippedDeleted = outcome.results.reduce((sum, r) => sum + (r.skippedDeleted ?? 0), 0)

      const deletedNote =
        skippedDeleted > 0
          ? `\nNote: ${skippedDeleted} matched target(s) were skipped because that text is a pending tracked deletion (already struck through). It is not current content — do not try to delete or replace it again; the user accepts/rejects revisions in the Review tab.`
          : ''
      return {
        output: outcome.summary + deletedNote,
        mutated: changed > 0,
        summary: outcome.summary,
      }
    }

    case 'docs_word_count': {
      const parts: string[] = []
      let blocks = 0
      let paragraphs = 0
      let headings = 0
      let tables = 0
      editor.state.doc.forEach((node) => {
        blocks++
        if (isTrackedDeleted(node)) return
        if (node.type.name === 'docHeading') headings++
        else if (node.type.name === 'docTable') tables++
        else if (node.type.name !== 'docProtected') paragraphs++
        const withheld =
          node.type.name === 'docProtected' &&
          typeof node.attrs.redact === 'string' &&
          node.attrs.redact !== ''
        if (node.type.name === 'docProtected') {
          if (!withheld && node.textContent) parts.push(node.textContent)
          return
        }
        const text = liveText(node, false, {
          blockSeparator: ' ',
          leafText: leafTextForWordCount,
        })
        if (text) parts.push(text)
      })
      const joined = parts.join(' ')
      const asianCharacters = asianCharCount(joined)
      const nonAsianWords = nonAsianWordCount(joined)
      const words = countWords(joined)
      const compact = parts.join('')
      const charactersWithSpaces = compact.length
      const charactersWithoutSpaces = compact.replace(/\s+/g, '').length
      return {
        output: JSON.stringify({
          words,
          asianCharacters,
          nonAsianWords,
          charactersWithSpaces,
          charactersWithoutSpaces,
          paragraphs,
          headings,
          tables,
          blocks,
        }),
        mutated: false,
        summary: t('aiSumReadDocContext'),
      }
    }

    case 'docs_insert_toc': {
      const summary = t('aiSumApplyCommands')
      const count = editor.state.doc.childCount
      const rawAfter = call.input.afterBlockIndex ?? -1
      if (
        typeof rawAfter !== 'number' ||
        !Number.isInteger(rawAfter) ||
        rawAfter < -1 ||
        rawAfter >= count
      ) {
        return fail(
          summary,
          `invalid afterBlockIndex ${String(rawAfter)}; valid range is -1..${count - 1} (totalBlocks: ${count}${currentRev ? `, revision ${currentRev}` : ''})`,
        )
      }
      const outcome = executeOps(
        editor,
        [{ op: 'insertToc', afterBlockIndex: rawAfter }],
        {
          numIds,
          track,
          selection: scope,
          dryRunApply: dryRunMode,
          revision: currentRev,
          styles: extras?.styles,
        },
      )
      if (!outcome.ok) return fail(summary, outcome.error ?? 'insertToc failed')
      return {
        output: outcome.summary,
        mutated: dryRunMode ? false : outcome.results.some((r) => r.changed > 0),
        summary: outcome.summary,
      }
    }

    case 'docs_read_header_footer': {
      const summary = t('aiSumReadDocContext')
      if (!hf) return fail(summary, 'header/footer access is not available here')
      const allSections: AiHfSectionState[] = hf.readAll
        ? hf.readAll()
        : [{ section: 0, ...hf.read() }]
      const sectionArg = call.input.section
      let selected = allSections
      if (sectionArg !== undefined && sectionArg !== null) {
        if (
          typeof sectionArg !== 'number' ||
          !Number.isInteger(sectionArg) ||
          sectionArg < 0 ||
          sectionArg >= allSections.length
        ) {
          return fail(summary, `section must be 0-${Math.max(0, allSections.length - 1)}`)
        }
        selected = [allSections[sectionArg]!]
      }
      const lines: string[] = []
      for (const sec of selected) {
        lines.push(`Section ${sec.section} (titlePg=${sec.titlePg}, evenOddHf=${sec.evenOddHf}):`)
        lines.push(`  header[default]: ${sec.header || '(empty)'}`)
        lines.push(`  footer[default]: ${sec.footer || '(empty)'}`)
        if (sec.titlePg || sec.headerFirst !== null || sec.footerFirst !== null) {
          lines.push(`  header[first]: ${sec.headerFirst || '(empty)'}`)
          lines.push(`  footer[first]: ${sec.footerFirst || '(empty)'}`)
        }
        if (sec.evenOddHf || sec.headerEven !== null || sec.footerEven !== null) {
          lines.push(`  header[even]: ${sec.headerEven || '(empty)'}`)
          lines.push(`  footer[even]: ${sec.footerEven || '(empty)'}`)
        }
      }
      return {
        output: lines.join('\n'),
        mutated: false,
        summary,
        data: {
          ...(currentRev ? { revision: currentRev } : {}),
          sections: selected,
        },
      }
    }

    case 'docs_get_pagination': {
      const summary = t('aiSumReadDocContext')
      const count = editor.state.doc.childCount
      const startArg = call.input.startIndex
      const endArg = call.input.endIndex
      let startIndex: number | undefined
      let endIndex: number | undefined
      if (startArg !== undefined && startArg !== null) {
        if (typeof startArg !== 'number' || !Number.isInteger(startArg) || startArg < 0 || startArg >= count) {
          return fail(summary, rangeError(editor, currentRev))
        }
        startIndex = startArg
      }
      if (endArg !== undefined && endArg !== null) {
        if (typeof endArg !== 'number' || !Number.isInteger(endArg) || endArg < 0 || endArg >= count) {
          return fail(summary, rangeError(editor, currentRev))
        }
        endIndex = endArg
      }
      if (startIndex !== undefined && endIndex !== undefined && startIndex > endIndex) {
        return fail(summary, rangeError(editor, currentRev))
      }
      const info = extras?.pagination
        ? extras.pagination.inspect({ startIndex, endIndex })
        : estimateFallbackPagination(editor, pageSetup?.list() ?? [], startIndex, endIndex)
      const secLines = info.sections.map(
        (s) =>
          `- section ${s.section} (blocks ${s.startBlock}-${s.endBlock}): ${s.paper} ${s.orientation} (${s.pageWidthTwips}x${s.pageHeightTwips} twips), margins t=${s.marginsTwips.top} r=${s.marginsTwips.right} b=${s.marginsTwips.bottom} l=${s.marginsTwips.left} twips`,
      )
      const blockLines = info.blocks.map(
        (b) =>
          `- block ${b.blockIndex} (${b.type}): page ${b.startPage}${b.endPage > b.startPage ? `-${b.endPage}` : ''}`,
      )
      const output = [
        `Pagination (${info.estimated ? 'estimated' : 'measured'}): ${info.totalPages} page(s)${currentRev ? `, revision ${currentRev}` : ''}`,
        ...secLines,
        ...(blockLines.length > 0 ? ['Block pages:', ...blockLines] : []),
      ].join('\n')
      return {
        output,
        mutated: false,
        summary,
        data: {
          ...(currentRev ? { revision: currentRev } : {}),
          ...info,
        },
      }
    }

    case 'docs_batch_replace': {
      const summary = t('aiSumApplyCommands')
      const rawReplacements = call.input.replacements
      if (
        !Array.isArray(rawReplacements) ||
        rawReplacements.length < 1 ||
        rawReplacements.length > 50
      ) {
        return fail(summary, 'replacements must be an array of 1 to 50 items')
      }
      const target =
        call.input.target && typeof call.input.target === 'object' && !Array.isArray(call.input.target)
          ? call.input.target
          : undefined
      const ops: Array<Record<string, unknown>> = []
      for (const [idx, item] of rawReplacements.entries()) {
        if (!item || typeof item !== 'object' || Array.isArray(item)) {
          return fail(summary, `replacements[${idx}] must be an object`)
        }
        const entry = item as Record<string, unknown>
        if (typeof entry.find !== 'string' || entry.find.length === 0) {
          return fail(summary, `replacements[${idx}].find must be a non-empty string`)
        }
        if (typeof entry.replace !== 'string') {
          return fail(summary, `replacements[${idx}].replace must be a string`)
        }
        if (entry.matchCase !== undefined && typeof entry.matchCase !== 'boolean') {
          return fail(summary, `replacements[${idx}].matchCase must be a boolean`)
        }
        ops.push({
          op: 'findReplace',
          find: entry.find,
          replace: entry.replace,
          ...(entry.matchCase !== undefined ? { matchCase: entry.matchCase } : {}),
          ...(target !== undefined ? { target } : {}),
        })
      }
      const outcome = executeOps(editor, ops, {
        numIds,
        track,
        selection: scope,
        dryRunApply: dryRunMode,
        revision: currentRev,
        styles: extras?.styles,
      })
      if (!outcome.ok) return fail(summary, outcome.error ?? 'batch replace failed')
      const changed = outcome.results.reduce((sum, r) => sum + r.changed, 0)
      return {
        output: outcome.summary,
        mutated: dryRunMode ? false : changed > 0,
        summary: outcome.summary,
      }
    }

    case 'docs_set_font':
    case 'docs_set_paragraph':
    case 'docs_set_heading':
    case 'docs_set_list':
    case 'docs_delete_blocks': {
      const summary = t('aiSumApplyCommands')
      const input = call.input as Record<string, unknown>
      const rawTarget = input.target
      if (rawTarget !== undefined && (!rawTarget || typeof rawTarget !== 'object' || Array.isArray(rawTarget)))
        return fail(summary, 'target must be an object')
      if (call.name === 'docs_delete_blocks' && rawTarget === undefined)
        return fail(summary, 'docs_delete_blocks requires a target')
      const target = (rawTarget as Record<string, unknown> | undefined) ?? { scope: 'selection' }
      const pick = (keys: readonly string[]) =>
        Object.fromEntries(keys.filter((key) => input[key] !== undefined).map((key) => [key, input[key]]))
      let op: Record<string, unknown>
      if (call.name === 'docs_set_font') {
        const fields = pick(['fontFamily', 'fontSize', 'bold', 'italic', 'underline', 'strike', 'color', 'highlight'])
        if (Object.keys(fields).length === 0) return fail(summary, 'give at least one font field')
        op = { op: 'setFont', target, ...fields }
      } else if (call.name === 'docs_set_paragraph') {
        const toTwips = (pt: unknown) => (pt === null ? null : Math.round(Number(pt) * 20))
        const fontSize = typeof input.fontSizePt === 'number' ? input.fontSizePt : 12
        const fields: Record<string, unknown> = pick(['align', 'lineSpacing', 'pageBreakBefore'])
        if (input.spaceBeforePt !== undefined) fields.spaceBefore = toTwips(input.spaceBeforePt)
        if (input.spaceAfterPt !== undefined) fields.spaceAfter = toTwips(input.spaceAfterPt)
        if (input.firstLineIndentChars !== undefined)
          fields.indentFirstLine =
            input.firstLineIndentChars === null ? null : Math.round(Number(input.firstLineIndentChars) * fontSize * 20)
        if (Object.keys(fields).length === 0) return fail(summary, 'give at least one paragraph field')
        op = { op: 'setParagraphFormat', target, ...fields }
      } else if (call.name === 'docs_set_heading') {
        if (!Number.isInteger(input.level) || (input.level as number) < 0 || (input.level as number) > 6)
          return fail(summary, 'level must be an integer from 0 to 6')
        op = { op: 'setHeadingLevel', target, level: input.level }
      } else if (call.name === 'docs_set_list') {
        if (input.kind === 'none') op = { op: 'clearList', target }
        else if (input.kind === 'bullet' || input.kind === 'number') op = { op: 'setList', target, kind: input.kind }
        else return fail(summary, 'kind must be "bullet", "number" or "none"')
      } else {
        op = { op: 'deleteBlocks', target }
      }
      const outcome = executeOps(editor, [op as Op], {
        numIds,
        track,
        selection: scope,
        dryRunApply: dryRunMode,
        revision: currentRev,
        styles: extras?.styles,
      })
      if (!outcome.ok) return fail(summary, outcome.error ?? `${call.name} failed`)
      return {
        output: outcome.summary,
        mutated: dryRunMode ? false : outcome.results.some((r) => r.changed > 0),
        summary: outcome.summary,
      }
    }

    case 'docs_insert_table': {
      const summary = t('aiSumInsertContent')
      const rows = call.input.rows
      if (
        !Array.isArray(rows) ||
        rows.length === 0 ||
        rows.some((row) => !Array.isArray(row) || row.length === 0 || row.some((cell) => typeof cell !== 'string'))
      )
        return fail(summary, 'rows must be a non-empty list of non-empty lists of strings')
      const width = Math.max(...rows.map((row) => (row as string[]).length))
      const escape = (text: string) =>
        text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\n/g, '<br>')
      const header = call.input.headerRow !== false
      const cells = (row: string[], tag: 'th' | 'td') =>
        Array.from({ length: width }, (_, i) => `<${tag}>${escape(row[i] ?? '')}</${tag}>`).join('')
      const [first, ...rest] = rows as string[][]
      const html = header
        ? `<table><thead><tr>${cells(first!, 'th')}</tr></thead><tbody>${rest.map((row) => `<tr>${cells(row, 'td')}</tr>`).join('')}</tbody></table>`
        : `<table><tbody>${(rows as string[][]).map((row) => `<tr>${cells(row, 'td')}</tr>`).join('')}</tbody></table>`
      return runSyncTool(
        editor,
        {
          ...call,
          name: 'insert_content',
          input: {
            html,
            ...(call.input.afterBlockIndex !== undefined ? { afterBlockIndex: call.input.afterBlockIndex } : {}),
          },
        },
        numIds,
        track,
        scope,
        comments,
        hf,
        pageSetup,
        extras,
        notes,
        opts,
      )
    }
    default:
      return fail(call.name, `unknown tool: ${call.name}`)
  }
}

// 无实时测量布局时的纯估算分页回退（供无 DOM 测试或布局未刷新时使用）
function estimateFallbackPagination(
  editor: Editor,
  sectionsList: ReturnType<AiPageSetupAccess['list']>,
  startIndex?: number,
  endIndex?: number,
): AiPaginationInfo {
  const count = editor.state.doc.childCount
  const fromIdx = startIndex ?? 0
  const toIdx = endIndex ?? Math.max(-1, count - 1)
  const sections =
    sectionsList.length > 0
      ? sectionsList.map((s) => ({
          section: s.index,
          startBlock: s.firstBlock,
          endBlock: s.lastBlock,
          paper: s.paper,
          orientation: s.orientation,
          pageWidthTwips: s.width,
          pageHeightTwips: s.height,
          marginsTwips: {
            top: s.margins.top,
            right: s.margins.right,
            bottom: s.margins.bottom,
            left: s.margins.left,
          },
        }))
      : [
          {
            section: 0,
            startBlock: 0,
            endBlock: Math.max(0, count - 1),
            paper: 'Letter',
            orientation: 'portrait' as const,
            pageWidthTwips: 12240,
            pageHeightTwips: 15840,
            marginsTwips: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
          },
        ]

  let currentPage = 1
  let usedPt = 0
  const blocks: AiPaginationBlockPage[] = []
  let prevSection = 0

  for (let i = 0; i < count; i++) {
    const node = editor.state.doc.child(i)
    const secIdx = sectionsList.length > 0 ? sectionIndexOfBlock(sectionsList, i) : 0
    const sec = sections[Math.min(secIdx, sections.length - 1)]!
    const usablePt = Math.max(
      144,
      (sec.pageHeightTwips - sec.marginsTwips.top - sec.marginsTwips.bottom) / 20,
    )
    const pageWidthPt = Math.max(
      144,
      (sec.pageWidthTwips - sec.marginsTwips.left - sec.marginsTwips.right) / 20,
    )
    if (i > 0 && (secIdx !== prevSection || node.attrs?.pageBreakBefore)) {
      currentPage++
      usedPt = 0
    }
    prevSection = secIdx
    const textLen = node.textContent.length
    const charsPerLine = Math.max(20, Math.floor(pageWidthPt / 6.5))
    const lines =
      node.type.name === 'docTable'
        ? Math.max(2, node.childCount * 2)
        : node.type.name === 'docProtected' && node.attrs?.blockType === 'image'
          ? 12
          : Math.max(1, Math.ceil(Math.max(1, textLen) / charsPerLine))
    const estPt = lines * 16 + 8
    if (usedPt > 0 && usedPt + estPt > usablePt) {
      currentPage++
      usedPt = 0
    }
    const startPage = currentPage
    const extraPages = Math.floor(Math.max(0, usedPt + estPt - usablePt) / usablePt)
    currentPage += extraPages
    usedPt = (usedPt + estPt) % usablePt || (estPt <= usablePt ? estPt : usablePt)
    const endPage = currentPage
    if (i >= fromIdx && i <= toIdx) {
      blocks.push({
        blockIndex: i,
        type: node.type.name,
        startPage,
        endPage,
      })
    }
  }

  return {
    totalPages: Math.max(1, currentPage),
    estimated: true,
    sections,
    blocks,
  }
}

function getCursorBlockIndex(editor: Editor, scope?: SelectionScope | null): number {
  if (scope) return Math.min(Math.max(scope.endIndex, 0), editor.state.doc.childCount - 1)
  const { from } = editor.state.selection
  let result = editor.state.doc.childCount - 1
  let index = 0
  editor.state.doc.forEach((node, offset) => {
    if (from >= offset && from <= offset + node.nodeSize) result = index
    index++
  })
  return result
}
