import { V2Icon } from '@neuprose/ui'
import { useRef, useState } from 'react'
import type { Editor, JSONContent } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { closeHistory, redoDepth, undo, undoDepth } from '@tiptap/pm/history'
import { getActiveSubEditor } from '../editor/active-editor'
import { TextSelection, type Transaction } from '@tiptap/pm/state'
import {
  SHAPE_GALLERY_GROUPS,
  useDismissablePopover,
  wordArtSolidColor,
  type WordArtPreset,
} from '@neuprose/ui'
import {
  buildLineParagraphXml,
  buildShapeParagraphXml,
  buildTextboxParagraphXml,
  buildWordArtParagraphXml,
  LINE_KINDS,
  type HeaderFooter,
  type StyleInfo,
  type TextboxDisplay,
} from '@neuprose/docx-engine'
import type { DocsTabInfo } from '../../shared/ipc'
import { runUiOps } from '../ai/ops'
import { stepDocsZoom } from '../wheel-zoom'
import { defaultParagraphStyleId, headingStyleId, type StyleMap } from '../style-gallery'
import { tableModelToPmNode } from '../editor/convert'
import { wordTableCell, wordTableModel } from '../editor/new-table'
import { insertPageBreak } from '../editor/page-break'
import { insertPictureAtSelection } from '../editor/insert-picture'
import { isStraightLineKind } from '../editor/shape-svg'
import { HIGHLIGHTER_ALPHA, isPenKind, type InkPenKind, type InkTool } from '../editor/ink'
import { colorsFor, newInkPreset, widthsFor, type InkPreset } from '../editor/ink-presets'
import { t, useI18n, type StringKey } from '../i18n/locale'
import type { BalloonMode, RevisionDisplayMode } from '../editor/revision-view'
import type { RevisionFilter, RevisionScope } from '../editor/revision-filters'
import { TRANSLATE_LANGS, ribbonLangKey } from './translate-langs'
import {
  IconAccept,
  IconCaret,
  IconComment,
  IconCommentNext,
  IconCommentPrev,
  IconComments,
  IconCompare,
  IconEraser,
  IconHighlighterPen,
  IconPalette,
  IconPen,
  IconPencilInk,
  IconPlus,
  IconLock,
  IconMoon,
  IconNavPane,
  IconOutlineView,
  IconPageWidth,
  IconGridlines,
  IconNewWindow,
  IconPrintLayout,
  IconReadMode,
  IconRuler,
  IconSpellcheck,
  IconSplit,
  IconSwitchWindows,
  IconRedo,
  IconReject,
  IconTrackChanges,
  IconTrash,
  IconUndo,
  IconWebLayout,
  IconWholePage,
  IconMultiPage,
  IconZoom,
  IconZoom100,
  IconZoomIn,
  IconZoomOut,
} from './icons'

export {
  BookmarkModal,
  ChartInsertModal,
  CrossRefModal,
  InsertTab,
  LinkInsertModal,
  TableInsertModal,
} from './ribbon-insert-tab'
export { DesignTab } from './ribbon-design-tab'
export { LayoutTab } from './ribbon-layout-tab'
export { MailingsTab } from './ribbon-mailings-tab'
export { ReferencesTab } from './ribbon-references-tab'

export const BIG = 24

export type SetDropdown = (updater: (prev: string | null) => string | null) => void

export const toggleDropdown = (setDropdown: SetDropdown, key: string) =>
  setDropdown((prev) => (prev === key ? null : key))

export function toggleParaSpace(
  editor: Editor,
  side: 'spaceBefore' | 'spaceAfter',
  currentTwips: number,
): void {
  setParaAttrs(editor, { [side]: currentTwips > 0 ? 0 : 240, [`${side}Auto`]: null })
}

export function setParaAttrs(
  editor: Editor,
  attrs: Record<string, unknown>,

  range?: { from: number; to: number },
): void {
  const size = editor.state.doc.content.size
  const target = range
    ? { range: { from: Math.min(range.from, size), to: Math.min(range.to, size) } }
    : { scope: 'selection' as const }
  runUiOps(editor, [{ op: 'setParagraphAttrs', target, attrs }], { focus: !range })
}

const DIRECT_PARA_ATTRS: Record<string, unknown> = {
  align: null,
  lineSpacing: null,
  lineRule: null,
  lineRawTwips: null,
  indentLeft: null,
  indentRight: null,
  indentFirstLine: null,
  indentFirstLineChars: null,
  spaceBefore: null,
  spaceAfter: null,
  spaceBeforeAuto: null,
  spaceAfterAuto: null,
  contextualSpacing: null,
  keepNext: null,
  keepLines: null,
  widowControl: null,
  suppressLineNumbers: null,
  shadingFill: null,
  borders: null,
  borderLines: null,
  tabStops: null,
  dropCap: null,
  pageBreakBefore: false,
}

export function clearParagraphFormatting(editor: Editor): void {
  setParaAttrs(editor, { ...DIRECT_PARA_ATTRS })
}

export function clearAllFormatting(editor: Editor, sub: Editor | null, styles?: StyleMap): void {
  const ed = sub ?? editor
  const { $from, empty } = ed.state.selection
  const chain = ed.chain().focus()
  if (empty && $from.parent.isTextblock)
    chain.setTextSelection({ from: $from.start(), to: $from.end() })
  chain.unsetAllMarks()
  if (empty) chain.setTextSelection($from.pos)
  chain.run()
  if (sub) return
  applyParagraphStyleId(editor, defaultParagraphStyleId(styles) ?? null, null)
  clearParagraphFormatting(editor)
}

export function applyParagraphStyle(
  editor: Editor,
  key: 'p' | 'h1' | 'h2' | 'h3',
  styles?: StyleMap,
): void {
  const level = key === 'p' ? null : Number(key.slice(1))
  const styleId = level ? headingStyleId(styles, level) : defaultParagraphStyleId(styles)
  applyParagraphStyleId(editor, styleId ?? null, level)
}

const DIRECT_MARKS = ['bold', 'italic', 'underline', 'strike'] as const
const DIRECT_TEXT_STYLE_ATTRS = ['color', 'sizeHalfPoints', 'font', 'fontAscii'] as const

export function shedMajorityDirectFormatting(tr: Transaction, pos: number): void {
  const node = tr.doc.nodeAt(pos)
  if (!node?.isTextblock) return
  const total = node.textContent.length
  if (total === 0) return
  const covered = new Map<string, number>()
  node.forEach((child) => {
    if (!child.isText) return
    const len = child.text!.length
    for (const m of child.marks) {
      if ((DIRECT_MARKS as readonly string[]).includes(m.type.name)) {
        covered.set(m.type.name, (covered.get(m.type.name) ?? 0) + len)
      } else if (m.type.name === 'docTextStyle') {
        for (const a of DIRECT_TEXT_STYLE_ATTRS) {
          if (m.attrs[a] != null) covered.set(`ts:${a}`, (covered.get(`ts:${a}`) ?? 0) + len)
        }
      }
    }
  })
  const shed = [...covered].filter(([, n]) => n * 2 > total).map(([k]) => k)
  if (shed.length === 0) return
  const start = pos + 1
  const end = pos + node.nodeSize - 1
  const schema = tr.doc.type.schema
  for (const k of shed) if (!k.startsWith('ts:')) tr.removeMark(start, end, schema.marks[k])
  const attrsToClear = shed.filter((k) => k.startsWith('ts:')).map((k) => k.slice(3))
  if (attrsToClear.length === 0) return
  const type = schema.marks.docTextStyle
  const jobs: Array<{ from: number; to: number; attrs: Record<string, unknown> | null }> = []
  node.forEach((child, offset) => {
    const m = child.marks.find((mm) => mm.type === type)
    if (!m || !attrsToClear.some((a) => m.attrs[a] != null)) return
    const attrs = { ...m.attrs }
    for (const a of attrsToClear) attrs[a] = null
    const keep = Object.values(attrs).some((v) => v != null && v !== false)
    jobs.push({
      from: start + offset,
      to: start + offset + child.nodeSize,
      attrs: keep ? attrs : null,
    })
  })
  for (const job of jobs) {
    tr.removeMark(job.from, job.to, type)
    if (job.attrs) tr.addMark(job.from, job.to, type.create(job.attrs))
  }
}

export function applyParagraphStyleId(
  editor: Editor,
  styleId: string | null,
  headingLevel: number | null,
): void {
  editor
    .chain()
    .focus()
    .command(({ tr, state }) => {
      const { from, to } = tr.selection
      const schema = state.schema
      const targets: Array<{ pos: number; node: PmNode }> = []
      tr.doc.nodesBetween(from, to, (node, pos) => {
        if (!node.isTextblock) return true
        if (
          node.type.name === 'docParagraph' ||
          node.type.name === 'docHeading' ||
          node.type.name === 'docListItem'
        )
          targets.push({ pos, node })
        return false
      })
      for (const { pos, node } of targets) {
        let type = headingLevel
          ? schema.nodes.docHeading
          : node.type.name === 'docHeading'
            ? schema.nodes.docParagraph
            : node.type
        const $p = tr.doc.resolve(pos)
        if (type !== node.type && !$p.parent.canReplaceWith($p.index(), $p.index() + 1, type))
          type = node.type
        const attrs: Record<string, unknown> = { ...node.attrs, styleId }
        if (type === schema.nodes.docHeading) {
          attrs.level = headingLevel ?? node.attrs.level
          attrs.outlineOnly = null
        }
        tr.setNodeMarkup(pos, type === node.type ? undefined : type, attrs)
        shedMajorityDirectFormatting(tr, pos)
      }
      return targets.length > 0
    })
    .run()
}

export function applyGalleryStyle(
  editor: Editor,
  sub: Editor | null,
  info: StyleInfo,
  styles: StyleMap | undefined,
  activeCharStyleId: string | null,
): void {
  if (info.type === 'character') {
    const ed = sub ?? editor
    if (activeCharStyleId === info.styleId) ed.chain().focus().unsetMark('docTextStyle').run()
    else ed.chain().focus().setMark('docTextStyle', { styleId: info.styleId }).run()
    return
  }
  if (sub) return
  const styleId = styles?.has(info.styleId) ? info.styleId : null
  applyParagraphStyleId(editor, styleId, info.headingLevel ?? null)
}

export function activeParaAttrs(editor: Editor): Record<string, unknown> {
  if (editor.isActive('docHeading')) return editor.getAttributes('docHeading')
  if (editor.isActive('docListItem')) return editor.getAttributes('docListItem')
  return editor.getAttributes('docParagraph')
}

export interface TabProps {
  editor: Editor
  hasDoc: boolean
  dropdown: string | null
  setDropdown: SetDropdown
}

const MAX_IMAGE_WIDTH_PX = 620

export async function imageSizeOf(dataUrl: string): Promise<{ width: number; height: number }> {
  return new Promise((resolve, reject) => {
    const img = new Image()
    img.onload = () => resolve({ width: img.naturalWidth, height: img.naturalHeight })
    img.onerror = () => reject(new Error('Failed to read image'))
    img.src = dataUrl
  })
}

export const MAX_TABLE_COLS = 63

export const MAX_TABLE_ROWS = 200

export function insertTableAt(editor: Editor, rows: number, cols: number): void {
  rows = Math.min(MAX_TABLE_ROWS, Math.max(1, Math.round(rows)))
  cols = Math.min(MAX_TABLE_COLS, Math.max(1, Math.round(cols)))
  const table = wordTableModel(
    Array.from({ length: rows }, () => Array.from({ length: cols }, () => wordTableCell(['']))),
    cols,
  )

  const { $from } = editor.state.selection
  for (let depth = $from.depth; depth > 0; depth--) {
    const name = $from.node(depth).type.name
    if (name === 'docTableCell' || name === 'docTableHeader') {
      editor
        .chain()
        .focus()
        .insertContentAt($from.end(depth), [
          { type: 'docNestedTable', attrs: { model: table } },
          { type: 'docParagraph' },
        ])
        .run()
      return
    }
  }
  const node = tableModelToPmNode(table)

  const block = $from.depth > 0 ? $from.node(1) : null
  const at = block?.isTextblock && block.content.size === 0 ? $from.before(1) : null
  const chain = editor.chain().focus()
  if (at == null) chain.insertContent(node).run()
  else
    chain
      .insertContentAt(at, node)
      .command(({ tr }) => {
        tr.setSelection(TextSelection.near(tr.doc.resolve(at + 1)))
        return true
      })
      .run()
}

export async function insertImageFromDataUrl(
  editor: Editor,
  dataUrl: string,
  label = t('ribbonPicture'),
): Promise<boolean> {
  const m = /^data:([^;]+);base64,(.*)$/s.exec(dataUrl)
  if (!m) return false
  const mime = m[1]
  if (!/^image\/(png|jpeg|gif)$/.test(mime)) return false
  try {
    const natural = await imageSizeOf(dataUrl)
    const scale = Math.min(1, MAX_IMAGE_WIDTH_PX / natural.width)
    insertPictureAtSelection(editor, {
      dataUrl,
      base64: m[2],
      mime,
      widthPx: Math.round(natural.width * scale),
      heightPx: Math.round(natural.height * scale),
      label,
    })

    {
      const { doc, selection, schema } = editor.state
      const $after = doc.resolve(Math.min(selection.to, doc.content.size))
      if (!$after.parent.isTextblock) {
        const chain = editor.chain()
        if ($after.nodeAfter?.isTextblock !== true && schema.nodes.docParagraph) {
          chain.insertContentAt($after.pos, { type: 'docParagraph' })
        }
        chain.setTextSelection($after.pos + 1).run()
      }
    }
    return true
  } catch {
    return false
  }
}

export async function insertImageViaDialog(editor: Editor): Promise<void> {
  const picked = await window.desktop.pickImage()
  if (!picked) return
  await insertImageFromDataUrl(
    editor,
    `data:${picked.mime};base64,${picked.base64}`,
    t('ribbonPictureLabel', { name: picked.name }),
  )
}

export const TEXTBOX_WIDTH_EMU = 1800000
export const TEXTBOX_HEIGHT_EMU = 1080000

function emptyTextboxDisplay(widthEmu: number, heightEmu: number): TextboxDisplay {
  return {
    fill: 'FFFFFF',
    borderColor: '000000',
    widthPx: Math.round(widthEmu / 9525),
    heightPx: Math.round(heightEmu / 9525),
    paras: [{ runs: [{ text: '' }] }],
  }
}

export function insertTextboxAt(
  editor: Editor,
  opts?: { widthEmu?: number; heightEmu?: number; atPos?: number },
): number | null {
  const widthEmu = opts?.widthEmu ?? TEXTBOX_WIDTH_EMU
  const heightEmu = opts?.heightEmu ?? TEXTBOX_HEIGHT_EMU
  const xml = buildTextboxParagraphXml({
    widthEmu,
    heightEmu,
    id: Math.floor(Math.random() * 900000) + 100000,
  })
  const content = {
    type: 'docProtected',
    attrs: {
      docxIndex: null,
      blockType: 'passthrough',
      label: t('ribbonTextBox'),
      genXml: xml,
      textboxes: [emptyTextboxDisplay(widthEmu, heightEmu)],
    },
  }

  const { $from } = editor.state.selection
  const position = opts?.atPos ?? ($from.depth > 0 ? $from.after(1) : editor.state.selection.to)
  const inserted = editor.chain().focus().command(({ tr }) => {
    closeHistory(tr)
    return true
  }).insertContentAt(position, content).run()
  return inserted ? position : null
}

export function focusTextboxEditorAt(editor: Editor, pos: number): void {
  const wrapper = editor.view.nodeDOM(pos) as HTMLElement | null
  const box = wrapper?.querySelector('.doc-textbox') as HTMLElement | null
  const sub = box?.querySelector('.doc-textbox-editor') as HTMLElement | null
  if (!box || !sub) return

  box.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }))
  sub.focus()

  // The new box owns focus before it has a local history. Only the original
  // focus session may undo its insertion. Never forward edits to the parent.
  const inner = getActiveSubEditor()
  const original = editor.state.doc
  const node = original.nodeAt(pos)
  if (!inner || inner.view.dom !== sub || !inner.isEmpty || !node?.attrs.textboxes) return
  const disarm = () => {
    sub.removeEventListener('keydown', onUndo, true)
    sub.removeEventListener('blur', disarm)
    inner.off('update', disarm)
  }
  const onUndo = (event: KeyboardEvent) => {
    if (!(event.ctrlKey || event.metaKey) || event.key.toLowerCase() !== 'z' ||
        event.shiftKey || event.altKey || event.isComposing || event.defaultPrevented) return
    disarm()
    if (editor.isDestroyed || !editor.isEditable || editor.state.doc !== original ||
        inner.isDestroyed || !inner.isEmpty || undoDepth(inner.state) || redoDepth(inner.state)) return
    const expected = editor.state.tr.delete(pos, pos + node.nodeSize).doc
    undo(editor.state, (tr) => {
      if (!tr.doc.eq(expected)) return
      event.preventDefault()
      event.stopImmediatePropagation()
      editor.view.dispatch(tr)
      editor.view.focus()
    })
  }
  inner.on('update', disarm)
  sub.addEventListener('blur', disarm)
  sub.addEventListener('keydown', onUndo, true)
}

export const DOC_SHAPE_GROUPS = SHAPE_GALLERY_GROUPS

const DOC_SHAPES = DOC_SHAPE_GROUPS.flatMap((g) => g.shapes)

export function shapeLabel(prst: string): string {
  const def = DOC_SHAPES.find((s) => s.prst === prst)
  return def ? t(def.labelKey as StringKey) : prst
}

export function insertTopLevelBlockAtSelection(editor: Editor, content: JSONContent): boolean {
  const { $from } = editor.state.selection
  const position = $from.depth > 0 ? $from.after(1) : editor.state.selection.to
  return editor.chain().focus().insertContentAt(position, content).run()
}

export function insertShapeAt(
  editor: Editor,
  prst: string,
  opts?: { widthEmu?: number; heightEmu?: number; atPos?: number },
): number | null {
  if (prst in LINE_KINDS) return insertLineAt(editor, prst, opts)
  const widthEmu = opts?.widthEmu ?? 1800000
  const heightEmu = opts?.heightEmu ?? 1080000
  const id = Math.floor(Math.random() * 900000) + 100000
  const xml = buildShapeParagraphXml({
    prst,
    widthEmu,
    heightEmu,
    id,

    fillHex: '4472C4',
    borderHex: '2F5496',
    withTextbox: true,
  })

  const textbox: TextboxDisplay = {
    fill: '4472C4',
    borderColor: '2F5496',
    widthPx: Math.round(widthEmu / 9525),
    heightPx: Math.round(heightEmu / 9525),
    prst,
    shapeId: String(id),
    vAlign: 'center',
    textColor: 'FFFFFF',
    paras: [{ runs: [{ text: '' }], align: 'center' }],
  }
  const content = {
    type: 'docProtected',
    attrs: {
      docxIndex: null,
      blockType: 'passthrough',
      label: t('ribbonShapeLabel', { name: shapeLabel(prst) }),
      genXml: xml,
      textboxes: [textbox],
    },
  }
  const { $from } = editor.state.selection
  const position = opts?.atPos ?? ($from.depth > 0 ? $from.after(1) : editor.state.selection.to)
  return editor.chain().focus().insertContentAt(position, content).run() ? position : null
}

const LINE_HEIGHT_EMU = 114300

function insertLineAt(
  editor: Editor,
  kind: string,
  opts?: { widthEmu?: number; heightEmu?: number; atPos?: number },
): number | null {
  const widthEmu = opts?.widthEmu ?? 1800000
  const heightEmu = isStraightLineKind(kind) ? LINE_HEIGHT_EMU : (opts?.heightEmu ?? 1080000)
  const xml = buildLineParagraphXml({
    kind,
    widthEmu,
    heightEmu,
    id: Math.floor(Math.random() * 900000) + 100000,
    colorHex: '000000',
  })

  const textbox: TextboxDisplay = {
    borderColor: '000000',
    widthPx: Math.round(widthEmu / 9525),
    heightPx: Math.round(heightEmu / 9525),
    prst: kind,
    paras: [],
    readOnly: true,
    insetTopPx: 0,
    insetRightPx: 0,
    insetBottomPx: 0,
    insetLeftPx: 0,
  }
  const content = {
    type: 'docProtected',
    attrs: {
      docxIndex: null,
      blockType: 'passthrough',
      label: t('ribbonShapeLabel', { name: shapeLabel(kind) }),
      genXml: xml,
      textboxes: [textbox],
    },
  }
  const { $from } = editor.state.selection
  const position = opts?.atPos ?? ($from.depth > 0 ? $from.after(1) : editor.state.selection.to)
  return editor.chain().focus().insertContentAt(position, content).run() ? position : null
}

const WORDART_WIDTH_EMU = 2700000
const WORDART_HEIGHT_EMU = 720000

export function insertWordArtAt(editor: Editor, preset: WordArtPreset): void {

  const solidHex = wordArtSolidColor(preset).replace('#', '')
  const xml = buildWordArtParagraphXml({
    colorHex: solidHex,
    italic: preset.italic,
    widthEmu: WORDART_WIDTH_EMU,
    heightEmu: WORDART_HEIGHT_EMU,
    id: Math.floor(Math.random() * 900000) + 100000,
  })
  const textbox: TextboxDisplay = {

    widthPx: Math.round(WORDART_WIDTH_EMU / 9525),
    heightPx: Math.round(WORDART_HEIGHT_EMU / 9525),
    wordArtId: preset.id,
    paras: [
      {
        runs: [
          {
            text: t('ribbonWordArtDefaultText'),
            color: solidHex,
            bold: true,
            italic: preset.italic,
            sizeHalfPoints: 72,
          },
        ],
        align: 'center',
      },
    ],
  }

  insertTopLevelBlockAtSelection(editor, {
    type: 'docProtected',
    attrs: {
      docxIndex: null,
      blockType: 'passthrough',
      label: t('ribbonWordArtLabel', { name: t(preset.nameKey as StringKey) }),
      genXml: xml,
      textboxes: [textbox],
    },
  })
}

export function insertPageBreakAt(editor: Editor): void {
  insertPageBreak(editor)
}

export function insertBlankPageAt(editor: Editor): void {
  editor
    .chain()
    .focus()
    .insertContent({ type: 'docParagraph', attrs: { pageBreakBefore: true } })
    .run()

  const { doc, selection } = editor.state
  const isBlankBreak = (index: number): boolean => {
    if (index < 0 || index >= doc.childCount) return false
    const n = doc.child(index)
    return n.type.name === 'docParagraph' && n.childCount === 0 && n.attrs.pageBreakBefore === true
  }
  const caretIndex = selection.$to.index(0)
  const blankIndex = isBlankBreak(caretIndex)
    ? caretIndex
    : isBlankBreak(caretIndex - 1)
      ? caretIndex - 1
      : -1
  if (blankIndex < 0) return
  let blankPos = 0
  for (let i = 0; i < blankIndex; i++) blankPos += doc.child(i).nodeSize

  editor.commands.setTextSelection(blankPos + 1)
  const followIndex = blankIndex + 1
  if (followIndex >= doc.childCount) return
  const follow = doc.child(followIndex)
  const followPos = blankPos + doc.child(blankIndex).nodeSize
  if ('pageBreakBefore' in follow.attrs) {
    if (!follow.attrs.pageBreakBefore) {
      editor.view.dispatch(
        editor.state.tr.setNodeMarkup(followPos, undefined, {
          ...follow.attrs,
          pageBreakBefore: true,
        }),
      )
    }
    return
  }

  const spacer = editor.state.schema.nodes.docParagraph!.createAndFill({ pageBreakBefore: true })
  if (spacer) editor.view.dispatch(editor.state.tr.insert(followPos, spacer))
}

export interface InsertTabProps extends TabProps {
  header: HeaderFooter | null
  onHeader: (next: HeaderFooter) => void
  footer: HeaderFooter | null
  onFooter: (next: HeaderFooter) => void

  onPageNumFormat: () => void

  onInsertField: (instr: string) => void

  onHfEdit: (kind: 'header' | 'footer') => void

  canComment: boolean
  onNewComment: () => void

  isProtected: boolean
  commentsAllowed: boolean

  onTableInserted: () => void
}

export const AI_REWRITE_ACK_KEY = 'docs-ai-rewrite-ack'

export type { BalloonMode, RevisionDisplayMode }

interface ReviewTabProps extends TabProps {
  onAiPreset: (instruction: string) => void
  commentCount: number

  openCommentCount: number
  resolvedCommentCount: number
  onShowComments: () => void

  canComment: boolean
  onNewComment: () => void

  commentAtCaret: boolean
  onDeleteComment: () => void
  onDeleteAllComments: (resolvedOnly: boolean) => void
  onGotoComment: (dir: 1 | -1) => void
  trackChanges: boolean
  onTrackChanges: (on: boolean) => void

  spellcheck: boolean
  onSpellcheck: (on: boolean) => void
  revisionDisplay: RevisionDisplayMode
  onRevisionDisplay: (mode: RevisionDisplayMode) => void

  balloonMode: BalloonMode
  onBalloonMode: (mode: BalloonMode) => void

  onTrackChangesOptions: () => void
  revisionCount: number
  onAcceptRevision: (scope: RevisionScope) => void
  onRejectRevision: (scope: RevisionScope) => void
  onGotoRevision: (dir: 1 | -1) => void

  revisionFilter: RevisionFilter
  onRevisionFilter: (filter: RevisionFilter) => void

  revisionAuthors: string[]
  showReviewPane: boolean
  onToggleReviewPane: () => void

  isProtected: boolean

  commentsAllowed: boolean

  trackChangesForced: boolean

  protectActive: boolean
  onProtectDoc: () => void
  onCompare: () => void
}

export function ReviewTab({
  editor,
  hasDoc,
  dropdown,
  setDropdown,
  onAiPreset,
  commentCount,
  openCommentCount,
  resolvedCommentCount,
  onShowComments,
  canComment,
  onNewComment,
  commentAtCaret,
  onDeleteComment,
  onDeleteAllComments,
  onGotoComment,
  trackChanges,
  onTrackChanges,
  spellcheck,
  onSpellcheck,
  revisionDisplay,
  onRevisionDisplay,
  balloonMode,
  onBalloonMode,
  onTrackChangesOptions,
  revisionCount,
  onAcceptRevision,
  onRejectRevision,
  onGotoRevision,
  revisionFilter,
  onRevisionFilter,
  revisionAuthors,
  showReviewPane,
  onToggleReviewPane,
  isProtected,
  commentsAllowed,
  trackChangesForced,
  protectActive,
  onProtectDoc,
  onCompare,
}: ReviewTabProps) {
  const { t } = useI18n()
  const unknownAuthor = t('editorUnknownAuthor')
  const hasSelection = !!editor && !editor.state.selection.empty
  const toggleAuthor = (author: string) =>
    onRevisionFilter({
      ...revisionFilter,
      hiddenAuthors: revisionFilter.hiddenAuthors.includes(author)
        ? revisionFilter.hiddenAuthors.filter((a) => a !== author)
        : [...revisionFilter.hiddenAuthors, author],
    })
  const revisionMenu = (action: 'accept' | 'reject', onPick: (scope: RevisionScope) => void) => {
    const key = (suffix: string) =>
      `${action === 'accept' ? 'ribbonAccept' : 'ribbonReject'}${suffix}` as StringKey
    const pick = (scope: RevisionScope) => () => {
      onPick(scope)
      setDropdown(() => null)
    }
    return (
      <div data-rb-panel="" className="layout-menu as-v2-menu" role="menu">
        <button onClick={pick('next')}>{t(key('Next'))}</button>
        <button onClick={pick('all')}>{t(key('All'))}</button>
        <button onClick={pick('shown')}>{t(key('Shown'))}</button>
        <button disabled={!hasSelection} onClick={pick('selection')}>
          {t(key('Selection'))}
        </button>
        {revisionAuthors.length > 1 && <div className="rb-menu-sep" />}
        {revisionAuthors.length > 1 &&
          revisionAuthors.map((author) => (
            <button key={author} onClick={pick({ author })}>
              {t(key('By'), { author: author || unknownAuthor })}
            </button>
          ))}
      </div>
    )
  }

  const confirmAiRewrite = () => {
    if (localStorage.getItem(AI_REWRITE_ACK_KEY) === '1') return true
    if (!window.confirm(t('ribbonAiRewriteConfirm'))) return false
    localStorage.setItem(AI_REWRITE_ACK_KEY, '1')
    return true
  }

  const hasRangeSelection = () => !editor.state.selection.empty
  return (
    <>

      <div className="ribbon-group">
        <div className="ribbon-group-items">
          <button
            className="rb-big"
            disabled={!hasDoc}
            data-tip={`${t('ribbonEditorTip')} — ${t('ribbonAiCreditNote')}`}
            onClick={() => {
              if (hasRangeSelection()) onAiPreset(t('ribbonEditorSelectionPrompt'))
              else if (confirmAiRewrite()) onAiPreset(t('ribbonEditorPrompt'))
            }}
          >
            <span className="rb-big-icon">
              <V2Icon name="review" size={BIG} />
            </span>
            <span>{t('ribbonEditorBtn')}</span>
          </button>
          <button
            className={`rb-big rb-spellcheck-toggle ${spellcheck ? 'active' : ''}`}
            disabled={!hasDoc}
            aria-pressed={spellcheck}
            data-tip={t('ribbonSpellcheckTip')}
            onClick={() => onSpellcheck(!spellcheck)}
          >
            <span className="rb-big-icon">
              <IconSpellcheck size={BIG} />
            </span>
            <span>{t('ribbonSpellcheckBtn')}</span>
          </button>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupProofing')}</div>
      </div>

      <div className="ribbon-sep" />

      <div className="ribbon-group">
        <div className="ribbon-group-items">
          <div className="rb-split-wrap">
            <button
              className="rb-big"
              disabled={!hasDoc}
              data-tip={`${t('ribbonTranslateTip')} — ${t('ribbonAiCreditNote')}`}
              onClick={() => toggleDropdown(setDropdown, 'translate')}
            >
              <span className="rb-big-icon">
                <V2Icon name="translate" size={BIG} />
                <IconCaret />
              </span>
              <span>{t('ribbonTranslate')}</span>
            </button>
            {dropdown === 'translate' && (
              <div data-rb-panel="" className="layout-menu as-v2-menu" role="menu">
                {TRANSLATE_LANGS.map(({ code }) => (
                  <button
                    key={code}
                    onClick={() => {
                      setDropdown(() => null)
                      if (hasRangeSelection()) {
                        onAiPreset(
                          t('ribbonTranslateSelectionPrompt', { lang: t(ribbonLangKey(code)) }),
                        )
                      } else if (confirmAiRewrite()) {
                        onAiPreset(t('ribbonTranslatePrompt', { lang: t(ribbonLangKey(code)) }))
                      }
                    }}
                  >
                    {t('ribbonTranslateTo', { lang: t(ribbonLangKey(code)) })}
                  </button>
                ))}
              </div>
            )}
          </div>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupLanguage')}</div>
      </div>

      <div className="ribbon-sep" />

      <div className="ribbon-group">
        <div className="ribbon-group-items">
          <button
            className="rb-big"
            disabled={!hasDoc || !canComment || (isProtected && !commentsAllowed)}
            data-tip={canComment ? t('ribbonNewCommentTip') : t('ribbonNewCommentSelectTip')}
            onClick={onNewComment}
          >
            <span className="rb-big-icon">
              <IconComment size={BIG} />
            </span>
            <span>{t('ribbonNewComment')}</span>
          </button>
          <div className="rb-split-wrap">
            <button
              className="rb-big"
              disabled={!hasDoc || commentCount === 0 || (isProtected && !commentsAllowed)}
              data-tip={t('ribbonDeleteCommentTip')}
              onClick={() => toggleDropdown(setDropdown, 'deleteComment')}
            >
              <span className="rb-big-icon">
                <IconTrash size={BIG} />
                <IconCaret />
              </span>
              <span>{t('ribbonDeleteComment')}</span>
            </button>
            {dropdown === 'deleteComment' && (
              <div data-rb-panel="" className="layout-menu as-v2-menu" role="menu">
                <button
                  disabled={!commentAtCaret}
                  onClick={() => {
                    onDeleteComment()
                    setDropdown(() => null)
                  }}
                >
                  {t('ribbonDeleteComment')}
                </button>
                <button
                  disabled={resolvedCommentCount === 0}
                  onClick={() => {
                    onDeleteAllComments(true)
                    setDropdown(() => null)
                  }}
                >
                  {t('ribbonDeleteResolvedComments')}
                </button>
                <button
                  onClick={() => {
                    onDeleteAllComments(false)
                    setDropdown(() => null)
                  }}
                >
                  {t('ribbonDeleteAllComments')}
                </button>
              </div>
            )}
          </div>
          <div className="rb-col">
            <button
              className="rb-small"
              disabled={!hasDoc || openCommentCount === 0}
              data-tip={t('ribbonPrevCommentTip')}
              onClick={() => onGotoComment(-1)}
            >
              <IconCommentPrev size={16} />
              <span>{t('ribbonPrevComment')}</span>
            </button>
            <button
              className="rb-small"
              disabled={!hasDoc || openCommentCount === 0}
              data-tip={t('ribbonNextCommentTip')}
              onClick={() => onGotoComment(1)}
            >
              <IconCommentNext size={16} />
              <span>{t('ribbonNextComment')}</span>
            </button>
            <button
              className="rb-small"
              disabled={!hasDoc}
              data-tip={t('ribbonShowCommentsTip', { count: commentCount })}
              onClick={onShowComments}
            >
              <IconComments size={16} />
              <span>{t('ribbonShowComments')}</span>
            </button>
          </div>
          <button
            className="rb-big"
            disabled={!hasDoc || openCommentCount === 0}
            data-tip={`${t('ribbonAiCommentsTip', { count: openCommentCount })} — ${t('ribbonAiCreditNote')}`}
            onClick={() => onAiPreset(t('ribbonAiCommentsPrompt'))}
          >
            <span className="rb-big-icon">
              <V2Icon name="sparkles" size={BIG} />
            </span>
            <span>{t('ribbonAiComments')}</span>
          </button>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupComments')}</div>
      </div>

      <div className="ribbon-sep" />

      <div className="ribbon-group">
        <div className="ribbon-group-items">
          <button
            className={`rb-big ${trackChanges ? 'active' : ''}`}
            disabled={!hasDoc || isProtected || trackChangesForced}
            data-tip={t('ribbonTrackChangesTip')}
            onClick={() => onTrackChanges(!trackChanges)}
          >
            <span className="rb-big-icon">
              <IconTrackChanges size={BIG} />
            </span>
            <span>{t('ribbonTrackChanges')}</span>
          </button>
          <div className="rb-col">
            <div className="rb-split-wrap">
              <button
                className="rb-small"
                disabled={!hasDoc || revisionCount === 0 || isProtected || trackChangesForced}
                data-tip={t('ribbonAcceptTip', { count: revisionCount })}
                onClick={() => toggleDropdown(setDropdown, 'acceptRev')}
              >
                <IconAccept size={16} />
                <span>{t('ribbonAccept')}</span>
                <IconCaret />
              </button>
              {dropdown === 'acceptRev' && revisionMenu('accept', onAcceptRevision)}
            </div>
            <div className="rb-split-wrap">
              <button
                className="rb-small"
                disabled={!hasDoc || revisionCount === 0 || isProtected || trackChangesForced}
                data-tip={t('ribbonRejectTip', { count: revisionCount })}
                onClick={() => toggleDropdown(setDropdown, 'rejectRev')}
              >
                <IconReject size={16} />
                <span>{t('ribbonReject')}</span>
                <IconCaret />
              </button>
              {dropdown === 'rejectRev' && revisionMenu('reject', onRejectRevision)}
            </div>
            <button
              className={`rb-small ${showReviewPane ? 'active' : ''}`}
              disabled={!hasDoc}
              data-tip={t('ribbonReviewingPaneTip')}
              onClick={onToggleReviewPane}
            >
              <IconNavPane size={16} />
              <span>{t('ribbonReviewingPane')}</span>
            </button>
          </div>
          <div className="rb-col">
            <div className="rb-split-wrap">
              <button
                className={`rb-small ${revisionDisplay === 'none' || revisionDisplay === 'original' ? 'active' : ''}`}
                disabled={!hasDoc}
                data-tip={t('ribbonRevDisplayTip')}
                onClick={() => toggleDropdown(setDropdown, 'revDisplay')}
              >
                <IconReadMode size={16} />
                <span>{t('ribbonRevDisplay')}</span>
                <IconCaret />
              </button>
              {dropdown === 'revDisplay' && (
                <div data-rb-panel="" className="layout-menu as-v2-menu" role="menu">
                  {(
                    [
                      ['simple', t('ribbonRevDisplaySimple')],
                      ['all', t('ribbonRevDisplayAll')],
                      ['none', t('ribbonRevDisplayNone')],
                      ['original', t('ribbonRevDisplayOriginal')],
                    ] as Array<[RevisionDisplayMode, string]>
                  ).map(([mode, label]) => (
                    <button
                      key={mode}
                      role="menuitemradio"
                      aria-checked={revisionDisplay === mode}
                      onClick={() => {
                        onRevisionDisplay(mode)
                        setDropdown(() => null)
                      }}
                    >
                      <span className="as-v2-menu-check">
                        {revisionDisplay === mode ? <V2Icon name="check" size={14} /> : null}
                      </span>
                      {label}
                    </button>
                  ))}
                  <div className="rb-menu-sep" />
                  <div className="layout-menu-head">{t('ribbonMarkupShow')}</div>
                  <button
                    role="menuitemcheckbox"
                    aria-checked={revisionFilter.insDel}
                    onClick={() =>
                      onRevisionFilter({ ...revisionFilter, insDel: !revisionFilter.insDel })
                    }
                  >
                    <span className="as-v2-menu-check">
                      {revisionFilter.insDel ? <V2Icon name="check" size={14} /> : null}
                    </span>
                    {t('ribbonMarkupInsDel')}
                  </button>
                  <button
                    role="menuitemcheckbox"
                    aria-checked={revisionFilter.format}
                    onClick={() =>
                      onRevisionFilter({ ...revisionFilter, format: !revisionFilter.format })
                    }
                  >
                    <span className="as-v2-menu-check">
                      {revisionFilter.format ? <V2Icon name="check" size={14} /> : null}
                    </span>
                    {t('ribbonMarkupFormatting')}
                  </button>
                  {revisionAuthors.length > 0 && (
                    <div className="layout-menu-head">{t('ribbonMarkupPeople')}</div>
                  )}
                  {revisionAuthors.map((author) => (
                    <button
                      key={author}
                      role="menuitemcheckbox"
                      aria-checked={!revisionFilter.hiddenAuthors.includes(author)}
                      onClick={() => toggleAuthor(author)}
                    >
                      <span className="as-v2-menu-check">
                        {revisionFilter.hiddenAuthors.includes(author) ? null : (
                          <V2Icon name="check" size={14} />
                        )}
                      </span>
                      {author || unknownAuthor}
                    </button>
                  ))}
                  <div className="layout-menu-head">{t('ribbonMarkupBalloons')}</div>
                  {(
                    [
                      ['revisions', t('ribbonBalloonsRevisions')],
                      ['inline', t('ribbonBalloonsInline')],
                      ['comments', t('ribbonBalloonsComments')],
                    ] as Array<[BalloonMode, string]>
                  ).map(([mode, label]) => (
                    <button
                      key={mode}
                      role="menuitemradio"
                      aria-checked={balloonMode === mode}
                      onClick={() => {
                        onBalloonMode(mode)
                        setDropdown(() => null)
                      }}
                    >
                      <span className="as-v2-menu-check">
                        {balloonMode === mode ? <V2Icon name="check" size={14} /> : null}
                      </span>
                      {label}
                    </button>
                  ))}
                  <div className="rb-menu-sep" />
                  <button
                    data-testid="tc-options"
                    onClick={() => {
                      onTrackChangesOptions()
                      setDropdown(() => null)
                    }}
                  >
                    <span className="as-v2-menu-check" />
                    {t('ribbonTcOptions')}
                  </button>
                </div>
              )}
            </div>
            <button
              className="rb-small"
              disabled={!hasDoc || revisionCount === 0}
              data-tip={t('ribbonPrevChangeTip')}
              onClick={() => onGotoRevision(-1)}
            >
              <IconUndo size={16} />
              <span>{t('ribbonPrevChange')}</span>
            </button>
            <button
              className="rb-small"
              disabled={!hasDoc || revisionCount === 0}
              data-tip={t('ribbonNextChangeTip')}
              onClick={() => onGotoRevision(1)}
            >
              <IconRedo size={16} />
              <span>{t('ribbonNextChange')}</span>
            </button>
          </div>
          <button
            className="rb-big"
            disabled={!hasDoc || revisionCount === 0}
            data-tip={`${t('ribbonAiRevisionsTip', { count: revisionCount })} — ${t('ribbonAiCreditNote')}`}
            onClick={() => onAiPreset(t('ribbonAiRevisionsPrompt'))}
          >
            <span className="rb-big-icon">
              <V2Icon name="wand" size={BIG} />
            </span>
            <span>{t('ribbonAiRevisions')}</span>
          </button>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupTracking')}</div>
      </div>

      <div className="ribbon-sep" />

      <div className="ribbon-group">
        <div className="ribbon-group-items">
          <button
            className="rb-big"
            disabled={!hasDoc}
            data-tip={t('ribbonCompareTip')}
            onClick={onCompare}
          >
            <span className="rb-big-icon">
              <IconCompare size={BIG} />
            </span>
            <span>{t('ribbonCompare')}</span>
          </button>
        </div>
        <div className="ribbon-group-label">{t('ribbonCompare')}</div>
      </div>

      <div className="ribbon-sep" />

      <div className="ribbon-group">
        <div className="ribbon-group-items">
          <button
            className={`rb-big ${protectActive ? 'active' : ''}`}
            disabled={!hasDoc}
            title={t('ribbonProtectDocTip')}
            onClick={onProtectDoc}
          >
            <span className="rb-big-icon">
              <IconLock size={BIG} />
            </span>
            <span>{t('ribbonProtectDoc')}</span>
          </button>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupProtect')}</div>
      </div>
    </>
  )
}

export type ViewMode = 'print' | 'web' | 'outline'

interface ViewTabProps {
  hasDoc: boolean

  filePath: string | null
  zoom: number
  onZoom: (zoom: number) => void
  onZoomFit: (mode: 'width' | 'page' | 'multi') => void
  onZoomDialog: () => void
  darkPage: boolean
  onDarkPage: (v: boolean) => void
  showRuler: boolean
  onShowRuler: (v: boolean) => void
  showNav: boolean
  onShowNav: (v: boolean) => void
  viewMode: ViewMode
  onViewMode: (mode: ViewMode) => void
  readMode: boolean
  onReadMode: (v: boolean) => void
  showGrid: boolean
  onShowGrid: (v: boolean) => void
  splitView: boolean
  onSplitView: (v: boolean) => void
  onPagePreview: () => void
}

export function ViewTab({
  hasDoc,
  filePath,
  zoom,
  onZoom,
  onZoomFit,
  onZoomDialog,
  darkPage,
  onDarkPage,
  showRuler,
  onShowRuler,
  showNav,
  onShowNav,
  viewMode,
  onViewMode,
  readMode,
  onReadMode,
  showGrid,
  onShowGrid,
  splitView,
  onSplitView,
  onPagePreview,
}: ViewTabProps) {
  const { t } = useI18n()
  const [winMenuOpen, setWinMenuOpen] = useState(false)
  const [windows, setWindows] = useState<DocsTabInfo[]>([])

  const winMenuRef = useRef<HTMLDivElement>(null)

  const toggleWinMenu = async () => {
    if (!winMenuOpen) setWindows(await window.desktop.listDocsTabs())
    setWinMenuOpen((v) => !v)
  }

  useDismissablePopover(winMenuOpen, () => setWinMenuOpen(false), {
    escape: true,
    inside: () => [winMenuRef.current],
  })

  return (
    <>
      <div className="ribbon-group">
        <div className="ribbon-group-items">
          <button
            className={`rb-big ${viewMode === 'print' && !readMode ? 'active' : ''}`}
            disabled={!hasDoc}
            data-tip={t('ribbonPrintLayoutTip')}
            onClick={() => {
              onViewMode('print')
              onReadMode(false)
            }}
          >
            <span className="rb-big-icon">
              <IconPrintLayout size={BIG} />
            </span>
            <span>{t('ribbonPrintLayout')}</span>
          </button>
          <button
            className={`rb-big ${viewMode === 'web' ? 'active' : ''}`}
            disabled={!hasDoc}
            data-tip={t('ribbonWebLayoutTip')}
            onClick={() => onViewMode(viewMode === 'web' ? 'print' : 'web')}
          >
            <span className="rb-big-icon">
              <IconWebLayout size={BIG} />
            </span>
            <span>{t('ribbonWebLayout')}</span>
          </button>
          <button
            className={`rb-big ${viewMode === 'outline' ? 'active' : ''}`}
            disabled={!hasDoc}
            data-tip={t('ribbonOutlineViewTip')}
            onClick={() => onViewMode(viewMode === 'outline' ? 'print' : 'outline')}
          >
            <span className="rb-big-icon">
              <IconOutlineView size={BIG} />
            </span>
            <span>{t('ribbonOutlineView')}</span>
          </button>
          <button
            className={`rb-big ${readMode ? 'active' : ''}`}
            disabled={!hasDoc}
            data-tip={t('ribbonReadModeTip')}
            onClick={() => onReadMode(!readMode)}
          >
            <span className="rb-big-icon">
              <IconReadMode size={BIG} />
            </span>
            <span>{t('ribbonReadMode')}</span>
          </button>
          <button
            className="rb-big"
            disabled={!hasDoc || viewMode !== 'print' || readMode}
            data-tip={t('ribbonPagePreviewTip')}
            onClick={onPagePreview}
          >
            <span className="rb-big-icon">
              <IconWholePage size={BIG} />
            </span>
            <span>{t('ribbonPagePreview')}</span>
          </button>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupViews')}</div>
      </div>

      <div className="ribbon-sep" />
      <div className="ribbon-group">
        <div className="ribbon-group-items">
          <button
            className="rb-big"
            disabled={!hasDoc}
            data-tip={t('ribbonZoomDialogTip')}
            onClick={onZoomDialog}
          >
            <span className="rb-big-icon">
              <IconZoom size={BIG} />
            </span>
            <span>{t('ribbonZoomDialog')}</span>
          </button>
          <button
            className="rb-big"
            disabled={!hasDoc}
            data-tip={t('ribbonZoomOut')}
            onClick={() => onZoom(stepDocsZoom(zoom, -1))}
          >
            <span className="rb-big-icon">
              <IconZoomOut size={BIG} />
            </span>
            <span>{t('ribbonZoomOut')}</span>
          </button>
          <button
            className="rb-big"
            disabled={!hasDoc}
            data-tip={t('ribbonZoomIn')}
            onClick={() => onZoom(stepDocsZoom(zoom, 1))}
          >
            <span className="rb-big-icon">
              <IconZoomIn size={BIG} />
            </span>
            <span>{t('ribbonZoomIn')}</span>
          </button>
          <button
            className={`rb-big ${zoom === 100 ? 'active' : ''}`}
            disabled={!hasDoc}
            data-tip={t('ribbonZoom100Tip')}
            aria-label={t('ribbonZoom100Tip')}
            onClick={() => onZoom(100)}
          >
            <span className="rb-big-icon">
              <IconZoom100 size={BIG} />
            </span>
            <span>100%</span>
          </button>
          <button
            className="rb-big"
            disabled={!hasDoc}
            data-tip={t('ribbonPageWidthTip')}
            onClick={() => onZoomFit('width')}
          >
            <span className="rb-big-icon">
              <IconPageWidth size={BIG} />
            </span>
            <span>{t('ribbonPageWidth')}</span>
          </button>
          <button
            className="rb-big"
            disabled={!hasDoc}
            data-tip={t('ribbonWholePageTip')}
            onClick={() => onZoomFit('page')}
          >
            <span className="rb-big-icon">
              <IconWholePage size={BIG} />
            </span>
            <span>{t('ribbonWholePage')}</span>
          </button>
          <button
            className="rb-big"
            disabled={!hasDoc}
            data-tip={t('ribbonMultiPageTip')}
            onClick={() => onZoomFit('multi')}
          >
            <span className="rb-big-icon">
              <IconMultiPage size={BIG} />
            </span>
            <span>{t('ribbonMultiPage')}</span>
          </button>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupZoom')}</div>
      </div>

      <div className="ribbon-sep" />

      <div className="ribbon-group">
        <div className="ribbon-group-items">
          <button
            className={`rb-big ${darkPage ? 'active' : ''}`}
            data-tip={t('ribbonDarkModeTip')}
            onClick={() => onDarkPage(!darkPage)}
          >
            <span className="rb-big-icon">
              <IconMoon size={BIG} />
            </span>
            <span>{t('ribbonDarkMode')}</span>
          </button>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupAppearance')}</div>
      </div>

      <div className="ribbon-sep" />

      <div className="ribbon-group">
        <div className="ribbon-group-items">
          <button
            className={`rb-big ${showRuler ? 'active' : ''}`}
            disabled={!hasDoc}
            data-tip={t('ribbonRulerTip')}
            onClick={() => onShowRuler(!showRuler)}
          >
            <span className="rb-big-icon">
              <IconRuler size={BIG} />
            </span>
            <span>{t('ribbonRuler')}</span>
          </button>
          <button
            className={`rb-big ${showGrid ? 'active' : ''}`}
            disabled={!hasDoc}
            data-tip={t('ribbonGridlinesTip')}
            onClick={() => onShowGrid(!showGrid)}
          >
            <span className="rb-big-icon">
              <IconGridlines size={BIG} />
            </span>
            <span>{t('ribbonGridlines')}</span>
          </button>
          <button
            className={`rb-big ${showNav ? 'active' : ''}`}
            disabled={!hasDoc}
            data-tip={t('ribbonNavPaneTip')}
            onClick={() => onShowNav(!showNav)}
          >
            <span className="rb-big-icon">
              <IconNavPane size={BIG} />
            </span>
            <span>{t('ribbonNavPane')}</span>
          </button>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupShow')}</div>
      </div>

      <div className="ribbon-sep" />

      <div className="ribbon-group">
        <div className="ribbon-group-items">
          <button
            className="rb-big"
            data-tip={t('ribbonNewTabTip')}
            onClick={() => void window.desktop.openNewTab(filePath)}
          >
            <span className="rb-big-icon">
              <IconNewWindow size={BIG} />
            </span>
            <span>{t('ribbonNewTab')}</span>
          </button>
          <button
            className={`rb-big ${splitView ? 'active' : ''}`}
            disabled={!hasDoc}
            data-tip={t('ribbonSplitTip')}
            onClick={() => onSplitView(!splitView)}
          >
            <span className="rb-big-icon">
              <IconSplit size={BIG} />
            </span>
            <span>{t('ribbonSplit')}</span>
          </button>
          <div className="rb-split-wrap" ref={winMenuRef}>
            <button
              className="rb-big"
              data-tip={t('ribbonSwitchTabsTip')}
              onClick={() => void toggleWinMenu()}
            >
              <span className="rb-big-icon">
                <IconSwitchWindows size={BIG} />
                <IconCaret />
              </span>
              <span>{t('ribbonSwitchTabs')}</span>
            </button>
            {winMenuOpen && (
              <div data-rb-panel="" className="layout-menu align-right as-v2-menu" role="menu">
                {windows.map((w) => (
                  <button
                    key={w.id}
                    role="menuitemradio"
                    aria-checked={w.focused}
                    onClick={() => {
                      void window.desktop.focusDocsTab(w.id)
                      setWinMenuOpen(false)
                    }}
                  >
                    <span className="as-v2-menu-check">
                      {w.focused ? <V2Icon name="check" size={14} /> : null}
                    </span>
                    {w.title || 'Neuprose Docs'}
                  </button>
                ))}
              </div>
            )}
          </div>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupWindow')}</div>
      </div>
    </>
  )
}

interface DrawTabProps {
  hasDoc: boolean
  dropdown: string | null
  setDropdown: SetDropdown
  tool: InkTool
  onTool: (tool: InkTool) => void
  presets: InkPreset[]
  activeId: string
  onPresets: (presets: InkPreset[]) => void
  onActivate: (id: string) => void
  annotationCount: number
  onClearAll: () => void
}

function PenGlyph({ kind, size = 24 }: { kind: InkPenKind; size?: number }) {
  if (kind === 'highlighter') return <IconHighlighterPen size={size} />
  if (kind === 'pencil') return <IconPencilInk size={size} />
  return <IconPen size={size} />
}

export function DrawTab({
  hasDoc,
  dropdown,
  setDropdown,
  tool,
  onTool,
  presets,
  activeId,
  onPresets,
  onActivate,
  annotationCount,
  onClearAll,
}: DrawTabProps) {
  const { t } = useI18n()
  const active = presets.find((p) => p.id === activeId) ?? presets[0]
  const drawing = isPenKind(tool)
  const kindLabel = (kind: InkPenKind) =>
    kind === 'highlighter'
      ? t('ribbonHighlighter')
      : kind === 'pencil'
        ? t('ribbonPencil')
        : t('ribbonPen')
  const update = (id: string, patch: Partial<InkPreset>) =>
    onPresets(presets.map((p) => (p.id === id ? { ...p, ...patch } : p)))
  const remove = (id: string) => {
    const rest = presets.filter((p) => p.id !== id)
    onPresets(rest)
    if (id === activeId) {
      onActivate(rest[0].id)
      if (drawing) onTool(rest[0].kind)
    }
    setDropdown(() => null)
  }
  const add = (kind: InkPenKind) => {
    const preset = newInkPreset(kind)
    onPresets([...presets, preset])
    onActivate(preset.id)
    onTool(kind)
    setDropdown(() => null)
  }

  const pickSlot = (preset: InkPreset) => {
    if (drawing && preset.id === activeId) {
      toggleDropdown(setDropdown, `inkPen:${preset.id}`)
      return
    }
    onActivate(preset.id)
    onTool(preset.kind)
  }

  return (
    <>
      <div className="ribbon-group">
        <div className="ribbon-group-items rb-col">
          <button
            className={`rb-small ${drawing ? 'active' : ''}`}
            disabled={!hasDoc}
            data-tip={t('ribbonInkDrawTip')}
            onClick={() => onTool(drawing ? 'select' : active.kind)}
          >
            <span style={drawing ? { color: `#${active.color}` } : undefined}>
              <PenGlyph kind={active.kind} size={16} />
            </span>
            <span>{t('ribbonInkDraw')}</span>
          </button>
          <button
            className={`rb-small ${tool === 'eraser' ? 'active' : ''}`}
            disabled={!hasDoc}
            data-tip={t('ribbonEraserTip')}
            onClick={() => onTool(tool === 'eraser' ? 'select' : 'eraser')}
          >
            <IconEraser size={16} />
            <span>{t('ribbonEraser')}</span>
          </button>
          <button
            className="rb-small"
            disabled={!hasDoc || annotationCount === 0}
            data-tip={t('ribbonClearAllTip')}
            onClick={onClearAll}
          >
            <IconTrash size={16} />
            <span>{t('ribbonClearAll')}</span>
          </button>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupDrawingTools')}</div>
      </div>
      <div className="ribbon-sep" />
      <div className="ribbon-group">
        <div className="ribbon-group-items ink-pens">
          {presets.map((preset) => {
            const armed = drawing && preset.id === activeId
            const open = dropdown === `inkPen:${preset.id}`
            const widths = widthsFor(preset.kind)
            const colors = colorsFor(preset.kind)
            return (
              <div key={preset.id} className="rb-split-wrap">
                <button
                  className={`ink-pen-slot ${armed ? 'active' : ''}`}
                  disabled={!hasDoc}
                  data-tip={`${kindLabel(preset.kind)} · #${preset.color}`}
                  aria-label={kindLabel(preset.kind)}
                  onClick={() => pickSlot(preset)}
                >
                  <span className="ink-pen-glyph" style={{ color: `#${preset.color}` }}>
                    <PenGlyph kind={preset.kind} />
                  </span>
                  <span
                    className="ink-pen-bar"
                    style={{
                      background: `#${preset.color}`,
                      height: Math.max(
                        2,
                        Math.min(8, preset.width / (preset.kind === 'highlighter' ? 4 : 1)),
                      ),
                      opacity: preset.kind === 'highlighter' ? HIGHLIGHTER_ALPHA : 1,
                    }}
                  />
                  {armed && <IconCaret />}
                </button>
                {open && (
                  <div data-rb-panel="" className="layout-menu ink-pen-pop">
                    <div className="ink-pen-preview">
                      <span
                        style={{
                          background: `#${preset.color}`,
                          height: preset.width,
                          opacity: preset.kind === 'highlighter' ? HIGHLIGHTER_ALPHA : 1,
                        }}
                      />
                    </div>
                    <div className="ink-pen-section">{t('ribbonInkThickness')}</div>
                    <div className="ink-widths">
                      {widths.map((w, i) => (
                        <button
                          key={w}
                          className={`ink-width ${preset.width === w ? 'active' : ''}`}
                          data-tip={t('ribbonPixels', { w })}
                          aria-label={t('ribbonPixels', { w })}
                          onClick={() => update(preset.id, { width: w })}
                        >
                          <span
                            className="ink-width-dot"
                            style={{
                              width: 4 + i * 3,
                              height: 4 + i * 3,
                              background: `#${preset.color}`,
                            }}
                          />
                        </button>
                      ))}
                    </div>
                    <div className="ink-pen-section">{t('ribbonInkColors')}</div>
                    <div className="ink-pen-grid">
                      {colors.map((hex) => (
                        <button
                          key={hex}
                          className={`ink-swatch ${preset.color === hex ? 'active' : ''}`}
                          style={{ background: `#${hex}` }}
                          data-tip={`#${hex}`}
                          aria-label={`#${hex}`}
                          onClick={() => update(preset.id, { color: hex })}
                        />
                      ))}
                    </div>
                    <label className="ink-pen-item ink-pen-more">
                      <IconPalette size={14} />
                      {t('ribbonMoreColors')}
                      <input
                        type="color"
                        value={`#${preset.color}`}
                        onChange={(e) =>
                          update(preset.id, { color: e.target.value.slice(1).toUpperCase() })
                        }
                      />
                    </label>
                    <button
                      className="ink-pen-item ink-pen-delete"
                      disabled={presets.length <= 1}
                      onClick={() => remove(preset.id)}
                    >
                      <IconTrash size={14} />
                      {t('ribbonInkDelete')}
                    </button>
                  </div>
                )}
              </div>
            )
          })}
          <div className="rb-split-wrap">
            <button
              className="rb-big ink-pen-add"
              disabled={!hasDoc}
              data-tip={t('ribbonInkAddTip')}
              onClick={() => toggleDropdown(setDropdown, 'inkAdd')}
            >
              <span className="rb-big-icon">
                <IconPlus size={BIG} />
                <IconCaret />
              </span>
              <span>{t('ribbonInkAdd')}</span>
            </button>
            {dropdown === 'inkAdd' && (
              <div data-rb-panel="" className="layout-menu ink-pen-pop">
                {(['pen', 'highlighter', 'pencil'] as const).map((kind) => (
                  <button key={kind} className="ink-pen-item" onClick={() => add(kind)}>
                    <PenGlyph kind={kind} size={16} />
                    {kindLabel(kind)}
                  </button>
                ))}
              </div>
            )}
          </div>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupPens')}</div>
      </div>
    </>
  )
}
