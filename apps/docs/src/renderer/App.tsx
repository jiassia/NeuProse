import { scriptFontHtml } from './editor/script-fonts'
import { carryDocSeen } from './ai/tools'
import { flushSync } from 'react-dom'
import { createDocsAgentAuthority, isMetadataOnlySave } from './ai/workspace-authority'
import { registerAgentWorkspaceAuthority } from '@neuprose/electron-utils/agent-workspace-live'
import { DOC_CSS_COMMITTED_EVENT, WRAP_WIDTHS_COMMITTED_EVENT } from './editor/cjk-punct-shrink'
import { justifyShrinkPluginKey } from './editor/justify-shrink'
import { tabReflowMeta } from './editor/decoration-extensions'
import {
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useReducer,
  useRef,
  useState,
} from 'react'
import type { CSSProperties, MouseEvent as ReactMouseEvent, SetStateAction } from 'react'
import { EditorContent, useEditor } from '@tiptap/react'
import type { Editor } from '@tiptap/core'
import { handleDocsControl, type ControlRequest } from './control'
import { DOMParser as PmDOMParser, type Mark as PmMark, Slice as PmSlice } from '@tiptap/pm/model'
import { NodeSelection, TextSelection, type Command, type Transaction } from '@tiptap/pm/state'
import { closeHistory } from '@tiptap/pm/history'
import { attachTiptapInlineCompletion } from '@neuprose/ui/inline-completion'
import { canCompleteWordParagraph, normalizeWordCompletion, wordCompletionContext, wordCompletionTextBounds } from './editor/inline-completion'
import {
  Dropdown,
  ImageViewer,
  aiPanelInitiallyOpen,
  rememberAiPanelOpen,
  createZoomWheelClassifier,
  useAutoSavePref,
  useAiSidebarEnabled,
} from '@neuprose/ui'
import { commentAnchors, commentIdsAt, wordRangeAtCaret } from './editor/comments'
import { setFieldInstr, toggleAllFieldCodes, type FieldRange } from './editor/field-codes'
import { linkTarget } from './editor/link-actions'
import { openAuthoredCitation, preserveAuthoredCitationSelection } from '@neuprose/ui'
import { FieldDialog } from './components/FieldDialog'
import { markdownPasteHtml } from './editor/markdown-paste'
import { pasteTextSlice, singleCellPasteText } from './editor/paste-text'
import {
  imageFilesFromDataTransfer,
  insertImageFilesAtCoords,
  isImageFileDrag,
} from './editor/image-drop'
import {
  caretFontSlots,
  fillMissingRunFonts,
  isForeignPasteHtml,
  pushDownWebInlineStyles,
} from './editor/paste-web-html'
import {
  beginForeignPaste,
  caretParaFormat,
  caretStyleMark,
  consumeForeignPaste,
  defaultPasteMode,
  lastForeignPasteMode,
  mergeFormattingFragment,
  stashPastePayload,
  takeTextReroute,
} from './editor/paste-options'
import { PasteOptionsChip } from './components/PasteOptionsChip'
import {
  BLANK_BULLET_NUM_ID,
  BLANK_ORDERED_NUM_ID,
  DEFAULT_SECTION,
  applyPageNumType,
  customLevelFromNumberingLevel,
  applySectionSettings,
  applySectionStartType,
  applyTitlePg,
  resolveCtxOf,
  lineNumberingOf,
  lineNumberingXmlOf,
  verifyProtectionPassword,
  type Block,
  type CommentInfo,
  type CustomNumberingLevel,
  type NumberingDef,
  type DocProtection,
  type WriteProtection,
  mergeFieldName,
  nextNoteId,
  placeholderText,
  type HeaderFooter,
  type HfPictureEdit,
  type HfImage,
  type NoteInfo,
  type TextboxDisplay,
  type ParsedDocFull,
  type SectionInfo,
  type SectionSettings,
  type SourceInfo,
  pendingHeadingLevel,
  pictureWatermarkPreviewImage,
  textWatermarkPreviewImage,
  previewFontSettings,
  type StyleInfo,
  type StyleUpsert,
  type DefaultFonts,
  type ThemeColors,
  type ThemeFonts,
  type PictureWatermarkSpec,
  type Watermark,
  type WatermarkSpec,
  type CommentImage,
} from '@neuprose/docx-engine'
import type {
  AiDocContent,
  AiSettings,
  MenuCommand,
  MergeDataSource,
  OpenDocxResult,
} from '../shared/ipc'
import { AI_PROVIDERS } from '../shared/ipc'
import {
  buildMailMergeFiles,
  type MailMergeRequest,
  type MailMergeResponse,
} from './mail-merge/output'
import { ZoteroDocumentController } from './zotero/controller'
import { projectedSelectionText } from './ai/selection-quote'
import { wordSelectionPreview } from './ai/selection-preview'
import { isBlankDocument, wordSelectionBounds } from './ai/protocol'
import { AiPanel, aiRevisionAuthor } from './ai/AiPanel'
import type { BackgroundWorkflowControls } from '@neuprose/ui'
import { WordFormatGallery, WordTemplateChatResult } from './ai/WordFormatGallery'
import { renderWordSnapshot } from './ai/visual'
import { applyGalleryTemplate, formatTaskNeedsManualSave, undoFormatTask, type FormatSectionAccess } from './ai/format-task'
import { AI_REVIEW_KEY } from '@neuprose/ui/ai-review'
import type { WordTemplate } from '../shared/word-templates'
import type {
  AiCommentsAccess,
  AiDocExtras,
  AiHeaderFooterAccess,
  AiHfSectionState,
  AiPaginationBlockPage,
  AiPaginationInfo,
} from './ai/tools'
import type { AiStyleInfo } from './ai/style-ops'
import { applyResolvedPageSetup, describeSection, sectionIndexOfBlock, type AiPageSetupAccess } from './ai/page-setup'
import { hasPendingSectBreak, patchPendingSectPr, sectionIndexAtBlock } from './ai/pending-sections'
import { protectedNoteMarkBlock, type AiNotesAccess } from './ai/note-ops'
import { applyHfText, hfEditText } from './editor/hf-text'
import {
  insertHfField,
  insertHfInstrField,
  insertHfPicture,
  mountHfEditor,
  type HfEditorHandle,
} from './editor/hf-editor'
import type { HfAction, HfEditingInfo } from './components/ribbon-hf-tab'
import {
  hfCommitTarget,
  hfLinked,
  hfTextCommit,
  ownHf,
  resolveHf,
  withHfLink,
  withHfPictureEdit,
  type HfSectionState,
} from './hf-sections'
import { installHfFloatEdit, tagHfFloatEl } from './editor/hf-float-edit'
import { hfFooterLine, hfLayoutResolved, hfPhantomSpec, hfWithPhantom } from './hf-phantom'
import { hfVariantHeightsPx, sectionHfHeights } from './hf-heights'
import { makeGapNotesEl, measureNoteHeightDom, noteRowMetrics } from './editor/note-dom'
import {
  asianCharCount,
  countWords,
  documentTextForWordCount,
  nonAsianWordCount,
  selectedWordCount,
} from './word-count'
import { CommentsPanel } from './components/CommentsPanel'
import { EquationModal } from './components/EquationModal'
import { HeaderFooterArea } from './components/HeaderFooterArea'
import { PageFootnotes, PageEndnotes } from './components/PageNoteAreas'
import type { NoteKind } from './note-format'
import { PaginationPreview } from './components/PaginationPreview'
import { imageParaPaginationMeta, paraPaginationMeta, tableWidowOff } from './editor/para-flags'
import {
  comparePlanToBlocks,
  planByElement,
  planDiffHistogram,
  planPropsOf,
  type PlanOf,
  type PlanDiff,
} from './pagination-plan'
import { PrintDialog } from './components/PrintDialog'
import {
  hfVariantOf,
  hfVariantReservedPx,
  appendEndnotesBlock,
  appendFloatSpillBlock,
  assignSections,
  bumpLineSampleFontEpoch,
  carryStreamedSamples,
  endnotesAnchorY,
  createLineRectsCache,
  anchorElement,
  lineStartAnchor,
  liveSections,
  nextLineAnchor,
  measureBlocks,
  alignJoinedParagraphs,
  docGridPitchPt,
  type LineAnchor,
  hfPartWidthPx,
  buildPageCuts,
  headingPagesOf,
  pageCutSignature,
  applyGapLedger,
  pagePaperEdges,
  pageReaderShadow,
  type FlowCarry,
  LEAD_ROW_TOL_PX,
  outerTableRows,
  type PageCut,
  pageNumbers,
  sliceWithLineSplit,
  type SliceOutputs,
  tableRowFlags,
  type BlockBox,
  type BlockMeta,
  type PageNoteItem,
  pageAt,
  pageOfY,
  singleCutCell,
  columnLayoutSpecs,
  widthPassGate,
  newWidthPassState,
  resetWidthPassHistory,
  vAlignShiftSpecs,
  verticalTextSpecs,
  blockInlineExtraPx,
  sectionVertical,
  sectionPageStartSpecs,
  wrapWidthSig,
  sectionTopMarginSpecs,
  sectionWidthSpecs,
  mirrorMarginSpecs,
  paperWidthPx,
  pageLeftPx,
  sectionGridPitchPt,
  sectionGridPitchSpecs,
  docCharSpacePt,
  sectionCharSpaceSpecs,
  singleByteCharSpacePt,
  type ColumnBlockPlacement,
  sectionBidi,
  sectionColGeom,
  sectionColumns,
  sectionGeoms,
  sectionPageBox,
  canvasContentTopPx,
  effectiveTopPx,
  effectiveBottomPx,
  singleVariantGeomOf,
  formatPageNumber,
  sectionPageCounts,
  visiblePageCount,
  type SectionGeom,
  type SectionHfHeights,
  isResumePage,
  type PageSlice,
  type PassResume,
} from './pagination'
import {
  GAP_BAND,
  alignGapHfStrips,
  alignTableGapFills,
  clearFloatShifts,
  floatFlowChangedMeta,
  insideFloatTable,
  setFloatVShifts,
  floatCarriesOf,
  floatShiftsOf,
  setOversizeClips,
  setPageGaps,
  stampGapFlowTops,
  canvasZoomOf,
  rowFillsSig,
  setRowFills,
  syncAnchorBands,
  syncCutOverlays,
  syncFloatShifts,
  syncPageBorders,
  syncPageSheets,
  clampCellBoxTops,
  clampCellImageTops,
  pinCellBoxesToPage,
  pinPageRelXPictures,
  pinParagraphRelVPictures,
  pageBorderStyleOf,
  type PageGapSpec,
  type GapMetrics,
  LayoutBatch,
  pageFramesFromGaps,
  gapLedgerOf,
  PAGE_TURN_SEL,
  type PageFrame,
} from './editor/pagination-gaps'
import { syncWrapObstacles } from './editor/wrap-obstacles'
import { newObstacleShadow, obstaclePlanDiffs } from './editor/obstacle-plan'
import { MultipageGrid, snapshotCanvas, type CanvasSnapshot } from './components/MultipageGrid'
import { layoutMultipage, multipageColumns, multipageZoomForColumns } from './multipage'
import { setColumnLayout } from './editor/column-layout'
import { pageMargins } from './page-margins'
import { syncLineNumbers } from './editor/line-numbers'
import { formattingMarksPluginKey, sectionBreakMap } from './editor/formatting-marks'
import {
  COMMENT_AREA_W,
  clearMarginAnnotations,
  syncMarginAnnotations,
  type MarginHandlers,
} from './editor/margin-annotations'
import {
  bumpHfProbeFontEpoch,
  hfHasPageField,
  hfHasVisibleContent,
  hfPageNumberOnly,
  hfWithoutPageMarks,
  hfStripGeom,
  hfBodyObstacles,
  makeGapHfEl,
  hfImageHangsOnPara,
  makeHfFloatImgEl,
  type HfFloatBox,
} from './editor/hf-dom'
import {
  estimateFootnoteHeight,
  resolveNoteStyle,
  noteRunStyle,
  footnoteLineHeightPx,
  FOOTNOTE_SEPARATOR_H,
  takeSettledMetricFaces,
  textHasCjk,
} from './line-metrics'
import { saveUntilPersisted } from './save-until-persisted'
import { SPELLCHECK_KEY, spellcheckEnabled } from './spellcheck-pref'
import { cachedByDoc } from './doc-cache'
import { useShallowStable, useStableCallbacks } from './use-stable'
import { FindPanel } from './components/FindPanel'
import { ZoomDialog } from './components/ZoomDialog'
import { TrackChangesOptionsDialog } from './components/TrackChangesOptionsDialog'
import {
  loadTrackChangesOptions,
  movesByAuthor,
  saveTrackChangesOptions,
  trackChangesOptionsCss,
  trackChangesOptionsState,
  type TrackChangesOptions,
} from './editor/track-changes-options'
import type { PageLayout } from './editor/goto'
import { Ribbon, type ConvertFormat } from './components/Ribbon'
import {
  AdjustListIndentsDialog,
  DefineBulletDialog,
  DefineMultilevelDialog,
  DefineNumberFormatDialog,
  SetNumberingValueDialog,
  type ListDialogKind,
} from './components/ListDialogs'
import {
  documentListPresets,
  numberPresetLevels,
  recentListPresets,
  rememberListPreset,
} from './list-presets'
import { computeFormatState } from './components/ribbon-format-state'
import {
  IconOutlineView,
  IconPrintLayout,
  IconReadMode,
  IconRedo,
  IconSave,
  IconUndo,
  IconWebLayout,
} from './components/icons'
import { ToastHost } from './components/toast'
import {
  imageSizeOf,
  AI_REWRITE_ACK_KEY,
  LinkInsertModal,
  TableInsertModal,
  applyParagraphStyle,
  clearParagraphFormatting,
  insertImageFromDataUrl,
  insertImageViaDialog,
  insertPageBreakAt,
  setParaAttrs,
  type RevisionDisplayMode,
  type ViewMode,
} from './components/ribbon-tabs'
import { ComparePanel } from './components/ComparePanel'
import {
  EditorContextMenu,
  FontDialog,
  ParagraphDialog,
  type ContextMenuState,
} from './components/ContextMenu'
import { RedactDialog } from './editor/RedactDialog'
import {
  CellMarginsDialog,
  DeleteCellsDialog,
  InsertCellsDialog,
  SplitCellsDialog,
  type TableDialogKind,
} from './components/TableDialogs'
import { TablePropertiesDialog } from './components/TablePropertiesDialog'
import { showToast } from './components/toast-bus'
import { setTableAutoFit, toggleRepeatHeaderRows } from './editor/table-properties'
import { distributeSelectedColumns } from './editor/table-sizing'
import {
  deleteTableColumn,
  distributeRowsEvenly,
  editableOrToast,
  ensureCaretInTable,
  insertRowsOrColumns,
  selectTablePart,
  splitTableAtSelection,
} from './editor/table-ops'
import { deleteRow, deleteTable, mergeCells } from '@tiptap/pm/tables'
import { PromptModal } from './components/PromptModal'
import { ShortcutsDialog } from './components/ShortcutsDialog'
import { WordCountDialog, type DocStats } from './components/WordCountDialog'
import { AutoCorrectDialog } from './components/AutoCorrectDialog'
import { PreferencesDialog } from './components/PreferencesDialog'
import { applyCase, nextCaseMode, selectionText } from './editor/case-transform'
import { stepHangingIndent, stepParagraphIndent } from './editor/indent'
import { PasswordDialog } from './components/PasswordDialog'
import { ProtectDialog, type ProtectDialogResult } from './components/ProtectDialog'
import { t, useI18n } from './i18n/locale'
import {
  getActiveSubEditor,
  setActiveSubEditor,
  subscribeSubEditorState,
} from './editor/active-editor'
import { installSelectionBar } from './editor/selection-bar'
import type { CompareEntry } from './editor/compare'
import { writeChapterCard } from './editor/chapter-cards'
import { collectHeadings } from './editor/headings'
import { applyTocPageDisplays, backfillTocPageDom } from './editor/toc-refresh'
import { setSelectionAlign } from './editor/direction'

import {
  editorExtensions,
  findFloatImageAt,
  runPictureAtEvent,
  resolvedCommentsPluginKey,
  revisionDisplayState,
} from './editor/extensions'
import { resolveDarkPage, writeDarkPagePref } from './dark-page-pref'
import { useDocThemeIsDark, useUiThemeIsDark } from './ui-theme'
import { type InkAnnotation, type InkTool } from './editor/ink'
import { loadInkPresets, saveInkPresets, type InkPreset } from './editor/ink-presets'
import { InkOverlay } from './components/InkOverlay'
import {
  TRACK_IGNORE,
  collectRevisions,
  selectRevision,
  type RevisionRange,
  type TrackChangesStorage,
} from './editor/revisions'
import {
  DEFAULT_REVISION_FILTER,
  authorInkIndex,
  buildReviewEntries,
  filterRevisions,
  revisionAuthorCss,
  revisionAuthors,
  revisionsInSelection,
  type ReviewEntry,
  type RevisionFilter,
  type RevisionScope,
} from './editor/revision-filters'
import { ReviewingPane } from './components/ReviewingPane'
import {
  collectHfRevisions,
  collectNoteRevisions,
  collectTextboxRevisions,
  liveStoryRevision,
  ownHfSlots,
  resolveHfValue,
  resolveNotes,
  resolveTextboxes,
  type StoryRevision,
} from './editor/story-revisions'
import {
  BALLOON_MODE_KEY,
  balloonKindOf,
  balloonRevKinds,
  loadBalloonMode,
  markupPrintsIn,
  noteRunsInView,
  revisionHiddenIn,
  type BalloonMode,
} from './editor/revision-view'
import { setInlineComments } from './editor/balloon-markers'
import { NavPane } from './components/NavPane'
import { loadLeftPane, saveLeftPane, type LeftPane } from './components/pane-width'
import {
  commentsView,
  iconClickTarget,
  loadCommentsMode,
  saveCommentsMode,
  type CommentsMode,
} from './components/comments-mode'
import { StylesPane } from './components/StylesPane'
import { Ruler } from './components/Ruler'
import { docBodyFont, docHasCjk, docLineFactor, docStyleCss, docThemeCss } from './doc-style-css'
import { docFontsCoveredBy } from './font-check'
import { onFontAliasesChanged } from './system-fonts'
import { isDocDirty, runGuardedDocumentAction } from './doc-dirty'
import {
  EMPTY_HF_VARIANTS,
  type DocState,
  type HfVariantKey,
  type HfVariantsState,
  type HfView,
  EMPTY_PENDING_NUMBERING,
  pendingNumberingDirty,
  type PendingNumbering,
} from './doc-state'
import {
  applyAiDocContent as applyAiDocContentImpl,
  buildDocBytes,
  exportPdf as exportPdfImpl,
  exportHtml as exportHtmlImpl,
  exportMarkdown as exportMarkdownImpl,
  exportImages as exportImagesImpl,
  loadFile as loadFileImpl,
  newFile as newFileImpl,
  printDoc as printDocImpl,
  save as saveImpl,
  suggestedSaveAsName,
  writeRecoveryCopy as writeRecoveryCopyImpl,
  currentDocGeneration,
  type FileActionContext,
  type PendingPdfExport,
} from './file-actions'
import { BlockIndex } from './pagination-index'
import { isPhasedContentPending } from './phased-content'
import { sameSectionInfos } from './pagination-sections'
import {
  blocksKeepSlicing,
  firstChangedTopLevelIndex,
  singleInlineEditIndex,
  type FastPassBlock,
} from './editor/pagination-fast-path'
import { FollowUpChain } from './pagination-loop'
import { tabLayoutDiag } from './editor/decoration-extensions'
import { layoutHealth } from './editor/layout-health'

const STREAMING_PASS_GAP_MS = 1500

const STREAMING_PASS_DUTY = 4
const STREAMING_PASS_GAP_MAX_MS = 15_000

const EDIT_PASS_DUTY = 3
const EDIT_PASS_DEBOUNCE_MAX_MS = 2000

const FOLLOW_UP_PASS_DELAY_MS = 100
const WORD_COUNT_THROTTLE_MS = 400

import { runHeadlessDocumentExport } from './headless-export'
import { installMcpBridge } from './mcp-bridge'
import {
  clampDocsZoom,
  DOCS_ZOOM_MAX,
  DOCS_ZOOM_MIN,
  nextDocsZoom,
  stepDocsZoom,
  type ZoomFitMode,
} from './wheel-zoom'
import {
  allocateListNumId as allocateListNumIdImpl,
  addPictureBullet,
  changeListLevel as changeListLevelImpl,
  continueNumbering as continueNumberingImpl,
  currentListTarget as currentListTargetImpl,
  currentListValue,
  editListLevel as editListLevelImpl,
  hasPreviousList,
  setNumberingValue as setNumberingValueImpl,
  createCustomListDef as createCustomListDefImpl,
  restartNumbering as restartNumberingImpl,
  type NumberingContext,
} from './numbering-actions'
import {
  addInk as addInkImpl,
  addCommentAt as addCommentAtImpl,
  cancelNewComment as cancelNewCommentImpl,
  clearInks as clearInksImpl,
  commentThreadAtCaret as commentThreadAtCaretImpl,
  compareWithFile as compareWithFileImpl,
  deleteAllComments as deleteAllCommentsImpl,
  deleteComment as deleteCommentImpl,
  deleteCommentAtCaret as deleteCommentAtCaretImpl,
  deleteNote as deleteNoteImpl,
  editComment as editCommentImpl,
  gotoComment as gotoCommentImpl,
  handleRevision as handleRevisionImpl,
  handleRevisionRange as handleRevisionRangeImpl,
  removeInks as removeInksImpl,
  replyToComment as replyToCommentImpl,
  resolveComment as resolveCommentImpl,
  startNewComment as startNewCommentImpl,
  submitNewComment as submitNewCommentImpl,
  submitNote as submitNoteImpl,
  type NotePrompt,
  type ReviewContext,
} from './review-actions'
import { authorName, onAuthorNameChanged } from './author-name'

const IS_MAC = navigator.platform.toLowerCase().includes('mac')

const twipsToPx = (twips: number) => (twips / 1440) * 96

function hashStr(str: string): number {
  let h = 0
  for (let i = 0; i < str.length; i++) h = (h * 31 + str.charCodeAt(i)) | 0
  return h
}

const EMPTY_BLOCKS: Block[] = []

const wordCountOfDoc = cachedByDoc((d) => countWords(documentTextForWordCount(d)))
const revisionsOfDoc = cachedByDoc((d) => collectRevisions(d))

function posFromAnchor(view: Editor['view'], anchor: LineAnchor): number | undefined {
  try {

    const pos =
      anchor.node instanceof Element
        ? anchor.node.parentNode
          ? view.posAtDOM(
              anchor.node.parentNode,
              Array.prototype.indexOf.call(anchor.node.parentNode.childNodes, anchor.node),
            )
          : -1
        : view.posAtDOM(anchor.node, anchor.charOffset)
    return pos >= 0 ? pos : undefined
  } catch {
    return undefined
  }
}

function cleanPastedHtml(html: string): string {
  const cleaned = unwrapSingleCellTable(
    html
      .replace(/<!--\[if[\s\S]*?<!\[endif\]-->/g, '')
      .replace(/<o:p>[\s\S]*?<\/o:p>/g, '')
      .replace(/<li([^>]*)>\s*<p[^>]*>([\s\S]*?)<\/p>\s*<\/li>/g, '<li$1>$2</li>'),
  )
  return isForeignPasteHtml(html) ? pushDownWebInlineStyles(cleaned) : cleaned
}

function htmlFallbackText(html: string): string {
  if (!html) return ''
  try {
    const body = new window.DOMParser().parseFromString(html, 'text/html').body
    for (const block of body.querySelectorAll('p,div,li,tr,h1,h2,h3,h4,h5,h6,br')) {
      block.after(body.ownerDocument.createTextNode('\n'))
    }
    return (body.textContent ?? '').replace(/\n{2,}/g, '\n').trim()
  } catch {
    return ''
  }
}

function unwrapSingleCellTable(html: string): string {
  if (!/<table/i.test(html)) return html
  try {
    const doc = new window.DOMParser().parseFromString(html, 'text/html')
    const body = doc.body
    const tables = body.querySelectorAll('table')
    if (tables.length !== 1) return html
    const table = tables[0]!

    if ((body.textContent ?? '').trim() !== (table.textContent ?? '').trim()) return html

    if (
      [...body.querySelectorAll('img,svg,video,hr')].some((element) => !table.contains(element))
    ) {
      return html
    }
    const cells = table.querySelectorAll('td,th')
    if (cells.length !== 1) return html
    if (cells[0]!.querySelector('table')) return html
    return cells[0]!.innerHTML
  } catch {
    return html
  }
}

function blockNoteScanRuns(b: Block): NonNullable<Block['runs']> {
  const out: NonNullable<Block['runs']> = []
  if (b.runs) out.push(...b.runs)
  const walkTable = (table: NonNullable<Block['table']> | undefined): void => {
    for (const row of table?.rows ?? []) {
      for (const cell of row) {
        for (const p of cell.richParas ?? []) out.push(...p.runs)
        for (const nested of cell.nestedTables ?? []) walkTable(nested)
      }
    }
  }
  if (b.table) walkTable(b.table)
  return out
}

const DEFAULT_SETTINGS: AiSettings = {
  provider: 'anthropic',
  providers: Object.fromEntries(
    AI_PROVIDERS.map((p) => [
      p.id,
      { apiKey: '', model: p.defaultModel, baseUrl: p.needsBaseUrl ? '' : undefined },
    ]),
  ) as AiSettings['providers'],
}

const TABLE_MENU_COMMANDS: Partial<Record<MenuCommand, (widthPx: number) => Command>> = {
  'table-insert-rows-above': (w) => insertRowsOrColumns(1, 'above', w),
  'table-insert-rows-below': (w) => insertRowsOrColumns(1, 'below', w),
  'table-insert-cols-left': (w) => insertRowsOrColumns(1, 'left', w),
  'table-insert-cols-right': (w) => insertRowsOrColumns(1, 'right', w),
  'table-delete-table': () => deleteTable,
  'table-delete-columns': () => deleteTableColumn,
  'table-delete-rows': () => deleteRow,
  'table-select-table': () => selectTablePart('table'),
  'table-select-column': () => selectTablePart('column'),
  'table-select-row': () => selectTablePart('row'),
  'table-select-cell': () => selectTablePart('cell'),
  'table-merge-cells': () => mergeCells,
  'table-split-table': () => splitTableAtSelection(),
  'table-autofit-contents': (w) => setTableAutoFit('contents', w),
  'table-autofit-window': (w) => setTableAutoFit('window', w),
  'table-autofit-fixed': (w) => setTableAutoFit('fixed', w),
  'table-distribute-columns': (w) => distributeSelectedColumns(w),
  'table-repeat-header': () => toggleRepeatHeaderRows(),
}

const warnedPlanClasses = new Set<string>()

function shadowPlanDiff(
  planOf: PlanOf,
  blocks: BlockBox[],
  metaOf: (docxIndex: number) => BlockMeta | undefined,
): PlanDiff[] {
  const diffs = comparePlanToBlocks(blocks, planOf, metaOf)
  if (import.meta.env.DEV) {
    for (const d of diffs) {
      if (warnedPlanClasses.has(d.cls)) continue
      warnedPlanClasses.add(d.cls)
      console.warn(`[pagination] plan/scrape disagree on ${d.cls}`, d)
    }
  }
  return diffs
}

export function App() {

  const { lang } = useI18n()
  const [doc, setDoc] = useState<DocState | null>(null)

  const [docLoading, setDocLoading] = useState(false)

  const bootPendingRef = useRef<Promise<[OpenDocxResult, boolean, AiDocContent | null]> | null>(
    null,
  )
  const bootHandledRef = useRef(false)

  const [docPwdPrompt, setDocPwdPrompt] = useState<{
    path: string
    name: string
    value: string

    errorKey: '' | 'appDocPwdWrong' | 'appDocPwdUnsupported'
    busy: boolean
  } | null>(null)
  // 密码解密尝试令牌：取消或切换提示框时递增，用于丢弃过期响应
  const docPwdAttemptRef = useRef(0)

  const [showProtectDialog, setShowProtectDialog] = useState(false)

  const [modifyPwdPrompt, setModifyPwdPrompt] = useState<{
    value: string
    errorKey: '' | 'appDocPwdWrong'
  } | null>(null)
  const [_recent, setRecent] = useState<string[]>([])
  const [settings, setSettings] = useState<AiSettings>(DEFAULT_SETTINGS)
  const [preferredAiOpen, setPreferredAiOpen] = useState(
    () => aiPanelInitiallyOpen('aidocs.showAi'),
  )
  const [evidenceAiOpen, setEvidenceAiOpen] = useState(false)
  const showAi = doc?.evidenceOpen ? evidenceAiOpen : preferredAiOpen
  const setShowAi = doc?.evidenceOpen ? setEvidenceAiOpen : setPreferredAiOpen

  const aiSidebarEnabled = useAiSidebarEnabled(setShowAi)
  const [spellcheck, setSpellcheck] = useState(spellcheckEnabled)
  const [largeDocSpellOff, setLargeDocSpellOff] = useState(false)
  const spellcheckActive = spellcheck && !largeDocSpellOff
  const spellcheckActiveRef = useRef(spellcheckActive)
  spellcheckActiveRef.current = spellcheckActive

  const [aiPanelKey, setAiPanelKey] = useState(0)
  const [wordTemplateSlot, setWordTemplateSlot] = useState<HTMLDivElement | null>(null)
  const [draftReview, setDraftReview] = useState<{ panelKey: number; template: WordTemplate }>()
  const [wordWorkflow, setWordWorkflow] = useState<{ key: number; controls: BackgroundWorkflowControls }>()
  const [wordWorkflowBusy, setWordWorkflowBusy] = useState(false)
  const receiveWordWorkflow = useCallback((controls: BackgroundWorkflowControls) => {
    setWordWorkflow({ key: aiPanelKey, controls })
  }, [aiPanelKey])
  const [ribbonTabRequest, setRibbonTabRequest] = useState<{ tab: string; nonce: number } | null>(
    null,
  )
  const [statusNotice, setStatus] = useState<string | { revisionAccepted: string }>('')
  const status = typeof statusNotice === 'string' ? statusNotice : statusNotice.revisionAccepted
  const [zoom, setZoom] = useState(100)
  const scrollContainerRef = useRef<HTMLElement>(null)

  const [layoutRev, setLayoutRev] = useState(0)

  const multipageActiveRef = useRef<number | null>(null)
  const mpFramesRef = useRef<PageFrame[]>([])

  const themeDark = useUiThemeIsDark()
  const docThemeDark = useDocThemeIsDark()
  const [darkPage, setDarkPage] = useState(() => resolveDarkPage(docThemeDark))
  useEffect(() => {
    setDarkPage(resolveDarkPage(docThemeDark))
  }, [docThemeDark])

  const darkPageRef = useRef(darkPage)
  darkPageRef.current = darkPage

  const updateDarkPage = useCallback(
    (next: boolean) => {
      if (docThemeDark) writeDarkPagePref(next)
      setDarkPage(next)
    },
    [docThemeDark],
  )
  const [section, setSection] = useState<SectionSettings | null>(null)

  const [sections, setSections] = useState<SectionInfo[]>([])
  const [sectionDirty, setSectionDirty] = useState(false)

  const [activeSection, setActiveSection] = useState(0)

  const [caretPageNo, setCaretPageNo] = useState(1)
  const locateCaretPageRef = useRef<() => void>(() => {})

  const [sectionsDirty, setSectionsDirty] = useState<number[]>([])

  const [trailingStartType, setTrailingStartType] = useState<SectionInfo['startType'] | null>(null)
  const [pageColor, setPageColor] = useState<string | null>(null)
  const [pageColorDirty, setPageColorDirty] = useState(false)
  const [header, setHeader] = useState<HeaderFooter | null>(null)
  const [headerDirty, setHeaderDirty] = useState(false)
  const [footer, setFooter] = useState<HeaderFooter | null>(null)
  const [footerDirty, setFooterDirty] = useState(false)
  const [hfVariants, setHfVariants] = useState<HfVariantsState>(EMPTY_HF_VARIANTS)
  const [hfVariantsDirty, setHfVariantsDirty] = useState<HfVariantKey[]>([])
  const [titlePg, setTitlePg] = useState(false)
  const [titlePgDirty, setTitlePgDirty] = useState(false)
  const [evenOddHf, setEvenOddHf] = useState(false)
  const [evenOddHfDirty, setEvenOddHfDirty] = useState(false)
  const [mirrorMargins, setMirrorMargins] = useState(false)
  const [mirrorMarginsDirty, setMirrorMarginsDirty] = useState(false)
  const [pageInfo, setPageInfo] = useState({ current: 1, total: 1 })

  const [lastPageNo, setLastPageNo] = useState<{ text: string; num: number } | null>(null)

  const [edgeSectionPages, setEdgeSectionPages] = useState<{ first: number; last: number } | null>(
    null,
  )

  const [pgNumModal, setPgNumModal] = useState<{ fmt: string; start: string } | null>(null)
  const [pgNumEdit, setPgNumEdit] = useState<{ fmt?: string; start?: number } | null>(null)
  const [pgNumDirtySections, setPgNumDirtySections] = useState<number[]>([])

  const [pendingNumbering, setPendingNumbering] =
    useState<PendingNumbering>(EMPTY_PENDING_NUMBERING)
  const numberingDirty = pendingNumberingDirty(pendingNumbering)

  const [sectionHfEdits, setSectionHfEdits] = useState<Record<string, HeaderFooter>>({})

  const [hfLinks, setHfLinks] = useState<Record<string, true>>({})

  const [hfEditing, setHfEditing] = useState<{
    kind: 'header' | 'footer'
    section: number
    variant: HfView

    pageIdx: number

    owner: number
  } | null>(null)

  const [hfSessionTransfer, setHfSessionTransfer] = useState<typeof hfEditing>(null)
  const hfEditingRef = useRef(hfEditing)
  hfEditingRef.current = hfEditing

  const edgeHfTarget = (kind: 'header' | 'footer', view: HfView) => {
    const open = hfEditingRef.current
    return open?.kind === kind
      ? { variant: open.variant, owner: open.owner }
      : { variant: view, owner: undefined }
  }

  const [docVersion, setDocVersion] = useState(0)
  const hfEditorRef = useRef<HfEditorHandle | null>(null)
  const [hfAreaEditRequest, setHfAreaEditRequest] = useState<{
    kind: 'header' | 'footer'
    nonce: number
  } | null>(null)
  const hfAreaEditNonce = useRef(0)

  const [hfNavigationRequest, setHfNavigationRequest] = useState<{
    kind: 'header' | 'footer'
    pageIdx: number
  } | null>(null)

  const [hfOptionReopen, setHfOptionReopen] = useState<{
    kind: 'header' | 'footer'
    pageIdx: number
    layoutRev: number
    handle: HfEditorHandle
  } | null>(null)

  const pageLayoutRef = useRef<PageLayout | null>(null)
  const multiHf = sections.length > 1

  const areaView = (kind: 'header' | 'footer'): HfView => {
    const slices = pageLayoutRef.current?.slices
    const last = (slices?.length ?? 0) - 1
    const lastIsFirst =
      last < 0
        ? pageInfo.total <= 1
        : !slices![last].continuedSection &&
          (last === 0 || slices![last - 1].section !== slices![last].section)
    const firstOn = multiHf
      ? !!sections[kind === 'header' ? 0 : sections.length - 1]?.titlePg
      : titlePg
    return hfVariantOf(
      firstOn,
      kind === 'header' || lastIsFirst,
      evenOddHf,
      kind === 'header' ? (sections[0]?.pageNumberStart ?? 1) : (lastPageNo?.num ?? pageInfo.total),
    )
  }
  const headerAreaView = areaView('header')
  const footerAreaView = areaView('footer')

  const commitHf = (kind: 'header' | 'footer', next: HeaderFooter, viewOverride?: HfView) => {
    commitHfAt(
      kind === 'header' ? 0 : lastSectionIdx,
      kind,
      viewOverride ?? (kind === 'header' ? headerAreaView : footerAreaView),
      next,
    )
  }

  const toggleTitlePg = (on: boolean): boolean => {
    const live = hfSections[hfEditingRef.current?.section ?? activeSection]
    const saved = live ? sections.findIndex((s) => s.lastBlockIndex === live.lastBlockIndex) : -1
    const sec = sections[saved]
    if (sec?.pendingBreak && editor) {
      const xml = applyTitlePg(effectiveSectPrXml(saved) ?? sec.sectPrXml, on)
      if (!patchPendingSectPr(editor, sections, saved, xml)) return false
      setSections((prev) =>
        prev.map((s, i) => (i === saved ? { ...s, titlePg: on, sectPrXml: xml } : s)),
      )
    } else if (saved >= 0) {
      setSections((prev) => prev.map((s, i) => (i === saved ? { ...s, titlePg: on } : s)))
      if (saved < sections.length - 1)
        setSectionsDirty((d) => (d.includes(saved) ? d : [...d, saved]))
    }
    if (saved < 0 || saved === sections.length - 1) {
      setTitlePg(on)
      setTitlePgDirty(true)
    }
    setStatus(on ? t('appTitlePgOn') : t('appTitlePgOff'))
    return true
  }
  const [showMarks, setShowMarks] = useState(false)
  const [showRuler, setShowRuler] = useState(false)
  const [leftPane, setLeftPane] = useState<LeftPane>(loadLeftPane)
  const showNav = leftPane === 'nav'
  const setShowNav = useCallback((on: boolean) => setLeftPane(on ? 'nav' : null), [])
  const closeNav = useCallback(() => setLeftPane(null), [])

  const [showReviewPane, setShowReviewPane] = useState(false)
  const [viewMode, setViewMode] = useState<ViewMode>('print')
  const [readMode, setReadMode] = useState(false)
  const [showGrid, setShowGrid] = useState(false)
  const [splitView, setSplitView] = useState(false)
  const [showPagePreview, setShowPagePreview] = useState(false)
  const [splitHtml, setSplitHtml] = useState('')
  const [showFind, setShowFind] = useState(false)
  const [imageDragOver, setImageDragOver] = useState(false)
  const [findFocusInput, setFindFocusInput] = useState(0)
  const [findFocusReplace, setFindFocusReplace] = useState(0)
  const [findFocusGoTo, setFindFocusGoTo] = useState(0)

  const lastSecListRef = useRef<SectionInfo[] | null>(null)
  const cutsNow = useCallback(() => pageLayoutRef.current?.cuts, [])

  const flushPaginationRef = useRef<() => void>(() => {})

  const layoutNow = useCallback((): PageLayout | null => {
    flushPaginationRef.current()
    return pageLayoutRef.current
  }, [])
  const [showShortcuts, setShowShortcuts] = useState(false)
  const [showAutoCorrect, setShowAutoCorrect] = useState(false)
  const [showPreferences, setShowPreferences] = useState(false)
  const ribbonActionsRef = useRef<{
    stepFontSize?: (dir: 1 | -1) => void
    nudgeFontSize?: (dir: 1 | -1) => void
  }>({})

  const [showComments, setShowComments] = useState(true)
  const [commentsMode, setCommentsModeState] = useState<CommentsMode>(loadCommentsMode)
  const setCommentsMode = useCallback((mode: CommentsMode) => {
    saveCommentsMode(mode)
    setCommentsModeState(mode)
    setShowComments(true)
  }, [])

  const [commentPopup, setCommentPopup] = useState<string | null>(null)

  const [commentPanelOpen, setCommentPanelOpen] = useState(false)
  const [showStylesPane, setShowStylesPane] = useState(false)
  const [commentFocus, setCommentFocus] = useState<{
    id: string
    nonce: number
    reply?: boolean
  } | null>(null)

  const [defaultFonts, setDefaultFonts] = useState<DefaultFonts>()
  const fontSettingsVersionRef = useRef(0)
  const fontSettingsPendingRef = useRef<Promise<void> | null>(null)
  const [styleUpserts, setStyleUpserts] = useState<Record<string, StyleUpsert>>({})
  const [comments, setCommentsState] = useState<CommentInfo[]>([])

  const commentsLiveRef = useRef<CommentInfo[]>([])
  const setComments = useCallback((action: SetStateAction<CommentInfo[]>) => {
    commentsLiveRef.current =
      typeof action === 'function' ? action(commentsLiveRef.current) : action
    setCommentsState(commentsLiveRef.current)
  }, [])
  const [commentsDirty, setCommentsDirty] = useState(false)
  const [watermark, setWatermark] = useState<string | null>(null)
  const [watermarkDirty, setWatermarkDirty] = useState(false)
  const [watermarkStyle, setWatermarkStyle] = useState<Omit<WatermarkSpec, 'text'> | null>(null)
  const [watermarkPicture, setWatermarkPicture] = useState<PictureWatermarkSpec | null>(null)

  const pendingWatermarkImage = useMemo(() => {
    if (!watermarkDirty) return null
    if (watermarkPicture) {
      const s = sections[sections.length - 1]?.settings ?? section
      const box = s
        ? {
            widthPt: (s.pageWidth - s.marginLeft - s.marginRight) / 20,
            heightPt: (s.pageHeight - s.marginTop - s.marginBottom) / 20,
          }
        : null
      return pictureWatermarkPreviewImage(watermarkPicture, box)
    }
    if (watermark) return textWatermarkPreviewImage({ text: watermark, ...(watermarkStyle ?? {}) })
    return null
  }, [watermarkDirty, watermarkPicture, watermark, watermarkStyle, sections, section])

  const applyWatermark = useCallback((spec: Watermark | null) => {
    const wm = typeof spec === 'string' ? { text: spec } : spec
    if (wm && 'image' in wm) {
      setWatermark(null)
      setWatermarkStyle(null)
      setWatermarkPicture(wm)
    } else if (wm) {
      const { text, ...style } = wm
      setWatermark(text)
      setWatermarkStyle(Object.keys(style).length > 0 ? style : null)
      setWatermarkPicture(null)
    } else {
      setWatermark(null)
      setWatermarkStyle(null)
      setWatermarkPicture(null)
    }
    setWatermarkDirty(true)
  }, [])
  const [inkAnnotations, setInkAnnotations] = useState<InkAnnotation[]>([])
  const [inksDirty, setInksDirty] = useState(false)
  const [inkTool, setInkTool] = useState<InkTool>('select')
  const [inkPresets, setInkPresetsState] = useState<InkPreset[]>(loadInkPresets)
  const [inkActiveId, setInkActiveId] = useState(() => inkPresets[0].id)
  const setInkPresets = useCallback((next: InkPreset[]) => {
    setInkPresetsState(next)
    saveInkPresets(next)
  }, [])
  const inkActive = inkPresets.find((p) => p.id === inkActiveId) ?? inkPresets[0]
  const [footnotes, setFootnotes] = useState<NoteInfo[]>([])

  const [gapNoteIds, setGapNoteIds] = useState<Set<string>>(new Set())
  const [endnotes, setEndnotes] = useState<NoteInfo[]>([])

  const [endnotesAreaTop, setEndnotesAreaTop] = useState<number | null>(null)
  const [notesDirty, setNotesDirty] = useState(false)
  const [sources, setSources] = useState<SourceInfo[]>([])
  const [sourcesDirty, setSourcesDirty] = useState(false)
  const [zoteroDocumentData, setZoteroDocumentDataState] = useState('')
  const [zoteroDocumentDataDirty, setZoteroDocumentDataDirty] = useState(false)
  const zoteroDocumentDataRef = useRef('')
  const setZoteroDocumentData = useCallback((value: string) => {
    zoteroDocumentDataRef.current = value
    setZoteroDocumentDataState(value)
  }, [])
  const [themeFonts, setThemeFonts] = useState<ThemeFonts | null>(null)
  const [themeFontsDirty, setThemeFontsDirty] = useState(false)
  const [themeColors, setThemeColors] = useState<ThemeColors | null>(null)
  const [themeColorsDirty, setThemeColorsDirty] = useState(false)
  const [commentComposing, setCommentComposing] = useState(false)
  const [trackChanges, setTrackChanges] = useState(false)

  const [trackRevisionsDirty, setTrackRevisionsDirty] = useState(false)
  const setTrackChangesByUser = useCallback((on: boolean) => {
    setTrackChanges(on)
    setTrackRevisionsDirty(true)
  }, [])
  const toggleTrackChangesByUser = useCallback(() => {
    setTrackChanges((v) => !v)
    setTrackRevisionsDirty(true)
  }, [])
  const [revisionDisplay, setRevisionDisplay] = useState<RevisionDisplayMode>('all')

  const revisionDisplayRef = useRef(revisionDisplay)
  revisionDisplayRef.current = revisionDisplay
  const [revisionFilter, setRevisionFilter] = useState<RevisionFilter>(DEFAULT_REVISION_FILTER)
  const revisionFilterRef = useRef(revisionFilter)
  revisionFilterRef.current = revisionFilter

  const [balloonMode, setBalloonMode] = useState<BalloonMode>(loadBalloonMode)
  useEffect(() => {
    localStorage.setItem(BALLOON_MODE_KEY, balloonMode)
  }, [balloonMode])

  const [tcOptions, setTcOptions] = useState<TrackChangesOptions>(loadTrackChangesOptions)
  const [showTcOptions, setShowTcOptions] = useState(false)
  const tcOptionsStyle = useMemo(() => trackChangesOptionsCss(tcOptions), [tcOptions])

  const balloonsActive = markupPrintsIn(revisionDisplay, viewMode)
  const commentCardsPossible =
    balloonsActive && balloonMode !== 'inline' && revisionDisplay !== 'simple'
  const commentsUi = commentsView(
    showComments,
    commentsMode,
    commentCardsPossible,
    commentPanelOpen,
  )
  useEffect(() => {
    if (commentComposing) setCommentPanelOpen(true)
  }, [commentComposing])
  useEffect(() => {
    if (commentFocus && !commentCardsPossible) setCommentPanelOpen(true)
  }, [commentFocus, commentCardsPossible])
  useEffect(() => {
    revisionDisplayState.mode = revisionDisplay
    revisionDisplayState.balloons = balloonMode
    revisionDisplayState.balloonsActive = balloonsActive
    if (editor) editor.view.dispatch(editor.state.tr.setMeta('addToHistory', false))
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [revisionDisplay, balloonMode, balloonsActive])

  const delSectBreaks = useMemo(
    () =>
      revisionDisplay === 'original'
        ? undefined
        : new Set(
            (doc?.parsed.blocks ?? [])
              .filter((b) => b.paraMarkDel && b.docxIndex != null)
              .map((b) => b.docxIndex as number),
          ),
    [doc, revisionDisplay],
  )
  const [protection, setProtection] = useState<DocProtection | null>(null)
  const [protectionDirty, setProtectionDirty] = useState(false)
  const [writeProtection, setWriteProtection] = useState<WriteProtection | null>(null)
  const [writeProtectionDirty, setWriteProtectionDirty] = useState(false)
  const [removePersonalInfo, setRemovePersonalInfo] = useState(false)
  const [removePersonalInfoDirty, setRemovePersonalInfoDirty] = useState(false)

  const [modifyUnlocked, setModifyUnlocked] = useState(true)
  const [compareResult, setCompareResult] = useState<{
    otherName: string
    entries: CompareEntry[]
  } | null>(null)
  const [autoSave, setAutoSave] = useAutoSavePref('aidocs.autoSave', window.desktop)

  const [tornDown, setTornDown] = useState(false)
  const [aiPreset, setAiPreset] = useState<{
    text: string
    nonce: number
    autoRun?: boolean
  } | null>(null)

  const [docCss, setDocCss] = useState('')

  const [liveDocCjk, setLiveDocCjk] = useState<boolean | null>(null)

  const [hfMeasureEpoch, setHfMeasureEpoch] = useState(0)

  const parsedDocCjk = useMemo(() => (doc ? docHasCjk(doc.parsed) : false), [doc])
  const liveLineFactor =
    doc && liveDocCjk != null && liveDocCjk !== parsedDocCjk
      ? docLineFactor(doc.parsed, liveDocCjk)
      : null
  useEffect(() => {
    setHfMeasureEpoch((e) => e + 1)

    document.dispatchEvent(new Event(DOC_CSS_COMMITTED_EVENT))
  }, [docCss, liveLineFactor, themeFonts, themeColors, revisionDisplay])
  const [stats, setStats] = useState<DocStats | null>(null)
  const [showLinkModal, setShowLinkModal] = useState(false)
  const [fieldEdit, setFieldEdit] = useState<FieldRange | null>(null)
  const [showTableModal, setShowTableModal] = useState(false)
  const [showZoomDialog, setShowZoomDialog] = useState(false)
  const [showEquationModal, setShowEquationModal] = useState(false)
  const [eqEditTarget, setEqEditTarget] = useState<{
    pos: number
    latex: string
    kind: 'inline' | 'block'
  } | null>(null)
  const [ctxMenu, setCtxMenu] = useState<ContextMenuState | null>(null)
  const ctxSeq = useRef(0)
  useEffect(() => {
    window.desktop.armContextMenu?.()
    return window.desktop.onContextMenuRequest?.((req) => {
      setCtxMenu((prev) =>
        prev && prev.seq === req.seq
          ? {
              ...prev,
              spell: req.misspelledWord
                ? { word: req.misspelledWord, suggestions: req.suggestions }
                : null,
            }
          : prev,
      )
    })
  }, [])
  const [viewImage, setViewImage] = useState<string | null>(null)
  useEffect(() => window.desktop.onViewImage?.((src) => setViewImage(src)), [])
  const saveImageAs = useCallback((src: string) => void window.desktop.saveImageAs(src), [])
  const [showFontDialog, setShowFontDialog] = useState(false)
  const [showParaDialog, setShowParaDialog] = useState(false)

  const [redactTarget, setRedactTarget] = useState<{
    from: number
    to: number
    seed: string
  } | null>(null)

  const [tableDialog, setTableDialog] = useState<TableDialogKind | null>(null)
  const [tableGridlines, setTableGridlines] = useState(
    () => localStorage.getItem('aidocs.tableGridlines') === '1',
  )
  const toggleTableGridlines = useCallback(
    () =>
      setTableGridlines((on) => {
        localStorage.setItem('aidocs.tableGridlines', on ? '0' : '1')
        return !on
      }),
    [],
  )

  const tableSection = sections[activeSection]?.settings ?? section
  const tableSectionWidthPx = tableSection
    ? Math.max(
        1,
        (tableSection.pageWidth - tableSection.marginLeft - tableSection.marginRight) / 15,
      )
    : 624
  const [, forceRender] = useReducer((x: number) => x + 1, 0)
  const dirtyRef = useRef(false)

  const saveInFlightRef = useRef(false)

  const saveIncompleteRef = useRef(false)

  const editorRef = useRef<Editor | null>(null)
  const zoteroControllerRef = useRef<ZoteroDocumentController | null>(null)
  const editor = useEditor({
    extensions: editorExtensions,
    content: { type: 'doc', content: [{ type: 'docParagraph' }] },
    editorProps: {

      attributes: { class: 'doc-page', spellcheck: spellcheckActive ? 'true' : 'false' },

      transformPastedHTML: cleanPastedHtml,

      clipboardTextParser: (text, $context, _plain, view) => pasteTextSlice(text, $context, view),
      handleDOMEvents: {
        paste: (_view, event) => {
          const html = event.clipboardData?.getData('text/html') ?? ''
          const armed = beginForeignPaste(html)
          stashPastePayload(
            armed
              ? {
                  html,
                  text: event.clipboardData?.getData('text/plain') ?? '',
                  mode: defaultPasteMode(),
                }
              : null,
          )
          return false
        },
      },

      transformPasted: (slice, view) => {
        const mode = consumeForeignPaste()
        if (!mode || mode === 'text') return slice
        const schema = view.state.schema
        const markType = schema.marks.docTextStyle
        if (!markType) return slice
        const marks = view.state.storedMarks ?? view.state.selection.$from.marks()
        if (mode === 'merge') {
          return new PmSlice(
            mergeFormattingFragment(
              slice.content,
              schema,
              caretStyleMark(marks, schema),
              caretParaFormat(view.state.selection.$from, schema),
            ),
            slice.openStart,
            slice.openEnd,
          )
        }
        const slots = caretFontSlots(marks, markType)
        if (!slots) return slice
        return new PmSlice(
          fillMissingRunFonts(slice.content, slots, schema),
          slice.openStart,
          slice.openEnd,
        )
      },

      handleDrop: (_view, event) => {
        const ed = editorRef.current
        const files = imageFilesFromDataTransfer(event.dataTransfer)
        if (!ed || files.length === 0) return false
        return insertImageFilesAtCoords(ed, files, { left: event.clientX, top: event.clientY })
      },

      handlePaste: (view, event) => {
        const data = event.clipboardData
        if (!data) return false
        const html = data.getData('text/html')

        if (takeTextReroute()) {
          const plain = data.getData('text/plain') || htmlFallbackText(html)
          if (plain) {
            const slice = pasteTextSlice(plain, view.state.selection.$from, view)
            view.dispatch(view.state.tr.replaceSelection(slice).scrollIntoView())
            return true
          }
        }

        if (html) {
          const cellText = singleCellPasteText(html)
          if (cellText !== null) {
            const slice = pasteTextSlice(cellText, view.state.selection.$from, view)
            view.dispatch(view.state.tr.replaceSelection(slice).scrollIntoView())
            return true
          }
        }

        let htmlImgSrcs: string[] = []
        let htmlHasText = false
        if (html) {
          try {
            const imgDom = new window.DOMParser().parseFromString(html, 'text/html')
            htmlImgSrcs = [...imgDom.querySelectorAll('img')]
              .map((img) => img.getAttribute('src') ?? '')
              .filter(Boolean)
            htmlHasText = (imgDom.body.textContent ?? '').trim().length > 0
          } catch {

          }
        }

        const imageOnlyHtml =
          htmlImgSrcs.length > 0 &&
          !htmlHasText &&
          htmlImgSrcs.every((src) => /^https?:\/\//i.test(src))

        const { $from, empty: selEmpty } = view.state.selection
        if (
          !imageOnlyHtml &&
          html &&
          selEmpty &&
          $from.parent.isTextblock &&
          $from.parent.content.size === 0 &&
          $from.depth === 1
        ) {
          try {
            const dom = new window.DOMParser().parseFromString(cleanPastedHtml(html), 'text/html')
            const parsed = PmDOMParser.fromSchema(view.state.schema).parse(dom.body)
            if (parsed.content.childCount > 0) {

              let content = parsed.content
              if (isForeignPasteHtml(html)) {
                const schema = view.state.schema
                const markType = schema.marks.docTextStyle
                const marks = view.state.storedMarks ?? $from.marks()
                if (lastForeignPasteMode() === 'merge') {
                  content = mergeFormattingFragment(
                    content,
                    schema,
                    caretStyleMark(marks, schema),
                    caretParaFormat($from, schema),
                  )
                } else {
                  const slots = markType ? caretFontSlots(marks, markType) : null
                  if (slots) content = fillMissingRunFonts(content, slots, schema)
                }
              }
              view.dispatch(view.state.tr.replaceWith($from.before(1), $from.after(1), content))
              return true
            }
          } catch {

          }
        }
        const imageFile = [...data.items]
          .find((item) => item.type.startsWith('image/'))
          ?.getAsFile()
        const text = data.getData('text/plain')

        if (imageFile && (!text.trim() || imageOnlyHtml)) {
          const reader = new FileReader()
          reader.onload = () => {
            const ed = editorRef.current
            if (ed && typeof reader.result === 'string') {
              void insertImageFromDataUrl(ed, reader.result, 'Image (pasted)')
            }
          }
          reader.readAsDataURL(imageFile)
          return true
        }

        if (!imageFile && imageOnlyHtml) {
          void (async () => {
            for (const src of htmlImgSrcs.slice(0, 10)) {
              const ed = editorRef.current
              if (!ed) return
              const fetched = await window.desktop.fetchImage(src)
              if (fetched) {
                await insertImageFromDataUrl(
                  ed,
                  `data:${fetched.mime};base64,${fetched.base64}`,
                  'Image (pasted)',
                )
              }
            }
          })()
          return true
        }

        if (!html && text) {
          const markdownHtml = markdownPasteHtml(text)
          if (markdownHtml !== null) {
            try {

              const dom = new window.DOMParser().parseFromString(
                cleanPastedHtml(markdownHtml),
                'text/html',
              )
              const parser = PmDOMParser.fromSchema(view.state.schema)
              if (
                selEmpty &&
                $from.parent.isTextblock &&
                $from.parent.content.size === 0 &&
                $from.depth === 1
              ) {

                const parsed = parser.parse(dom.body)
                if (parsed.content.childCount > 0) {
                  view.dispatch(
                    view.state.tr.replaceWith($from.before(1), $from.after(1), parsed.content),
                  )
                  return true
                }
              } else {
                view.dispatch(
                  view.state.tr.replaceSelection(parser.parseSlice(dom.body)).scrollIntoView(),
                )
                return true
              }
            } catch {

            }
          }
        }
        return false
      },
    },
    onSelectionUpdate: () => forceRender(),

    onFocus: () => setActiveSubEditor(null),
    onUpdate: () => {
      dirtyRef.current = true
      forceRender()
    },
  })
  useEffect(() => {
    saveTrackChangesOptions(tcOptions)
    trackChangesOptionsState.current = tcOptions
    if (!editor) return
    editor.storage.trackChanges.trackMoves = tcOptions.trackMoves
    editor.storage.trackChanges.trackFormatting = tcOptions.trackFormatting
    editor.view.dispatch(editor.state.tr.setMeta('addToHistory', false))

  }, [tcOptions, editor])

  const hfSectionsMemoRef = useRef<SectionInfo[] | null>(null)
  const hfSections = useMemo(() => {
    if (!editor || sections.length <= 1) return sections
    const present: Array<{ docxIndex: number }> = []
    editor.state.doc.forEach((node) => {
      const di = node.attrs?.docxIndex
      if (typeof di === 'number') present.push({ docxIndex: di })
    })
    const next = liveSections(sections, present as BlockBox[], undefined, delSectBreaks)

    const prev = hfSectionsMemoRef.current
    if (prev && sameSectionInfos(prev, next)) return prev
    hfSectionsMemoRef.current = next
    return next

    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editor, sections, delSectBreaks, docVersion])
  const hfState = useMemo<HfSectionState>(
    () => ({
      sections: hfSections,
      edits: sectionHfEdits,
      links: hfLinks,
      docStrips: { header, footer, variants: hfVariants },
      parsed: doc?.parsed ?? null,
    }),
    [hfSections, sectionHfEdits, hfLinks, header, footer, hfVariants, doc],
  )
  const hfResolveAt = useCallback(
    (si: number, kind: 'header' | 'footer', variant: HfView) =>
      resolveHf(hfState, si, kind, variant),
    [hfState],
  )
  const hfValueAt = useCallback(
    (si: number, kind: 'header' | 'footer', variant: HfView) =>
      resolveHf(hfState, si, kind, variant).value,
    [hfState],
  )
  const hfLinkedAt = (si: number, kind: 'header' | 'footer', variant: HfView) =>
    hfLinked(hfState, si, kind, variant)
  const lastSectionIdx = Math.max(0, hfSections.length - 1)
  const shownHeader = hfValueAt(0, 'header', headerAreaView)
  const shownFooter = hfValueAt(lastSectionIdx, 'footer', footerAreaView)

  const hfImagesOf = (kind: 'header' | 'footer') =>
    hfResolveAt(
      kind === 'header' ? 0 : lastSectionIdx,
      kind,
      kind === 'header' ? headerAreaView : footerAreaView,
    ).images?.filter((img) => !img.floating)

  const commitHfAt = (
    si: number,
    kind: 'header' | 'footer',
    variant: HfView,
    next: HeaderFooter,
    ownerAtOpen?: number,
  ): boolean => {
    const target = hfCommitTarget(hfState, si, kind, variant, ownerAtOpen)
    if (!target) return false

    setSectionHfEdits((m) => ({ ...m, [target.key]: hfTextCommit(m[target.key], next) }))
    return true
  }

  const commitHfPictureAt = (
    si: number,
    kind: 'header' | 'footer',
    variant: HfView,
    drawing: number,
    edit: HfPictureEdit,
  ): boolean => {
    if (!hfCommitTarget(hfState, si, kind, variant)) return false
    setSectionHfEdits(
      (m) =>
        withHfPictureEdit({ ...hfState, edits: m }, si, kind, variant, drawing, edit)?.edits ?? m,
    )
    return true
  }

  const storyRevisionsRef = useRef<StoryRevision[]>([])
  const hfStateRef = useRef(hfState)
  hfStateRef.current = hfState

  const footnotesLiveRef = useRef(footnotes)
  footnotesLiveRef.current = footnotes
  const endnotesLiveRef = useRef(endnotes)
  endnotesLiveRef.current = endnotes

  const applyStoryRevisions = (
    targets: StoryRevision[],
    mode: 'accept' | 'reject',
    all = false,
  ): number => {
    const live = storyRevisionsRef.current
    const picked = targets
      .map((t) => liveStoryRevision(live, t))
      .filter((r): r is StoryRevision => !!r)
    if (picked.length === 0 && !all) return 0
    const locs = (kind: StoryRevision['story']['kind']) =>
      picked.filter((r) => r.story.kind === kind).map((r) => r.story)
    const nextNotes = { footnote: footnotesLiveRef.current, endnote: endnotesLiveRef.current }
    for (const kind of ['footnote', 'endnote'] as const) {
      const mine = locs(kind)
      if (mine.length === 0 && !all) continue

      nextNotes[kind] = all
        ? resolveNotes(nextNotes[kind], mine, mode, true).map((n) =>
            n.revisionsResolved?.some((r) => !r.filter)
              ? n
              : { ...n, revisionsResolved: [...(n.revisionsResolved ?? []), { mode }] },
          )
        : resolveNotes(nextNotes[kind], mine, mode)
      ;(kind === 'footnote' ? setFootnotes : setEndnotes)(nextNotes[kind])
      ;(kind === 'footnote' ? footnotesLiveRef : endnotesLiveRef).current = nextNotes[kind]
      setNotesDirty(true)
    }
    let state = hfStateRef.current
    const slots = new Map<string, StoryRevision[]>()
    for (const r of picked) {
      if (!r.story.hf) continue
      const key = `${r.story.hf.section}:${r.story.hf.kind}:${r.story.hf.variant}`
      slots.set(key, [...(slots.get(key) ?? []), r])
    }
    const hfTargets = all
      ? ownHfSlots(state).map((slot) => ({
          ...slot,
          revs: slots.get(`${slot.si}:${slot.kind}:${slot.variant}`) ?? [],
        }))
      : [...slots.values()].map((revs) => {
          const { section: si, kind, variant } = revs[0].story.hf!
          return { si, kind, variant, value: ownHf(state, si, kind, variant)?.value, revs }
        })
    for (const slot of hfTargets) {
      const { si, kind, variant, revs } = slot
      let value = slot.value
      if (!value) continue
      let pending = Object.values(state.edits).includes(value)

      const open = hfEditingRef.current
      const handle = hfEditorRef.current
      if (handle && open && open.kind === kind && open.owner === si) {
        const typed = handle.changed()
        handle.discard()
        if (typed) {
          value = typed
          pending = true
        }
      }
      const next = resolveHfValue(
        value,
        revs.map((r) => r.story),
        mode,
        pending,
        all,
      )
      const target = hfCommitTarget(state, si, kind, variant)
      if (!target) continue
      commitHfAt(si, kind, variant, next)
      state = { ...state, edits: { ...state.edits, [target.key]: next } }
      hfStateRef.current = state
    }
    if (editor) {
      const tr = editor.state.tr.setMeta(TRACK_IGNORE, true)
      const byPos = new Map<number, StoryRevision[]>()
      for (const r of picked) {
        if (r.story.textbox)
          byPos.set(r.story.textbox.pos, [...(byPos.get(r.story.textbox.pos) ?? []), r])
      }
      for (const [pos, revs] of byPos) {
        const node = tr.doc.nodeAt(pos)
        const boxes = node?.attrs?.textboxes as TextboxDisplay[] | null | undefined
        if (!node || !boxes) continue
        tr.setNodeMarkup(pos, undefined, {
          ...node.attrs,
          textboxes: resolveTextboxes(
            boxes,
            revs.map((r) => r.story),
            mode,
          ),
        })
      }
      if (tr.docChanged) editor.view.dispatch(tr)

      storyRevisionsRef.current = [
        ...collectHfRevisions(state),
        ...collectTextboxRevisions(editor.state.doc),
        ...collectNoteRevisions(editor.state.doc, 'footnote', nextNotes.footnote),
        ...collectNoteRevisions(editor.state.doc, 'endnote', nextNotes.endnote),
      ]
    }
    dirtyRef.current = true
    return picked.length
  }
  const setHfLink = (si: number, kind: 'header' | 'footer', variant: HfView, on: boolean) => {
    if (
      on &&
      !window.confirm(t(kind === 'header' ? 'appHfLinkConfirmHeader' : 'appHfLinkConfirmFooter'))
    )
      return

    if (on) hfEditorRef.current?.discard()
    if (!withHfLink(hfState, si, kind, variant, on)) return
    setSectionHfEdits(
      (m) => withHfLink({ ...hfState, edits: m }, si, kind, variant, on)?.edits ?? m,
    )
    setHfLinks((l) => withHfLink({ ...hfState, links: l }, si, kind, variant, on)?.links ?? l)
  }
  const setHfDistance = (si: number, kind: 'header' | 'footer', twips: number) => {

    const live = hfSections[si]
    const saved = live ? sections.findIndex((s) => s.lastBlockIndex === live.lastBlockIndex) : -1
    const cur = (saved >= 0 ? sections[saved].settings : undefined) ?? section
    if (!cur) return
    const next = { ...cur, [kind === 'header' ? 'headerDist' : 'footerDist']: twips }
    if (saved >= 0)
      setSections((prev) => prev.map((s, i) => (i === saved ? { ...s, settings: next } : s)))
    if (sections.length <= 1 || saved < 0 || saved === sections.length - 1) {
      setSection(next)
      setSectionDirty(true)
    } else setSectionsDirty((d) => (d.includes(saved) ? d : [...d, saved]))
  }

  useEffect(
    () =>
      subscribeSubEditorState((docChanged) => {
        if (docChanged) dirtyRef.current = true
        forceRender()
      }),
    [],
  )

  useEffect(() => {
    void window.desktop.getRecentFiles().then(setRecent)
    let revision = 0
    const loadSettings = () => {
      const request = ++revision
      void window.desktop.getAiSettings().then(
        next => { if (request === revision) setSettings(next) },
        () => {
          if (request !== revision) return
          // Keep the editor usable and do not continue using a stale credential
          // snapshot after the disk store has become unreadable.
          setSettings(DEFAULT_SETTINGS)
          console.warn('[word] AI settings are unavailable; no AI settings were changed')
        },
      )
    }
    loadSettings()
    const off = window.desktop.onAiSettingsChanged?.(loadSettings)
    return () => { revision++; off?.() }
  }, [])

  useEffect(() => {
    rememberAiPanelOpen('aidocs.showAi', preferredAiOpen)
  }, [preferredAiOpen])

  useEffect(() => {
    saveLeftPane(leftPane)
  }, [leftPane])

  const spellcheckWasOn = useRef(spellcheckActive)
  const respellKickBusy = useRef(false)

  const [respellNonce, setRespellNonce] = useState(0)
  const respellNonceSeen = useRef(0)

  const spellDiag = (line: string) => {
    try {
      window.desktop.spellDiag?.(line)
    } catch {

    }
  }
  useEffect(() => {
    let cancelRespellKick = () => {}
    localStorage.setItem(SPELLCHECK_KEY, spellcheck ? '1' : '0')
    spellDiag(
      `toggle spellcheck=${spellcheckActive} platform=${navigator.platform} composing=${editor.view.composing}`,
    )

    editor.setOptions({
      editorProps: {
        ...editor.options.editorProps,
        attributes: {
          ...(editor.options.editorProps.attributes as Record<string, string>),
          spellcheck: spellcheckActive ? 'true' : 'false',
        },
      },
    })

    const respellRequested = respellNonce !== respellNonceSeen.current
    if (spellcheckActive && (!spellcheckWasOn.current || respellRequested)) {
      let attempts = 0

      let cancelled = false
      let rafId = 0
      let retryTimer: ReturnType<typeof setTimeout> | undefined
      cancelRespellKick = () => {
        cancelled = true
        if (rafId) cancelAnimationFrame(rafId)
        if (retryTimer !== undefined) clearTimeout(retryTimer)
      }
      const runKick = () => {
        if (cancelled) return
        const view = editor.view
        const dom = view.dom
        if (!dom.isConnected) return spellDiag('kick abandoned: editor gone')
        if (!spellcheckActiveRef.current) return spellDiag('kick canceled: toggled off again')

        if (view.composing || respellKickBusy.current) {
          spellDiag(
            `kick deferred composing=${view.composing} busy=${respellKickBusy.current} attempt=${attempts}`,
          )
          if (attempts++ < 8) retryTimer = setTimeout(runKick, 600)
          else spellDiag('kick gave up after retries')
          return
        }
        respellKickBusy.current = true
        spellDiag('kick start')
        const sub = getActiveSubEditor()
        const prev = document.activeElement as HTMLElement | null

        const scroller = scrollContainerRef.current
        const pinTop = scroller?.scrollTop ?? 0
        const pinLeft = scroller?.scrollLeft ?? 0
        const pinScroll = () => {
          if (!scroller) return
          if (scroller.scrollTop !== pinTop) scroller.scrollTop = pinTop
          if (scroller.scrollLeft !== pinLeft) scroller.scrollLeft = pinLeft
        }
        scroller?.addEventListener('scroll', pinScroll, true)
        view.focus()
        const sel = window.getSelection()

        if (sel && !sel.isCollapsed) sel.collapseToEnd()

        const caretNode = sel?.anchorNode
        const caretText = caretNode instanceof Text ? caretNode : null
        const caretData = caretText?.data ?? null
        let sawKick = false
        let kickDown = false
        let kickPress = false

        const shield = (e: KeyboardEvent) => {
          let pass = false
          if (e.key === ' ') {
            if (e.type === 'keydown' && !kickDown) pass = kickDown = true
            else if (e.type === 'keypress' && !kickPress) pass = kickPress = true
          }
          if (pass && e.type === 'keypress') sawKick = true
          else if (!pass) e.preventDefault()
          e.stopPropagation()
        }
        document.addEventListener('keydown', shield, true)
        document.addEventListener('keypress', shield, true)
        const observer = (
          view as unknown as { domObserver: { stop: () => void; start: () => void } }
        ).domObserver
        observer.stop()
        const scrub = () => {

          if (caretText && caretData !== null && caretText.data !== caretData) {
            const now = caretText.data
            if (now.length === caretData.length + 1) {
              let i = 0
              while (i < caretData.length && now[i] === caretData[i]) i++
              caretText.deleteData(i, 1)
            }
            if (caretText.data !== caretData) caretText.data = caretData
            return
          }

          if (!sawKick) return
          const after = window.getSelection()
          const node = after?.anchorNode
          if (!(node instanceof Text) || !after || after.anchorOffset === 0) return
          if (node === caretText) return
          const ch = node.data[after.anchorOffset - 1]
          if (ch === ' ' || ch === '\u00a0') node.deleteData(after.anchorOffset - 1, 1)
        }
        void window.desktop
          .respellKick()
          .catch(() => undefined)
          .then(async () => {
            try {

              const deadline = Date.now() + 800
              while (!sawKick && Date.now() < deadline) {
                await new Promise((r) => setTimeout(r, 30))
              }

              if (sawKick) {
                await new Promise<void>((r) => {
                  if (typeof requestIdleCallback === 'function')
                    requestIdleCallback(() => r(), { timeout: 400 })
                  else setTimeout(r, 250)
                })
                await new Promise((r) => setTimeout(r, /win/i.test(navigator.platform) ? 900 : 150))
              }
              scrub()
            } finally {

              observer.start()
              document.removeEventListener('keydown', shield, true)
              document.removeEventListener('keypress', shield, true)
              respellKickBusy.current = false
              spellDiag(`kick done landed=${sawKick}`)

              if (dom.isConnected) {
                view.focus()

                if (sub) {
                  setActiveSubEditor(sub)
                  if (prev && prev !== dom) prev.focus({ preventScroll: true })
                }

                pinScroll()
              }

              scroller?.removeEventListener('scroll', pinScroll, true)
            }
          })
      }
      rafId = requestAnimationFrame(runKick)
    }
    spellcheckWasOn.current = spellcheckActive
    respellNonceSeen.current = respellNonce
    return () => cancelRespellKick()
  }, [editor, spellcheck, spellcheckActive, respellNonce])

  const zoomAnchorRef = useRef<{ vx: number; vy: number } | null>(null)
  useEffect(() => {
    const zoomWheel = createZoomWheelClassifier()
    const onWheel = (e: WheelEvent) => {
      if (!e.ctrlKey && !e.metaKey) return
      if (!(e.target as HTMLElement | null)?.closest?.('.editor-scroll')) return
      e.preventDefault()
      const intent = zoomWheel.feed(e, e.timeStamp)
      if (!intent) return
      const rect = scrollContainerRef.current?.getBoundingClientRect()
      const anchor = rect ? { vx: e.clientX - rect.left, vy: e.clientY - rect.top } : null
      setZoom((z) => {
        const next = nextDocsZoom(z, intent, e.deltaY)
        if (next !== z) zoomAnchorRef.current = anchor
        return next
      })
    }
    window.addEventListener('wheel', onWheel, { passive: false })
    return () => window.removeEventListener('wheel', onWheel)
  }, [])

  const scrollPosRef = useRef({ left: 0, top: 0 })
  const prevZoomRef = useRef(zoom)

  const editRestriction = protection?.enforced ? protection.edit : null

  const writeLocked = !!writeProtection?.hash && !modifyUnlocked

  const isProtected =
    !!doc?.sourcePreview || writeLocked ||
    editRestriction === 'readOnly' ||
    editRestriction === 'forms' ||
    editRestriction === 'comments'

  const commentsAllowed = !writeLocked && editRestriction === 'comments'

  const trackChangesForced = !writeLocked && editRestriction === 'trackedChanges'

  useEffect(() => {
    if (trackChangesForced && !trackChanges) setTrackChanges(true)
  }, [trackChangesForced, trackChanges])

  useEffect(() => {
    if (!editor) return
    editor.setEditable(!readMode && !isProtected)
    if (!readMode) return
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setReadMode(false)
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [editor, readMode, isProtected])

  // A new blank document has neither a path nor a content hash; give it a session-stable key so inline
  // completion still attaches (and its cache stays per-document) before the first save.
  const untitledCompletionKeys = useRef(new WeakMap<object, string>())
  const untitledCompletionKey = (parsed: object): string => {
    let key = untitledCompletionKeys.current.get(parsed)
    if (!key) {
      key = `untitled:${crypto.randomUUID()}`
      untitledCompletionKeys.current.set(parsed, key)
    }
    return key
  }
  const completionDocumentKey = doc
    ? doc.filePath || doc.hash || untitledCompletionKey(doc.parsed)
    : undefined
  useEffect(() => {
    if (!editor || !window.inlineCompletion || !completionDocumentKey || docLoading || tornDown ||
        readMode || isProtected || viewMode === 'outline' || revisionDisplay === 'original') return
    const completion = attachTiptapInlineCompletion({
      editor,
      api: window.inlineCompletion,
      mode: 'word',
      closeHistory,
      getDocumentKey: () => completionDocumentKey,
      canSuggest: (current) => !isPhasedContentPending() && canCompleteWordParagraph(current),
      hasPriorityInteraction: () => !!document.querySelector('.ctx-menu, .modal, [aria-modal="true"]'),
      getContext: wordCompletionContext,
      getTextBounds: (current, pos, _element, caret) => wordCompletionTextBounds(current.view, pos, caret, pageLayoutRef.current?.cuts),
      normalizeSuggestion: (raw, snapshot) => normalizeWordCompletion(raw, snapshot, editor.state.doc),
    })
    return () => completion.destroy()
  }, [editor, completionDocumentKey, docLoading, tornDown, readMode, isProtected, viewMode, revisionDisplay])

  useEffect(() => {
    if (!editor) return
    const storage = editor.storage.trackChanges as TrackChangesStorage
    storage.enabled = trackChanges
    storage.author = authorName()
    return onAuthorNameChanged(() => {
      storage.author = authorName()
    })
  }, [editor, trackChanges])

  useEffect(() => {
    if (!editor) return
    editor.storage.checkboxToggle.formsFill =
      !writeLocked && editRestriction === 'forms' && !readMode && !docLoading
  }, [editor, writeLocked, editRestriction, readMode, docLoading])

  useEffect(() => {
    if (!editor) return
    editor.commands.setOutlineViewActive(viewMode === 'outline')
  }, [editor, viewMode])

  useEffect(() => {
    document.title = doc ? doc.fileName : 'Neuprose Docs'
  }, [doc])

  useEffect(() => window.desktop.onTeardown?.(() => setTornDown(true)), [])

  useEffect(() => {
    window.desktop.reportViewMenuState?.({ aiSidebar: showAi, darkCanvas: darkPage })
  }, [showAi, darkPage])

  useEffect(() => {
    if (tornDown) return
    const timer = window.setInterval(() => {
      void writeRecoveryCopyImpl(fileCtxRef.current)
    }, 30_000)
    return () => window.clearInterval(timer)
  }, [tornDown])

  useEffect(() => {
    if (tornDown || !editor) return
    return installMcpBridge({ getCtx: () => fileCtxRef.current })
  }, [tornDown, editor])

  useEffect(() => {
    setLiveDocCjk(null)
  }, [doc])
  useEffect(() => {
    if (!editor) return
    const recompute = () => {
      let has = false
      editor.state.doc.descendants((node) => {
        if (has) return false
        if (node.isText && node.text && textHasCjk(node.text)) has = true
        return !has
      })
      setLiveDocCjk(has)
    }
    let timer = 0
    const onUpdate = () => {
      window.clearTimeout(timer)
      timer = window.setTimeout(recompute, 300)
    }
    editor.on('update', onUpdate)
    return () => {
      window.clearTimeout(timer)
      editor.off('update', onUpdate)
    }
  }, [editor])

  useEffect(() => {
    if (!splitView || !editor) return
    const sync = () => setSplitHtml(scriptFontHtml(editor.getHTML()))
    sync()
    let timer = 0
    const onUpdate = () => {
      window.clearTimeout(timer)
      timer = window.setTimeout(sync, 300)
    }
    editor.on('update', onUpdate)
    return () => {
      window.clearTimeout(timer)
      editor.off('update', onUpdate)
    }
  }, [splitView, editor])

  const pendingMixedExportRef = useRef<PendingPdfExport | false>(false)

  const [pendingExportTick, setPendingExportTick] = useState(0)

  const [showPrintDialog, setShowPrintDialog] = useState(false)
  const showPrintDialogRef = useRef(false)
  showPrintDialogRef.current = showPrintDialog

  const [exportLocksPreview, setExportLocksPreview] = useState(false)

  const printAutoOpenedPreviewRef = useRef(false)

  const fileCtxRef = useRef<FileActionContext>(null as unknown as FileActionContext)
  const agentSaveIntentRevisionRef = useRef(0)
  const formatSections: FormatSectionAccess = {
    read: () => fileCtxRef.current.sections.map(s =>
      s.lineNumberingOverride === undefined ? lineNumberingXmlOf(s.sectPrXml) : s.lineNumberingOverride),
    write: tags => {
      const ctx = fileCtxRef.current
      if (ctx.sections.length !== tags.length) throw new Error('文档分节已变化。')
      const next = ctx.sections.map((s, index) => {
        const tag = tags[index]!
        const original = lineNumberingXmlOf(s.sectPrXml)
        if (tag === (s.lineNumberingOverride === undefined ? original : s.lineNumberingOverride)) return s
        return { ...s, lineNumberingOverride: tag === original ? undefined : tag,
          settings: { ...s.settings, lineNumbers: tag ? lineNumberingOf(tag) : undefined } }
      })
      ctx.sections = next
      setSections(next)
      if (ctx.section) {
        const section = { ...ctx.section, lineNumbers: next.at(-1)?.settings.lineNumbers }
        ctx.section = section
        setSection(section)
      }
    },
  }

  const liveStylesRef = useRef<{ parsed: ParsedDocFull; styles: Map<string, StyleInfo> } | null>(
    null,
  )
  fileCtxRef.current = {
    editor,
    doc,
    dirtyRef,
    saveInFlightRef,
    saveIncompleteRef,
    pendingMixedExportRef,
    bumpPendingExportTick: () => setPendingExportTick((n) => n + 1),
    printAutoOpenedPreviewRef,
    setShowPrintDialog,
    setStatus,
    setRecent,
    setShowAi,
    setDoc,
    setAiPanelKey,
    setDocCss,
    setDocLoading,
    setReadMode,
    setLargeDocSpellOff,
    setShowPagePreview,
    section,
    sectionDirty,
    sections,
    sectionsDirty,
    trailingStartType,
    setSection,
    setSections,
    setSectionDirty,
    setSectionsDirty,
    setTrailingStartType,
    pageColor,
    pageColorDirty,
    setPageColor,
    setPageColorDirty,
    header,
    headerDirty,
    footer,
    footerDirty,
    setHeader,
    setHeaderDirty,
    setFooter,
    setFooterDirty,
    hfVariants,
    hfVariantsDirty,
    setHfVariants,
    setHfVariantsDirty,
    sectionHfEdits,
    setSectionHfEdits,
    pageCount: pageInfo.total,
    hfLinks,
    setHfLinks,
    titlePg,
    titlePgDirty,
    evenOddHf,
    evenOddHfDirty,
    setTitlePg,
    setTitlePgDirty,
    setEvenOddHf,
    setEvenOddHfDirty,
    mirrorMargins,
    mirrorMarginsDirty,
    setMirrorMargins,
    setMirrorMarginsDirty,
    pgNumEdit,
    pgNumDirtySections,
    setPgNumEdit,
    setPgNumDirtySections,
    pendingNumbering,
    numberingDirty,
    setPendingNumbering,
    styleUpserts,
    setStyleUpserts,
    defaultFonts,
    setDefaultFonts,
    fontSettingsVersionRef,
    currentSaveContext: () => fileCtxRef.current,
    settleFontSettings: async () => {
      await fontSettingsPendingRef.current?.catch(() => {})
      return fileCtxRef.current
    },
    comments,
    commentsDirty,
    setComments,
    setCommentsDirty,
    setShowComments,
    setCommentPanelOpen,
    setCommentPopup,
    setCommentComposing,
    watermark,
    watermarkDirty,
    setWatermark,
    setWatermarkDirty,
    watermarkStyle,
    setWatermarkStyle,
    watermarkPicture,
    setWatermarkPicture,
    inkAnnotations,
    inksDirty,
    setInkAnnotations,
    setInksDirty,
    setInkTool,
    footnotes,
    endnotes,
    notesDirty,
    setFootnotes,
    setEndnotes,
    setNotesDirty,
    sources,
    sourcesDirty,
    setSources,
    setSourcesDirty,
    zoteroDocumentData,
    zoteroDocumentDataDirty,
    setZoteroDocumentData,
    setZoteroDocumentDataDirty,
    themeFonts,
    themeFontsDirty,
    themeColors,
    themeColorsDirty,
    setThemeFonts,
    setThemeFontsDirty,
    setThemeColors,
    setThemeColorsDirty,
    trackChanges,
    setTrackChanges,
    trackRevisionsDirty,
    setTrackRevisionsDirty,
    protection,
    protectionDirty,
    setProtection,
    setProtectionDirty,
    writeProtection,
    writeProtectionDirty,
    setWriteProtection,
    setWriteProtectionDirty,
    removePersonalInfo,
    removePersonalInfoDirty,
    setRemovePersonalInfo,
    setRemovePersonalInfoDirty,
    onWriteProtectionLoaded: (wp) => {
      setModifyUnlocked(!wp?.hash)
      setModifyPwdPrompt(wp?.hash ? { value: '', errorKey: '' } : null)
    },
    setCompareResult,
    promptDocxPassword: (info) => {
      docPwdAttemptRef.current++
      setDocPwdPrompt({ path: info.path, name: info.name, value: '', errorKey: '', busy: false })
    },
  }

  const closeDocPwdPrompt = useCallback((expectedAttempt?: number) => {
    if (expectedAttempt !== undefined && docPwdAttemptRef.current !== expectedAttempt) return
    docPwdAttemptRef.current++
    setDocPwdPrompt(null)
  }, [])
  const loadFile = useCallback((result: OpenDocxResult) => loadFileImpl(fileCtxRef.current, result), [])
  const resetFile = useCallback(() => newFileImpl(fileCtxRef.current), [])
  const reportOpenFailed = useCallback((err: unknown) => {
    const error = err instanceof Error && err.message ? err.message : String(err)
    setStatus(t('appOpenFailed', { error }))
  }, [])
  const commitOpenedFile = useCallback(
    async (result: OpenDocxResult) => {
      if (!result) return
      bootHandledRef.current = true
      if ('needsPassword' in result && result.needsPassword) {
        try {
          await loadFile(result)
        } catch (err) {
          reportOpenFailed(err)
        }
        return
      }
      const pwdAttempt = ++docPwdAttemptRef.current
      let loaded = false
      try {
        loaded = (await loadFile(result)) === 'ok'
        if (loaded) closeDocPwdPrompt(pwdAttempt)
      } catch (err) {
        reportOpenFailed(err)
      } finally {
        if (!loaded && docPwdAttemptRef.current === pwdAttempt) {
          setDocPwdPrompt((prev) => (prev?.busy ? { ...prev, busy: false } : prev))
        }
      }
    },
    [closeDocPwdPrompt, loadFile, reportOpenFailed],
  )

  useEffect(
    () =>
      window.desktop.onRenamedDocx(({ oldPath, newPath }) => {
        setDoc((prev) =>
          prev && prev.filePath === oldPath
            ? {
                ...prev,
                filePath: newPath,
                fileName: newPath.split(/[\\/]/).pop() ?? prev.fileName,
              }
            : prev,
        )
      }),
    [],
  )

  useEffect(() => {
    if (!editor) return
    const unsubscribe = window.desktop.onOpenDocx((result) => {
      void commitOpenedFile(result)
    })

    bootPendingRef.current ??= Promise.all([
      window.desktop.consumePendingOpenDocx(),

      window.desktop.consumeNewBlankDoc(),
      window.desktop.consumeAiDocContent(),
    ])
    void bootPendingRef.current
      .then(async ([pending, , aiContent]) => {
        if (bootHandledRef.current) return
        bootHandledRef.current = true

        if (pending) await commitOpenedFile(pending)
        else await resetFile()
        if (aiContent && !pending) {

          for (let i = 0; i < 100 && !fileCtxRef.current.doc; i++) {
            await new Promise((resolve) => setTimeout(resolve, 20))
          }
          await applyAiDocContentImpl(fileCtxRef.current, aiContent)
        }
      })

      .catch((err) => {
        if (bootHandledRef.current) return
        bootHandledRef.current = true
        reportOpenFailed(err)
      })
    return unsubscribe
  }, [commitOpenedFile, editor, reportOpenFailed, resetFile])

  const openFile = useCallback(async () => {
    try {
      await commitOpenedFile(await window.desktop.openDocx())
    } catch (err) {
      bootHandledRef.current = true
      reportOpenFailed(err)
    }
  }, [commitOpenedFile, reportOpenFailed])

  const newFile = useCallback(
    () =>
      runGuardedDocumentAction(
        () => window.desktop.confirmDocumentReplace(),
        () => {
          closeDocPwdPrompt()
          return resetFile()
        },
      ),
    [closeDocPwdPrompt, resetFile],
  )

  const openRecent = useCallback(
    async (path: string) => {
      try {
        await commitOpenedFile(await window.desktop.openDocxPath(path))
      } catch (err) {
        bootHandledRef.current = true
        reportOpenFailed(err)
      }
    },
    [commitOpenedFile, reportOpenFailed],
  )

  const submitDocPwd = async () => {
    if (!docPwdPrompt || docPwdPrompt.busy || !docPwdPrompt.value) return
    const attempt = ++docPwdAttemptRef.current
    setDocPwdPrompt({ ...docPwdPrompt, busy: true, errorKey: '' })
    try {
      const res = await window.desktop.openDocxDecrypt(docPwdPrompt.path, docPwdPrompt.value)
      if (docPwdAttemptRef.current !== attempt) {
        if (res.ok) window.desktop.finishDocxOpen(res.result.dataUrl, false)
        return
      }
      if (res.ok) {
        setDocPwdPrompt(null)
        await commitOpenedFile(res.result)
        return
      }
      setDocPwdPrompt({
        ...docPwdPrompt,
        value: res.reason === 'wrong-password' ? '' : docPwdPrompt.value,
        busy: false,
        errorKey: res.reason === 'wrong-password' ? 'appDocPwdWrong' : 'appDocPwdUnsupported',
      })
    } catch (err) {
      if (docPwdAttemptRef.current !== attempt) return
      setDocPwdPrompt(null)
      reportOpenFailed(err)
    }
  }

  const cancelDocPwd = () => {
    docPwdAttemptRef.current++
    setDocPwdPrompt(null)
    setStatus(t('appCancel'))
  }

  const applyProtectDialog = async (result: ProtectDialogResult) => {
    setShowProtectDialog(false)
    let changed = false
    if (result.openPassword !== undefined) {
      const cur = fileCtxRef.current.doc
      const res = await window.desktop.setDocPassword(cur?.filePath ?? null, result.openPassword)
      if (res.ok) {
        agentSaveIntentRevisionRef.current++
        setDoc((d) => (d ? { ...d, encrypted: !!result.openPassword } : d))

        dirtyRef.current = true
        changed = true
      }
    }
    if (result.writeProtection !== undefined) {
      setWriteProtection(result.writeProtection)
      setWriteProtectionDirty(true)

      setModifyUnlocked(true)
      dirtyRef.current = true
      changed = true
    }
    if (result.protection !== undefined) {
      setProtection(result.protection)
      setProtectionDirty(true)
      dirtyRef.current = true
      changed = true
    }
    if (result.removePersonalInfo !== undefined) {
      setRemovePersonalInfo(result.removePersonalInfo)
      setRemovePersonalInfoDirty(true)
      dirtyRef.current = true
      changed = true
    }
    if (changed) setStatus(t('appProtectUpdated'))
  }

  const submitModifyPwd = async () => {
    if (!modifyPwdPrompt || !writeProtection) return
    if (await verifyProtectionPassword(modifyPwdPrompt.value, writeProtection)) {
      setModifyUnlocked(true)
      setModifyPwdPrompt(null)
    } else {
      setModifyPwdPrompt({ value: '', errorKey: 'appDocPwdWrong' })
    }
  }

  const save = useCallback(
    (saveAs: boolean, auto = false) => saveImpl(fileCtxRef.current, saveAs, auto),
    [],
  )

  const [mergeSource, setMergeSource] = useState<MergeDataSource | null>(null)

  const pickMergeDataSource = useCallback(async () => {
    const result = await window.desktop.pickMergeDataSource()
    if (!result) return
    if (!result.ok) {
      setStatus(result.error)
      return
    }
    setMergeSource(result.source)
    setStatus(
      t('appMergeSourceLoaded', {
        name: result.source.name,
        n: result.source.records.length,
      }),
    )
  }, [])

  const mergeMailings = useCallback(
    async (request: MailMergeRequest): Promise<MailMergeResponse> => {
      try {
        const files = await buildMailMergeFiles(fileCtxRef.current, request)
        if (files.length === 0) return { ok: false, error: t('appMergeNothingToWrite') }
        const written = await window.desktop.writeMergeOutput({
          mode: request.mode,
          files: files.map((file) => ({
            name: file.name,
            data: file.bytes.buffer.slice(
              file.bytes.byteOffset,
              file.bytes.byteOffset + file.bytes.byteLength,
            ) as ArrayBuffer,
          })),
        })
        if (written.ok) {
          setStatus(t('appMergeWritten', { n: written.count ?? files.length }))
        }
        return written
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
    [],
  )

  const nameWithAi = useCallback(async () => {
    if (!fileCtxRef.current.doc) return
    const generation = currentDocGeneration()
    const proposed = await suggestedSaveAsName(fileCtxRef.current).catch(() => '')
    if (generation !== currentDocGeneration()) return
    await saveImpl(fileCtxRef.current, true, false, proposed || undefined)
  }, [])

  const pendingSectionSaveRef = useRef(false)
  useEffect(() => {
    if (pendingSectionSaveRef.current && doc?.filePath) {
      pendingSectionSaveRef.current = false
      void save(false, true)
    }
  })

  const effectiveSectPrXml = (idx: number): string | null => {
    const sec = sections[idx]
    if (!sec) return null
    if (sec.pendingBreak) return sec.sectPrXml
    const isLast = idx === sections.length - 1
    let xml = sec.sectPrXml
    if (isLast ? sectionDirty : sectionsDirty.includes(idx)) {
      xml = applySectionSettings(xml, (isLast && section) || sec.settings)
      xml = applyTitlePg(xml, isLast ? titlePg : sec.titlePg)
    } else if (isLast && titlePgDirty) {
      xml = applyTitlePg(xml, titlePg)
    }
    if (isLast ? pgNumEdit !== null : pgNumDirtySections.includes(idx)) {
      const pg = isLast ? pgNumEdit : { fmt: sec.pageNumberFmt, start: sec.pageNumberStart }
      xml = applyPageNumType(xml, pg?.fmt, pg?.start)
    }
    return xml
  }

  const insertSectionBreak = useCallback(
    (
      type: SectionInfo['startType'],
      afterBlockIndex?: number,

      ai?: { sectPr: string; sections: SectionInfo[] },
    ) => {
      if (!editor || !doc) return
      const pmDoc = editor.state.doc
      const live = ai?.sections ?? sections

      const targetSection =
        afterBlockIndex === undefined
          ? activeSection
          : sectionIndexAtBlock(pmDoc, live, Math.max(afterBlockIndex, 0))
      const target = live[targetSection]
      const sectPrCopy =
        ai?.sectPr ||
        effectiveSectPrXml(targetSection) ||
        applySectionSettings(
          '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>',
          section ?? sections[0]?.settings ?? DEFAULT_SECTION,
        )
      const genXml = `<w:p><w:pPr>${sectPrCopy}</w:pPr></w:p>`

      const pendingXml = target?.pendingBreak ? applySectionStartType(target.sectPrXml, type) : null
      if (pendingXml) patchPendingSectPr(editor, live, targetSection, pendingXml)
      const { $head } = editor.state.selection
      let pos = $head.depth > 0 ? $head.after(1) : $head.pos
      if (afterBlockIndex !== undefined) {
        pos = 0
        for (let i = 0; i <= afterBlockIndex && i < pmDoc.childCount; i++)
          pos += pmDoc.child(i).nodeSize
      }
      editor
        .chain()
        .focus()
        .insertContentAt(pos, {
          type: 'docProtected',
          attrs: {
            blockType: 'passthrough',
            label: 'Section break paragraph',
            previewText: '',
            genXml,
          },
        })
        .run()

      if (pendingXml) {
        setSections((prev) =>
          prev.map((s, i) =>
            i === targetSection ? { ...s, startType: type, sectPrXml: pendingXml } : s,
          ),
        )
      } else if (live.length === 0 || targetSection === live.length - 1) {
        setTrailingStartType(type)
      } else {
        setSections((prev) =>
          prev.map((s, i) => (i === targetSection ? { ...s, startType: type } : s)),
        )
        setSectionsDirty((d) => (d.includes(targetSection) ? d : [...d, targetSection]))
      }
      const labels: Record<SectionInfo['startType'], string> = {
        nextPage: t('appBreakNextPage'),
        continuous: t('appBreakContinuous'),
        evenPage: t('appBreakEvenPage'),
        oddPage: t('appBreakOddPage'),

        nextColumn: t('appBreakNextPage'),
      }
      if (doc.filePath) {
        pendingSectionSaveRef.current = true
        setStatus(t('appSectionBreakInserted', { type: labels[type] }))
      } else {
        setStatus(t('appSectionBreakPending'))
      }
    },
    // eslint-disable-next-line react-hooks/exhaustive-deps -- effectiveSectPrXml is rebuilt per render from the state listed here
    [
      editor,
      doc,
      sections,
      activeSection,
      section,
      sectionDirty,
      sectionsDirty,
      titlePg,
      titlePgDirty,
      pgNumEdit,
      pgNumDirtySections,
    ],
  )
  const insertSectionBreakRef = useRef(insertSectionBreak)
  insertSectionBreakRef.current = insertSectionBreak

  const numIdFloorRef = useRef(0)

  const numberingCtxRef = useRef<NumberingContext>(null as unknown as NumberingContext)
  numberingCtxRef.current = {
    editor,
    doc,
    pendingNumbering,
    setPendingNumbering,
    numIdFloorRef,
    setStatus,
    linkStyle: (styleId, numId, ilvl) =>
      setStyleUpserts((prev) => ({
        ...prev,
        [styleId]: {
          ...(prev[styleId] ?? { styleId }),
          styleId,
          pPr: { ...(prev[styleId]?.pPr ?? {}), numPr: { numId, ilvl } },
        },
      })),
  }

  const createCustomListDef = useCallback(
    (levels: CustomNumberingLevel[]) => createCustomListDefImpl(numberingCtxRef.current, levels),
    [],
  )
  const allocateListNumId = useCallback(
    (kind: 'bullet' | 'ordered') => allocateListNumIdImpl(numberingCtxRef.current, kind),
    [],
  )
  const restartNumbering = useCallback(() => restartNumberingImpl(numberingCtxRef.current), [])
  const continueNumbering = useCallback(() => continueNumberingImpl(numberingCtxRef.current), [])

  const [listDialog, setListDialog] = useState<ListDialogKind | null>(null)
  const [listRecentsEpoch, setListRecentsEpoch] = useState(0)
  const recentLists = useMemo(
    () => ({
      bullets: recentListPresets('bullets'),
      numbers: recentListPresets('numbers'),
      multi: recentListPresets('multi'),
    }),

    // eslint-disable-next-line react-hooks/exhaustive-deps
    [listRecentsEpoch],
  )
  const documentLists = useMemo(() => {
    if (!doc) return undefined
    const defs = new Map(doc.parsed.numbering)
    for (const d of pendingNumbering.newDefs) {
      const overlay = (
        editor?.storage.listNumbering as { defs?: Map<string, NumberingDef> } | undefined
      )?.defs?.get(d.numId)
      if (overlay) defs.set(d.numId, overlay)
    }
    return documentListPresets(defs.values())
  }, [doc, pendingNumbering.newDefs, editor])
  const applyDefinedList = useCallback(
    (levels: CustomNumberingLevel[], kind: 'bullets' | 'numbers' | 'multi') => {
      if (!editor) return
      const numId = createCustomListDefImpl(numberingCtxRef.current, levels)
      if (!numId) return
      rememberListPreset(kind, levels)
      setListRecentsEpoch((n) => n + 1)
      const ilvl = editor.isActive('docListItem')
        ? Number(editor.getAttributes('docListItem').ilvl) || 0
        : 0
      editor
        .chain()
        .focus()
        .setNode('docListItem', {
          kind: levels[0]?.numFmt === 'bullet' ? 'bullet' : 'ordered',
          numId,
          ilvl,
        })
        .run()
      setListDialog(null)
    },
    [editor],
  )
  const changeListLevel = useCallback(
    (ilvl: number) => {
      if (editor) changeListLevelImpl(editor, ilvl)
    },
    [editor],
  )
  const listTarget = listDialog ? currentListTargetImpl(numberingCtxRef.current) : null

  useEffect(() => {
    if (!editor) return
    const storage = editor.storage.autocorrect
    storage.hooks = {
      bulletNumId: () => allocateListNumId('bullet'),
      numberedNumId: (numFmt, pattern, start) => {
        const levels = numberPresetLevels(numFmt, pattern)
        if (start > 1) levels[0] = { ...levels[0], start }
        return createCustomListDef(levels)
      },
    }
    return () => {
      storage.hooks = null
    }
  }, [editor, allocateListNumId, createCustomListDef])

  const fieldValue = useCallback(
    (instr: string): string => {
      const kw = instr.trim().split(/\s+/)[0]?.toUpperCase()
      const now = new Date()
      switch (kw) {
        case 'DATE':
        case 'CREATEDATE':
        case 'SAVEDATE':
          return now.toLocaleDateString('zh-CN')
        case 'TIME':
          return now.toLocaleTimeString('zh-CN', { hour: '2-digit', minute: '2-digit' })
        case 'NUMPAGES':
          return String(pageInfo.total)
        case 'PAGE':
          return String(pageInfo.current)
        case 'FILENAME':
          return doc?.fileName ?? ''
        case 'MERGEFIELD': {

          const name = mergeFieldName(instr)
          return name ? placeholderText(name) : ''
        }
        default:
          return ''
      }
    },
    [pageInfo, doc],
  )

  const insertField = useCallback(
    (instr: string) => {
      if (!editor) return
      const value = fieldValue(instr) || ' '
      editor
        .chain()
        .focus()
        .insertContent({
          type: 'text',
          text: value,
          marks: [{ type: 'instrField', attrs: { instr } }],
        })
        .unsetMark('instrField')
        .run()
      setStatus(t('appFieldInserted', { instr }))
    },
    [editor, fieldValue],
  )

  const updateFields = useCallback(() => {
    if (!editor) return
    const { state, view } = editor
    const jobs: Array<{ from: number; to: number; text: string; marks: readonly PmMark[] }> = []
    state.doc.descendants((node, pos) => {
      if (!node.isText) return
      const mark = node.marks.find((m) => m.type.name === 'instrField')
      if (!mark) return
      const next = fieldValue(String(mark.attrs.instr))
      if (next && next !== node.text) {
        jobs.push({ from: pos, to: pos + node.nodeSize, text: next, marks: node.marks })
      }
    })
    if (jobs.length === 0) {
      setStatus(t('appNoFieldsToUpdate'))
      return
    }
    let tr = state.tr
    for (const j of jobs.sort((a, b) => b.from - a.from)) {
      tr = tr.replaceWith(j.from, j.to, state.schema.text(j.text, [...j.marks]))
    }
    view.dispatch(tr)
    setStatus(t('appFieldsUpdated', { n: jobs.length }))
  }, [editor, fieldValue])

  useEffect(() => {
    editorRef.current = editor
    zoteroControllerRef.current = null
  }, [editor])

  useEffect(
    () =>
      window.desktop.onZoteroRequest(async (request) => {
        try {
          const activeEditor = editorRef.current
          if (!activeEditor) throw new Error('No active Neuprose document')
          const controller =
            zoteroControllerRef.current ??
            new ZoteroDocumentController(activeEditor, {
              get: () => zoteroDocumentDataRef.current,
              set: (value) => {
                setZoteroDocumentData(value)
                setZoteroDocumentDataDirty(true)
              },
            })
          zoteroControllerRef.current = controller
          const result = await controller.handle(request)
          window.desktop.respondToZotero({ requestId: request.requestId, ok: true, result })
        } catch (error) {
          window.desktop.respondToZotero({
            requestId: request.requestId,
            ok: false,
            error: error instanceof Error ? error.message : String(error),
          })
        }
      }),
    [setZoteroDocumentData],
  )

  useEffect(() => {
    if (!editor) return
    const fill = () => {
      const missing: Array<{ pos: number; attrs: Record<string, unknown> }> = []
      const reuse: Partial<Record<'bullet' | 'ordered', string>> = {}
      editor.state.doc.descendants((node, pos) => {
        if (node.type.name !== 'docListItem') return
        const kind = (node.attrs.kind as 'bullet' | 'ordered') ?? 'bullet'
        if (node.attrs.numId !== null) {
          if (!reuse[kind]) reuse[kind] = String(node.attrs.numId)
          return
        }
        missing.push({ pos, attrs: node.attrs })
      })
      if (missing.length === 0) return
      const idOf: Partial<Record<'bullet' | 'ordered', string | null>> = {}
      let tr = editor.state.tr
      for (const item of missing) {
        const kind = (item.attrs.kind as 'bullet' | 'ordered') ?? 'bullet'
        if (!(kind in idOf)) idOf[kind] = reuse[kind] ?? allocateListNumId(kind)
        const numId = idOf[kind]
        if (numId) tr = tr.setNodeMarkup(item.pos, undefined, { ...item.attrs, numId })
      }
      if (tr.docChanged) {
        const before = editor.state.doc
        editor.view.dispatch(tr)
        carryDocSeen(editor, before)
      }
    }
    editor.on('update', fill)
    return () => {
      editor.off('update', fill)
    }
  }, [editor, allocateListNumId])

  const openPgNumModal = useCallback(() => {
    const sec = sections[Math.min(activeSection, sections.length - 1)]
    setPgNumModal({
      fmt: sec?.pageNumberFmt ?? 'decimal',
      start: sec?.pageNumberStart !== undefined ? String(sec.pageNumberStart) : '',
    })
  }, [sections, activeSection])

  const applyPgNumFormat = useCallback(() => {
    if (!pgNumModal) return
    const fmt = pgNumModal.fmt === 'decimal' ? undefined : pgNumModal.fmt
    const start =
      pgNumModal.start.trim() === '' ? undefined : Math.max(0, parseInt(pgNumModal.start, 10) || 0)
    const idx = sections.length > 0 ? Math.min(activeSection, sections.length - 1) : -1
    if (idx >= 0) {
      setSections((prev) =>
        prev.map((s, i) => (i === idx ? { ...s, pageNumberFmt: fmt, pageNumberStart: start } : s)),
      )
    }
    if (idx < 0 || idx === sections.length - 1) {
      setPgNumEdit({
        ...(fmt !== undefined ? { fmt } : {}),
        ...(start !== undefined ? { start } : {}),
      })
    } else {
      setPgNumDirtySections((d) => (d.includes(idx) ? d : [...d, idx]))
    }
    setPgNumModal(null)
    setStatus(t('appPgNumFormatSet'))
  }, [pgNumModal, sections, activeSection])

  const exportPdf = useCallback(
    (outPath?: string) => exportPdfImpl(fileCtxRef.current, outPath),
    [],
  )
  const exportHtml = useCallback(
    (outPath?: string) => exportHtmlImpl(fileCtxRef.current, outPath),
    [],
  )
  const exportMarkdown = useCallback(
    (outPath?: string) => exportMarkdownImpl(fileCtxRef.current, outPath),
    [],
  )
  const exportImages = useCallback(() => exportImagesImpl(fileCtxRef.current), [])
  const printDoc = useCallback(() => printDocImpl(fileCtxRef.current), [])

  useEffect(() => {
    ;(window as unknown as Record<string, unknown>).__exportPdf = exportPdf
    ;(window as unknown as Record<string, unknown>).__exportImages = exportImages
    ;(window as unknown as Record<string, unknown>).__openPagePreview = () =>
      setShowPagePreview(true)
    ;(window as unknown as Record<string, unknown>).__setRevisionDisplay = (
      mode: RevisionDisplayMode,
    ) => setRevisionDisplay(mode)
  }, [exportPdf, exportImages])

  const headlessExportStartedRef = useRef(false)
  useEffect(() => {
    if (headlessExportStartedRef.current) return
    headlessExportStartedRef.current = true
    void (async () => {
      const target = await window.desktop.consumeHeadlessExport()
      if (!target) return
      const report = await runHeadlessDocumentExport(
        target.outPath,

        () => {
          const doc = fileCtxRef.current.doc
          return { opened: typeof doc?.filePath === 'string', failed: doc?.filePath === null }
        },
        target.format === 'html' ? exportHtml : target.format === 'md' ? exportMarkdown : exportPdf,
      )
      window.desktop.headlessExportDone(report)
    })()
  }, [exportPdf, exportHtml, exportMarkdown])

  useEffect(() => {
    const pending = pendingMixedExportRef.current
    if (pending === false) return
    if (!showPagePreview) {

      pendingMixedExportRef.current = false
      pending.resolve(false)
      setStatus(t('appExportPdfCanceled'))
      return
    }

    const claim = () => {
      if (pendingMixedExportRef.current !== pending) return false
      pendingMixedExportRef.current = false
      return true
    }
    const timer = window.setTimeout(async () => {

      for (let i = 0; i < 40 && !document.querySelector('.pv-page'); i++) {
        await new Promise((r) => window.setTimeout(r, 250))
        if (pendingMixedExportRef.current !== pending) return
        if (!document.querySelector('.pagination-preview')) {
          if (!claim()) return
          pending.resolve(false)
          setStatus(t('appExportPdfCanceled'))
          return
        }
      }
      if (!claim()) return
      if (!document.querySelector('.pv-page')) {
        pending.resolve(false)
        setStatus(t('appExportPdfFailed', { error: 'pagination preview produced no pages' }))
        return
      }
      setExportLocksPreview(true)
      const ok = await exportPdf(pending.outPath).catch(() => false)
      setExportLocksPreview(false)

      if (pending.closePreview && !showPrintDialogRef.current) setShowPagePreview(false)
      pending.resolve(ok)
    }, 1200)
    return () => window.clearTimeout(timer)
  }, [showPagePreview, pendingExportTick, exportPdf])

  const closePrintDialog = useCallback(() => {
    setShowPrintDialog(false)
    if (printAutoOpenedPreviewRef.current) {
      printAutoOpenedPreviewRef.current = false
      setShowPagePreview(false)
    }
  }, [])

  const [notePrompt, setNotePrompt] = useState<NotePrompt | null>(null)

  const reviewCtxRef = useRef<ReviewContext>(null as unknown as ReviewContext)
  reviewCtxRef.current = {
    editor,
    doc,
    dirtyRef,
    setStatus: (message, accepted) => setStatus(accepted ? { revisionAccepted: message } : message),
    notePrompt,
    setNotePrompt,
    footnotes,
    endnotes,
    setFootnotes,
    setEndnotes,
    setNotesDirty,

    get comments() {
      return commentsLiveRef.current
    },
    setComments,
    setCommentsDirty,
    setCommentComposing,
    setShowComments,
    setCommentFocus,
    setInkAnnotations,
    setInksDirty,
    setCompareResult,
    get revisionFilter() {
      return revisionFilterRef.current
    },
    showRevision: (target) => showRevision(target),
    storyRevisions: () => storyRevisionsRef.current,
    applyStoryRevisions: (targets, mode, all) => applyStoryRevisions(targets, mode, all),
    currentStoryRevision: () =>
      storyRevisionsRef.current.find((r) => r.story.id === lastStoryRef.current) ?? null,
  }

  const insertNote = useCallback((kind: 'footnote' | 'endnote') => {
    setNotePrompt({ kind })
  }, [])

  const editNote = useCallback((kind: 'footnote' | 'endnote', id: string) => {
    setNotePrompt({ kind, id })
  }, [])

  const submitNote = useCallback((text: string) => submitNoteImpl(reviewCtxRef.current, text), [])

  const deleteNote = useCallback(
    (kind: 'footnote' | 'endnote', id: string) => deleteNoteImpl(reviewCtxRef.current, kind, id),
    [],
  )

  useEffect(() => {
    if (!editor) return
    const done = new Set(comments.filter((c) => c.done).map((c) => c.id))
    editor.view.dispatch(editor.state.tr.setMeta(resolvedCommentsPluginKey, done))
  }, [editor, comments])

  const cancelNewComment = useCallback(() => cancelNewCommentImpl(reviewCtxRef.current), [])
  const startNewComment = useCallback(() => startNewCommentImpl(reviewCtxRef.current), [])

  const startRedaction = useCallback(() => {
    if (!editor) return
    const { from, to } = editor.state.selection
    if (from === to) return
    setRedactTarget({
      from,
      to,
      seed: editor.state.doc.textBetween(from, to, ' ').trim().slice(0, 24),
    })
  }, [editor])

  const clearRedaction = useCallback(() => {
    if (!editor) return
    editor.commands.unsetRedaction()
  }, [editor])

  const submitNewComment = useCallback(
    (text: string, image?: CommentImage) => submitNewCommentImpl(reviewCtxRef.current, text, image),
    [],
  )
  const replyToComment = useCallback(
    (parentId: string, text: string) => replyToCommentImpl(reviewCtxRef.current, parentId, text),
    [],
  )
  const editComment = useCallback(
    (id: string, text: string) => editCommentImpl(reviewCtxRef.current, id, text),
    [],
  )
  const resolveComment = useCallback(
    (id: string, done: boolean) => resolveCommentImpl(reviewCtxRef.current, id, done),
    [],
  )
  const deleteComment = useCallback((id: string) => deleteCommentImpl(reviewCtxRef.current, id), [])
  const handleRevision = useCallback(
    (action: 'accept' | 'reject', scope: RevisionScope) =>
      handleRevisionImpl(reviewCtxRef.current, action, scope),
    [],
  )
  const handleRevisionRange = useCallback(
    (action: 'accept' | 'reject', target: RevisionRange) =>
      handleRevisionRangeImpl(reviewCtxRef.current, action, target),
    [],
  )

  const showRevision = useCallback(
    (target: RevisionRange) => {
      if (!editor) return
      const show = target.story
        ? () => showStoryRevisionRef.current(target as StoryRevision)
        : () => {
            setActiveStoryId(null)
            selectRevision(editor, target)
          }
      if (revisionHiddenIn(revisionDisplayRef.current, target)) {
        setRevisionDisplay('all')
        window.setTimeout(show, 0)
      } else show()
    },
    [editor],
  )

  const [activeStoryId, setActiveStoryIdState] = useState<string | null>(null)
  const lastStoryRef = useRef<string | null>(null)
  const setActiveStoryId = (id: string | null) => {
    lastStoryRef.current = id
    setActiveStoryIdState(id)
  }

  const showStoryRevision = (target: StoryRevision) => {
    if (!editor) return
    const { story } = target
    if (story.hf) {
      const { section: si, kind } = story.hf

      const last = Math.max(0, hfStateRef.current.sections.length - 1)
      const edge = kind === 'header' ? si === 0 : si === last
      const strip = edge
        ? null
        : document.querySelector<HTMLElement>(
            `.page-gap-hf.page-hf-${kind}[data-hf-section="${si}"]`,
          )
      if (strip) startGapHfEditRef.current(strip)
      else if (edge) openHfEditorRef.current(kind)
      setActiveStoryId(story.id)
      return
    }
    if (target.from >= 0 && target.from <= editor.state.doc.content.size) {
      const tr = editor.state.tr
      tr.setSelection(TextSelection.near(tr.doc.resolve(target.from), 1))
      tr.scrollIntoView()
      tr.setMeta(TRACK_IGNORE, true)
      editor.view.dispatch(tr)
      editor.view.focus()
    }

    setActiveStoryId(story.id)
    if (story.noteId) {
      window.setTimeout(() => {
        const row = document.querySelector<HTMLElement>(
          `.page-gap-note[data-note-id="${CSS.escape(story.noteId!)}"]`,
        )
        if (!row) return
        row.scrollIntoView({ block: 'nearest' })
        row.classList.add('rev-target')
        window.setTimeout(() => row.classList.remove('rev-target'), 1500)
      }, 50)
    }
  }
  const showStoryRevisionRef = useRef(showStoryRevision)
  showStoryRevisionRef.current = showStoryRevision
  const addInk = useCallback(
    (annotation: InkAnnotation) => addInkImpl(reviewCtxRef.current, annotation),
    [],
  )
  const removeInks = useCallback((ids: string[]) => removeInksImpl(reviewCtxRef.current, ids), [])
  const clearInks = useCallback(() => clearInksImpl(reviewCtxRef.current), [])
  const compareWithFile = useCallback(() => compareWithFileImpl(reviewCtxRef.current), [])

  const [revisionRanges, setRevisionRanges] = useState<RevisionRange[]>([])

  const markupExtra = useMemo(() => {
    if (revisionDisplay === 'simple') return 0
    const commentCards = commentsUi.cards && comments.some((c) => !c.parentId && !c.done)
    const revKinds = balloonsActive ? balloonRevKinds(balloonMode) : null
    const revBalloons =
      !!revKinds &&
      revisionRanges.some((r) => {
        const k = balloonKindOf(r.kind)
        return k != null && revKinds.has(k)
      })
    return (revBalloons ? tcOptions.balloonWidth : 0) + (commentCards ? COMMENT_AREA_W : 0)
  }, [
    comments,
    revisionRanges,
    commentsUi.cards,
    revisionDisplay,
    balloonMode,
    balloonsActive,
    tcOptions.balloonWidth,
  ])

  useEffect(() => {
    setInlineComments(comments)
    if (editor && balloonMode === 'inline')
      editor.view.dispatch(editor.state.tr.setMeta('addToHistory', false))
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [comments])

  const rawFitWidth = useCallback(() => {
    if (!section) return null
    const scroller = document.querySelector('.editor-scroll')
    if (!scroller) return null
    return ((scroller.clientWidth - 48) / (twipsToPx(section.pageWidth) + markupExtra)) * 100
  }, [section, markupExtra])

  // Automatic fits may restore the previous scale, but must not zoom past it.
  type FitState = { mode: ZoomFitMode; value: number; ceiling?: number }
  const lastFitRef = useRef<FitState | null>(null)
  const zoomLiveRef = useRef(zoom)
  useEffect(() => {
    zoomLiveRef.current = zoom
  }, [zoom])

  const fitZoomFor = useCallback(
    (mode: ZoomFitMode): number | null => {
      if (!section) return null
      const scroller = document.querySelector('.editor-scroll')
      if (!scroller) return null
      const pad = 48
      const wFit =
        ((scroller.clientWidth - pad) / (twipsToPx(section.pageWidth) + markupExtra)) * 100
      const hFit = ((scroller.clientHeight - pad) / twipsToPx(section.pageHeight)) * 100
      const textW = twipsToPx(section.pageWidth - section.marginLeft - section.marginRight)
      const tFit = ((scroller.clientWidth - pad) / (textW + markupExtra)) * 100
      if (mode === 'multi') {

        const slotW = twipsToPx(section.pageWidth) + markupExtra
        const byHeight = clampDocsZoom(Math.floor(hFit))
        if (multipageColumns(scroller.clientWidth, slotW, byHeight) >= 2) return byHeight
        return clampDocsZoom(Math.floor(multipageZoomForColumns(scroller.clientWidth, slotW, 2)))
      }

      const next = mode === 'width' ? wFit : mode === 'text' ? tFit : Math.min(wFit, hFit)
      return clampDocsZoom(Math.floor(next))
    },
    [section, markupExtra],
  )

  const [multipageMode, setMultipageMode] = useState(false)

  const refitZoom = useCallback(
    (mode: ZoomFitMode, ceiling?: number) => {
      const fit = fitZoomFor(mode)
      if (fit == null) return
      // Removing the last balloon must not change the reading scale mid-thread.
      const applied =
        ceiling == null ? fit : Math.min(fit, ceiling, commentsUi.panel ? zoomLiveRef.current : ceiling)
      lastFitRef.current = { mode, value: applied, ceiling }
      zoomLiveRef.current = applied
      setZoom(applied)
    },
    [fitZoomFor, commentsUi.panel],
  )
  const zoomFit = useCallback(
    (mode: ZoomFitMode) => {
      setMultipageMode(mode === 'multi')
      refitZoom(mode)
    },
    [refitZoom],
  )

  useEffect(() => {
    const el = document.querySelector('.editor-scroll')
    if (!doc || !el) return
    let lastWidth = -1
    const ro = new ResizeObserver(() => {
      const raw = rawFitWidth()
      if (raw == null) return
      const widthChanged = el.clientWidth !== lastWidth
      lastWidth = el.clientWidth
      const lf = lastFitRef.current
      if (lf != null && Math.abs(zoomLiveRef.current - lf.value) <= 0.5) {
        refitZoom(lf.mode, lf.ceiling)
        return
      }

      if (!widthChanged || zoomLiveRef.current <= raw + 0.5) return
      refitZoom('width', zoomLiveRef.current)
    })
    ro.observe(el)
    return () => ro.disconnect()
  }, [doc, refitZoom, rawFitWidth])

  useEffect(() => {
    if (!doc) return
    const raw = rawFitWidth()
    if (raw == null) return
    const lf = lastFitRef.current
    if (lf != null && Math.abs(zoomLiveRef.current - lf.value) <= 0.5) refitZoom(lf.mode, lf.ceiling)
    else if (zoomLiveRef.current > raw + 0.5) refitZoom('width', zoomLiveRef.current)
  }, [doc, markupExtra, rawFitWidth, refitZoom])

  const preReadZoomRef = useRef<{
    zoom: number
    fit: FitState | null
  } | null>(null)
  useLayoutEffect(() => {
    if (readMode) {
      preReadZoomRef.current = { zoom: zoomLiveRef.current, fit: lastFitRef.current }
      lastFitRef.current = null
      zoomLiveRef.current = 100
      setZoom(100)
    } else if (preReadZoomRef.current) {
      const prev = preReadZoomRef.current
      preReadZoomRef.current = null
      lastFitRef.current = prev.fit
      zoomLiveRef.current = prev.zoom
      setZoom(prev.zoom)
    }
  }, [readMode])

  const noteStyleOf = useMemo(() => {
    const cache = new Map<string, ReturnType<typeof resolveNoteStyle>>()
    return (note?: Pick<NoteInfo, 'styleId' | 'spacing' | 'richParas'>) => {
      const runStyle = noteRunStyle(note?.richParas)
      const key = `${note?.styleId ?? ''}|${JSON.stringify(note?.spacing ?? null)}|${runStyle.fontFamily ?? ''}|${runStyle.sizeHalfPoints ?? ''}`
      let v = cache.get(key)
      if (!v) {
        v = doc
          ? { ...resolveNoteStyle(doc.parsed, note?.styleId, note?.spacing), ...runStyle }
          : {}
        cache.set(key, v)
      }
      return v
    }
  }, [doc])

  const noteRenderInfoOf = useMemo(() => {
    const cache = new Map<
      string,
      { height: number; lineHeightPx: number; fontSizePt: number; fontFamily?: string }
    >()
    return (
      fn: NoteInfo | undefined,
      no: number,
      sec: SectionSettings,
      kind: NoteKind,
    ): { height: number; lineHeightPx: number; fontSizePt: number; fontFamily?: string } => {
      const contentW = twipsToPx(sec.pageWidth - sec.marginLeft - sec.marginRight)
      const key = `${kind}|${fn?.id ?? ''}|${no}|${Math.round(contentW)}|${fn?.styleId ?? ''}|${fn?.text ?? ''}|${revisionDisplay}`
      let v = cache.get(key)
      if (!v) {
        const style = noteStyleOf(fn)
        const { lineHeightPx, fontSizePt, fontFamily } = noteRowMetrics(style, sec.docGrid)
        const richParas = noteRunsInView(revisionDisplay, fn?.richParas)
        const height =
          measureNoteHeightDom(
            {
              no,
              text: fn?.text ?? '',
              ...(richParas ? { richParas } : {}),
              ...(fn?.noRefMark ? { noRefMark: true as const } : {}),
            },
            kind,
            contentW,
            lineHeightPx,
            fontSizePt,
            fontFamily,
          ) ??
          estimateFootnoteHeight(fn?.text ?? '', contentW, sec.docGrid, undefined, style, richParas)
        v = { height, lineHeightPx, fontSizePt, ...(fontFamily ? { fontFamily } : {}) }
        cache.set(key, v)
      }
      return v
    }


    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [footnotes, endnotes, noteStyleOf, revisionDisplay])

  const noteMarkNumbers = useMemo(() => {
    const out = new Map<string, number>()
    editorRef.current?.state.doc.descendants((node) => {
      if (node.type.name !== 'docNoteRef') return true
      const key = `${node.attrs.kind}:${node.attrs.id}`
      if (!out.has(key)) out.set(key, Number(node.attrs.num))
      return false
    })
    return out

    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [footnotes, endnotes, doc])

  const noteNo = useCallback(
    (kind: 'footnote' | 'endnote', id: string, index: number): number =>
      noteMarkNumbers.get(`${kind}:${id}`) ??
      doc?.parsed.noteNumbers?.[`${kind}:${id}`] ??
      index + 1,
    [noteMarkNumbers, doc],
  )

  const footnoteBandsOf = useCallback(
    (b: Block): Array<{ heightPx: number }> => {
      const runs = blockNoteScanRuns(b)
      if (runs.length === 0 || footnotes.length === 0) return []
      const noOf = new Map(footnotes.map((f, i) => [f.id, noteNo('footnote', f.id, i)]))
      const bands: Array<{ heightPx: number }> = []
      for (const run of runs) {
        if (run.noteRef?.kind !== 'footnote') continue
        const sec =
          sections.find((s) => (b.docxIndex ?? 0) <= s.lastBlockIndex)?.settings ?? section
        if (!sec) continue
        const fn = footnotes.find((f) => f.id === run.noteRef!.id)
        bands.push({
          heightPx: noteRenderInfoOf(fn, noOf.get(run.noteRef!.id) ?? 0, sec, 'footnote').height,
        })
      }

      return bands
    },
    [footnotes, sections, section, noteRenderInfoOf, noteNo],
  )

  const gridPitchPt = useMemo(() => docGridPitchPt(sections), [sections])

  const mixedGridPitchPt = useMemo(() => {
    if (gridPitchPt != null) return null
    for (const s of sections) {
      const p = sectionGridPitchPt(s)
      if (p != null) return p
    }
    return null
  }, [sections, gridPitchPt])

  const charSpacePt = useMemo(() => docCharSpacePt(sections), [sections])

  const balancedGrid = doc?.parsed.balanceDbcsSpacing === true

  const hfPhantom = useMemo(
    () => (doc && pageColor ? hfPhantomSpec(doc.parsed) : null),
    [doc, pageColor],
  )

  const legacyBands = (doc?.parsed.compatibilityMode ?? 0) < 15

  const singleHfPx = useMemo((): SectionHfHeights => {
    if (!section) return { headerPx: 0, footerPx: 0 }
    const contentW = twipsToPx(section.pageWidth - section.marginLeft - section.marginRight)

    return hfVariantHeightsPx(
      (kind, variant) => hfLayoutResolved(kind, hfResolveAt(0, kind, variant), hfPhantom),
      () => contentW,
      hfStripGeom(section, legacyBands),
      multiHf ? !!sections[0]?.titlePg : titlePg,
      evenOddHf,
    )

    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [
    section,
    hfResolveAt,
    hfPhantom,
    titlePg,
    evenOddHf,
    legacyBands,
    hfMeasureEpoch,
    multiHf,
    sections,
  ])
  const effTopSingle = section ? effectiveTopPx(section, singleHfPx.headerPx) : 0
  const effBottomSingle = section ? effectiveBottomPx(section, singleHfPx.footerPx) : 0
  const canvasSection = sections[0]?.settings ?? section
  const canvasBox = canvasSection ? sectionPageBox(canvasSection) : null

  const firstPageHeaderPx = useMemo(
    (): number =>
      hfVariantReservedPx(
        singleHfPx,
        hfVariantOf(
          multiHf ? sections[0]?.titlePg : titlePg,
          true,
          evenOddHf,
          sections[0]?.pageNumberStart ?? 1,
        ),
      ).headerPx,
    [singleHfPx, titlePg, evenOddHf, sections, multiHf],
  )
  const canvasTop = section ? canvasContentTopPx(sections, section, firstPageHeaderPx) : 0

  const canvasBottom = canvasSection ? effectiveBottomPx(canvasSection, singleHfPx.footerPx) : 0

  const singleVariantGeom = useMemo(
    () => ({
      ...(section ? singleVariantGeomOf(section, singleHfPx) : {}),
      ...(sections[0]?.pageNumberStart !== undefined
        ? { pageNumberStart: sections[0].pageNumberStart }
        : {}),
    }),
    [section, singleHfPx, sections],
  )

  const hfHeightsOf = useCallback(
    (secs: SectionInfo[]): SectionHfHeights[] => {

      const liveState: HfSectionState = { ...hfState, sections: secs }
      return sectionHfHeights(
        secs,
        (i, kind, variant) =>
          hfLayoutResolved(kind, resolveHf(liveState, i, kind, variant), hfPhantom),
        { titlePg, evenOddHf, legacyBands },
      )
    },

    // eslint-disable-next-line react-hooks/exhaustive-deps
    [hfState, hfPhantom, titlePg, evenOddHf, legacyBands, hfMeasureEpoch],
  )

  const defaultParaStyle = useMemo(
    () =>
      doc
        ? [...doc.parsed.styles.values()].find((s) => s.type === 'paragraph' && s.isDefault)
        : undefined,
    [doc],
  )

  const blockByDocxIndex = useMemo(() => {
    const m = new Map<number, Block>()
    for (const b of doc?.parsed.blocks ?? [])
      if (b.docxIndex !== null && !m.has(b.docxIndex)) m.set(b.docxIndex, b)
    return m
  }, [doc])
  const blockMetaOf = useCallback(
    (docxIndex: number): BlockMeta | undefined => {
      const b = blockByDocxIndex.get(docxIndex)
      if (!b) return undefined
      if (b.type === 'table') {

        const fnBands = footnoteBandsOf(b)
        const fnExtra = fnBands.reduce((s, band) => s + band.heightPx, 0)
        const styleKeepNext = (id: string) => doc?.parsed.styles.get(id)?.display?.keepNext === true
        const xml = b.originalXml ?? ''
        const flagged =
          /tblHeader|cantSplit|keepNext|<w:trHeight\b/.test(xml) ||
          [...xml.matchAll(/<w:pStyle w:val="([^"]+)"/g)].some((m) => styleKeepNext(m[1]))
        const modern = (doc?.parsed.compatibilityMode ?? 0) >= 15
        if (!flagged && fnExtra === 0 && !modern) return undefined
        const cellWidowOff =
          modern &&
          tableWidowOff(
            xml,
            defaultParaStyle?.display?.widowControl ?? doc?.parsed.docDefaults?.widowControl,
            (id) => doc?.parsed.styles.get(id)?.display?.widowControl,
          )
        return {
          ...(flagged ? { tableRowFlags: tableRowFlags(xml, styleKeepNext) } : {}),
          ...(modern ? { modernTableHeaders: true } : {}),
          ...(cellWidowOff ? { cellWidowOff: true } : {}),
          ...(fnExtra > 0 ? { footnoteExtraPx: fnExtra, footnoteBands: fnBands } : {}),
        }
      }
      const styleOf = (id: string | undefined) =>
        (id ? doc?.parsed.styles.get(id) : defaultParaStyle)?.display
      const flags = b.format
        ? paraPaginationMeta(b.format)
        : imageParaPaginationMeta(b.originalXml, styleOf, doc?.parsed.docDefaults)
      const fnBands = footnoteBandsOf(b)
      const fnExtra = fnBands.reduce((s, band) => s + band.heightPx, 0)
      const modern = (doc?.parsed.compatibilityMode ?? 0) >= 15
      if (!flags && fnExtra === 0 && !modern) return undefined
      return {
        ...flags,
        ...(modern ? { modernAnchorFloats: true } : {}),
        ...(fnExtra > 0 ? { footnoteExtraPx: fnExtra, footnoteBands: fnBands } : {}),
      }
    },
    [doc, blockByDocxIndex, defaultParaStyle, footnoteBandsOf],
  )

  const planProps = useMemo(
    () => (doc ? planPropsOf(doc.parsed, sections, revisionDisplay === 'original') : null),
    [doc, sections, revisionDisplay],
  )

  const blockPlans = useCallback(
    (): PlanOf | undefined =>
      editor && planProps
        ? planByElement(editor.state.doc, editor.view, planProps, floatShiftsOf(editor.state))
        : undefined,
    [editor, planProps],
  )

  const pageFootnotesOf = useCallback(
    (blocks: BlockBox[], slices: PageSlice[]): PageNoteItem[][] => {
      const out: PageNoteItem[][] = slices.map(() => [])
      if (!doc || footnotes.length === 0 || !section) return out
      const noOf = new Map(footnotes.map((f, i) => [f.id, noteNo('footnote', f.id, i)]))
      for (const b of blocks) {
        if (b.docxIndex === undefined) continue
        const pb = blockByDocxIndex.get(b.docxIndex)
        if (!pb) continue
        const ids = blockNoteScanRuns(pb)
          .filter((r) => r.noteRef?.kind === 'footnote')
          .map((r) => r.noteRef!.id)
        if (ids.length === 0) continue
        const blockPage = pageOfY(slices, b.top)
        const sec = sections.find((s) => b.docxIndex! <= s.lastBlockIndex)?.settings ?? section
        for (let ri = 0; ri < ids.length; ri++) {
          const id = ids[ri]
          const fn = footnotes.find((f) => f.id === id)
          if (!fn) continue

          const band = b.noteBands?.length === ids.length ? b.noteBands[ri] : undefined
          const page = band
            ? pageOfY(slices, b.top + (b.spaceBeforePx ?? 0) + band.offset)
            : blockPage
          const info = noteRenderInfoOf(fn, noOf.get(id) ?? 0, sec, 'footnote')
          const richParas = noteRunsInView(revisionDisplay, fn.richParas)
          out[page]?.push({
            no: noOf.get(id) ?? 0,
            id,
            text: fn.text,
            ...(richParas ? { richParas } : {}),
            ...(fn.noRefMark ? { noRefMark: true as const } : {}),
            height: info.height,
            lineHeightPx: info.lineHeightPx,
            fontSizePt: info.fontSizePt,
            ...(info.fontFamily ? { fontFamily: info.fontFamily } : {}),
          })
        }
      }
      return out
    },
    [
      doc,
      blockByDocxIndex,
      footnotes,
      sections,
      section,
      noteRenderInfoOf,
      noteNo,
      revisionDisplay,
    ],
  )

  const endnoteItems = useMemo<PageNoteItem[]>(() => {
    if (!section || endnotes.length === 0) return []
    const sec = sections[sections.length - 1]?.settings ?? section
    return endnotes.map((n, i) => {
      const no = noteNo('endnote', n.id, i)
      const info = noteRenderInfoOf(n, no, sec, 'endnote')
      const richParas = noteRunsInView(revisionDisplay, n.richParas)
      return {
        no,
        id: n.id,
        text: n.text,
        ...(richParas ? { richParas } : {}),
        ...(n.noRefMark ? { noRefMark: true as const } : {}),
        height: info.height,
        lineHeightPx: info.lineHeightPx,
        fontSizePt: info.fontSizePt,
        ...(info.fontFamily ? { fontFamily: info.fontFamily } : {}),
      }
    })
  }, [endnotes, sections, section, noteRenderInfoOf, noteNo, revisionDisplay])

  const colMode = useMemo<'none' | 'uniform' | 'mixed'>(() => {
    if (sections.length === 0) return 'none'
    if (!sections.some((s) => sectionColumns(s) > 1)) return 'none'
    const g0 = sectionColGeom(sections[0])
    const uniform =
      !sections.some(sectionBidi) &&

      !sections.some(
        (s, i) => i > 0 && (s.startType === 'nextColumn' || s.startType === 'continuous'),
      ) &&
      sections.every((s) => {
        const g = sectionColGeom(s)
        return (
          g.cols === g0.cols &&
          g.cols > 1 &&
          g.equalWidth &&
          Math.abs(g.colWidthPx - g0.colWidthPx) < 0.5 &&
          Math.abs(g.gapPx - g0.gapPx) < 0.5
        )
      })
    return uniform ? 'uniform' : 'mixed'
  }, [sections])

  const colFlow = useMemo(
    () => (colMode === 'uniform' ? sectionColGeom(sections[0]) : null),
    [colMode, sections],
  )

  const hasVAlign = useMemo(
    () => sections.some((s) => s.settings.vAlign === 'center' || s.settings.vAlign === 'bottom'),
    [sections],
  )

  const hasVertical = useMemo(() => sections.some((s) => sectionVertical(s.settings)), [sections])

  const measureSingleFlow = useCallback(
    function run<T>(pm: HTMLElement, fn: () => T): T {
      if (
        (colMode === 'none' && !hasVAlign && !hasVertical && !mirrorMargins) ||
        viewMode !== 'print'
      )
        return fn()
      pm.classList.add('measuring-columns')
      try {
        return fn()
      } finally {
        pm.classList.remove('measuring-columns')
      }
    },
    [colMode, hasVAlign, hasVertical, mirrorMargins, viewMode],
  )

  const colGeomsFor = useCallback(
    (geoms: SectionGeom[]): SectionGeom[] => {
      if (colMode !== 'none' && viewMode === 'print') return geoms
      for (const g of geoms) if (g.cols) g.cols = undefined
      return geoms
    },
    [colMode, viewMode],
  )

  const headingPages = useCallback((): number[] | null => {
    if (!editor || !section) return null
    const layout = layoutNow()
    if (!layout || layout.cuts.length === 0) return null
    const { pages, misses } = headingPagesOf(
      layout.blocks,
      layout.cuts,
      collectHeadings(editor.state.doc, editor.storage.listNumbering?.styles).map(
        (h) => editor.view.nodeDOM(h.pos) as HTMLElement | null,
      ),
    )
    const dbg = (window as unknown as { __pageDebug?: Record<string, unknown> }).__pageDebug
    if (dbg) dbg.headingPageMisses = ((dbg.headingPageMisses as number) ?? 0) + misses
    return pages
  }, [editor, section, layoutNow])

  useEffect(() => {
    if (!doc || !section) {
      setPageInfo({ current: 1, total: 1 })
      setLastPageNo(null)
      setEdgeSectionPages(null)
      pageLayoutRef.current = null
      return
    }
    const scroller = document.querySelector('.editor-scroll')
    if (!scroller) return

    let factor = zoom / 100
    const mTopPx = canvasTop

    const paperWPx = paperWidthPx(sections, sections[0]?.settings ?? section)
    const pageLeftOf = (set: SectionSettings) => pageLeftPx(set, paperWPx)
    const mixedPaper = sections.some((s) => pageLeftOf(s.settings) > 0.5)
    const contentH = twipsToPx(section.pageHeight) - effTopSingle - effBottomSingle
    let slices: PageSlice[] = []
    let timer: number | null = null
    let rowFillSig = ''

    const chain = new FollowUpChain()
    let selfScheduled = false

    let disposed = false
    let retrigger: string[] = []

    const followUpAt = (why: string, dirtyIndex: number | null) => {
      retrigger.push(why)
      if (chain.request(why, dirtyIndex) !== 'run') return
      selfScheduled = true
      onUpdate(null, dirtyIndex, true)
    }
    const followUp = (why: string) => followUpAt(why, null)
    let secWidthSig = ''
    let charSpaceSig = ''
    const colWidthPass = newWidthPassState()

    const pmEl = () => {
      const pm = editor?.view.dom
      return pm && scroller.contains(pm) ? pm : null
    }
    const locate = () => {
      const pm = pmEl()
      if (!pm || slices.length === 0) return
      const pmRect = pm.getBoundingClientRect()
      const scrollRect = scroller.getBoundingClientRect()
      const origin = pmRect.top + mTopPx * factor

      const mpIdx = multipageActiveRef.current
      const mpFrame = mpIdx == null ? null : mpFramesRef.current[mpIdx]
      const wrapTop = pm.closest('.page-wrap')?.getBoundingClientRect().top ?? pmRect.top
      const midScreen = mpFrame
        ? wrapTop + (mpFrame.top + mTopPx + 1) * factor
        : Math.min(scrollRect.top + scrollRect.height / 2, pmRect.bottom)

      const fromDom = () => {
        let gapAbove = 0

        let pullUpAbove = 0
        for (const gap of pm.querySelectorAll<HTMLElement>(
          `${PAGE_TURN_SEL}, .page-repeat-header`,
        )) {
          if (gap.classList.contains('page-repeat-header') && insideFloatTable(gap)) continue
          const r = gap.getBoundingClientRect()
          if (r.top < midScreen) {
            gapAbove += Math.min(r.height, midScreen - r.top)
            pullUpAbove += Math.max(0, -parseFloat(gap.style.marginTop) || 0)
          }
        }
        return pageAt(slices, (midScreen - origin - gapAbove) / factor + pullUpAbove)
      }

      const fromCuts = () => {
        let page = 1
        for (const e of pagePaperEdges(pageCuts, mTopPx)) {
          if (pmRect.top + e.gapTop * factor > midScreen) break
          page = e.page + 1
        }
        return page
      }

      const shadowPage = pageReaderShadow.enabled ? fromDom() : null
      const page = pageCuts.some((c) => c.gap) ? fromCuts() : fromDom()
      if (shadowPage !== null && shadowPage !== page)
        pageReaderShadow.report('locate', shadowPage, page)

      const current = visiblePageCount(slices, page)
      const total = visiblePageCount(slices)
      setPageInfo((prev) =>
        prev.current === current && prev.total === total ? prev : { current, total },
      )
    }
    let lastPassAt = 0
    let lastPassMs = 0
    let lastBlocks: BlockBox[] = []
    let lastPre: PageSlice[] = []
    let lastOut: SliceOutputs | null = null
    let lastSecSig = ''

    let lastPassChildCount = 0
    let carriedSamples = 0

    let dirtyFrom: number | null = null
    let resumePasses = 0
    let resumeReject = ''
    let resumePage = -1
    let resumeDiag: Record<string, unknown> = {}

    let fastEdits: Set<number> | null = new Set()
    let fastPasses = 0
    let fastReject = ''
    let gapBoundaryMismatch = 0

    let pageCutMismatch = 0
    const pageCutDiag: string[] = []
    let pageCuts: PageCut[] = []
    let planDiff: PlanDiff[] = []
    const sameBox = (a: BlockBox, b: BlockBox) =>
      a.el === b.el &&
      Math.abs(a.top - b.top) < 0.01 &&
      Math.abs(a.height - b.height) < 0.01 &&
      a.section === b.section &&
      a.docxIndex === b.docxIndex &&
      !!a.floated === !!b.floated &&
      !!a.emptyPara === !!b.emptyPara &&
      (a.spaceBeforePx ?? 0) === (b.spaceBeforePx ?? 0)

    const resumeFor = (
      blocks: BlockBox[],
      secSig: string,
      dirty: number | null,
    ): PassResume | null => {
      const reject = (why: string) => {
        resumeReject = why
        return null
      }
      if (dirty === null) return reject('trigger')
      if (!editor || !lastOut || lastPre.length < 2 || lastBlocks.length === 0)
        return reject('state')
      if (secSig !== lastSecSig) return reject('sections')
      if (viewMode === 'print' && hasVertical) return reject('layout')
      const n = Math.min(blocks.length, lastBlocks.length)
      let d = 0
      while (d < n && sameBox(blocks[d], lastBlocks[d])) d++
      const geomDiff = d
      const { doc: pmDoc } = editor.state
      let trBlock = -1
      if (dirty < pmDoc.childCount) {
        let pos = 0
        for (let i = 0; i < dirty; i++) pos += pmDoc.child(i).nodeSize
        const el = editor.view.nodeDOM(pos)
        const bi = blocks.findIndex((b) => b.el === el)
        if (bi < 0) return reject('block')
        trBlock = bi
        d = Math.min(d, bi)
      }
      const a = blocks[geomDiff]
      const b = lastBlocks[geomDiff]
      resumeDiag = {
        dirty,
        trBlock,
        geomDiff,
        geomField:
          a && b
            ? (
                [
                  'el',
                  'top',
                  'height',
                  'section',
                  'docxIndex',
                  'floated',
                  'emptyPara',
                  'spaceBeforePx',
                ] as const
              ).find((f) =>
                f === 'top' || f === 'height'
                  ? Math.abs((a[f] ?? 0) - (b[f] ?? 0)) >= 0.01
                  : (a[f] ?? null) !== (b[f] ?? null),
              )
            : 'length',
        counts: [blocks.length, lastBlocks.length],
      }
      if (d <= 0) return reject('top')
      if (d >= blocks.length) d = blocks.length - 1
      const dirtyPage = pageOfY(lastPre, blocks[d].top)
      for (let p = dirtyPage - 1; p > 0; p--) {
        if (!isResumePage(lastPre, p)) continue
        const page = lastPre[p]
        let k = -1
        for (let i = 0; i < d; i++) {
          if (Math.abs(blocks[i].top - page.start) < 0.5) {
            k = i
            break
          }
        }
        if (k < 0 || blocks[k].floated) continue

        for (let i = 0; i < k; i++) {
          const prev = lastBlocks[i]
          if (prev.lineBoxes) blocks[i].lineBoxes = prev.lineBoxes
          if (prev.lineLeadPx !== undefined) blocks[i].lineLeadPx = prev.lineLeadPx
          if (prev.tableRows) blocks[i].tableRows = prev.tableRows
          if (prev.colWraps) blocks[i].colWraps = prev.colWraps
          if (prev.oversizeLineH !== undefined) blocks[i].oversizeLineH = prev.oversizeLineH
        }
        resumePage = p
        return { prevSlices: lastPre, page: p, block: k, prevOut: lastOut }
      }
      return reject('page')
    }

    const tryFastPass = (edited: Set<number>): boolean => {
      const reject = (why: string) => {
        fastReject = why
        return false
      }
      if (!editor || isPhasedContentPending() || lastBlocks.length === 0) return reject('state')

      if (viewMode === 'print' && hasVertical) return reject('layout')
      const { doc: pmDoc } = editor.state
      const items: FastPassBlock[] = []
      let pos = 0
      let i = 0
      for (const idx of [...edited].sort((a, b) => a - b)) {
        if (idx >= pmDoc.childCount) return reject('index')
        for (; i < idx; i++) pos += pmDoc.child(i).nodeSize
        const el = editor.view.nodeDOM(pos) as HTMLElement | null
        const prev = el ? lastBlocks.find((b) => b.el === el) : undefined
        if (!el || !prev) return reject('block')
        if (
          el.classList.contains('doc-para-join-head') ||
          el.classList.contains('doc-para-join-tail')
        )
          return reject('join')
        items.push({ el, prev })
      }
      return blocksKeepSlicing(items, slices, factor) || reject('geometry')
    }
    const remeasure = () => {
      if (disposed) return
      timer = null
      lastPassAt = performance.now()
      const edited = fastEdits
      fastEdits = new Set()
      const dirty = dirtyFrom
      dirtyFrom = Infinity
      try {
        const zoomEl = scroller.querySelector<HTMLElement>('.doc-zoom')

        const liveZoom = canvasZoomOf(zoomEl, zoom / 100)
        const swapZoom = zoomEl !== null && Math.abs(liveZoom - 1) > 0.0001
        const scrollTop = scroller.scrollTop
        const scrollLeft = scroller.scrollLeft
        if (swapZoom) {
          zoomEl.style.zoom = '1'
          factor = 1
        }
        let fast = false
        try {
          fast = Boolean(edited && edited.size > 0 && tryFastPass(edited))
          if (!fast) {
            if (!edited) fastReject = 'trigger'
            else if (edited.size === 0) fastReject = 'none'
            remeasurePass(dirty)
          }
        } finally {
          if (swapZoom) {
            zoomEl.style.zoom = String(liveZoom)
            factor = liveZoom
            scroller.scrollTop = scrollTop
            scroller.scrollLeft = scrollLeft
          }
        }
        if (fast) {
          fastPasses++
          const dbg = (window as unknown as Record<string, Record<string, unknown>>).__pageDebug
          if (dbg) dbg.fastPasses = fastPasses
        }
        locate()
      } finally {
        lastPassMs = performance.now() - lastPassAt

        pmEl()?.classList.remove('measuring-natural')
      }
    }
    const remeasurePass = (dirty: number | null) => {
      const pm = pmEl()
      if (!pm) return
      if (selfScheduled) chain.beginPass()
      else chain.reset()
      layoutHealth.beginPass(!selfScheduled)
      selfScheduled = false
      retrigger = []
      const tStart = performance.now()
      let tMeasure = 0
      let tSlice = 0
      let sliceIters = 0
      let sliceSplit = ''

      syncAnchorBands(pm, factor, (doc?.parsed.compatibilityMode ?? 0) >= 15)

      const planOf = blockPlans()
      const obstacleShadow = newObstacleShadow()
      pageReaderShadow.enabled =
        import.meta.env.DEV ||
        (window as unknown as { __pageReaderShadow?: boolean }).__pageReaderShadow === true

      const prevLayout = pageLayoutRef.current
      const pageLeads = prevLayout
        ? new Map<Element, number>(
            prevLayout.cuts.flatMap((c, i) => {
              const el =
                c.gap?.kind === 'block' && c.lead.kind === 'block'
                  ? prevLayout.blocks[c.lead.block]?.el
                  : undefined
              return el ? [[el, i] as const] : []
            }),
          )
        : undefined

      const headerObstacleCache = new Map<number, ReturnType<typeof hfBodyObstacles>>()
      const headerObstaclesOf = (pageIdx: number) => {
        const hit = headerObstacleCache.get(pageIdx)
        if (hit) return hit
        const cut = prevLayout?.cuts[pageIdx]
        const prevSecs = lastSecListRef.current
        const si = prevSecs ? Math.min(cut?.section ?? 0, prevSecs.length - 1) : 0
        const set = prevSecs ? prevSecs[si]?.settings : section
        let out: ReturnType<typeof hfBodyObstacles> = []
        if (cut && set) {
          const end = prevSecs?.[si]?.lastBlockIndex
          const hsi = end === undefined ? -1 : hfSections.findIndex((s) => s.lastBlockIndex === end)
          const images = hfResolveAt(hsi >= 0 ? hsi : si, 'header', cut.hf.variant).images
          out = hfBodyObstacles(
            images,
            hfStripGeom(set, legacyBands),
            effectiveTopPx(set, cut.hf.headerPx),
          )
        }
        headerObstacleCache.set(pageIdx, out)
        return out
      }
      const obstaclesChanged = syncWrapObstacles(
        pm,
        factor,
        editor.view,
        planOf,
        obstacleShadow,
        pageLeads,
        headerObstaclesOf,
      )

      pm.classList.add('measuring-natural')

      alignJoinedParagraphs(pm, factor, editor.view)

      const measured = measureSingleFlow(pm, () => {
        const t0 = performance.now()
        const origin = pm.getBoundingClientRect().top + mTopPx * factor
        const { blocks, totalHeight, floats, sectBreaks } = measureBlocks(
          pm,
          origin,
          factor,
          planOf,
          true,
          floatCarriesOf(editor.state),
        )
        if (hasVertical)
          for (const b of blocks) if (b.el && !b.floated) b.inlineExtraPx = blockInlineExtraPx(b.el)
        planDiff = planOf
          ? [
              ...shadowPlanDiff(planOf, blocks, blockMetaOf),
              ...obstaclePlanDiffs(obstacleShadow.diffs, blocks, planOf),
            ]
          : []
        carriedSamples += carryStreamedSamples(blocks, lastBlocks, {
          pending: isPhasedContentPending(),
          dirty,
          lastPassChildCount,
        })
        tMeasure = performance.now() - t0

        const secList =
          sections.length > 0 ? liveSections(sections, blocks, sectBreaks, delSectBreaks) : null
        lastSecListRef.current = secList
        if (secList) assignSections(blocks, secList)

        const withEndnotes = appendEndnotesBlock(
          blocks,
          totalHeight,
          endnoteItems,
          FOOTNOTE_SEPARATOR_H,
        )

        const hfHs = secList ? hfHeightsOf(secList) : null
        const geoms: SectionGeom[] = secList
          ? colGeomsFor(sectionGeoms(secList, hfHs!, evenOddHf))
          : [{ contentHeight: contentH, forceBreak: false, ...singleVariantGeom }]
        const lastSec = secList?.[secList.length - 1]?.settings ?? section
        const spillOverhangPx =
          geoms[geoms.length - 1]?.marginBottomPx ?? (lastSec ? twipsToPx(lastSec.marginBottom) : 0)
        const flowWithFloats = appendFloatSpillBlock(
          blocks,
          withEndnotes?.totalHeight ?? totalHeight,
          floats,
          spillOverhangPx,
        )
        const flowH = flowWithFloats ?? withEndnotes?.totalHeight ?? totalHeight
        const secSig = secList
          ? secList
              .map((s) => `${s.firstBlockIndex}:${s.lastBlockIndex}:${s.startType ?? ''}`)
              .join('|')
          : ''
        const resume = resumeFor(blocks, secSig, dirty)
        if (resume) resumePasses++
        const t1 = performance.now()

        const sliceOut: SliceOutputs = {
          rowFills: [],
          rowSplits: [],
          floatVShifts: [],
          floatPullUps: [],
          floatCarries: [],
          floatFlows: [],
          floatSplits: [],
          oversizeClips: [],
        }
        let s = sliceWithLineSplit(
          blocks,
          geoms,
          flowH,
          factor,
          blockMetaOf,
          sliceOut,
          resume ?? undefined,
        )
        const floatTops = floats.map((f) => f.top)
        const pullFloats = () => {
          floats.forEach((f, i) => (f.top = floatTops[i]))
          for (const p of sliceOut.floatPullUps ?? [])
            for (const f of floats)
              if (!f.pinned && !f.pageRelV && Math.abs(f.anchorTop - p.blockTop) < 0.5)
                f.top += p.dyPx
        }
        pullFloats()

        if (flowWithFloats !== null && sliceOut.floatPullUps?.length) {
          const spillAt = blocks.findIndex((b) => b.isFloatSpill)
          if (spillAt >= 0) blocks.splice(spillAt, 1)
          const base = withEndnotes?.totalHeight ?? totalHeight
          const again = appendFloatSpillBlock(blocks, base, floats, spillOverhangPx)
          if ((again ?? base) < flowH - 0.5) {
            s = sliceWithLineSplit(blocks, geoms, again ?? base, factor, blockMetaOf, sliceOut)
            pullFloats()
          }
        }
        tSlice = performance.now() - t1
        const cuts = buildPageCuts(blocks, s, geoms, hfHs ?? [singleHfPx], {
          evenOddHf,

          titlePgOf:
            secList && secList.length > 1
              ? (si) => secList[Math.min(si, secList.length - 1)].titlePg
              : () => titlePg,
          pageNumberFmtOf: secList
            ? (si) => secList[Math.min(si, secList.length - 1)]?.pageNumberFmt
            : undefined,
          floatSplits: sliceOut.floatSplits,
        })
        lastPre = sliceOut.preParity ?? []
        lastOut = sliceOut
        lastSecSig = secSig
        sliceIters = sliceOut.iterations ?? 0
        sliceSplit = `${Math.round(sliceOut.fillMs ?? 0)}+${Math.round(sliceOut.sliceRunMs ?? 0)}`
        return {
          blocks,
          secList,
          hfHs,
          s,
          cuts,
          geoms,
          floats,
          rowSplits: sliceOut.rowSplits ?? [],
          rowFills: sliceOut.rowFills ?? [],
          floatVShifts: sliceOut.floatVShifts ?? [],
          floatPullUps: sliceOut.floatPullUps ?? [],
          floatCarries: sliceOut.floatCarries ?? [],
          floatFlows: sliceOut.floatFlows ?? [],
          floatSplits: sliceOut.floatSplits ?? [],
          oversizeClips: sliceOut.oversizeClips ?? [],
        }
      })
      const {
        blocks,
        secList,
        hfHs,
        floats,
        rowFills,
        floatVShifts,
        floatPullUps,
        floatCarries,
        floatFlows,
        floatSplits,
        oversizeClips,
        cuts,
      } = measured
      slices = measured.s
      pageCuts = cuts
      lastBlocks = blocks
      lastPassChildCount = editor?.state.doc.childCount ?? lastPassChildCount
      pageLayoutRef.current = {
        blocks,
        slices,
        sections: secList ?? [],
        cuts,
        geoms: measured.geoms,
        hfHeights: hfHs ?? [singleHfPx],
        rowSplits: measured.rowSplits,
        carries: [],
      }
      if (mirrorMargins) locateCaretPageRef.current()
      const blockIndex = new BlockIndex(blocks)

      if (slices.length > 0) {
        const lastIdx = slices.length - 1
        const num = secList ? pageNumbers(slices, secList)[lastIdx] : slices.length
        setLastPageNo({
          num,
          text: secList
            ? formatPageNumber(
                num,
                secList[Math.min(slices[lastIdx].section, secList.length - 1)]?.pageNumberFmt,
              )
            : String(num),
        })
        const counts = sectionPageCounts(slices)
        const first = counts[0]
        const last = counts[lastIdx]
        setEdgeSectionPages((prev) =>
          prev?.first === first && prev.last === last ? prev : { first, last },
        )
      }

      if (editor && dirtyRef.current && slices.length > 0) {
        const nums = secList ? pageNumbers(slices, secList) : slices.map((_, n) => n + 1)
        const byEl = new Map(blocks.filter((b) => b.el).map((b) => [b.el as HTMLElement, b.top]))
        const headings = collectHeadings(editor.state.doc, editor.storage.listNumbering?.styles)

        const displays = headings.map((h) => {
          const dom = editor.view.nodeDOM(h.pos) as HTMLElement | null
          const top = dom ? byEl.get(dom) : undefined
          if (top === undefined) return undefined
          const idx = Math.min(Math.max(pageOfY(slices, top) + 1, 1), nums.length)
          const fmt =
            secList?.[Math.min(slices[idx - 1].section, secList.length - 1)]?.pageNumberFmt
          return formatPageNumber(nums[idx - 1] ?? idx, fmt)
        })
        const tr = editor.state.tr
        if (applyTocPageDisplays(editor.state.doc, tr, headings, displays)) {
          tr.setMeta('addToHistory', false)
          const before = editor.state.doc
          editor.view.dispatch(tr)

          carryDocSeen(editor, before)
        }
      }

      let tGapsBuild: number | undefined
      let tSetGaps: number | undefined
      let tCommit: number | undefined
      const tGaps0 = performance.now()
      if (editor) {
        const gaps: PageGapSpec[] = []

        const carryGaps = new Map<number, number>()
        const overlayCutAnchors: LineAnchor[] = []
        const overlayPages: number[] = []
        const carries: FlowCarry[] = []
        const lineRectsOf = createLineRectsCache()
        const gapIds = new Set<string>()
        let firstPageFloats: { els: HTMLElement[]; key: string } | undefined
        if (viewMode === 'print' && !readMode) {
          const pmRect = pm.getBoundingClientRect()
          const pageNotes = pageFootnotesOf(blocks, slices)

          const parsed = doc.parsed

          const resolveLive = (si: number, kind: 'header' | 'footer', variant: HfView) => {
            const end = secList?.[si]?.lastBlockIndex
            const hsi =
              end === undefined ? -1 : hfSections.findIndex((s) => s.lastBlockIndex === end)
            return hfResolveAt(hsi >= 0 ? hsi : si, kind, variant)
          }
          const pageHfOf = (
            pageIdx: number,
            kind: 'header' | 'footer',
          ): {
            value: HeaderFooter | null
            images?: HfImage[]
            floats: HfImage[]
            section: number
            variant: HfView
            owner: number
          } => {

            const split = (imgs?: HfImage[] | null) => ({
              images: imgs?.filter((img) => !img.floating || hfImageHangsOnPara(img)),
              floats: [
                ...(kind === 'header' && pendingWatermarkImage ? [pendingWatermarkImage] : []),
                ...(imgs?.filter(
                  (img) =>
                    img.floating &&
                    !hfImageHangsOnPara(img) &&
                    !(watermarkDirty && (img.wordArt || img.watermark)),
                ) ?? []),
              ],
            })
            const si = secList ? Math.min(slices[pageIdx].section, secList.length - 1) : 0
            const variant: HfView = cuts[pageIdx].hf.variant
            const resolved = resolveLive(si, kind, variant)
            return {
              value: resolved.value,
              ...split(resolved.images),
              section: si,
              variant,
              owner: resolved.owner,
            }
          }

          const hfOfPage = (idx: number): { headerPx: number; footerPx: number } => cuts[idx].hf

          const stripColumnW = (hf: ReturnType<typeof pageHfOf>, kind: 'header' | 'footer') =>
            secList
              ? { columnW: hfPartWidthPx(secList, hf.section, kind, hf.variant, hf.owner) }
              : {}

          const edgeHeaderHf = slices.length > 0 ? pageHfOf(0, 'header') : null
          const edgeFooterHf = slices.length > 0 ? pageHfOf(slices.length - 1, 'footer') : null
          const gapStripNeeded = (
            gap: ReturnType<typeof pageHfOf>,
            edge: ReturnType<typeof pageHfOf> | null,
            kind: 'header' | 'footer',
            pageIdx: number,
          ) =>
            hfHasVisibleContent(gap.value, gap.images) ||
            gap.variant !== edge?.variant ||
            gap.section !== edge.section ||
            (hfNavigationRequest?.kind === kind && hfNavigationRequest.pageIdx === pageIdx) ||
            (hfEditingRef.current?.kind === kind && hfEditingRef.current.pageIdx === pageIdx)

          const floatBoxOf = (pageIdx: number): HfFloatBox => {
            const s = secList?.[slices[pageIdx].section]?.settings ?? section
            const hfH = hfOfPage(pageIdx)
            const side = pageMargins(s, cuts[pageIdx].pageNo, mirrorMargins)
            return {
              pageW: twipsToPx(s.pageWidth),
              pageH: twipsToPx(s.pageHeight),
              marginLeft: twipsToPx(side.left),
              marginRight: twipsToPx(side.right),
              marginTop: effectiveTopPx(s, hfH.headerPx),
              marginBottom: effectiveBottomPx(s, hfH.footerPx),
              headerDist: twipsToPx(s.headerDist ?? 720),
              sectMarginTop: twipsToPx(s.marginTop),
              sectMarginBottom: twipsToPx(s.marginBottom),
              paperX: pageLeftOf(s),
              hostLeft: twipsToPx(s.marginLeft),
            }
          }
          const pageNoTextOf = (pageIdx: number) => cuts[pageIdx].display
          const hfSig = (v: HeaderFooter | null | undefined) =>
            v ? `${v.text}·${v.pageNumber ? 1 : 0}·${v.paras?.length ?? 0}` : ''

          const floatSig = (imgs: HfImage[]) =>
            imgs
              .map(
                (f) =>
                  `${f.dataUrl.length}:${hashStr(f.dataUrl.slice(0, 1024) + f.dataUrl.slice(-1024))}:${f.posXPx ?? f.posH ?? ''}:${f.posYPx ?? f.posV ?? ''}:${f.posHRel ?? ''}${f.posVRel ?? ''}:${f.widthPx ?? ''}x${f.heightPx ?? ''}${f.washout ? ':w' : ''}${f.rotationDeg ? `:r${f.rotationDeg}` : ''}${f.wordArt ? `:t${JSON.stringify(f.wordArt)}` : ''}`,
              )
              .join('|')
          const visiblePages = visiblePageCount(slices)
          const sectionPages = sectionPageCounts(slices)
          const canvasPaperW = pmRect.width / factor
          const canvasSet = secList?.[0]?.settings ?? section
          const canvasContentWPx = canvasSet
            ? twipsToPx(canvasSet.pageWidth - canvasSet.marginLeft - canvasSet.marginRight)
            : 0

          const mixedWidths =
            mixedPaper ||
            mirrorMargins ||
            (canvasSet != null &&
              (secList ?? []).some(
                (s) =>
                  Math.abs(
                    twipsToPx(
                      s.settings.pageWidth - s.settings.marginLeft - s.settings.marginRight,
                    ) - canvasContentWPx,
                  ) > 0.5,
              ))

          const sizeGapHf = (el: HTMLElement, box: { contentWidth: number }) => {
            if (mixedWidths) {
              el.style.width = `${box.contentWidth}px`
              el.style.left = '0px'
              el.style.transform = 'none'
            } else {
              el.style.width = `${Math.min(box.contentWidth, canvasPaperW)}px`
            }
          }

          const gapStripLeft = (
            set: SectionSettings,
            box: { contentWidth: number },
            pageIdx: number,
          ) =>
            mixedWidths
              ? twipsToPx(pageMargins(set, cuts[pageIdx].pageNo, mirrorMargins).left)
              : (canvasPaperW - Math.min(box.contentWidth, canvasPaperW)) / 2

          const bodyLeftOf = (set: SectionSettings, pageIdx: number) =>
            pageLeftOf(set) + twipsToPx(pageMargins(set, cuts[pageIdx].pageNo, mirrorMargins).left)

          const stripGeomSig = (set: typeof canvasSet, pageIdx: number) => {
            if (!set) return ''
            const b = sectionPageBox(set)
            return [bodyLeftOf(set, pageIdx), b.contentWidth, b.headerDist, b.footerDist]
              .map((v) => v.toFixed(1))
              .join(',')
          }
          slices.slice(1).forEach((slice, k) => {

            if (slice.start === slices[k].start && slices[k].end > slices[k].start) return

            const prevSec = secList?.[slices[k].section]?.settings ?? section
            const nextSec = secList?.[slice.section]?.settings ?? section

            const nextHf = hfOfPage(k + 1)
            const prevHf = hfOfPage(k)
            const metrics = {
              marginTop: effectiveTopPx(nextSec, nextHf.headerPx),
              marginBottom: effectiveBottomPx(prevSec, prevHf.footerPx),
              marginLeft: twipsToPx(nextSec.marginLeft),
              marginRight: twipsToPx(nextSec.marginRight),

              sectionMarginLeft: bodyLeftOf(nextSec, k + 1),
              sectionMarginRight: twipsToPx(nextSec.marginRight),
              sectionMarginTop: twipsToPx(nextSec.marginTop),
              ...(mixedPaper
                ? { pageLeft: pageLeftOf(nextSec), pageWidth: twipsToPx(nextSec.pageWidth) }
                : {}),
            }

            const prevCut = cuts[k]
            const cut = cuts[k + 1]
            const stacked = !slices[k].regions || colMode === 'mixed'
            const items = pageNotes[k] ?? []
            const fnH =
              items.length > 0 ? items.reduce((s, n) => s + n.height, 0) + FOOTNOTE_SEPARATOR_H : 0
            const remaining = stacked ? prevCut.padPx : 0
            const pullUp = stacked ? Math.max(0, prevCut.usedPx - prevCut.physUsedPx) : 0

            const pad = Math.max(0, Math.round(remaining - fnH))

            const gapFooter = pageHfOf(k, 'footer')
            const gapHeader = pageHfOf(k + 1, 'header')
            const hfEls: HTMLElement[] = []
            const drawFooter = gapStripNeeded(gapFooter, edgeFooterHf, 'footer', k)
            const drawHeader = gapStripNeeded(gapHeader, edgeHeaderHf, 'header', k + 1)
            if (drawFooter) {
              const box = sectionPageBox(prevSec)
              const el = makeGapHfEl({
                kind: 'footer',
                value: gapFooter.value ?? { text: '' },
                images: gapFooter.images,
                pageNo: pageNoTextOf(k),
                pageTotal: visiblePages,
                sectionPages: sectionPages[k],
                geom: {
                  ...hfStripGeom(prevSec, legacyBands),
                  stripLeft: gapStripLeft(prevSec, box, k),
                  ...stripColumnW(gapFooter, 'footer'),
                },
              })
              Object.assign(el.dataset, {
                hfKind: 'footer',
                hfSection: String(gapFooter.section),
                hfVariant: gapFooter.variant,
                hfPageIdx: String(k),
                hfPage: pageNoTextOf(k),
                hfTotal: String(visiblePages),
                hfSectionPages: String(sectionPages[k]),
              })
              el.style.top = 'auto'
              el.style.bottom = `${GAP_BAND + metrics.marginTop + box.footerDist}px`
              sizeGapHf(el, box)

              el.style.setProperty('--hf-ml', `${bodyLeftOf(prevSec, k)}px`)
              hfEls.push(el)
            }
            if (drawHeader) {
              const box = sectionPageBox(nextSec)
              const el = makeGapHfEl({
                kind: 'header',
                value: gapHeader.value ?? { text: '' },
                images: gapHeader.images,
                pageNo: pageNoTextOf(k + 1),
                pageTotal: visiblePages,
                sectionPages: sectionPages[k + 1],
                geom: {
                  ...hfStripGeom(nextSec, legacyBands),
                  stripLeft: gapStripLeft(nextSec, box, k + 1),
                  ...stripColumnW(gapHeader, 'header'),
                },
              })
              Object.assign(el.dataset, {
                hfKind: 'header',
                hfSection: String(gapHeader.section),
                hfVariant: gapHeader.variant,
                hfPageIdx: String(k + 1),
                hfPage: pageNoTextOf(k + 1),
                hfTotal: String(visiblePages),
                hfSectionPages: String(sectionPages[k + 1]),
              })
              el.style.bottom = 'auto'

              el.style.top = `calc(100% + ${box.headerDist - metrics.marginTop}px)`
              sizeGapHf(el, box)
              el.style.setProperty('--hf-ml', `${bodyLeftOf(nextSec, k + 1)}px`)
              hfEls.push(el)
            }

            for (const img of gapHeader.floats) {
              hfEls.push(
                tagHfFloatEl(makeHfFloatImgEl(img, floatBoxOf(k + 1), 'gap'), gapHeader, k + 1),
              )
            }
            const hfProps =
              hfEls.length > 0
                ? {
                    hfEls,

                    hfKey: `${pageNoTextOf(k)}·${pageNoTextOf(k + 1)}·${visiblePages}·${sectionPages[k]}/${sectionPages[k + 1]}·${gapFooter.section}${gapFooter.variant[0]}·${gapHeader.section}${gapHeader.variant[0]}·${hfSig(gapFooter.value)}·${hfSig(gapHeader.value)}·v${Number(drawFooter)}${Number(drawHeader)}·f${floatSig(gapHeader.floats)}·g${mixedWidths ? 1 : 0}:${stripGeomSig(prevSec, k)}:${stripGeomSig(nextSec, k + 1)}`,
                  }
                : {}

            let notes: HTMLElement | undefined
            let notesKey: string | undefined

            const prevContentH =
              twipsToPx(prevSec.pageHeight) -
              effectiveTopPx(prevSec, prevHf.headerPx) -
              metrics.marginBottom
            let notesMetrics: GapMetrics = { ...metrics, bodyHeight: prevContentH - fnH }
            if (items.length > 0) {
              const contentW = twipsToPx(
                prevSec.pageWidth - prevSec.marginLeft - prevSec.marginRight,
              )
              const notesLeft = bodyLeftOf(prevSec, k)
              notes = makeGapNotesEl(
                items,
                notesLeft,
                contentW,
                fnH,
                footnoteLineHeightPx(prevSec.docGrid),
                (id) => editNote('footnote', id),
              )
              notesKey = `${Math.round(fnH)}:${notesLeft.toFixed(1)}:${items.map((n) => `${n.no}${n.text}`).join('|')}`
              notesMetrics = {
                ...notesMetrics,
                marginBottom: metrics.marginBottom + fnH,
                bodyMarginBottom: metrics.marginBottom,
              }
            }
            const markShown = () => items.forEach((n) => gapIds.add(n.id))

            const lead = cut.lead
            const missCut = (why: string) => {
              pageCutMismatch++
              if (pageCutDiag.length < 20) pageCutDiag.push(`page ${k + 2}: ${why}`)
            }
            if (lead.kind === 'block') {
              const el = blocks[lead.block]?.el
              if (!el) {
                missCut('block lead without element')
                return
              }

              if (notes && pad > 0) notes.style.top = `${5 + pad}px`
              gaps.push({
                el,
                page: k + 1,
                boundaryY: slice.start,
                metrics:
                  pad > 0
                    ? {
                        ...notesMetrics,
                        marginBottom: notesMetrics.marginBottom + pad,
                        bodyPad: pad,
                        bodyMarginBottom: metrics.marginBottom,
                      }
                    : notesMetrics,
                ...(pullUp > 0.5 ? { pullUp } : {}),
                ...(cut.leadDropsSpaceBefore ? { suppressLeadMt: true } : {}),
                ...(cut.leadMtPx !== undefined ? { leadMtPx: cut.leadMtPx } : {}),
                ...(notes ? { notes, notesKey } : {}),
                ...hfProps,
              })
              markShown()
              return
            }
            if (lead.kind === 'tail') {

              if (k + 2 === slices.length) {
                gaps.push({
                  pos: editor.state.doc.content.size,
                  kind: 'inline',
                  page: k + 1,
                  boundaryY: slice.start,
                  metrics:
                    pad > 0
                      ? {
                          ...notesMetrics,
                          marginBottom: notesMetrics.marginBottom + pad,
                          bodyPad: pad,
                          bodyMarginBottom: metrics.marginBottom,
                        }
                      : notesMetrics,
                  ...(pullUp > 0.5 ? { pullUp } : {}),
                  ...hfProps,
                })
                markShown()
              }
              return
            }
            const b = blocks[lead.block]
            if (!b?.el) {
              missCut(`${lead.kind} lead without element`)
              return
            }
            const cutOff = lead.lineOffset ?? 0
            if (lead.kind === 'row' || lead.kind === 'cell') {

              const realRows = outerTableRows(b.el)
              if (lead.kind === 'row') {
                const tr = realRows[lead.row ?? -1]
                if (!tr) {
                  missCut(`row ${lead.row} beyond ${realRows.length} DOM rows`)
                  return
                }

                const gapRects = Array.from(b.el.querySelectorAll('.page-gap-inline')).map((g) =>
                  g.getBoundingClientRect(),
                )
                const trTop = tr.getBoundingClientRect().top
                const gapsAbove = gapRects.reduce((s, g) => (g.top <= trTop ? s + g.height : s), 0)
                const off = (trTop - b.el.getBoundingClientRect().top - gapsAbove) / factor
                const rowTop = (b.tableRows ?? [])
                  .slice(0, lead.row)
                  .reduce((s, r) => s + r.height, 0)
                if (Math.abs(off - rowTop) >= LEAD_ROW_TOL_PX)
                  missCut(`row ${lead.row} DOM offset ${off.toFixed(1)} vs ${rowTop.toFixed(1)}`)

                const fsplit = floatSplits.find((f) =>
                  f.cutYs.some((y) => Math.abs(y - slice.start) < 0.5),
                )
                try {
                  const $pos = editor.view.state.doc.resolve(editor.view.posAtDOM(tr, 0))

                  let repeatHeaderEls: HTMLElement[] | undefined
                  let repeatHeaderPx = 0
                  if (slice.repeatHeader) {
                    const tableEl = tr.closest('table')
                    const srcRows = tableEl
                      ? (Array.from(tableEl.querySelectorAll(':scope > tbody > tr')).filter(
                          (r) =>
                            !r.classList.contains('page-gap') &&
                            !r.classList.contains('page-repeat-header'),
                        ) as HTMLElement[])
                      : []
                    const els: HTMLElement[] = []
                    let acc = 0
                    for (const row of srcRows) {
                      if (acc >= slice.repeatHeader.height - 1.5) break
                      const clone = row.cloneNode(true) as HTMLElement
                      clone.classList.add('page-gap-inline', 'page-repeat-header')
                      clone.setAttribute('contenteditable', 'false')
                      els.push(clone)
                      acc += row.getBoundingClientRect().height / factor
                    }
                    if (els.length > 0) {
                      repeatHeaderEls = els
                      repeatHeaderPx = acc
                    }
                  }

                  const gridCols = Math.max(
                    1,
                    ...Array.from(
                      tr
                        .closest('table')
                        ?.querySelectorAll<HTMLTableRowElement>(':scope > tbody > tr') ?? [],
                    )
                      .filter(
                        (r) =>
                          !r.classList.contains('page-gap') &&
                          !r.classList.contains('page-repeat-header'),
                      )
                      .map((r) => Array.from(r.cells).reduce((s, c) => s + c.colSpan, 0)),
                  )
                  for (let d = $pos.depth; d > 0; d--) {
                    if ($pos.node(d).type.name === 'docTableRow') {

                      const tablePad = Math.round(remaining)
                      gaps.push({
                        pos: $pos.before(d),
                        kind: 'table',
                        cols: gridCols,
                        page: k + 1,
                        boundaryY: slice.start,
                        ...(fsplit ? { floatGap: true } : {}),
                        ...(repeatHeaderPx > 0 ? { repeatHeaderPx } : {}),
                        metrics:
                          tablePad > 0
                            ? {
                                ...metrics,
                                marginBottom: metrics.marginBottom + tablePad,
                                bodyMarginBottom: metrics.marginBottom,
                              }
                            : metrics,
                        ...hfProps,
                        ...(repeatHeaderEls
                          ? {
                              repeatHeaderEls,

                              repeatHeaderKey: `${repeatHeaderEls.length}-${Math.round(slice.repeatHeader!.height)}-${hashStr(repeatHeaderEls.map((e) => e.innerHTML).join('§'))}`,
                            }
                          : {}),
                      })
                      if (fsplit) {
                        const gapH = metrics.marginBottom + tablePad + GAP_BAND + metrics.marginTop
                        carryGaps.set(fsplit.blockTop, (carryGaps.get(fsplit.blockTop) ?? 0) + gapH)
                      }
                      break
                    }
                  }
                } catch {

                  missCut(`row ${lead.row} has no ProseMirror position`)
                }
                return
              }

              const cutRow =
                lead.row !== undefined && lead.row >= 0 ? (realRows[lead.row] ?? null) : null
              const anchor = nextLineAnchor(b.el, cutOff, factor, lineRectsOf)
              if (anchor == null) {
                missCut(`no line anchor after the cut in row ${lead.row}`)
                return
              }

              if (anchorElement(anchor)?.closest('.doc-nested-table')) {
                overlayCutAnchors.push(anchor)
                overlayPages.push(k + 1)
                return
              }
              const pos = posFromAnchor(editor.view, anchor)
              if (pos == null) {
                missCut(`cell lead has no ProseMirror position`)
                return
              }
              const cutCell = singleCutCell(cutRow, anchor, factor)
              if (cutCell) {

                const r = (
                  anchorElement(anchor)?.closest('td > *, th > *') ?? cutCell
                ).getBoundingClientRect()
                gaps.push({
                  pos,
                  kind: 'cell',
                  page: k + 1,
                  boundaryY: slice.start,
                  metrics: {
                    ...metrics,

                    marginLeft: (r.left - pmRect.left) / factor - pageLeftOf(nextSec),
                    marginRight: (pmRect.right - r.right) / factor - pageLeftOf(nextSec),
                  },
                  ...(pullUp > 0.5 ? { pullUp } : {}),
                  ...hfProps,
                })
              } else {

                gaps.push({ pos, kind: 'cut', page: k + 1, metrics })
              }
              return
            }

            const anchor =
              lineStartAnchor(b.el, cutOff, factor, lineRectsOf) ??
              nextLineAnchor(b.el, cutOff, factor, lineRectsOf)
            const pos = anchor ? posFromAnchor(editor.view, anchor) : undefined
            if (pos == null) {
              console.warn('[pagination] no line anchor at page boundary', slice.start)
              missCut('no line anchor at the cut')
              return
            }

            const elRect = b.el.getBoundingClientRect()
            gaps.push({
              pos,
              page: k + 1,
              boundaryY: slice.start,
              metrics: {
                ...notesMetrics,
                marginLeft: (elRect.left - pmRect.left) / factor - pageLeftOf(nextSec),
                marginRight: (pmRect.right - elRect.right) / factor - pageLeftOf(nextSec),
              },
              ...(pullUp > 0.5 ? { pullUp } : {}),
              ...(notes ? { notes, notesKey } : {}),
              ...hfProps,
            })
            markShown()
          })

          if (slices.length > 0) {
            const firstHeader = pageHfOf(0, 'header')
            const floats = firstHeader.floats
            if (floats.length > 0) {
              const box = floatBoxOf(0)
              firstPageFloats = {
                els: floats.map((img) =>
                  tagHfFloatEl(makeHfFloatImgEl(img, box, 'lead'), firstHeader, 0),
                ),
                key: `${floatSig(floats)}·${Math.round(box.pageW)}x${Math.round(box.pageH)}·${Math.round(box.marginLeft)}·${Math.round(box.hostLeft ?? 0)}·${Math.round(box.marginTop)}·${Math.round(box.sectMarginTop)}·${Math.round(box.paperX ?? 0)}`,
              }
            }
          }

          const boundaries = slices.slice(1).filter((s, k) => s.start !== slices[k].start).length
          if (gaps.length + overlayCutAnchors.length !== boundaries) {
            gapBoundaryMismatch++
            console.warn(
              `[pagination] ${gaps.length + overlayCutAnchors.length} page gaps built for ${boundaries} boundaries`,
            )
          }

          const tocLines = pm.querySelectorAll<HTMLElement>('.doc-toc-line[data-toc-anchor]')
          if (tocLines.length > 0 && slices.length > 0) {
            const anchorIdx = new Map<string, number>()
            for (const b of parsed.blocks) {
              if (b.docxIndex == null) continue
              for (const a of b.hiddenBookmarks ?? []) anchorIdx.set(a, b.docxIndex)
            }
            const topByIdx = new Map<number, number>()
            for (const b of blocks) {
              if (b.docxIndex != null) topByIdx.set(b.docxIndex, b.top)
            }
            backfillTocPageDom(
              tocLines,
              (anchor) => {
                const idx = anchorIdx.get(anchor)
                const top = idx === undefined ? undefined : topByIdx.get(idx)
                if (top === undefined) return undefined

                return pageNoTextOf(Math.max(0, Math.min(pageOfY(slices, top), slices.length - 1)))
              },
              dirtyRef.current,
            )
          }
        }
        tGapsBuild = performance.now() - tGaps0
        const tSet0 = performance.now()
        const syncMs: Array<[string, number]> = []
        let tStage = tSet0
        const stage = (name: string) => {
          const now = performance.now()
          syncMs.push([name, Math.round(now - tStage)])
          tStage = now
        }
        const layoutBatch = new LayoutBatch(editor.view)

        const rowFillEls: Array<{ el: Element; targetPx: number; extraPx?: number }> = []
        for (const f of rowFills) {
          const b = blocks[blockIndex.firstAtTop(f.blockTop, (bb) => !!bb.tableRows)]
          if (!b?.el) continue
          const trs = Array.from(b.el.querySelectorAll('tr')).filter(
            (tr) =>
              !tr.closest('.doc-nested-table') &&
              !tr.classList.contains('page-gap') &&
              !tr.classList.contains('page-repeat-header'),
          )
          const tr = trs[f.row]
          if (tr)
            rowFillEls.push({
              el: tr,
              targetPx: f.targetPx,
              ...(f.extraPx ? { extraPx: f.extraPx } : {}),
            })
        }
        setRowFills(editor.view, rowFillEls, layoutBatch)
        stage('rowFills')

        const oversizeEls: Array<{ el: HTMLElement; clipPx: number }> = []
        for (const c of oversizeClips) {
          const b =
            blocks[blockIndex.firstAtTop(c.blockTop, (bb) => bb.oversizeLineH !== undefined)]
          if (b?.el) oversizeEls.push({ el: b.el, clipPx: c.clipPx })
        }
        setOversizeClips(editor.view, oversizeEls)
        stage('oversize')

        const floatVEls: Array<{
          el: Element
          dyPx: number
          flow?: boolean
          carryPx?: number
          pull?: boolean
        }> = []

        const blockAtTop = (pred: (b: BlockBox) => boolean) => {
          const byTop = new Map<number, Array<{ i: number; bb: BlockBox }>>()
          blocks.forEach((bb, i) => {
            if (!pred(bb)) return
            const k = Math.round(bb.top)
            const list = byTop.get(k)
            if (list) list.push({ i, bb })
            else byTop.set(k, [{ i, bb }])
          })
          return (top: number): BlockBox | undefined => {
            const k = Math.round(top)
            let hit: { i: number; bb: BlockBox } | undefined
            for (const kk of [k - 1, k, k + 1]) {
              const c = byTop.get(kk)?.find((e) => Math.abs(e.bb.top - top) < 0.5)
              if (c && (!hit || c.i < hit.i)) hit = c
            }
            return hit?.bb
          }
        }
        const pageRelBlockAt = blockAtTop((bb) => bb.pageRelVyPx !== undefined)
        for (const f of floatVShifts) {
          const b = pageRelBlockAt(f.blockTop)
          if (b?.el) floatVEls.push({ el: b.el, dyPx: f.dyPx })
        }
        const pictureAt = blockAtTop((bb) => !!bb.floatPicture)
        for (const f of floatPullUps) {
          const b = pictureAt(f.blockTop)
          if (b?.el) floatVEls.push({ el: b.el, dyPx: f.dyPx, pull: true })
        }
        for (const f of floatCarries) {
          const b = blocks.find(
            (bb) =>
              !!bb.el &&
              !bb.floated &&
              Math.abs(bb.top - (bb.carryAppliedPx ?? 0) - f.blockTop) < 0.5,
          )
          if (b?.el && f.carryPx > 0.5) floatVEls.push({ el: b.el, dyPx: 0, carryPx: f.carryPx })
        }
        const floatTableAt = blockAtTop((bb) => Boolean(bb.floatTable))
        for (const f of floatFlows) {
          const b = floatTableAt(f.blockTop)
          if (b?.el) floatVEls.push({ el: b.el, dyPx: 0, flow: true })
        }

        for (const f of floatSplits) {
          const bi = blockIndex.firstAtTop(f.blockTop, (bb) => !!bb.el && !!bb.floatTable)
          const anchor = bi >= 0 ? blocks[bi + 1] : undefined
          if (!anchor?.el || anchor.floated) continue
          const carry = f.blockTop + f.carryPx - (anchor.top - (anchor.carryAppliedPx ?? 0))
          if (carry > 0.5) floatVEls.push({ el: anchor.el, dyPx: 0, carryPx: carry })
          const gapPx = carryGaps.get(f.blockTop) ?? 0
          if (gapPx > 0.5) {
            gaps.push({
              el: anchor.el,
              carryPx: gapPx,
              metrics: { marginTop: 0, marginBottom: 0, marginLeft: 0, marginRight: 0 },
            })
            carries.push({ y: anchor.top, px: Math.round(gapPx) })
          }
        }

        applyGapLedger(cuts, gapLedgerOf(gaps, overlayPages))
        if (pageLayoutRef.current) pageLayoutRef.current.carries = carries

        const ledgered = cuts.some((c) => c.gap)
        setFloatVShifts(editor.view, floatVEls, layoutBatch)
        stage('floatV')
        pm.classList.remove('measuring-natural')
        setPageGaps(editor.view, gaps, firstPageFloats, layoutBatch)
        stage('pageGaps')

        const colSpecs =
          viewMode === 'print' && !readMode && colMode === 'mixed' && secList
            ? columnLayoutSpecs(blocks, slices, secList)
            : []

        const colGranted = widthPassGate(colWidthPass, colSpecs)

        const vaSpecs =
          viewMode === 'print' && !readMode && secList && hfHs
            ? vAlignShiftSpecs(blocks, slices, secList, sectionGeoms(secList, hfHs))
            : []

        const secWSpecs =
          viewMode === 'print' && !readMode && secList && hfHs
            ? sectionWidthSpecs(blocks, secList, sectionGeoms(secList, hfHs), paperWPx)
            : []

        const gridSpecs =
          viewMode === 'print' && !readMode && secList ? sectionGridPitchSpecs(blocks, secList) : []

        const charSpecs =
          viewMode === 'print' && !readMode && secList
            ? sectionCharSpaceSpecs(blocks, secList, doc.parsed.balanceDbcsSpacing === true)
            : []

        const topSpecs =
          viewMode === 'print' && !readMode && secList ? sectionTopMarginSpecs(blocks, secList) : []

        const sectStartSpecs =
          viewMode === 'print' && !readMode && secList ? sectionPageStartSpecs(blocks, secList) : []

        const mirrorSpecs =
          viewMode === 'print' && !readMode && mirrorMargins
            ? mirrorMarginSpecs(
                blocks,
                slices,
                secList ?? [],
                section,
                secList ? pageNumbers(slices, secList) : slices.map((_, n) => n + 1),
              )
            : []

        const vertSpecs =
          viewMode === 'print' && !readMode && secList && hfHs
            ? verticalTextSpecs(blocks, slices, secList, sectionGeoms(secList, hfHs))
            : []

        const specLists = [
          gridSpecs,
          charSpecs,
          topSpecs,
          sectStartSpecs,
          secWSpecs,
          mirrorSpecs,
          colSpecs,
          vaSpecs,
          vertSpecs,
        ].filter((l) => l.length > 0)
        let layoutSpecs = specLists.flat()
        if (specLists.length > 1) {
          const mergedSpecs = new Map<HTMLElement, ColumnBlockPlacement>()
          for (const s of layoutSpecs) {
            const prev = mergedSpecs.get(s.el)
            mergedSpecs.set(
              s.el,
              prev ? { ...prev, ...s, dx: prev.dx + s.dx, dy: prev.dy + s.dy } : s,
            )
          }
          layoutSpecs = [...mergedSpecs.values()]
        }
        setColumnLayout(editor.view, layoutSpecs, layoutBatch)
        stage('columnLayout')
        const tCommit0 = performance.now()
        layoutBatch.commit()
        tCommit = performance.now() - tCommit0
        stage('commit')

        alignTableGapFills(pm, factor)
        stage('tableGapFills')
        if ((secWSpecs.length > 0 || mirrorMargins) && section) {
          const cSet = secList?.[0]?.settings ?? section
          alignGapHfStrips(pm, pageLeftOf(cSet) + twipsToPx(cSet.marginLeft), factor)
        }
        stage('hfStrips')

        if (ledgered)
          stampGapFlowTops(pm, cuts, pm.getBoundingClientRect().top + mTopPx * factor, factor)
        syncFloatShifts(
          pm,
          floats,
          pm.getBoundingClientRect().top + mTopPx * factor,
          factor,
          mTopPx - twipsToPx((sections[0]?.settings ?? section)?.marginTop ?? 0),
          ledgered ? { cuts, carries } : undefined,
        )
        stage('floatShifts')

        clampCellBoxTops(pm, pm.getBoundingClientRect().top, factor)
        clampCellImageTops(pm, factor)
        pinCellBoxesToPage(pm, factor, cuts)
        pinPageRelXPictures(pm, factor, cuts)
        pinParagraphRelVPictures(
          pm,
          planOf,
          new Set(gaps.flatMap((g) => ('el' in g && g.suppressLeadMt ? [g.el] : []))),
        )
        stage('clampCells')
        syncCutOverlays((pm.closest('.page-wrap') as HTMLElement) ?? pm, overlayCutAnchors, factor)
        stage('cutOverlays')
        {

          const pbSec = secList?.[0]?.settings ?? section
          const borderStyle = pbSec ? pageBorderStyleOf(pbSec) : null
          const wrapEl = (pm.closest('.page-wrap') as HTMLElement) ?? pm
          const firstFrame = pbSec
            ? { left: pageLeftOf(pbSec), width: twipsToPx(pbSec.pageWidth) }
            : undefined
          syncPageBorders(wrapEl, borderStyle, factor, firstFrame, cuts)
          stage('pageBorders')
          syncLineNumbers(wrapEl, pm, blocks, secList ?? [], factor, blockMetaOf, firstFrame, cuts)
          stage('lineNumbers')

          syncPageSheets(
            wrapEl,
            factor,
            mixedPaper && viewMode === 'print' && !readMode ? (firstFrame ?? null) : null,
            cuts,
          )
        }
        syncMarginAnnotations(
          (pm.closest('.page-wrap') as HTMLElement) ?? pm,
          pm,
          comments,
          factor,
          doc.parsed.blocks,
          editor.view,
          marginHandlersRef.current,
          cuts,
        )
        stage('sheets+annotations')
        tSetGaps = performance.now() - tSet0
        if (obstaclesChanged) followUp('obstacles')

        const fSig = rowFillsSig(rowFills)
        if (fSig !== rowFillSig) {
          rowFillSig = fSig
          followUp('rowFills')
        }

        const wSig = wrapWidthSig([...secWSpecs, ...colSpecs, ...vertSpecs, ...sectStartSpecs])
        let wrapWidthsChanged = false
        if (wSig !== secWidthSig) {
          secWidthSig = wSig
          wrapWidthsChanged = true
          followUp('width')
        }
        if (colGranted) {
          wrapWidthsChanged = true
          followUp('columns')
        }

        const cSig =
          charSpecs.length === 0
            ? ''
            : `${charSpecs.length}:${[...new Set(charSpecs.map((s) => s.charSpacePt))].join(',')}`
        if (cSig !== charSpaceSig) {
          charSpaceSig = cSig
          wrapWidthsChanged = true
          followUp('charSpace')
        }

        if (wrapWidthsChanged) document.dispatchEvent(new Event(WRAP_WIDTHS_COMMITTED_EVENT))

        const bands = pagePaperEdges(cuts, mTopPx).filter((e) => e.gap.kind !== 'cut')
        const lastBand = bands[bands.length - 1]
        if (lastBand && slices.length > 1) {
          const last = slices[slices.length - 1]
          const lastSec = secList?.[last.section]?.settings ?? section
          const lastHf = hfHs?.[last.section] ?? singleHfPx
          const paperTop = lastBand.gapBottom - effectiveTopPx(lastSec, lastHf.headerPx)
          if (pageReaderShadow.enabled) {
            const gapEls = pm.querySelectorAll(PAGE_TURN_SEL)
            const lastGapEl = gapEls[gapEls.length - 1]
            const domTop = lastGapEl
              ? (lastGapEl.getBoundingClientRect().bottom - pm.getBoundingClientRect().top) /
                  factor -
                effectiveTopPx(lastSec, lastHf.headerPx)
              : NaN
            if (!(Math.abs(domTop - paperTop) <= 1))
              pageReaderShadow.report('lastPaper', domTop.toFixed(1), paperTop.toFixed(1))
          }
          const paperH = Math.round(paperTop + twipsToPx(lastSec.pageHeight))
          pm.style.minHeight = `${paperH}px`

          const stackedTail = last.regions && colMode === 'mixed' && (last.physHeight ?? 0) > 0
          if (stackedTail) pm.style.height = `${paperH}px`
          else pm.style.removeProperty('height')
        } else {
          pm.style.removeProperty('min-height')
          pm.style.removeProperty('height')
        }

        setEndnotesAreaTop(
          endnoteItems.length > 0
            ? endnotesAnchorY(
                pm,
                (pm.closest('.page-wrap') ?? pm).getBoundingClientRect().top,
                factor,
              )
            : null,
        )

        ;(window as unknown as Record<string, unknown>).__pageDebug = {
          slices,
          fastPasses,
          fastReject,
          gapBoundaryMismatch,
          pageCutMismatch,
          pageCutDiag,
          get pageReaderMismatch() {
            return pageReaderShadow.count
          },
          get pageReaderDiag() {
            return pageReaderShadow.diag
          },
          pageReaderShadowed: pageReaderShadow.enabled,
          pageCuts,
          floatSplits,
          pageCutSig: pageCutSignature(pageCuts),
          planDiff,
          planDiffHistogram: planDiffHistogram(planDiff),
          obstacleShadow: { wrappers: obstacleShadow.wrappers, boxes: obstacleShadow.boxes },
          layoutHealth: layoutHealth.snapshot(),
          carriedSamples,
          resumePasses,
          resumeReject,
          resumePage,
          resumeDiag,
          colMode,
          retrigger,
          retriggerLog: chain.log,
          followUps: chain.passes,

          get loopStops() {
            return chain.stops
          },
          get tabFreezes() {
            return tabLayoutDiag.freezes
          },
          sliceIterationsCapped: lastOut?.iterationsCapped ?? false,
          sliceRunaway: lastOut?.runaway ?? false,
          rowSplitOverflows: lastOut?.rowSplitOverflows ?? 0,
          colSpecs: colSpecs.map((s) => ({
            w: s.widthPx === undefined ? null : Math.round(s.widthPx),
            dx: Math.round(s.dx),
            dy: Math.round(s.dy),
            cls: s.el.className.slice(0, 30),
          })),
          secs: secList?.map((s, i) => ({
            startType: s.startType,
            cols: sectionColumns(s),
            first: s.firstBlockIndex,
            last: s.lastBlockIndex,
            contentH: hfHs
              ? Math.round(sectionGeoms(secList, hfHs)[i]?.contentHeight ?? -1)
              : undefined,
          })),
          blocks: blocks.map((b) => ({
            top: b.top,
            height: b.height,
            docxIndex: b.docxIndex,
            section: b.section,
            empty: b.emptyPara,
            nLines: b.lineBoxes?.length,
            oversize: b.oversizeLineH,
          })),
          tableRows: blocks
            .filter((b) => b.tableRows)
            .map((b) => ({
              top: b.top,
              rows: b.tableRows!.map((r) => ({
                h: Math.round(r.height),
                cb: r.contentBottom === undefined ? null : Math.round(r.contentBottom),
                cuts: r.cutYs?.map((c) => Math.round(c)) ?? null,
              })),
            })),
          remeasureMs: performance.now() - tStart,
          measureMs: tMeasure,
          sliceMs: tSlice,
          sliceIters,
          sliceSplit,
          commitMs: tCommit,
          syncMs,
          gapsBuildMs: tGapsBuild,
          setGapsMs: tSetGaps,
        }
        requestAnimationFrame(() => {
          const tf = performance.now()
          requestAnimationFrame(() => {
            const dbg = (window as unknown as Record<string, Record<string, unknown>>).__pageDebug
            if (dbg) dbg.frameMs = performance.now() - tf
          })
        })
        setGapNoteIds((prev) => {
          if (prev.size === gapIds.size && [...gapIds].every((id) => prev.has(id))) return prev
          return gapIds
        })
      }
      setLayoutRev((v) => v + 1)
    }
    const onUpdate = (
      fastIndex: number | null = null,
      dirtyIndex: number | null = fastIndex,
      isFollowUp = false,
    ) => {
      if (disposed) return
      if (fastIndex === null) fastEdits = null
      else fastEdits?.add(fastIndex)
      dirtyFrom = dirtyIndex === null || dirtyFrom === null ? null : Math.min(dirtyFrom, dirtyIndex)

      if (isPhasedContentPending()) {
        if (timer) return

        const gap = Math.min(
          STREAMING_PASS_GAP_MAX_MS,
          Math.max(STREAMING_PASS_GAP_MS, lastPassMs * STREAMING_PASS_DUTY),
        )
        const delay = Math.max(300, gap - (performance.now() - lastPassAt))
        timer = window.setTimeout(remeasure, delay)
        return
      }
      if (timer) window.clearTimeout(timer)

      timer = window.setTimeout(
        remeasure,
        isFollowUp
          ? FOLLOW_UP_PASS_DELAY_MS
          : Math.min(EDIT_PASS_DEBOUNCE_MAX_MS, Math.max(300, lastPassMs * EDIT_PASS_DUTY)),
      )
    }

    flushPaginationRef.current = () => {
      if (timer === null) return
      window.clearTimeout(timer)
      remeasure()
    }
    if (isPhasedContentPending()) onUpdate()
    else remeasure()

    let hfTimer: number | undefined
    const onFontsChanged = (reprobeHf: boolean) => {
      bumpLineSampleFontEpoch()

      if (takeSettledMetricFaces()) {
        const parsed = fileCtxRef.current.doc?.parsed
        const live = liveStylesRef.current
        if (parsed) {
          setDocCss(
            docStyleCss(live?.parsed === parsed ? { ...parsed, styles: live.styles } : parsed),
          )
        }
      }
      if (reprobeHf) {
        bumpHfProbeFontEpoch()
        if (hfTimer) window.clearTimeout(hfTimer)
        hfTimer = window.setTimeout(() => setHfMeasureEpoch((e) => e + 1), 300)
      }
      onUpdate()
    }

    const fontsLoading = document.fonts.status === 'loading'
    document.fonts.ready.then(() => onFontsChanged(fontsLoading)).catch(() => {})
    const onLoadingDone = () => onFontsChanged(true)
    document.fonts.addEventListener('loadingdone', onLoadingDone)

    const offFontAliases = onFontAliasesChanged((names) => {
      const parsed = fileCtxRef.current.doc?.parsed
      if (!parsed) return
      if (!docFontsCoveredBy(parsed, names).length) return
      bumpLineSampleFontEpoch()
      const live = liveStylesRef.current
      setDocCss(docStyleCss(live?.parsed === parsed ? { ...parsed, styles: live.styles } : parsed))
      onUpdate()
    })
    scroller.addEventListener('scroll', locate, { passive: true })
    const onDocUpdate = ({ transaction }: { transaction: Transaction }) => {
      resetWidthPassHistory(colWidthPass)
      onUpdate(singleInlineEditIndex(transaction), firstChangedTopLevelIndex(transaction))
    }
    editor?.on('update', onDocUpdate)

    let shrinkSig = new Map<number, string>()
    const onShrinkTr = (props: { transaction: Transaction }) => {
      const decos = props.transaction.getMeta(justifyShrinkPluginKey) as
        Array<{ from: number; to: number; type?: { attrs?: { style?: string } } }> | undefined
      if (decos && editor) {
        const next = new Map<number, string>()

        for (const d of decos) if (d) next.set(d.from, `${d.to}:${d.type?.attrs?.style ?? ''}`)
        let minPos = Infinity
        for (const [from, sig] of next)
          if (shrinkSig.get(from) !== sig) minPos = Math.min(minPos, from)
        for (const from of shrinkSig.keys()) if (!next.has(from)) minPos = Math.min(minPos, from)
        shrinkSig = next
        if (minPos === Infinity) return
        const { doc: pmDoc } = editor.state
        followUpAt('justify-shrink', pmDoc.resolve(Math.min(minPos, pmDoc.content.size)).index(0))
        return
      }
      if (props.transaction.getMeta(floatFlowChangedMeta)) followUp('float-flow')
      const tabFrom = props.transaction.getMeta(tabReflowMeta) as number | undefined
      if (tabFrom !== undefined && editor) {
        const { doc: pmDoc } = editor.state
        followUpAt('tab-wrap', pmDoc.resolve(Math.min(tabFrom, pmDoc.content.size)).index(0))
      }
    }
    editor?.on('transaction', onShrinkTr)
    return () => {
      disposed = true
      flushPaginationRef.current = () => {}
      if (timer) window.clearTimeout(timer)
      if (hfTimer) window.clearTimeout(hfTimer)
      document.fonts.removeEventListener('loadingdone', onLoadingDone)
      offFontAliases()
      scroller.removeEventListener('scroll', locate)
      editor?.off('update', onDocUpdate)
      editor?.off('transaction', onShrinkTr)
    }
  }, [
    doc,
    section,
    sections,
    zoom,
    editor,
    viewMode,
    readMode,
    blockMetaOf,
    blockPlans,
    pageFootnotesOf,
    endnoteItems,
    editNote,
    canvasTop,
    effTopSingle,
    effBottomSingle,
    singleVariantGeom,
    singleHfPx,
    hfHeightsOf,
    measureSingleFlow,
    colGeomsFor,
    header,
    footer,
    hfVariants,
    titlePg,
    evenOddHf,
    hfNavigationRequest,
    mirrorMargins,
    hfState,
    hfSections,
    hfResolveAt,
    legacyBands,
    comments,
    commentsUi.cards,
    commentsUi.panel,

    revisionDisplay,
    balloonMode,
    delSectBreaks,
    pendingWatermarkImage,
  ])

  useEffect(() => {
    if (!editor || sections.length === 0) {
      setActiveSection(0)
      return
    }
    const locateSection = () => {
      const { $head } = editor.state.selection
      const topIndex = $head.depth > 0 ? $head.index(0) : 0
      setActiveSection(sectionIndexAtBlock(editor.state.doc, sections, topIndex))
      if (!mirrorMargins) return
      const layout = pageLayoutRef.current
      const el = $head.depth > 0 ? editor.view.nodeDOM($head.before(1)) : null

      const idx = el instanceof HTMLElement ? el.dataset.idx : undefined
      const block =
        layout && el
          ? layout.blocks.find(
              (b) => b.el === el || (idx !== undefined && String(b.docxIndex) === idx),
            )
          : undefined
      setCaretPageNo(
        block && layout
          ? (pageNumbers(layout.slices, layout.sections as SectionInfo[])[
              pageOfY(layout.slices, block.top)
            ] ?? 1)
          : 1,
      )
    }
    locateCaretPageRef.current = locateSection
    locateSection()
    editor.on('selectionUpdate', locateSection)
    return () => {
      editor.off('selectionUpdate', locateSection)
    }
  }, [editor, sections, mirrorMargins])

  const [wordCount, setWordCount] = useState(0)

  const [selectionWordCount, setSelectionWordCount] = useState(0)
  const [selectionHead, setSelectionHead] = useState(0)

  const storyRevisions = useMemo<StoryRevision[]>(() => {
    if (!editor || !doc) return []
    const pmDoc = editor.state.doc
    return [
      ...collectHfRevisions(hfState),
      ...collectTextboxRevisions(pmDoc),
      ...collectNoteRevisions(pmDoc, 'footnote', footnotes),
      ...collectNoteRevisions(pmDoc, 'endnote', endnotes),
    ]

    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editor, doc, hfState, footnotes, endnotes, revisionRanges])
  storyRevisionsRef.current = storyRevisions
  const allRevisions = useMemo(
    () => (storyRevisions.length ? [...revisionRanges, ...storyRevisions] : revisionRanges),
    [revisionRanges, storyRevisions],
  )
  const revisionCount = allRevisions.length
  const shownRevisions = useMemo(
    () => filterRevisions(allRevisions, revisionFilter),
    [allRevisions, revisionFilter],
  )
  const reviewAuthors = useMemo(() => revisionAuthors(allRevisions), [allRevisions])
  const reviewEntries = useMemo(
    () => (editor ? buildReviewEntries(editor.state.doc, shownRevisions, reviewAuthors) : []),
    [editor, shownRevisions, reviewAuthors],
  )
  const revisionAuthorStyle = useMemo(
    () => revisionAuthorCss(reviewAuthors, revisionFilter.hiddenAuthors, movesByAuthor(tcOptions)),
    [reviewAuthors, revisionFilter.hiddenAuthors, tcOptions],
  )
  const isActiveEntry = (e: ReviewEntry) =>
    e.rev.story
      ? e.rev.story.id === activeStoryId
      : activeStoryId === null && selectionHead >= e.rev.from && selectionHead <= e.rev.to
  const activeReviewIndex = useMemo(
    () => reviewEntries.findIndex(isActiveEntry),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [reviewEntries, selectionHead, activeStoryId],
  )

  const allReviewEntries = useMemo(
    () => (editor ? buildReviewEntries(editor.state.doc, allRevisions, reviewAuthors) : []),
    [editor, allRevisions, reviewAuthors],
  )
  const activeAllReviewIndex = useMemo(
    () => allReviewEntries.findIndex(isActiveEntry),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [allReviewEntries, selectionHead, activeStoryId],
  )
  useEffect(() => {
    if (!editor) return
    const refreshSelection = () => {
      setSelectionWordCount(selectedWordCount(editor.state.doc, editor.state.selection))
      setSelectionHead(editor.state.selection.head)

      if (lastStoryRef.current !== null) setActiveStoryId(null)
    }
    refreshSelection()
    editor.on('selectionUpdate', refreshSelection)
    return () => {
      editor.off('selectionUpdate', refreshSelection)
    }
  }, [editor])
  useEffect(() => {
    if (!editor) return
    let timer = 0
    const refresh = () => {
      timer = 0
      setWordCount(wordCountOfDoc(editor.state.doc))
      setRevisionRanges(doc ? revisionsOfDoc(editor.state.doc) : [])
      setSelectionWordCount(selectedWordCount(editor.state.doc, editor.state.selection))
    }
    const onUpdate = () => {
      // A review decision can move every subsequent range before the word count refreshes.
      if (doc && showReviewPane) setRevisionRanges(revisionsOfDoc(editor.state.doc))
      if (!timer) timer = window.setTimeout(refresh, WORD_COUNT_THROTTLE_MS)
    }
    refresh()
    editor.on('update', onUpdate)
    return () => {
      window.clearTimeout(timer)
      editor.off('update', onUpdate)
    }
  }, [editor, doc, docLoading, showReviewPane])

  const openStats = useCallback(() => {
    if (!editor) return
    const text = documentTextForWordCount(editor.state.doc)
    const pm = document.querySelector('.ProseMirror')
    const zoomFactor = zoom / 100
    let lines = 0
    if (pm) {
      for (const el of Array.from(pm.children) as HTMLElement[]) {
        const cs = getComputedStyle(el)
        let lh = parseFloat(cs.lineHeight)
        if (!Number.isFinite(lh) || lh <= 0) lh = (parseFloat(cs.fontSize) || 15) * 1.2
        lines += Math.max(1, Math.round(el.getBoundingClientRect().height / zoomFactor / lh))
      }
    }

    let paragraphs = 0
    editor.state.doc.descendants((node) => {
      if (node.isTextblock && documentTextForWordCount(node).trim() !== '') paragraphs++
      return true
    })
    setStats({
      pages: pageInfo.total,
      words: countWords(text),
      asianChars: asianCharCount(text),
      nonAsianWords: nonAsianWordCount(text),
      charsNoSpace: text.replace(/\s/g, '').length,
      charsWithSpace: text.replace(/\n/g, '').length,
      paragraphs,
      lines,
    })
  }, [editor, zoom, pageInfo.total])

  const runAiProofread = useCallback(() => {
    if (
      localStorage.getItem(AI_REWRITE_ACK_KEY) !== '1' &&
      !window.confirm(t('ribbonAiRewriteConfirm'))
    )
      return
    localStorage.setItem(AI_REWRITE_ACK_KEY, '1')
    setShowAi(true)
    setAiPreset({ text: t('ribbonEditorPrompt'), nonce: Date.now(), autoRun: true })
  }, [setShowAi])

  const anyDirtyRef = useRef(false)
  const hasUnsavedChanges = !doc?.sourcePreview && isDocDirty(fileCtxRef.current)
  anyDirtyRef.current = hasUnsavedChanges

  useEffect(() => {
    const offCheck = window.desktop.onCloseCheck?.(() => {
      window.desktop.reportCloseCheck({
        dirty: !!doc && !doc.sourcePreview && (anyDirtyRef.current || dirtyRef.current),
        autoSave: autoSave && !!doc?.filePath && !doc.sourcePreview && !formatTaskNeedsManualSave(editor),
        filePath: doc?.filePath ?? null,
      })
    })
    const offSave = window.desktop.onCloseSaveRequest?.(() => {

      void saveUntilPersisted({
        save: () => save(false),
        wasIncomplete: () => saveIncompleteRef.current,
        hasPath: () => true,
      }).then(
        (ok) => window.desktop.reportCloseSaveResult(ok === true),
        () => window.desktop.reportCloseSaveResult(false),
      )
    })
    return () => {
      offCheck?.()
      offSave?.()
    }
  }, [doc, save, autoSave, editor])

  useEffect(() => {
    if (tornDown || !autoSave || !doc || !doc.filePath || doc.sourcePreview) return
    const tick = () => {
      if (!isDocDirty(fileCtxRef.current) || formatTaskNeedsManualSave(editor)) return
      if (editor?.view.composing) return
      const active = document.activeElement as HTMLElement | null
      if (active?.closest('td[contenteditable], .doc-textbox')) return
      void save(false, true)
    }
    const id = window.setInterval(tick, 30_000)
    window.addEventListener('blur', tick)
    return () => {
      window.clearInterval(id)
      window.removeEventListener('blur', tick)
    }
  }, [tornDown, autoSave, doc, editor, save])

  useEffect(() => {
    const handler = () => {
      const cur = fileCtxRef.current
      if (!cur.doc || cur.doc.filePath || !anyDirtyRef.current) return
      if (editor?.view.composing) return
      void save(false, true)
    }
    window.addEventListener('ai-docs-run-done', handler)
    return () => window.removeEventListener('ai-docs-run-done', handler)
  }, [editor, save])

  useEffect(() => {

    const focusInEditor = () => {
      const el = document.activeElement
      if (!el || el === document.body) return true
      return !!(el as HTMLElement).closest('.ProseMirror, td[contenteditable]')
    }
    const handler = (e: KeyboardEvent) => {
      if (e.isComposing || e.keyCode === 229) return
      const canEdit = !!editor?.isEditable && focusInEditor()
      if ((e.metaKey || e.ctrlKey) && !e.altKey && e.key.toLowerCase() === 's') {
        e.preventDefault()
        void save(e.shiftKey)
      }
      if ((e.metaKey || e.ctrlKey) && e.key === 'o') {
        e.preventDefault()
        void openFile()
      }
      if ((e.metaKey || e.ctrlKey) && e.key === 'f') {
        e.preventDefault()
        if (doc) {

          setShowFind(true)
          setFindFocusInput((n) => n + 1)
        }
      }

      if ((e.metaKey || e.ctrlKey) && !e.shiftKey && !e.altKey && e.key === 'h') {
        e.preventDefault()
        if (doc) {
          setShowFind(true)
          setFindFocusReplace((n) => n + 1)
        }
      }

      if (
        (e.metaKey || e.ctrlKey) &&
        !e.shiftKey &&
        e.altKey === IS_MAC &&
        e.code === 'KeyG' &&
        doc
      ) {
        e.preventDefault()
        setShowFind(true)
        setFindFocusGoTo((n) => n + 1)
      }

      if ((e.metaKey || e.ctrlKey) && !e.shiftKey && !e.altKey && e.key === 'd' && doc && canEdit) {
        e.preventDefault()
        setShowFontDialog(true)
      }
      if ((e.metaKey || e.ctrlKey) && e.altKey && e.code === 'KeyM' && doc && canEdit) {
        e.preventDefault()
        setShowParaDialog(true)
      }
      if ((e.metaKey || e.ctrlKey) && !e.shiftKey && !e.altKey && e.key === 'k' && doc && canEdit) {
        e.preventDefault()
        setShowLinkModal(true)
      }
      if (e.key === 'F9' && e.altKey && doc && editor) {
        e.preventDefault()
        toggleAllFieldCodes(editor.view)
      } else if (e.key === 'F9' && doc && editor?.isEditable) {
        e.preventDefault()
        updateFields()
      }

      const ALIGN_KEYS: Record<string, 'left' | 'center' | 'right' | 'justify'> = {
        l: 'left',
        e: 'center',
        r: 'right',
        j: 'justify',
      }
      if (
        (e.metaKey || e.ctrlKey) &&
        !e.shiftKey &&
        !e.altKey &&
        e.key in ALIGN_KEYS &&
        editor &&
        canEdit
      ) {
        e.preventDefault()

        const target = getActiveSubEditor() ?? editor
        setSelectionAlign(target, ALIGN_KEYS[e.key])
      }

      const SPACING_KEYS: Record<string, number> = { Digit1: 1, Digit2: 2, Digit5: 1.5 }
      if (
        (e.metaKey || e.ctrlKey) &&
        !e.shiftKey &&
        !e.altKey &&
        e.code in SPACING_KEYS &&
        editor &&
        canEdit
      ) {
        e.preventDefault()
        const attrs = { lineSpacing: SPACING_KEYS[e.code], lineRule: null, lineRawTwips: null }
        setParaAttrs(getActiveSubEditor() ?? editor, attrs)
      }

      const STYLE_KEYS: Record<string, 'p' | 'h1' | 'h2' | 'h3'> = {
        Digit0: 'p',
        Digit1: 'h1',
        Digit2: 'h2',
        Digit3: 'h3',
      }
      if (
        (e.metaKey || e.ctrlKey) &&
        e.altKey &&
        !e.shiftKey &&
        e.code in STYLE_KEYS &&
        editor &&
        canEdit
      ) {
        e.preventDefault()

        if (!getActiveSubEditor())
          applyParagraphStyle(editor, STYLE_KEYS[e.code], ribbonStylesRef.current)
      }

      if (
        (e.metaKey || e.ctrlKey) &&
        e.shiftKey &&
        !e.altKey &&
        (e.code === 'Period' || e.code === 'Comma') &&
        editor &&
        canEdit
      ) {
        e.preventDefault()
        ribbonActionsRef.current.stepFontSize?.(e.code === 'Period' ? 1 : -1)
      }

      if (
        (e.metaKey || e.ctrlKey) &&
        !e.shiftKey &&
        !e.altKey &&
        (e.code === 'BracketRight' || e.code === 'BracketLeft') &&
        editor &&
        canEdit
      ) {
        e.preventDefault()
        ribbonActionsRef.current.nudgeFontSize?.(e.code === 'BracketRight' ? 1 : -1)
      }

      const vertAlign = e.shiftKey
        ? e.code === 'Equal'
          ? 'superscript'
          : null
        : e.code === 'Period'
          ? 'superscript'
          : e.code === 'Comma'
            ? 'subscript'
            : null
      if ((e.metaKey || e.ctrlKey) && !e.altKey && vertAlign && editor && canEdit) {
        e.preventDefault()
        const target = getActiveSubEditor() ?? editor
        const current = target.getAttributes('docTextStyle').vertAlign
        target
          .chain()
          .focus()
          .setMark('docTextStyle', { vertAlign: current === vertAlign ? null : vertAlign })
          .run()
      }

      if (e.shiftKey && e.key === 'F3' && editor && canEdit) {
        e.preventDefault()
        const target = getActiveSubEditor() ?? editor
        applyCase(target, nextCaseMode(selectionText(target)))
      }

      if (e.ctrlKey && !e.metaKey && !e.shiftKey && !e.altKey && e.code === 'Space' && canEdit) {
        e.preventDefault()
        ;(getActiveSubEditor() ?? editor)?.chain().focus().unsetAllMarks().run()
      }

      if (e.ctrlKey && !e.metaKey && !e.altKey && e.code === 'KeyM' && editor && canEdit) {
        e.preventDefault()
        if (!getActiveSubEditor()) stepParagraphIndent(editor, e.shiftKey ? -1 : 1)
      }
      if ((e.metaKey || e.ctrlKey) && !e.altKey && e.code === 'KeyT' && editor && canEdit) {
        e.preventDefault()
        if (!getActiveSubEditor()) stepHangingIndent(editor, e.shiftKey ? -1 : 1)
      }

      if (e.ctrlKey && !e.metaKey && !e.shiftKey && !e.altKey && e.code === 'KeyQ' && canEdit) {
        e.preventDefault()
        if (editor && !getActiveSubEditor()) clearParagraphFormatting(editor)
      }

      if ((e.metaKey || e.ctrlKey) && !e.altKey && e.code === 'Digit8' && doc) {
        e.preventDefault()
        setShowMarks((v) => !v)
      }

      if ((e.metaKey || e.ctrlKey) && e.shiftKey && !e.altKey && e.code === 'KeyE' && doc) {
        e.preventDefault()
        if (!isProtected && !trackChangesForced) toggleTrackChangesByUser()
      }

      if ((e.metaKey || e.ctrlKey) && e.shiftKey && !e.altKey && e.code === 'KeyG' && doc) {
        e.preventDefault()
        openStats()
      }

      if ((e.metaKey || e.ctrlKey) && e.altKey && e.code === 'KeyA' && doc && canEdit) {
        e.preventDefault()
        setShowComments(true)
        startNewComment()
      }

      if ((e.metaKey || e.ctrlKey) && e.altKey && doc && canEdit) {
        const endnoteCode = IS_MAC ? 'KeyE' : 'KeyD'
        const note = e.code === 'KeyF' ? 'footnote' : e.code === endnoteCode ? 'endnote' : null
        if (note) {
          e.preventDefault()
          insertNote(note)
        }
      }

      if (e.altKey && e.shiftKey && !e.metaKey && !e.ctrlKey && doc && canEdit) {
        const instr = e.code === 'KeyD' ? 'DATE' : e.code === 'KeyT' ? 'TIME' : null
        if (instr) {
          e.preventDefault()
          insertField(instr)
        }
      }

      if (e.key === 'F7' && !e.shiftKey && doc) {
        e.preventDefault()
        runAiProofread()
      }
    }
    window.addEventListener('keydown', handler)
    return () => window.removeEventListener('keydown', handler)
  }, [
    save,
    openFile,
    editor,
    doc,
    updateFields,
    openStats,
    startNewComment,
    insertNote,
    insertField,
    runAiProofread,
    trackChangesForced,
    isProtected,
    toggleTrackChangesByUser,
  ])

  useEffect(() => {
    const handler = (e: Event) => {
      const detail = (e as CustomEvent<{ pos: number; latex: string; kind?: 'inline' | 'block' }>)
        .detail
      if (editor && doc && detail) setEqEditTarget({ kind: 'inline', ...detail })
    }
    window.addEventListener('ai-docs-edit-inline-math', handler)
    return () => window.removeEventListener('ai-docs-edit-inline-math', handler)
  }, [editor, doc])

  useEffect(() => {
    return window.desktop.onMenuCommand((command, payload) => {
      const align = (value: 'left' | 'center' | 'right' | 'justify') =>
        editor && setSelectionAlign(editor, value)
      switch (command) {
        case 'new':
          void newFile()
          break
        case 'open':
          void openFile()
          break
        case 'open-path':
          if (payload) void openRecent(payload)
          break
        case 'save':
          void save(false)
          break
        case 'save-as':
          void save(true)
          break
        case 'name-with-ai':
          void nameWithAi()
          break
        case 'undo':
          editor?.chain().focus().undo().run()
          break
        case 'redo':
          editor?.chain().focus().redo().run()
          break
        case 'zoom-in':
          setZoom((z) => stepDocsZoom(z, 1))
          break
        case 'zoom-out':
          setZoom((z) => stepDocsZoom(z, -1))
          break
        case 'zoom-100':
          setZoom(100)
          break
        case 'zoom-set':
          if (payload) setZoom(clampDocsZoom(Number(payload)))
          break
        case 'zoom-page-width':
          zoomFit('width')
          break
        case 'zoom-whole-page':
          zoomFit('page')
          break
        case 'zoom-multi-page':
          zoomFit('multi')
          break
        case 'toggle-ai':
          setShowAi((v) => !v)
          break
        case 'toggle-dark':
          updateDarkPage(!darkPageRef.current)
          break
        case 'insert-table':

          if (editor && doc) setShowTableModal(true)
          break
        case 'insert-image':
          if (editor && doc) void insertImageViaDialog(editor)
          break
        case 'insert-page-break':
          if (editor && doc) insertPageBreakAt(editor)
          break
        case 'insert-link':
          if (editor && doc) setShowLinkModal(true)
          break
        case 'insert-equation':
          if (editor && doc) setShowEquationModal(true)
          break

        case 'insert-comment':
          if (editor && doc) {
            setShowComments(true)
            startNewComment()
          }
          break
        case 'font-dialog':
          if (doc) setShowFontDialog(true)
          break
        case 'paragraph-dialog':
          if (doc) setShowParaDialog(true)
          break
        case 'word-count':
          if (doc) openStats()
          break
        case 'ai-proofread':
          if (doc) runAiProofread()
          break
        case 'shortcuts':
          setShowShortcuts(true)
          break
        case 'autocorrect-options':
          setShowAutoCorrect(true)
          break
        case 'preferences':
          setShowPreferences(true)
          break
        case 'table-gridlines':
          toggleTableGridlines()
          break
        case 'table-insert-cells':
        case 'table-delete-cells':
        case 'table-split-cells':
        case 'table-properties':
          if (!editor || !doc || !editableOrToast(editor)) break
          if (!ensureCaretInTable(editor.state, editor.view.dispatch)) {
            showToast(t('ribbonNotInTable'), 'error')
            break
          }
          setTableDialog(
            command === 'table-insert-cells'
              ? 'insertCells'
              : command === 'table-delete-cells'
                ? 'deleteCells'
                : command === 'table-split-cells'
                  ? 'splitCells'
                  : 'properties',
          )
          break
        default:
          if (command.startsWith('table-')) {
            if (!editor || !doc) break

            if (!command.startsWith('table-select-') && !editableOrToast(editor)) break
            if (!ensureCaretInTable(editor.state, editor.view.dispatch)) {
              showToast(t('ribbonNotInTable'), 'error')
              break
            }
            editor.view.focus()
            const cmd = TABLE_MENU_COMMANDS[command]?.(tableSectionWidthPx)
            if (command === 'table-distribute-rows') distributeRowsEvenly(editor.view)
            else if (cmd) cmd(editor.state, editor.view.dispatch)
          }
          break

        case 'bold':
          ;(getActiveSubEditor() ?? editor)?.chain().focus().toggleMark('bold').run()
          break
        case 'italic':
          ;(getActiveSubEditor() ?? editor)?.chain().focus().toggleMark('italic').run()
          break
        case 'underline':
          ;(getActiveSubEditor() ?? editor)?.chain().focus().toggleMark('underline').run()
          break
        case 'align-left':
          align('left')
          break
        case 'align-center':
          align('center')
          break
        case 'align-right':
          align('right')
          break
        case 'align-justify':
          align('justify')
          break
        case 'page-setup':
          setRibbonTabRequest({ tab: 'layout', nonce: Date.now() })
          break
        case 'find':
          if (doc) {
            setShowFind(true)
            setFindFocusInput((n) => n + 1)
          }
          break
        case 'replace':
          if (doc) {
            setShowFind(true)
            setFindFocusReplace((n) => n + 1)
          }
          break
        case 'goto':
          if (doc) {
            setShowFind(true)
            setFindFocusGoTo((n) => n + 1)
          }
          break
        case 'export-pdf':
          void exportPdf()
          break
        case 'export-html':
          void exportHtml()
          break
        case 'export-markdown':
          void exportMarkdown()
          break
        case 'export-images':
          void exportImages()
          break
        case 'print':
          if (doc) void printDoc()
          break
      }
    })
  }, [
    editor,
    doc,
    newFile,
    openFile,
    openRecent,
    save,
    nameWithAi,
    exportPdf,
    exportHtml,
    exportMarkdown,
    exportImages,
    printDoc,
    zoomFit,
    openStats,
    setShowAi,
    startNewComment,
    runAiProofread,
    toggleTableGridlines,
    tableSectionWidthPx,
    updateDarkPage,
  ])

  const jumpToAnchor = useCallback(
    (anchor: string, tocTitle = '') => {
      let target: Element | null = null
      if (anchor && doc) {
        const block = doc.parsed.blocks.find((b) => b.originalXml?.includes(`w:name="${anchor}"`))
        if (block && block.docxIndex !== null) {
          target = document.querySelector(`.ProseMirror [data-idx="${block.docxIndex}"]`)
        }
      }
      const title = tocTitle.replace(/\s+/g, '')
      if (!target && title) {
        target =
          [
            ...document.querySelectorAll(
              '.ProseMirror h1, .ProseMirror h2, .ProseMirror h3, .ProseMirror h4, .ProseMirror h5, .ProseMirror h6',
            ),
          ].find((h) => (h.textContent ?? '').replace(/\s+/g, '') === title) ?? null
      }
      target?.scrollIntoView({ behavior: 'smooth', block: 'start' })
    },
    [doc],
  )

  const openLink = useCallback(
    (href: string, tocTitle = '') => {
      if (openAuthoredCitation(href, message => showToast(message, 'error'))) return
      const target = linkTarget(href)
      if (target?.kind === 'external') window.open(target.url)
      else if (target?.kind === 'anchor' || tocTitle) {
        jumpToAnchor(target?.kind === 'anchor' ? target.name : '', tocTitle)
      }
    },
    [jumpToAnchor],
  )

  const onDocClick = useCallback(
    (e: ReactMouseEvent) => {
      const tag = (e.target as HTMLElement).closest('.doc-comment-marker') as HTMLElement | null
      if (tag?.dataset.commentId) {
        setShowComments(true)
        setCommentFocus({ id: tag.dataset.commentId, nonce: Date.now() })
        return
      }
      const commentSpan = (e.target as HTMLElement).closest('.doc-comment') as HTMLElement | null
      if (commentSpan) {
        const ids = (commentSpan.dataset.commentIds ?? '').split(' ')
        const hit = comments.find((c) => !c.done && !c.parentId && ids.includes(c.id))
        if (hit) {
          setShowComments(true)
          setCommentFocus({ id: hit.id, nonce: Date.now() })
        }
      }
      const mod = e.metaKey || e.ctrlKey

      const a = (e.target as HTMLElement).closest('a[href]') as HTMLAnchorElement | null
      if (a) {
        e.preventDefault()
        if (mod) openLink(a.getAttribute('href') ?? '')
        return
      }
      if (!mod) return
      const line = (e.target as HTMLElement).closest('.doc-toc-line') as HTMLElement | null
      if (line) jumpToAnchor(line.dataset.tocAnchor ?? '', line.dataset.tocTitle ?? '')
    },
    [comments, openLink, jumpToAnchor],
  )

  const onDocContextMenu = useCallback(
    (e: ReactMouseEvent) => {
      if (readMode || (isProtected && !commentsAllowed)) return
      const bubble = (e.target as HTMLElement).closest(
        '.comment-bubble, .comment-balloon, .doc-del-marker',
      ) as HTMLElement | null
      if (!bubble && !(e.target as HTMLElement).closest('.doc-page')) return

      const seq = ++ctxSeq.current
      window.desktop.claimContextMenu?.(seq)

      const fromKeyboard = e.clientX === 0 && e.clientY === 0
      let x = e.clientX
      let y = e.clientY
      let pos: number | null = null
      if (fromKeyboard && editor) {
        pos = editor.state.selection.head
        const c = editor.view.coordsAtPos(pos)
        x = c.left
        y = c.bottom
      }
      let imageSrc: string | null = null
      if (bubble && editor) {

        const commentId = bubble.dataset.commentId ?? null
        const at = commentId
          ? commentAnchors(editor.state.doc).find((a) => a.id === commentId)?.from
          : bubble.classList.contains('doc-del-marker')
            ? editor.view.posAtDOM(bubble, 0)
            : Number(bubble.dataset.pos)
        if (at != null && Number.isFinite(at)) {
          const size = editor.state.doc.content.size
          pos = Math.min(at, size)

          const end = Math.min(Number(bubble.dataset.end), size)
          const doc = editor.state.doc

          const sel =
            Number.isFinite(end) && end > pos
              ? TextSelection.between(doc.resolve(pos), doc.resolve(end))
              : TextSelection.near(doc.resolve(pos), 1)
          editor.view.dispatch(editor.state.tr.setSelection(sel))
        }
        setCtxMenu({ x, y, seq, pos, imageSrc, link: null, commentId, balloon: true })
        return
      }

      if (editor) {

        let protectedEl = (e.target as HTMLElement).closest(
          ".doc-protected[data-doc-protected='image'], .doc-protected.doc-img-float",
        ) as HTMLElement | null

        // press hits no glyph, fall through to the picture painted below

        if (!protectedEl && !fromKeyboard) {
          const under = findFloatImageAt(x, y)
          if (under) protectedEl = under.closest('.doc-protected') as HTMLElement | null
        }
        const img = (e.target as HTMLElement).closest('img') ?? protectedEl?.querySelector('img')
        imageSrc = img?.getAttribute('src') || null
        let selectedNode = false

        const runPic =
          !protectedEl && !fromKeyboard ? runPictureAtEvent(editor.view, e.target, x, y) : null
        if (runPic) {
          editor.view.dispatch(
            editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, runPic.pos)),
          )
          imageSrc = runPic.img.getAttribute('src') || imageSrc
          selectedNode = true
        } else if (protectedEl) {
          const dom = editor.view.nodeDOM.bind(editor.view)
          let nodePos = -1
          editor.state.doc.descendants((node, pos) => {
            if (nodePos !== -1) return false
            if (node.type.name === 'docProtected' && dom(pos) === protectedEl) nodePos = pos
            return nodePos === -1
          })
          if (nodePos !== -1) {
            const tr = editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, nodePos))
            editor.view.dispatch(tr)
            selectedNode = true
          }
        }
        if (!selectedNode && !fromKeyboard) {
          const hit = editor.view.posAtCoords({ left: x, top: y })
          if (hit) {
            pos = hit.pos
            const { from, to } = editor.state.selection
            if (hit.pos < from || hit.pos > to) {
              editor.commands.setTextSelection(hit.pos)
            }
          }
        }
      }
      const anchorEl = (e.target as HTMLElement).closest('a[href]') as HTMLAnchorElement | null
      const tocLine = (e.target as HTMLElement).closest('.doc-toc-line') as HTMLElement | null
      const link = anchorEl
        ? { href: anchorEl.getAttribute('href') ?? '' }
        : tocLine
          ? {
              href: `#${tocLine.dataset.tocAnchor ?? ''}`,
              toc: true,
              tocTitle: tocLine.dataset.tocTitle ?? '',
            }
          : null
      setCtxMenu({ x, y, seq, pos, imageSrc, link })
    },
    [readMode, isProtected, commentsAllowed, editor],
  )

  const startGapHfEdit = (el: HTMLElement) => {
    if (readMode || isProtected || hfEditorRef.current) return
    const kind = el.dataset.hfKind as 'header' | 'footer' | undefined
    if (!kind) return
    const si = Number(el.dataset.hfSection ?? 0)
    const variant = (el.dataset.hfVariant as HfView | undefined) ?? 'default'
    const pageIdx = Number(el.dataset.hfPageIdx ?? 0)
    const page = el.dataset.hfPage ?? '1'
    const resolved = hfResolveAt(si, kind, variant)
    const value = resolved.value ?? { text: '' }
    let host = el
    let saved = Array.from(el.childNodes)
    const surface = document.createElement('div')
    surface.className = 'page-hf-edit-surface'
    el.replaceChildren(surface)
    el.classList.add('page-hf-editing')
    let committed = false
    const handle = mountHfEditor(surface, {
      value,
      pageNo: page,
      pageTotal: el.dataset.hfTotal ?? '1',
      sectionPages: el.dataset.hfSectionPages,
      spellcheck: spellcheckActive,
      onCommit: (next) => {
        committed = true

        commitHfAtRef.current(si, kind, variant, next, resolved.owner)
      },
      onExit: () => {
        host.classList.remove('page-hf-editing')
        if (!committed) host.replaceChildren(...saved)
        if (hfEditorRef.current === handle) hfEditorRef.current = null
        setHfEditing(null)
      },
    })
    hfEditorRef.current = handle
    setHfEditing({ kind, section: si, variant, pageIdx, owner: resolved.owner })
    setHfSessionTransfer(null)

    const selector = `.page-gap-hf.page-hf-${kind}[data-hf-page-idx="${pageIdx}"]`
    const watch = () => {
      if (hfEditorRef.current !== handle) return
      if (!host.isConnected) {
        const next = document.querySelector<HTMLElement>(selector)
        if (!next) {
          handle.exit()
          return
        }
        saved = Array.from(next.childNodes)
        next.replaceChildren(surface)
        next.classList.add('page-hf-editing')
        host = next

        handle.editor.view.focus()
      }
      requestAnimationFrame(watch)
    }
    requestAnimationFrame(watch)
  }
  const startGapHfEditRef = useRef(startGapHfEdit)
  startGapHfEditRef.current = startGapHfEdit
  const applyStoryRevisionsRef = useRef(applyStoryRevisions)
  applyStoryRevisionsRef.current = applyStoryRevisions
  const commitHfAtRef = useRef(commitHfAt)
  commitHfAtRef.current = commitHfAt
  const firstPageNoText = formatPageNumber(
    sections[0]?.pageNumberStart ?? 1,
    sections[0]?.pageNumberFmt,
  )
  const lastPageNoText = lastPageNo?.text ?? String(pageInfo.total)
  const lastPageIdx = Math.max(0, pageInfo.total - 1)

  const openHfEditor = (kind: 'header' | 'footer', pageIdx?: number) => {
    hfEditorRef.current?.exit()
    setHfNavigationRequest(null)
    const strip =
      pageIdx === undefined
        ? null
        : document.querySelector<HTMLElement>(
            `.page-gap-hf.page-hf-${kind}[data-hf-page-idx="${pageIdx}"]`,
          )
    if (strip) {
      startGapHfEdit(strip)
      return
    }
    const edge =
      pageIdx === undefined || (kind === 'header' ? pageIdx === 0 : pageIdx === lastPageIdx)
    if (edge) setHfAreaEditRequest({ kind, nonce: ++hfAreaEditNonce.current })
    else setHfNavigationRequest({ kind, pageIdx })
  }
  const openHfEditorRef = useRef(openHfEditor)
  openHfEditorRef.current = openHfEditor
  useEffect(() => {
    if (!hfNavigationRequest) return
    const { kind, pageIdx } = hfNavigationRequest
    const strip = document.querySelector<HTMLElement>(
      `.page-gap-hf.page-hf-${kind}[data-hf-page-idx="${pageIdx}"]`,
    )
    if (!strip) return
    setHfNavigationRequest(null)
    startGapHfEdit(strip)

    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [hfNavigationRequest, layoutRev])

  const hfFloatEditRef = useRef({ open: openHfEditor, commit: commitHfPictureAt, editable: false })
  hfFloatEditRef.current = {
    open: openHfEditor,
    commit: commitHfPictureAt,
    editable: !readMode && !isProtected,
  }
  useEffect(() => {
    const root = scrollContainerRef.current
    if (!root) return
    return installHfFloatEdit({
      root,
      editing: () => hfEditingRef.current != null,
      editable: () => hfFloatEditRef.current.editable,
      open: (pageIdx) => hfFloatEditRef.current.open('header', pageIdx),
      commit: (t, edit) =>
        hfFloatEditRef.current.commit(t.section, 'header', t.variant, t.drawing, edit),
    })
  }, [])
  const toggleEvenOddHf = (on: boolean) => {
    setEvenOddHf(on)
    setEvenOddHfDirty(true)
    setStatus(on ? t('appEvenOddOn') : t('appEvenOddOff'))
  }
  const onHfAction = (action: HfAction) => {
    const cur = hfEditing
    const sub = hfEditorRef.current?.editor

    const refocus = () => {
      if (hfEditorRef.current) sub?.commands.focus()
    }
    const sectionOf = (kind: 'header' | 'footer') =>
      cur?.section ?? (kind === 'header' ? 0 : lastSectionIdx)
    const reopenAfterLayout = () => {
      const handle = hfEditorRef.current
      if (cur && handle)
        setHfOptionReopen({ kind: cur.kind, pageIdx: cur.pageIdx, layoutRev, handle })
    }
    const variant = cur?.variant ?? 'default'
    switch (action.type) {
      case 'close':
        setHfSessionTransfer(null)
        setHfAreaEditRequest(null)
        setHfNavigationRequest(null)
        hfEditorRef.current?.exit()
        break
      case 'goto':
      case 'edit':
        openHfEditor(action.kind, cur?.pageIdx)
        break
      case 'remove':
        hfEditorRef.current?.exit()
        commitHfAt(sectionOf(action.kind), action.kind, variant, { text: '' })
        break
      case 'pageNumber':
        hfEditorRef.current?.exit()
        commitHfAt(sectionOf(action.kind), action.kind, variant, hfPageNumberOnly(action.align))
        break
      case 'pageNumberHere':
        if (sub) insertHfField(sub, 'PAGE')
        break
      case 'numPages':
        if (sub) insertHfField(sub, 'NUMPAGES')
        break
      case 'pageNumberFormat':
        openPgNumModal()
        break
      case 'removePageNumbers':
        hfEditorRef.current?.exit()
        for (const kind of ['header', 'footer'] as const) {
          const v = hfValueAt(sectionOf(kind), kind, variant)
          if (hfHasPageField(v)) commitHfAt(sectionOf(kind), kind, variant, hfWithoutPageMarks(v!))
        }
        break
      case 'field':
        if (sub) insertHfInstrField(sub, action.instr, fieldValue(action.instr))
        break
      case 'picture':
        if (sub) {
          void (async () => {
            const picked = await window.desktop.pickImage()
            if (!picked || !hfEditorRef.current) return
            const dataUrl = `data:${picked.mime};base64,${picked.base64}`
            const natural = await imageSizeOf(dataUrl)
            insertHfPicture(sub, { dataUrl, widthPx: natural.width, heightPx: natural.height })
          })()
        }
        break
      case 'linkToPrevious':
        if (cur) setHfLink(cur.section, cur.kind, cur.variant, action.on)
        if (!action.on) refocus()
        break
      case 'distance':
        setHfDistance(cur?.section ?? activeSection, action.kind, action.twips)
        refocus()
        break
      case 'titlePg':
        if (toggleTitlePg(action.on)) reopenAfterLayout()
        break
      case 'evenOddHf':
        toggleEvenOddHf(action.on)
        reopenAfterLayout()
        break
    }
  }
  useEffect(() => {
    if (!hfOptionReopen || layoutRev <= hfOptionReopen.layoutRev) return
    setHfOptionReopen(null)
    const open = hfEditingRef.current
    if (!open || hfEditorRef.current !== hfOptionReopen.handle) return
    const { kind, pageIdx } = hfOptionReopen
    const edge = kind === 'header' ? pageIdx === 0 : pageIdx === lastPageIdx
    const strip = edge
      ? null
      : document.querySelector<HTMLElement>(
          `.page-gap-hf.page-hf-${kind}[data-hf-page-idx="${pageIdx}"]`,
        )
    const nextVariant = edge
      ? kind === 'header'
        ? headerAreaView
        : footerAreaView
      : (strip?.dataset.hfVariant as HfView | undefined)
    if (!nextVariant) return
    if (nextVariant !== open.variant) {
      setHfSessionTransfer(open)
      openHfEditor(kind, pageIdx)
    } else hfOptionReopen.handle.editor.commands.focus()

    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [hfOptionReopen, layoutRev])
  const hfRibbonSession = hfEditing ?? hfSessionTransfer
  const hfEditingInfo: HfEditingInfo | null = hfRibbonSession
    ? {
        kind: hfRibbonSession.kind,
        section: hfRibbonSession.section,
        sectionCount: hfSections.length,
        variant: hfRibbonSession.variant,
        linked: hfLinkedAt(hfRibbonSession.section, hfRibbonSession.kind, hfRibbonSession.variant),
        headerDistTwips:
          (hfSections[hfRibbonSession.section]?.settings ?? section)?.headerDist ?? 720,
        footerDistTwips:
          (hfSections[hfRibbonSession.section]?.settings ?? section)?.footerDist ?? 720,
        titlePg: multiHf ? !!hfSections[hfRibbonSession.section]?.titlePg : titlePg,
        evenOddHf,
      }
    : null
  const hfSectionLabel = (kind: 'header' | 'footer', si: number) =>
    hfSections.length > 1
      ? t(kind === 'header' ? 'appHfHeaderSectionTag' : 'appHfFooterSectionTag', { n: si + 1 })
      : null

  const onDocDoubleClick = useCallback((e: ReactMouseEvent) => {
    const target = e.target as HTMLElement
    if (!target.closest('.doc-page')) return
    const gap = target.closest('.page-gap-hf') as HTMLElement | null
    if (gap) startGapHfEditRef.current(gap)
  }, [])

  useEffect(() => {
    ;(window as unknown as Record<string, unknown>).__neuproseControl = (req: ControlRequest) =>
      handleDocsControl(req, editor, doc !== null && !docLoading)
  })

  useEffect(() => (editor ? installSelectionBar(editor) : undefined), [editor])

  useEffect(() => {
    ;(window as unknown as Record<string, unknown>).__aidocs = {
      editor,
      openPath: (path: string) => openRecent(path),
      save: () => save(false),
      getStatus: () => status,
      exportPdfTo: (path: string) => exportPdf(path),
      exportHtmlTo: (path: string) => exportHtml(path),
      exportMarkdownTo: (path: string) => exportMarkdown(path),
      subEditor: () => getActiveSubEditor(),
    }
  }, [editor, openRecent, save, status, exportPdf, exportHtml, exportMarkdown])

  const [liveStyles, setLiveStyles] = useState<{
    parsed: ParsedDocFull
    styles: Map<string, StyleInfo>
  } | null>(null)
  useEffect(() => {
    const parsed = doc?.parsed
    const upserts = Object.values(styleUpserts)
    if (!parsed || upserts.length === 0) {
      liveStylesRef.current = null
      setLiveStyles(null)
      return
    }
    let cancelled = false
    previewFontSettings(parsed, upserts, defaultFonts)
      .then((r) => {

        if (cancelled || fileCtxRef.current.doc?.parsed !== parsed) return
        liveStylesRef.current = { parsed, styles: r.styles }
        setLiveStyles({ parsed, styles: r.styles })
        editor.storage.listNumbering.styles = r.styles
        setDocCss(docStyleCss({ ...parsed, styles: r.styles }))
      })
      .catch(() => {})
    return () => {
      cancelled = true
    }
  }, [doc, styleUpserts, defaultFonts, editor])

  const formatState = useShallowStable(
    computeFormatState(
      editor,
      liveStyles?.parsed === doc?.parsed ? liveStyles?.styles : doc?.parsed.styles,
      doc?.parsed.docDefaults,
    ),
  )

  const ribbonStyles = useMemo(
    () =>
      doc
        ? liveStyles?.parsed === doc.parsed
          ? liveStyles.styles
          : new Map(doc.parsed.styles)
        : undefined,
    [doc, liveStyles],
  )
  const ribbonStylesRef = useRef(ribbonStyles)
  ribbonStylesRef.current = ribbonStyles

  const aiCommentsAccess = useMemo<AiCommentsAccess>(
    () => ({
      list: () => reviewCtxRef.current.comments,
      reply: (parentId, text) =>
        replyToCommentImpl(reviewCtxRef.current, parentId, text, aiRevisionAuthor()),
      resolve: (id) => {
        const ctx = reviewCtxRef.current
        if (!ctx.comments.some((c) => c.id === id)) return false
        resolveCommentImpl(ctx, id, true)
        return true
      },
      add: (range, text, meta) =>
        addCommentAtImpl(
          reviewCtxRef.current,
          range,
          text,
          meta.author ?? aiRevisionAuthor(),
          meta.initials,
        ),
      remove: (id) => {
        const ctx = reviewCtxRef.current
        if (!ctx.comments.some((c) => c.id === id)) return false
        deleteCommentImpl(ctx, id)
        return true
      },
    }),
    [],
  )

  const aiNotesMirror = useRef<Record<'footnote' | 'endnote', NoteInfo[] | null>>({
    footnote: null,
    endnote: null,
  })
  useEffect(() => {
    aiNotesMirror.current = { footnote: null, endnote: null }
  }, [footnotes, endnotes])
  const aiNotesAccess = useMemo<AiNotesAccess>(() => {
    const list = (kind: 'footnote' | 'endnote') =>
      aiNotesMirror.current[kind] ??
      (kind === 'footnote' ? reviewCtxRef.current.footnotes : reviewCtxRef.current.endnotes)
    const commit = (kind: 'footnote' | 'endnote', next: NoteInfo[]) => {
      aiNotesMirror.current[kind] = next
      ;(kind === 'footnote' ? reviewCtxRef.current.setFootnotes : reviewCtxRef.current.setEndnotes)(
        next,
      )
      reviewCtxRef.current.setNotesDirty(true)
    }
    return {
      list,
      add: (kind, text) => {
        const id = nextNoteId(list(kind))
        commit(kind, [...list(kind), { id, text }])
        return id
      },
      remove: (kind, id) => {
        const current = list(kind)
        if (!current.some((n) => n.id === id)) return false
        commit(
          kind,
          current.filter((n) => n.id !== id),
        )
        return true
      },
      replace: (kind, id, next) => {
        const current = list(kind)
        if (!current.some((n) => n.id === id)) return false
        commit(
          kind,
          current.map((n) => (n.id === id ? next : n)),
        )
        return true
      },
      protectedMarkBlock: (kind, id) => {
        const { editor, doc } = reviewCtxRef.current
        if (!editor || !doc) return null
        return protectedNoteMarkBlock(
          editor.state.doc,
          (block) =>
            typeof block.attrs.genXml === 'string'
              ? block.attrs.genXml
              : typeof block.attrs.docxIndex === 'number'
                ? (doc.parsed.blocks[block.attrs.docxIndex]?.originalXml ?? '')
                : '',
          kind,
          id,
        )
      },
    }
  }, [])

  const aiHfCtx = {
    overlay: new Map<string, HeaderFooter>(),
    valueOf(kind: 'header' | 'footer', view: HfView): HeaderFooter | null {
      const pending = this.overlay.get(`${kind}:${view}`)
      if (pending) return pending
      return hfValueAt(kind === 'header' ? 0 : lastSectionIdx, kind, view)
    },
    hfState,
    lastSectionIdx,
    commit: commitHf,
    titlePg,
    evenOddHf,
    multiHf,
    locked: isProtected || readMode,
  }
  const aiHfCtxRef = useRef(aiHfCtx)
  aiHfCtxRef.current = aiHfCtx

  const aiStyleUpsertsRef = useRef(styleUpserts)
  aiStyleUpsertsRef.current = styleUpserts

  const upsertStyleDef = useCallback((up: StyleUpsert): string | null => {
    const ctx = fileCtxRef.current
    if (!ctx.doc) return 'no document is open'
    const prev = aiStyleUpsertsRef.current[up.styleId]
    const next = {
      ...aiStyleUpsertsRef.current,
      [up.styleId]: prev
        ? {
            ...prev,
            ...up,
            pPr: up.pPr || prev.pPr ? { ...prev.pPr, ...up.pPr } : undefined,
            rPr: up.rPr || prev.rPr ? { ...prev.rPr, ...up.rPr } : undefined,
          }
        : up,
    }
    aiStyleUpsertsRef.current = next
    ctx.setStyleUpserts(next)
    return null
  }, [])
  const aiDocExtras = useMemo<AiDocExtras>(
    () => ({
      styles: {
        list: () => {
          const ctx = fileCtxRef.current
          const out = new Map<string, AiStyleInfo>()
          for (const s of ctx.doc?.parsed.styles.values() ?? []) {
            if (s.linkedCharShell) continue
            out.set(s.styleId, {
              styleId: s.styleId,
              name: s.name,
              type: s.type,
              ...(s.basedOn ? { basedOn: s.basedOn } : {}),
              ...(s.headingLevel ? { headingLevel: s.headingLevel } : {}),
            })
          }
          const upserts = aiStyleUpsertsRef.current
          const parsed = (id: string) => ctx.doc?.parsed.styles.get(id)
          for (const up of Object.values(upserts)) {
            const cur = out.get(up.styleId)
            const headingLevel = pendingHeadingLevel(up.styleId, (id) => upserts[id], parsed)
            out.set(up.styleId, {
              styleId: up.styleId,
              name: up.name ?? cur?.name ?? up.styleId,
              type: cur?.type ?? up.type ?? 'paragraph',
              ...(up.basedOn === undefined
                ? cur?.basedOn
                  ? { basedOn: cur.basedOn }
                  : {}
                : up.basedOn
                  ? { basedOn: up.basedOn }
                  : {}),
              ...(headingLevel ? { headingLevel } : {}),
              pending: true,
            })
          }
          return [...out.values()]
        },
        canUpsert: () => (fileCtxRef.current.doc ? null : 'no document is open'),
        upsert: upsertStyleDef,
      },
      watermark: {
        current: () => fileCtxRef.current.watermark,
        canSet: () => (fileCtxRef.current.doc ? null : 'no document is open'),
        set: (spec) => {
          if (!fileCtxRef.current.doc) return 'no document is open'
          applyWatermark(spec)
          return null
        },
      },
      revisionsLocked: isProtected || trackChangesForced,
      storyRevisions: {
        list: () => storyRevisionsRef.current,
        apply: (targets, mode, all) => applyStoryRevisionsRef.current(targets, mode, all),
      },
      pagination: {
        inspect: (range?: { startIndex?: number; endIndex?: number }): AiPaginationInfo => {
          layoutNow()
          const layout = pageLayoutRef.current
          const pctx = aiPageCtxRef.current
          const doc = editor?.state.doc
          const count = doc?.childCount ?? 0
          const secStates =
            !editor || pctx.isBlank || pctx.sections.length === 0 || !doc
              ? []
              : (() => {
                  const ranges = pctx.sections.map(() => ({ first: -1, last: -1 }))
                  for (let i = 0; i < doc.childCount; i++) {
                    const r = ranges[sectionIndexAtBlock(doc, pctx.sections, i)]!
                    if (r.first < 0) r.first = i
                    r.last = i
                  }
                  return pctx.sections.map((sec, i) =>
                    describeSection(sec, i, Math.max(ranges[i]!.first, 0), Math.max(ranges[i]!.last, 0)),
                  )
                })()
          const sectionsOut = secStates.map((s) => ({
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
          const fromIdx = range?.startIndex ?? 0
          const toIdx = range?.endIndex ?? Math.max(-1, count - 1)
          const blocks: AiPaginationBlockPage[] = []
          if (layout && layout.slices.length > 0 && editor && doc) {
            const nums = pageNumbers(layout.slices, layout.sections as SectionInfo[])
            let pos = 0
            for (let i = 0; i < count; i++) {
              const node = doc.child(i)
              if (i >= fromIdx && i <= toIdx) {
                const dom = editor.view.nodeDOM(pos)
                const idxAttr = dom instanceof HTMLElement ? dom.dataset.idx : undefined
                const box = layout.blocks.find(
                  (b) => (dom && b.el === dom) || (idxAttr !== undefined && String(b.docxIndex) === idxAttr),
                )
                const startSlice = box ? pageOfY(layout.slices, box.top) : 0
                const endSlice = box
                  ? pageOfY(layout.slices, Math.max(box.top, box.top + Math.max(0, box.height - 1)))
                  : startSlice
                blocks.push({
                  blockIndex: i,
                  type: node.type.name,
                  startPage: startSlice + 1,
                  endPage: endSlice + 1,
                  displayStartPage: nums[startSlice],
                  displayEndPage: nums[endSlice],
                })
              }
              pos += node.nodeSize
            }
            return {
              totalPages: layout.slices.length,
              estimated: false,
              sections: sectionsOut,
              blocks,
            }
          }
          // 回退至基于节几何与块数的估算分页
          let curPage = 1
          let usedPt = 0
          let prevSec = 0
          for (let i = 0; i < count && doc; i++) {
            const node = doc.child(i)
            const secIdx = secStates.length > 0 ? sectionIndexOfBlock(secStates, i) : 0
            const sec = sectionsOut[Math.min(secIdx, Math.max(0, sectionsOut.length - 1))]
            const usablePt = sec
              ? Math.max(144, (sec.pageHeightTwips - sec.marginsTwips.top - sec.marginsTwips.bottom) / 20)
              : 648
            if (i > 0 && (secIdx !== prevSec || node.attrs?.pageBreakBefore)) {
              curPage++
              usedPt = 0
            }
            prevSec = secIdx
            const estPt = Math.max(1, Math.ceil(Math.max(1, node.textContent.length) / 72)) * 16 + 8
            if (usedPt > 0 && usedPt + estPt > usablePt) {
              curPage++
              usedPt = 0
            }
            const startPage = curPage
            usedPt += estPt
            if (i >= fromIdx && i <= toIdx) {
              blocks.push({ blockIndex: i, type: node.type.name, startPage, endPage: curPage })
            }
          }
          return {
            totalPages: Math.max(1, curPage),
            estimated: true,
            sections: sectionsOut,
            blocks,
          }
        },
      },
    }),
    [upsertStyleDef, applyWatermark, isProtected, trackChangesForced, editor, layoutNow],
  )

  const aiHfAccess = useMemo<AiHeaderFooterAccess>(
    () => ({
      read: () => {
        const ctx = aiHfCtxRef.current
        const textOf = (kind: 'header' | 'footer', view: HfView) => {
          const value = ctx.valueOf(kind, view)
          return value ? hfEditText(value) : ''
        }
        return {
          header: textOf('header', 'default'),
          footer: textOf('footer', 'default'),
          headerFirst: ctx.titlePg ? textOf('header', 'first') : null,
          footerFirst: ctx.titlePg ? textOf('footer', 'first') : null,
          headerEven: ctx.evenOddHf ? textOf('header', 'even') : null,
          footerEven: ctx.evenOddHf ? textOf('footer', 'even') : null,
          titlePg: ctx.titlePg,
          evenOddHf: ctx.evenOddHf,
          multiSection: ctx.multiHf,
        }
      },
      // 读取全部节的完整页眉与页脚内容（不受 160 字符首页截断限制）
      readAll: (): AiHfSectionState[] => {
        const ctx = aiHfCtxRef.current
        const state = ctx.hfState
        const total = Math.max(1, state.sections.length)
        return Array.from({ length: total }, (_unused, si): AiHfSectionState => {
          const sec = state.sections[si]
          const secTitlePg = total > 1 && sec ? sec.titlePg : ctx.titlePg
          const textAt = (kind: 'header' | 'footer', view: HfView): string => {
            if (
              (kind === 'header' && si === 0) ||
              (kind === 'footer' && si === ctx.lastSectionIdx)
            ) {
              const pending = ctx.overlay.get(`${kind}:${view}`)
              if (pending) return hfEditText(pending)
            }
            const resolved = resolveHf(state, si, kind, view).value
            return resolved ? hfEditText(resolved) : ''
          }
          return {
            section: si,
            titlePg: secTitlePg,
            evenOddHf: ctx.evenOddHf,
            multiSection: ctx.multiHf,
            header: textAt('header', 'default'),
            footer: textAt('footer', 'default'),
            headerFirst: secTitlePg ? textAt('header', 'first') : null,
            footerFirst: secTitlePg ? textAt('footer', 'first') : null,
            headerEven: ctx.evenOddHf ? textAt('header', 'even') : null,
            footerEven: ctx.evenOddHf ? textAt('footer', 'even') : null,
            ...(si > 0
              ? {
                  linkedFromPrevious: {
                    headerDefault: hfLinked(state, si, 'header', 'default'),
                    footerDefault: hfLinked(state, si, 'footer', 'default'),
                    headerFirst: hfLinked(state, si, 'header', 'first'),
                    footerFirst: hfLinked(state, si, 'footer', 'first'),
                    headerEven: hfLinked(state, si, 'header', 'even'),
                    footerEven: hfLinked(state, si, 'footer', 'even'),
                  },
                }
              : {}),
          }
        })
      },
      canSet: () =>
        aiHfCtxRef.current.locked
          ? 'the document is read-only; headers/footers cannot be edited'
          : null,
      set: (kind, view, text) => {
        const ctx = aiHfCtxRef.current
        if (ctx.locked) return 'the document is read-only; headers/footers cannot be edited'
        if (view === 'first' && !ctx.titlePg) {
          setTitlePg(true)
          setTitlePgDirty(true)
          ctx.titlePg = true
        }
        if (view === 'even' && !ctx.evenOddHf) {
          setEvenOddHf(true)
          setEvenOddHfDirty(true)
          ctx.evenOddHf = true
        }
        const next = applyHfText(ctx.valueOf(kind, view), text)
        ctx.commit(kind, next, view)
        ctx.overlay.set(`${kind}:${view}`, next)
        return null
      },
    }),
    [],
  )

  const aiPageCtx = {
    sections: sections.map((s) => ({ ...s })),
    effective: sections.map((_s, i) => effectiveSectPrXml(i) ?? ''),
    locked: isProtected || readMode,
    isBlank: !doc,
  }
  const aiPageCtxRef = useRef(aiPageCtx)
  aiPageCtxRef.current = aiPageCtx
  const aiPageSetupAccess = useMemo<AiPageSetupAccess>(
    () => ({
      list: () => {
        const ctx = aiPageCtxRef.current
        if (!editor || ctx.isBlank || ctx.sections.length === 0) return []
        const pmDoc = editor.state.doc
        const ranges = ctx.sections.map(() => ({ first: -1, last: -1 }))
        for (let i = 0; i < pmDoc.childCount; i++) {
          const r = ranges[sectionIndexAtBlock(pmDoc, ctx.sections, i)]!
          if (r.first < 0) r.first = i
          r.last = i
        }
        return ctx.sections.map((sec, i) =>
          describeSection(sec, i, Math.max(ranges[i]!.first, 0), Math.max(ranges[i]!.last, 0)),
        )
      },
      current: (index) => aiPageCtxRef.current.sections[index],
      canSet: (index) => {
        const ctx = aiPageCtxRef.current
        if (ctx.locked) return 'the document is read-only; the page setup cannot be changed'
        const sec = ctx.sections[index]
        if (!sec || !editor) return `section ${index} does not exist`
        if (sec.pendingBreak && !hasPendingSectBreak(editor, ctx.sections, index)) {
          return `section ${index} was removed from the document`
        }
        return null
      },
      set: (index, resolved) => {
        const ctx = aiPageCtxRef.current
        if (ctx.locked) return 'the document is read-only; the page setup cannot be changed'
        const sec = ctx.sections[index]
        if (!sec || !editor) return `section ${index} does not exist`
        const nextXml = applyResolvedPageSetup(ctx.effective[index] ?? sec.sectPrXml, resolved)
        const next: SectionInfo = {
          ...sec,
          settings: resolved.settings,
          titlePg: resolved.titlePg ?? sec.titlePg,
          ...(resolved.pgNum
            ? { pageNumberStart: resolved.pgNum.start, pageNumberFmt: resolved.pgNum.fmt }
            : {}),
        }
        if (sec.pendingBreak) {
          if (!patchPendingSectPr(editor, ctx.sections, index, nextXml))
            return `section ${index} was removed from the document`
          next.sectPrXml = nextXml
        }
        ctx.sections[index] = next
        ctx.effective[index] = nextXml
        setSections((prev) => prev.map((s, i) => (i === index ? next : s)))
        if (sec.pendingBreak) return null
        if (ctx.sections.length <= 1 || index === ctx.sections.length - 1) {
          setSection(resolved.settings)
          setSectionDirty(true)
          if (resolved.titlePg !== undefined) {
            setTitlePg(resolved.titlePg)
            setTitlePgDirty(true)
          }
          if (resolved.pgNum) setPgNumEdit(resolved.pgNum)
        } else {
          setSectionsDirty((d) => (d.includes(index) ? d : [...d, index]))
          if (resolved.pgNum) setPgNumDirtySections((d) => (d.includes(index) ? d : [...d, index]))
        }
        return null
      },
      canInsertBreak: () => {
        const ctx = aiPageCtxRef.current
        if (ctx.locked) return 'the document is read-only; a section break cannot be inserted'
        if (!editor || ctx.isBlank) return 'no document is open'
        return null
      },
      insertBreak: (type, afterBlockIndex) => {
        const ctx = aiPageCtxRef.current
        if (ctx.locked) return 'the document is read-only; a section break cannot be inserted'
        if (!editor || ctx.isBlank) return 'no document is open'
        const pmDoc = editor.state.doc
        const ownerIdx = sectionIndexAtBlock(pmDoc, ctx.sections, Math.max(afterBlockIndex, 0))
        const owner = ctx.sections[ownerIdx]
        const copyXml = ctx.effective[ownerIdx]
        insertSectionBreakRef.current(
          type,
          afterBlockIndex,
          copyXml ? { sectPr: copyXml, sections: ctx.sections } : undefined,
        )
        if (!owner || !copyXml) return null

        let lastDocx: number | null = null
        for (let i = Math.min(afterBlockIndex, pmDoc.childCount - 1); i >= 0; i--) {
          const di = pmDoc.child(i).attrs?.docxIndex as number | null | undefined
          if (di !== null && di !== undefined) {
            lastDocx = di
            break
          }
        }
        const created: SectionInfo = {
          ...owner,
          pendingBreak: true,
          sectPrXml: copyXml,
          lastBlockIndex: lastDocx ?? owner.firstBlockIndex - 1,
        }

        const remainderXml = applySectionStartType(copyXml, type)
        const ownerNext: SectionInfo = {
          ...owner,
          firstBlockIndex: created.lastBlockIndex + 1,
          startType: type,
          ...(owner.pendingBreak ? { sectPrXml: remainderXml } : {}),
        }
        ctx.sections.splice(ownerIdx, 0, created)
        ctx.sections[ownerIdx + 1] = ownerNext
        ctx.effective.splice(ownerIdx, 0, copyXml)
        ctx.effective[ownerIdx + 1] = remainderXml
        setSections((prev) => {
          const next = [...prev]
          next.splice(ownerIdx, 0, created)
          if (next[ownerIdx + 1]) {
            next[ownerIdx + 1] = {
              ...next[ownerIdx + 1]!,
              firstBlockIndex: ownerNext.firstBlockIndex,
              startType: type,
            }
          }
          return next
        })
        const shift = (d: number[]) => d.map((i) => (i >= ownerIdx ? i + 1 : i))
        setSectionsDirty(shift)
        setPgNumDirtySections(shift)
        return null
      },
    }),
    [editor],
  )

  const [chatSelection, setChatSelection] = useState<{ text: string; focusToken: string; preview: React.ReactNode } | null>(null)
  useEffect(() => {
    if (!chatSelection || !editor) return
    const clear = () => setChatSelection(null)
    const timer = window.setTimeout(clear, 15 * 60_000)
    const invalidate = ({ transaction }: { transaction: import('@tiptap/pm/state').Transaction }) => {
      if (transaction.docChanged && !isMetadataOnlySave(transaction, fileCtxRef.current)) clear()
    }
    editor.on('transaction', invalidate)
    return () => { window.clearTimeout(timer); editor.off('transaction', invalidate) }
  }, [chatSelection, editor])
  const agentFocusCaptureRef = useRef<((selectionOnly?: boolean) => string) | undefined>(undefined)
  const agentAccessRef = useRef({
    ready: false,
    readMode,
    isProtected,
    commentsAllowed,
    trackChanges,
    trackChangesForced,
    comments: aiCommentsAccess,
    headerFooter: aiHfAccess,
    pageSetup: aiPageSetupAccess,
    extras: aiDocExtras,
    notes: aiNotesAccess,
  })
  agentAccessRef.current = {
    ready: !!doc && !!editor && !docLoading && !tornDown && !isPhasedContentPending(),
    readMode,
    isProtected,
    commentsAllowed,
    trackChanges,
    trackChangesForced,
    comments: aiCommentsAccess,
    headerFooter: aiHfAccess,
    pageSetup: aiPageSetupAccess,
    extras: aiDocExtras,
    notes: aiNotesAccess,
  }
  useEffect(() => {
    if (!editor || !agentAccessRef.current.ready || !window.agentWorkspace) return
    const authority = createDocsAgentAuthority({
      getContext: () => fileCtxRef.current,
      generation: currentDocGeneration,
      saveIntentRevision: () => agentSaveIntentRevisionRef.current,
      ready: () => agentAccessRef.current.ready && !isPhasedContentPending(),
      canWrite: (tool) => {
        const access = agentAccessRef.current
        if (!access.ready || access.readMode) return false
        if (['add_comment', 'reply_comment', 'resolve_comment', 'delete_comment'].includes(tool))
          return !access.isProtected || access.commentsAllowed
        return editor.isEditable && !access.isProtected
      },
      comments: () => agentAccessRef.current.comments,
      headerFooter: () => agentAccessRef.current.headerFooter,
      pageSetup: () => agentAccessRef.current.pageSetup,
      formatSections,
      extras: () => agentAccessRef.current.extras,
      notes: () => agentAccessRef.current.notes,
      track: () =>
        agentAccessRef.current.trackChanges || agentAccessRef.current.trackChangesForced
          ? { author: aiRevisionAuthor() }
          : undefined,
      commitSync: (action) => {
        let result: ReturnType<typeof action>
        flushSync(() => {
          result = action()
        })
        return result!
      },
    })
    agentFocusCaptureRef.current = authority.captureFocus
    const off = registerAgentWorkspaceAuthority(
      window.agentWorkspace,
      authority.handler,
      () => authority.dispose(),
    )
    return () => {
      setChatSelection(null)
      agentFocusCaptureRef.current = undefined
      off()
      authority.dispose()
    }
  }, [editor, !!doc, docLoading, tornDown, aiPanelKey])

  const ribbonActions = useStableCallbacks({
    allocateNumId: (kind: 'bullet' | 'ordered') => allocateListNumId(kind),
    createListDef: (levels: CustomNumberingLevel[]) => {
      setListRecentsEpoch((n) => n + 1)
      return createCustomListDef(levels)
    },
    onListDialog: (kind: ListDialogKind) => setListDialog(kind),
    onParagraphDialog: () => setShowParaDialog(true),
    onPasteDefaults: () => setShowAutoCorrect(true),
    onTableDialog: (kind: TableDialogKind) => {
      if (
        editor &&
        editableOrToast(editor) &&
        ensureCaretInTable(editor.state, editor.view.dispatch)
      )
        setTableDialog(kind)
    },
    onToggleTableGridlines: toggleTableGridlines,
    onOpen: () => void openFile(),
    onSave: () => void save(false),
    onSaveAs: () => void save(true),
    onConvert: (format: ConvertFormat) => {
      if (format === 'pdf') void exportPdf()
      else if (format === 'html') void exportHtml()
      else if (format === 'md') void exportMarkdown()
      else exportImages()
    },
    onNameWithAi: () => void nameWithAi(),
    onToggleAi: () => setShowAi((v) => !v),
    onSection: (next: SectionSettings) => {

      setSections((prev) =>
        prev.map((s, i) => (i === activeSection ? { ...s, settings: next } : s)),
      )
      if (sections.length <= 1 || activeSection === sections.length - 1) {
        setSection(next)
        setSectionDirty(true)
      } else {
        setSectionsDirty((d) => (d.includes(activeSection) ? d : [...d, activeSection]))
        setStatus(t('appSectionSettingsApplied', { n: activeSection + 1 }))
      }
    },
    onPageBorderAll: (props: SectionSettings['pageBorderProps'] | null) => {
      const bordered = ({ pageBorderProps: _drop, ...s }: SectionSettings): SectionSettings =>
        props ? { ...s, pageBorder: true, pageBorderProps: props } : { ...s, pageBorder: false }
      setSections((prev) => prev.map((s) => ({ ...s, settings: bordered(s.settings) })))
      if (section) {
        setSection(bordered(section))
        setSectionDirty(true)
      }
      const earlier = sections.slice(0, -1).map((_, i) => i)
      if (earlier.length > 0) setSectionsDirty((d) => [...new Set([...d, ...earlier])])
    },
    onPaperSizeAll: (
      portraitW: number,
      portraitH: number,
      orientation: SectionSettings['orientation'],
    ) => {
      const sized = (s: SectionSettings): SectionSettings =>
        orientation === 'landscape'
          ? { ...s, orientation, pageWidth: portraitH, pageHeight: portraitW }
          : { ...s, orientation, pageWidth: portraitW, pageHeight: portraitH }
      setSections((prev) => prev.map((s) => ({ ...s, settings: sized(s.settings) })))
      if (section) {
        setSection(sized(section))
        setSectionDirty(true)
      }
      const earlier = sections.slice(0, -1).map((_, i) => i)
      if (earlier.length > 0) setSectionsDirty((d) => [...new Set([...d, ...earlier])])
    },
    onMirrorMargins: (on: boolean) => {
      if (on === mirrorMargins) return
      setMirrorMargins(on)
      setMirrorMarginsDirty(true)
    },
    onInsertSectionBreak: (type: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage') =>
      insertSectionBreak(type),
    onPageColor: (next: string | null) => {
      setPageColor(next)
      setPageColorDirty(true)
    },
    onWatermark: (next: Watermark | null) => {
      applyWatermark(next)
      const text = typeof next === 'string' ? next : next && 'text' in next ? next.text : null
      setStatus(
        next
          ? t('appWatermarkSet', { text: text ?? t('ribbonWatermarkPicture') })
          : t('appWatermarkRemoved'),
      )
    },
    onThemeFonts: (fonts: ThemeFonts) => {
      setThemeFonts(fonts)
      setThemeFontsDirty(true)
      setStatus(t('appThemeFontsChanged'))
    },
    onThemeColors: (colors: ThemeColors) => {
      setThemeColors(colors)
      setThemeColorsDirty(true)
      setStatus(t('appThemeColorsApplied', { name: colors.name ?? '' }))
    },
    onInkTool: setInkTool,
    onInkPresets: setInkPresets,
    onInkActivate: setInkActiveId,
    onInkClearAll: clearInks,
    onInsertNote: insertNote,
    onAddSource: (source: SourceInfo) => {
      setSources((prev) => [...prev, source])
      setSourcesDirty(true)
      setStatus(t('appSourceAdded', { title: source.title }))
    },
    headingPages,
    onZoom: setZoom,
    onZoomFit: zoomFit,
    onZoomDialog: () => setShowZoomDialog(true),
    onDarkPage: updateDarkPage,
    onAiPreset: (text: string) => {

      setShowAi(true)
      setAiPreset({ text, nonce: Date.now(), autoRun: true })
    },
    onHeader: (next: HeaderFooter) => commitHfAt(0, 'header', headerAreaView, next),
    onPageNumFormat: openPgNumModal,
    onInsertField: insertField,
    onPickMergeDataSource: () => void pickMergeDataSource(),
    onMergeMailings: mergeMailings,
    onFooter: (next: HeaderFooter) => commitHfAt(lastSectionIdx, 'footer', footerAreaView, next),
    onHfAction: (action: HfAction) => onHfAction(action),
    onHfEdit: (kind: 'header' | 'footer') => openHfEditor(kind),
    onShowMarks: setShowMarks,
    onShowRuler: setShowRuler,
    onShowNav: setShowNav,
    onShowComments: () => toggleShowComments(),
    onToggleComments: () => toggleShowComments(),
    onNewComment: startNewComment,
    onDeleteComment: () => deleteCommentAtCaretImpl(reviewCtxRef.current),
    onDeleteAllComments: (resolvedOnly: boolean) =>
      deleteAllCommentsImpl(reviewCtxRef.current, resolvedOnly),
    onGotoComment: (dir: 1 | -1) => gotoCommentImpl(reviewCtxRef.current, dir),
    onTrackChanges: setTrackChangesByUser,
    onSpellcheck: (on: boolean) => {
      if (largeDocSpellOff) setLargeDocSpellOff(false)
      setSpellcheck(on)
    },
    onRevisionDisplay: (mode: RevisionDisplayMode) => setRevisionDisplay(mode),
    onAcceptRevision: (scope: RevisionScope) => handleRevision('accept', scope),
    onRejectRevision: (scope: RevisionScope) => handleRevision('reject', scope),
    onRevisionFilter: setRevisionFilter,
    onToggleReviewPane: () => setShowReviewPane((v) => !v),
    onGotoRevision: (dir: 1 | -1) => {
      if (!editor) return
      const body = filterRevisions(collectRevisions(editor.state.doc), revisionFilterRef.current)
      const stories = filterRevisions(storyRevisionsRef.current, revisionFilterRef.current)
      const ranges: RevisionRange[] = [...body, ...stories]
      if (ranges.length === 0) return

      const at = ranges.findIndex((r) => r.story && r.story.id === lastStoryRef.current)
      setActiveStoryId(null)
      let target: RevisionRange | undefined
      if (at >= 0) target = ranges[(at + dir + ranges.length) % ranges.length]
      else {
        const anchor = editor.state.selection.from
        target =
          dir === 1
            ? (body.find((r) => r.from > anchor) ?? stories[0] ?? body[0])
            : ([...body].reverse().find((r) => r.from < anchor) ?? ranges[ranges.length - 1])
      }
      if (target) showRevision(target)
    },
    onProtectDoc: () => setShowProtectDialog(true),
    onCompare: () => void compareWithFile(),
    onViewMode: setViewMode,
    onReadMode: setReadMode,
    onShowGrid: setShowGrid,
    onSplitView: setSplitView,
    onPagePreview: () => setShowPagePreview(true),
  })

  const closeCommentsPanel = useCallback(() => {
    setCommentPanelOpen(false)
    setCommentFocus(null)
    cancelNewComment()
    if (commentsMode === 'list') setShowComments(false)
  }, [cancelNewComment, commentsMode])
  const toggleShowComments = useCallback(() => {
    if (showComments) {
      setCommentPanelOpen(false)
      setCommentFocus(null)
      setCommentPopup(null)
      cancelNewComment()
    }
    setShowComments(!showComments)
  }, [showComments, cancelNewComment])

  useEffect(() => {
    if (!commentPopup) return
    const onDown = (e: PointerEvent) => {
      const el = e.target as Element | null
      if (!el?.closest('.comment-bubble.comment-popup, .comment-balloon')) setCommentPopup(null)
    }
    const onKey = (e: globalThis.KeyboardEvent) => {
      if (e.key === 'Escape') setCommentPopup(null)
    }
    document.addEventListener('pointerdown', onDown, true)
    document.addEventListener('keydown', onKey, true)
    return () => {
      document.removeEventListener('pointerdown', onDown, true)
      document.removeEventListener('keydown', onKey, true)
    }
  }, [commentPopup])
  useEffect(() => {
    setCommentPopup(null)
  }, [commentsUi.cards, commentsUi.panel])

  useEffect(() => {
    if (!editor || !doc) return
    const pm = editor.view.dom
    const wrap = pm?.closest('.page-wrap') as HTMLElement | null
    if (!pm || !wrap) return
    syncMarginAnnotations(
      wrap,
      pm,
      comments,
      zoom / 100,
      doc.parsed.blocks,
      editor.view,
      marginHandlersRef.current,
    )

    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [commentFocus?.id, commentPopup, revisionRanges.length])

  const marginHandlersRef = useRef<MarginHandlers>({})
  marginHandlersRef.current = {
    onChangeBar: (pos) => {
      setRevisionDisplay('all')
      if (!editor) return

      const { doc, tr } = editor.state
      const $pos = doc.resolve(Math.min(pos, doc.content.size))
      editor.view.dispatch(tr.setSelection(TextSelection.near($pos, 1)).setMeta(TRACK_IGNORE, true))
    },
    onCommentBalloon: (id) => {
      if (iconClickTarget(commentsUi) === 'focus') setCommentFocus({ id, nonce: Date.now() })
      else setCommentPopup(id)
    },
    onCommentSelect: (id) => setCommentFocus({ id, nonce: Date.now() }),
    onCommentReply: (id, text) => replyToComment(id, text),
    onCommentResolve: resolveComment,
    onCommentEdit: editComment,
    onCommentDelete: deleteComment,
  }

  const hasDoc = !!doc

  const revisionsAtCtx = (all: RevisionRange[], pos: number, balloon: boolean) => {
    const hits = revisionsInSelection(all, pos, pos)
    if (!balloon) return hits
    const own = hits.filter((r) => r.from <= pos && pos < r.to)
    return own.length ? own : hits
  }
  const ctxCommentId = useMemo(() => {
    if (!ctxMenu || !editor) return null
    const ids = ctxMenu.commentId
      ? [ctxMenu.commentId]
      : commentIdsAt(editor.state, ctxMenu.pos ?? editor.state.selection.from)
    const open = ids
      .map((id) => comments.find((c) => c.id === id))
      .filter((c): c is CommentInfo => !!c && !c.done)
    const root = open.find((c) => !c.parentId) ?? open[0]
    return root ? (root.parentId ?? root.id) : null
  }, [ctxMenu, editor, comments])

  const liveRevisions = useMemo(
    () => (ctxMenu && editor ? collectRevisions(editor.state.doc) : []),
    [ctxMenu, editor],
  )

  const [histState, setHistState] = useState({ canUndo: false, canRedo: false })
  useEffect(() => {
    if (!editor) return
    const refresh = ({ transaction }: { transaction?: { docChanged: boolean } } = {}) => {
      setHistState({ canUndo: editor.can().undo(), canRedo: editor.can().redo() })
      if (transaction?.docChanged) setDocVersion((v) => v + 1)
    }
    refresh()
    editor.on('transaction', refresh)
    return () => {
      editor.off('transaction', refresh)
    }
  }, [editor])
  const quickActions = useMemo(
    () => (
      <>
        <button
          className="qa-btn"
          data-tip={t('appSaveShortcutTip')}
          aria-label={t('appSaveShortcutTip')}
          disabled={!hasDoc || !hasUnsavedChanges}
          onClick={() => void save(false)}
        >
          <IconSave size={16} />
        </button>
        <button
          className="qa-btn"
          data-tip={t('appUndo')}
          aria-label={t('appUndo')}
          disabled={!hasDoc || !histState.canUndo}
          onClick={() => editor?.chain().focus().undo().run()}
        >
          <IconUndo size={16} />
        </button>
        <button
          className="qa-btn"
          data-tip={t('appRedo')}
          aria-label={t('appRedo')}
          disabled={!hasDoc || !histState.canRedo}
          onClick={() => editor?.chain().focus().redo().run()}
        >
          <IconRedo size={16} />
        </button>
        <label className={`autosave-toggle ${autoSave ? 'on' : ''}`} data-tip={t('appAutoSaveTip')}>
          <span className="autosave-knob" />
          <span className="autosave-text">{t('appAutoSave')}</span>
          <input
            type="checkbox"
            checked={autoSave}
            onChange={(e) => setAutoSave(e.target.checked)}
          />
        </label>
        <span className="qa-sep" aria-hidden="true" />
      </>
    ),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [hasDoc, hasUnsavedChanges, autoSave, editor, save, lang, histState],
  )

  const [paneW, setPaneW] = useState(0)
  useEffect(() => {
    const el = scrollContainerRef.current
    if (!doc || !el) return
    const ro = new ResizeObserver(() => setPaneW(el.clientWidth))
    ro.observe(el)
    setPaneW(el.clientWidth)
    return () => ro.disconnect()
  }, [doc])
  const mpPaperW = canvasBox ? paperWidthPx(sections, canvasSection) : 0
  const mpSlotW = mpPaperW + markupExtra

  const mpUniform = !sections.some((s) => pageLeftPx(s.settings, mpPaperW) > 0.5)
  const mpCols =
    doc && viewMode === 'print' && !readMode && mpUniform && multipageMode
      ? multipageColumns(paneW, mpSlotW, zoom)
      : 1
  const mpWanted = mpCols >= 2
  const [mpFrames, setMpFrames] = useState<PageFrame[]>([])
  const canvasPageH = canvasBox?.height ?? 0
  useEffect(() => {
    if (!mpWanted) {
      setMpFrames((prev) => (prev.length ? [] : prev))
      return
    }
    const wrap = editor?.view.dom.closest<HTMLElement>('.page-wrap')
    if (!wrap) return
    const frames = pageFramesFromGaps(wrap, zoom / 100, undefined, pageLayoutRef.current?.cuts)

    const last = frames[frames.length - 1]
    if (last && last.bottom - last.top < canvasPageH) last.bottom = last.top + canvasPageH
    setMpFrames(frames)
  }, [doc, editor, mpWanted, zoom, layoutRev, canvasPageH])
  const multipage = mpWanted && mpFrames.length >= 2
  const mpLayout = useMemo(
    () =>
      multipage
        ?

          layoutMultipage(
            mpFrames.map((f) => Math.max(canvasPageH, f.bottom - f.top)),
            mpCols,
            mpSlotW,
          )
        : null,
    [multipage, mpFrames, mpCols, mpSlotW, canvasPageH],
  )
  const [mpActive, setMpActive] = useState(0)
  const mpActiveIdx = Math.max(0, Math.min(mpActive, mpFrames.length - 1))
  multipageActiveRef.current = multipage ? mpActiveIdx : null
  mpFramesRef.current = mpFrames

  const [mpSnap, setMpSnap] = useState<CanvasSnapshot | null>(null)
  useEffect(() => {
    if (!multipage) {
      setMpSnap(null)
      return
    }
    const wrap = editor?.view.dom.closest<HTMLElement>('.page-wrap')
    if (!wrap) return
    const raf = requestAnimationFrame(() => setMpSnap(snapshotCanvas(wrap, zoom / 100)))
    return () => cancelAnimationFrame(raf)
  }, [multipage, editor, zoom, layoutRev, mpFrames, mpActiveIdx])

  const mpFollowCaret = useCallback(() => {
    if (!editor || multipageActiveRef.current == null) return
    const frames = mpFramesRef.current
    const wrap = editor.view.dom.closest<HTMLElement>('.page-wrap')
    if (!wrap || frames.length === 0) return
    let y: number
    try {
      y = editor.view.coordsAtPos(editor.state.selection.head).top
    } catch {
      return
    }
    const canvasY = (y - wrap.getBoundingClientRect().top) / (zoomLiveRef.current / 100)
    let idx = 0
    for (let i = 1; i < frames.length; i++) if (frames[i].top <= canvasY + 0.5) idx = i
    setMpActive(idx)
  }, [editor])
  useEffect(() => {
    if (!editor || !multipage) return
    const onTr = ({ transaction }: { transaction: Transaction }) => {

      if (!transaction.docChanged && transaction.selectionSet) mpFollowCaret()
    }
    editor.on('transaction', onTr)
    return () => {
      editor.off('transaction', onTr)
    }
  }, [editor, multipage, mpFollowCaret])
  useEffect(() => {
    if (multipage) mpFollowCaret()
  }, [multipage, mpFrames, mpFollowCaret])

  const mpPickRef = useRef<{ x: number; y: number } | null>(null)
  const onMpPick = useCallback((index: number, x: number, y: number) => {
    mpPickRef.current = { x, y }
    setMpActive(index)
  }, [])
  useLayoutEffect(() => {
    const pick = mpPickRef.current
    if (!pick || !editor) return
    mpPickRef.current = null
    const view = editor.view
    const wrap = view.dom.closest<HTMLElement>('.page-wrap')
    const frames = mpFramesRef.current
    const frame = frames[mpActiveIdx]
    if (!wrap || !frame) return
    const z = zoomLiveRef.current / 100
    const wrapTop = wrap.getBoundingClientRect().top
    const pageOf = (pos: number): number => {
      const y = (view.coordsAtPos(pos).top - wrapTop) / z
      let idx = 0
      for (let i = 1; i < frames.length; i++) if (frames[i].top <= y + 0.5) idx = i
      return idx
    }
    let pos = view.posAtCoords({ left: pick.x, top: pick.y })?.pos ?? null
    if (pos != null && pageOf(pos) !== mpActiveIdx) pos = null
    if (pos == null) {

      const canvasY = (pick.y - wrapTop) / z
      let best: { el: HTMLElement; d: number; r: DOMRect } | null = null
      for (const el of Array.from(view.dom.children) as HTMLElement[]) {
        if (el.classList.contains('ProseMirror-widget')) continue
        const r = el.getBoundingClientRect()
        const top = (r.top - wrapTop) / z
        const bottom = (r.bottom - wrapTop) / z
        if (bottom <= frame.top || top >= frame.bottom) continue
        const d = canvasY < top ? top - canvasY : canvasY > bottom ? canvasY - bottom : 0
        if (!best || d < best.d) best = { el, d, r }
      }
      if (best) {
        const x = Math.min(Math.max(pick.x, best.r.left + 1), best.r.right - 1)
        const y = Math.min(Math.max(pick.y, best.r.top + 1), best.r.bottom - 1)
        pos = view.posAtCoords({ left: x, top: y })?.pos ?? null
      }
    }
    if (pos != null) {
      const sel = TextSelection.near(view.state.doc.resolve(pos), 1)
      view.dispatch(view.state.tr.setSelection(sel))
    }
    view.focus()
  }, [mpActiveIdx, editor])

  const mpActiveSlotTop = useCallback((): number | null => {
    const scroller = scrollContainerRef.current
    const grid = scroller?.querySelector<HTMLElement>('.doc-zoom')
    const slot = mpLayout?.slots[mpActiveIdx]
    if (!scroller || !grid || !slot) return null
    const gridTop =
      grid.getBoundingClientRect().top - scroller.getBoundingClientRect().top + scroller.scrollTop
    return gridTop + slot.top * (zoom / 100)
  }, [mpLayout, mpActiveIdx, zoom])

  const mpSeenActiveRef = useRef<number | null>(null)
  useLayoutEffect(() => {
    const scroller = scrollContainerRef.current
    const seen = mpSeenActiveRef.current
    mpSeenActiveRef.current = multipage ? mpActiveIdx : null
    if (!multipage || !scroller || !mpLayout || seen === mpActiveIdx) return
    const top = mpActiveSlotTop()
    if (top == null) return
    const slot = mpLayout.slots[mpActiveIdx]
    const bottom = top + slot.height * (zoom / 100)
    const viewTop = scroller.scrollTop
    const viewBottom = viewTop + scroller.clientHeight
    if (bottom > viewTop && top < viewBottom) return
    scroller.scrollTop = Math.max(0, top - 26)
    scrollPosRef.current = { left: scroller.scrollLeft, top: scroller.scrollTop }
  }, [multipage, mpActiveIdx, mpLayout, mpActiveSlotTop, zoom])

  const multipagePrevRef = useRef({ on: false, cols: 1 })
  useLayoutEffect(() => {
    const prevZoom = prevZoomRef.current
    prevZoomRef.current = zoom
    const anchor = zoomAnchorRef.current
    zoomAnchorRef.current = null
    const container = scrollContainerRef.current
    const page = container?.querySelector<HTMLElement>('.doc-zoom')
    if (!container || !page) return

    const prevMp = multipagePrevRef.current
    const colsNow = multipage ? mpCols : 1
    multipagePrevRef.current = { on: multipage, cols: colsNow }
    if (multipage !== prevMp.on || colsNow !== prevMp.cols) {
      let top = mpActiveSlotTop()
      if (top == null && editor) {

        try {
          const c = editor.view.coordsAtPos(editor.state.selection.head)
          top = c.top - container.getBoundingClientRect().top + container.scrollTop - 120
        } catch {
          top = null
        }
      }
      if (top != null) {
        container.scrollTop = Math.max(0, top - 26)
        scrollPosRef.current = { left: container.scrollLeft, top: container.scrollTop }
      }
      return
    }
    if (prevZoom === zoom) return

    const ratio = zoom / prevZoom
    const vx = anchor ? anchor.vx : container.clientWidth / 2
    const vy = anchor ? anchor.vy : container.clientHeight / 2
    const cs = getComputedStyle(container)
    const padLeft = parseFloat(cs.paddingLeft) || 0
    const innerWidth = container.clientWidth - padLeft - (parseFloat(cs.paddingRight) || 0)
    const containerRect = container.getBoundingClientRect()
    const pageRect = page.getBoundingClientRect()
    const pageLeft = pageRect.left - containerRect.left + container.scrollLeft
    const pageTop = pageRect.top - containerRect.top + container.scrollTop
    const prevPageLeft = padLeft + Math.max(0, (innerWidth - pageRect.width / ratio) / 2)
    const prev = scrollPosRef.current

    const docX = Math.max(0, prev.left + vx - prevPageLeft)
    const docY = Math.max(0, prev.top + vy - pageTop)
    container.scrollLeft = pageLeft + docX * ratio - vx
    container.scrollTop = pageTop + docY * ratio - vy
    scrollPosRef.current = { left: container.scrollLeft, top: container.scrollTop }
  }, [zoom, multipage, mpCols, mpActiveSlotTop, editor])

  useEffect(() => {
    if (!editor) return
    editor.view.dispatch(
      editor.state.tr
        .setMeta(formattingMarksPluginKey, { on: showMarks, breaks: sectionBreakMap(sections) })
        .setMeta('addToHistory', false),
    )
  }, [editor, showMarks, sections, lang])

  if (!editor) return null

  const paperW = canvasBox ? paperWidthPx(sections, canvasSection) : 0
  const pageLeftOf = (set: SectionSettings) => pageLeftPx(set, paperW)
  const mixedPaper =
    viewMode === 'print' && !readMode && sections.some((s) => pageLeftOf(s.settings) > 0.5)

  const lastSection = sections[sections.length - 1]?.settings ?? section
  const lastBox = lastSection ? sectionPageBox(lastSection) : null

  const firstPageMargins = canvasSection
    ? pageMargins(canvasSection, sections[0]?.pageNumberStart ?? 1, mirrorMargins)
    : null
  const lastPageMargins = lastSection
    ? pageMargins(lastSection, lastPageNo?.num ?? 1, mirrorMargins)
    : null
  const edgeFooterStyle =
    lastBox &&
    canvasBox &&
    lastPageMargins &&
    (paperW - lastBox.width > 0.5 ||
      Math.abs(lastBox.contentWidth - canvasBox.contentWidth) > 0.5 ||
      mirrorMargins)
      ? {
          width: `${lastBox.contentWidth}px`,
          left: `${pageLeftOf(lastSection!) + twipsToPx(lastPageMargins.left)}px`,
          transform: 'none',
          bottom: `${lastBox.footerDist}px`,
        }
      : undefined

  const edgeHeaderStyle =
    canvasBox &&
    canvasSection &&
    firstPageMargins &&
    (paperW - canvasBox.width > 0.5 || mirrorMargins)
      ? {
          width: `${canvasBox.contentWidth}px`,
          left: `${pageLeftOf(canvasSection) + twipsToPx(firstPageMargins.left)}px`,
          transform: 'none',
        }
      : undefined
  const rulerBase = sections[activeSection]?.settings ?? section
  const rulerSwap = mirrorMargins && caretPageNo % 2 === 0
  const rulerSection =
    rulerBase && rulerSwap
      ? { ...rulerBase, marginLeft: rulerBase.marginRight, marginRight: rulerBase.marginLeft }
      : rulerBase
  const docZoomStyle = {
    zoom: zoom / 100,
    '--page-w': canvasBox ? `${paperW}px` : undefined,
    '--page-h': canvasBox ? `${canvasBox.height}px` : undefined,
    '--section-content-w': canvasBox ? `${canvasBox.contentWidth}px` : undefined,
    '--page-pad': canvasSection
      ? `${canvasTop}px ${twipsToPx(canvasSection.marginRight)}px ${canvasBottom}px ${twipsToPx(canvasSection.marginLeft)}px`
      : undefined,
    '--page-mt': canvasSection ? `${canvasTop}px` : undefined,
    '--page-mb': canvasSection ? `${canvasBottom}px` : undefined,
    '--page-ml': canvasSection ? `${twipsToPx(canvasSection.marginLeft)}px` : undefined,
    '--page-mr': canvasSection ? `${twipsToPx(canvasSection.marginRight)}px` : undefined,
    '--header-dist': canvasBox ? `${canvasBox.headerDist}px` : undefined,
    '--footer-dist': canvasBox ? `${canvasBox.footerDist}px` : undefined,
    '--page-bg': pageColor ? `#${pageColor}` : undefined,
    '--page-cols': colFlow && viewMode === 'print' ? colFlow.cols : undefined,

    '--last-page-w': mixedPaper && lastBox ? `${lastBox.width}px` : undefined,
    '--last-page-x': mixedPaper && lastSection ? `${pageLeftOf(lastSection)}px` : undefined,
  } as CSSProperties

  const workspaceClass = [
    'workspace',
    darkPage && !pageColor ? 'page-dark' : '',
    darkPage && !themeDark ? 'workspace-dark' : '',
  ]
    .filter(Boolean)
    .join(' ')

  const docZoomClass = [
    'doc-zoom',
    multipage ? 'multipage' : '',
    showMarks ? 'show-marks' : '',
    `view-${viewMode}`,
    showGrid ? 'show-grid' : '',
    tableGridlines ? 'show-table-gridlines' : '',
  ].join(' ')

  return (
    <div
      className={`app ${readMode ? 'read-mode' : ''}${commentsUi.panel ? ' comments-pane-open' : ''}${revisionDisplay !== 'all' ? ` rev-display-${revisionDisplay}` : ''}${balloonsActive && balloonMode === 'revisions' ? ' rev-balloon' : ''}${revisionFilter.insDel ? '' : ' rev-hide-insdel'}${revisionFilter.format ? '' : ' rev-hide-format'}${tcOptions.balloonLines ? '' : ' markup-no-lines'}`}
      data-balloons={balloonsActive ? balloonMode : undefined}
      data-comment-cards={commentsUi.cards ? '' : undefined}
      data-comment-focus={commentFocus?.id}
      data-comment-popup={commentPopup ?? undefined}
    >
      <ToastHost />
      {docCss && <style data-doc-css="">{docCss}</style>}
      {revisionAuthorStyle && <style data-rev-authors="">{revisionAuthorStyle}</style>}
      {tcOptionsStyle && <style data-rev-options="">{tcOptionsStyle}</style>}
      {liveLineFactor != null && (
        <style data-doc-css="">{`.doc-page { --doc-line-factor:${liveLineFactor} }`}</style>
      )}
      {doc && (gridPitchPt ?? mixedGridPitchPt) != null && (

        <style>{`.doc-page { --doc-grid-pitch:${gridPitchPt ?? mixedGridPitchPt}pt }`}</style>
      )}
      {doc && charSpacePt != null && (

        <style>{`.doc-page { --doc-char-space:${Math.round(charSpacePt * 10000) / 10000}pt${
          balancedGrid
            ? `; --doc-char-space-sb:${Math.round(singleByteCharSpacePt(charSpacePt, true) * 10000) / 10000}pt`
            : ''
        } }`}</style>
      )}
      {doc && balancedGrid && (

        <style>{`.doc-page .doc-east-asian-font:not(.doc-east-asian-halfwidth, [style*='letter-spacing'] .doc-east-asian-font, .page-gap-hf *) { letter-spacing: var(--doc-char-space, normal) }`}</style>
      )}
      {doc && section && (

        <style>{`.doc-page { --doc-margin-left:${twipsToPx(section.marginLeft)}px; --doc-margin-right:${twipsToPx(section.marginRight)}px; --doc-margin-top:${twipsToPx((canvasSection ?? section).marginTop)}px }`}</style>
      )}
      {/* Theme CSS comes from live state, so a Design ▸ Themes/Fonts/Colors pick shows
          on the page immediately instead of only in the saved file */}
      {doc && (
        <style data-doc-css="">
          {docThemeCss(themeFonts, themeColors, !!docBodyFont(doc.parsed))}
        </style>
      )}
      {colFlow && viewMode === 'print' && (

        <style>{`.editor-scroll .doc-page { column-count: ${colFlow.cols}; column-gap: ${colFlow.gapPx}px; column-fill: balance; }
.editor-scroll .doc-page.measuring-columns { column-count: auto; width: ${colFlow.colWidthPx + twipsToPx(canvasSection?.marginLeft ?? section?.marginLeft ?? 0) + twipsToPx(canvasSection?.marginRight ?? section?.marginRight ?? 0)}px; }`}</style>
      )}
      <Ribbon
        wordTemplateSlotRef={setWordTemplateSlot}
        actionsRef={ribbonActionsRef}
        quickActions={quickActions}
        mergeSource={mergeSource}
        editor={editor}
        formatState={formatState}
        hasDoc={!!doc}
        onFind={() => {
          setShowFind(true)
          setFindFocusInput((n) => n + 1)
        }}
        onReplace={() => {
          setShowFind(true)
          setFindFocusReplace((n) => n + 1)
        }}
        blocks={doc?.parsed.blocks ?? EMPTY_BLOCKS}
        styles={ribbonStyles}
        docDefaults={doc?.parsed.docDefaults}
        documentListPresets={documentLists}
        recentListPresets={recentLists}
        showAi={showAi}
        section={sections[activeSection]?.settings ?? section}
        tableGridlines={tableGridlines}
        activeSection={sections.length > 1 ? activeSection : null}
        mirrorMargins={mirrorMargins}
        pageColor={pageColor}
        watermark={watermark}
        watermarkStyle={watermarkStyle}
        watermarkPicture={watermarkPicture}
        watermarkDocImage={
          watermarkDirty
            ? null
            : (doc?.parsed.headerImages?.find((img) => img.wordArt || img.watermark) ?? null)
        }
        themeFonts={themeFonts}
        themeColors={themeColors}
        inkTool={inkTool}
        inkPresets={inkPresets}
        inkActiveId={inkActiveId}
        inkCount={inkAnnotations.length}
        sources={sources}
        zoteroNoteFields={
          footnotes.some((note) => note.zoteroField) || endnotes.some((note) => note.zoteroField)
        }
        zoom={Math.round(zoom)}
        darkPage={darkPage}
        tabRequest={ribbonTabRequest}
        header={shownHeader}
        footer={shownFooter}
        hfEditing={hfEditingInfo}
        showMarks={showMarks}
        showRuler={showRuler}
        showNav={showNav}
        showStylesPane={showStylesPane}
        onShowStylesPane={setShowStylesPane}
        commentCount={comments.length}
        showComments={showComments}
        commentsMode={commentsMode}
        onCommentsMode={setCommentsMode}
        openCommentCount={comments.filter((c) => !c.parentId && c.done !== true).length}
        resolvedCommentCount={comments.filter((c) => !c.parentId && c.done === true).length}
        commentAtCaret={commentThreadAtCaretImpl(reviewCtxRef.current) !== null}
        canComment={!editor.state.selection.empty || wordRangeAtCaret(editor) !== null}
        trackChanges={trackChanges}
        spellcheck={spellcheckActive}
        revisionDisplay={revisionDisplay}
        balloonMode={balloonMode}
        onBalloonMode={setBalloonMode}
        onTrackChangesOptions={() => setShowTcOptions(true)}
        revisionCount={revisionCount}
        revisionFilter={revisionFilter}
        revisionAuthors={reviewAuthors}
        showReviewPane={showReviewPane}
        isProtected={isProtected}
        commentsAllowed={commentsAllowed}
        trackChangesForced={trackChangesForced}
        protectActive={
          isProtected || trackChangesForced || (doc?.encrypted ?? false) || !!writeProtection?.hash
        }
        filePath={doc?.filePath ?? null}
        viewMode={viewMode}
        readMode={readMode}
        showGrid={showGrid}
        splitView={splitView}
        {...ribbonActions}
      />

      <WordFormatGallery key={aiPanelKey} editable={agentAccessRef.current.ready && !isPhasedContentPending() && editor.isEditable && !isBlankDocument(editor)}
        requestedDraft={draftReview?.panelKey === aiPanelKey ? draftReview.template : undefined}
        tracked={trackChanges || trackChangesForced || isProtected} slot={wordTemplateSlot}
        revealProgress={() => setShowAi(true)}
        onApplyTemplate={(template, chatPrompt) => {
          const generation = currentDocGeneration()
          const canWrite = () => {
            const access = agentAccessRef.current
            return generation === currentDocGeneration() && access.ready && !isPhasedContentPending() &&
              !saveInFlightRef.current && !access.readMode && !access.isProtected && !access.trackChanges &&
              !access.trackChangesForced && !editor.isDestroyed && editor.isEditable && !AI_REVIEW_KEY.getState(editor.state)?.runActive
          }
          const parsed = fileCtxRef.current.doc?.parsed
          if (!parsed || !canWrite()) throw new Error('请等当前任务结束，并在可编辑且未开启修订的文档中套用模板。')
          return applyGalleryTemplate(editor, template, chatPrompt,
            resolveCtxOf({ ...parsed, styles: editor.storage.listNumbering?.styles ?? parsed.styles }), formatSections, canWrite)
        }}
        controls={wordWorkflow?.key === aiPanelKey ? wordWorkflow.controls : undefined} onBusy={setWordWorkflowBusy} />

      <div className="app-main">
        {doc && (
          <div className={`ai-dock${showAi ? '' : ' collapsed ai-dock-off'}`}>
            {/* always mounted: collapse must not drop state or in-flight runs */}
            <AiPanel
              key={aiPanelKey}
              onBackgroundWorkflow={receiveWordWorkflow}
              backgroundWorkflowActive={wordWorkflowBusy}
              renderWordTemplateResult={value => <WordTemplateChatResult value={value}
                onReview={template => setDraftReview({ panelKey: aiPanelKey, template })} />}
              undoDocumentRun={runId => {
                try {
                  undoFormatTask(editor, runId)
                  return true
                } catch (error) {
                  showToast(error instanceof Error ? error.message : String(error), 'error')
                  return false
                }
              }}
              selection={chatSelection}
              onDismissSelection={() => setChatSelection(null)}
              editor={editor}
              blocks={doc.parsed.blocks}
              settings={settings}
              docEmpty={isBlankDocument(editor)}
              numIdFallback={
                doc.isBlank ? { bullet: BLANK_BULLET_NUM_ID, ordered: BLANK_ORDERED_NUM_ID } : null
              }
              preset={aiPreset}
              open={showAi}
              hideRail={true}
              onExpand={() => setShowAi(true)}
              onCollapse={() => setShowAi(false)}
              filePath={doc?.filePath ?? null}
              commentsAccess={aiCommentsAccess}
              hfAccess={aiHfAccess}
              pageSetupAccess={aiPageSetupAccess}
              docExtras={aiDocExtras}
              notesAccess={aiNotesAccess}
              trackChanges={trackChanges}
              trackChangesLocked={isProtected || trackChangesForced}
              onTrackChangesToggle={() => setTrackChanges((v) => !v)}
              revisionCount={revisionCount}
              onRevisions={(action) => {
                if (!isProtected && !trackChangesForced) handleRevision(action, 'all')
              }}
              reviewEntries={allReviewEntries}
              activeReviewIndex={activeAllReviewIndex}
              onRevisionSelect={showRevision}
              onRevisionRange={(action, rev) => {
                if (!isProtected && !trackChangesForced) handleRevisionRange(action, rev)
              }}
            />
          </div>
        )}
        <div className="app-content">
          <div className={workspaceClass}>
            {doc && showFind && (
              <FindPanel
                editor={editor}
                onClose={() => {
                  setShowFind(false)

                  setFindFocusReplace(0)
                  setFindFocusGoTo(0)
                }}
                focusFindNonce={findFocusInput}
                focusReplaceNonce={findFocusReplace}
                focusGoToNonce={findFocusGoTo}
                layout={() => pageLayoutRef.current}
              />
            )}
            {doc && showNav && (
              <NavPane
                comments={comments}
                onDraftChapter={aiSidebarEnabled ? notes => {
                  const { from, to } = wordSelectionBounds(editor)
                  const text = projectedSelectionText(editor, from, to, doc.parsed.blocks)
                  const focusToken = text.trim() && agentFocusCaptureRef.current?.(true)
                  if (!focusToken) return
                  setChatSelection({ text, focusToken, preview: wordSelectionPreview(editor, from, to, text, doc.parsed.blocks) })
                  setShowAi(true)
                  setAiPreset({ text: [t('appChapterDraftPrompt'), notes].filter(Boolean).join('\n'), nonce: Date.now() })
                } : undefined}
                onChapterChange={(pos, node, text, done) => writeChapterCard(
                  { ...reviewCtxRef.current, comments: commentsLiveRef.current }, pos, node, text, done,
                )}
                editor={editor}
                doc={editor.state.doc}
                zoom={zoom / 100}
                pageInfo={pageInfo}
                onClose={closeNav}
                cuts={cutsNow}
              />
            )}
            {doc && <PasteOptionsChip editor={editor} />}
            <div className="editor-area">
              <main
                className={`editor-scroll${imageDragOver ? ' image-drop-target' : ''}${doc ? '' : ' start-screen-host'}`}
                ref={scrollContainerRef}
                onScroll={(e) => {
                  scrollPosRef.current = {
                    left: e.currentTarget.scrollLeft,
                    top: e.currentTarget.scrollTop,
                  }
                }}
                onDragOver={(e) => {
                  if (!editor?.isEditable || !isImageFileDrag(e.dataTransfer)) return
                  e.preventDefault()
                  if (!imageDragOver) setImageDragOver(true)
                }}
                onDragLeave={(e) => {
                  const next = e.relatedTarget as Node | null
                  if (!next || !e.currentTarget.contains(next)) setImageDragOver(false)
                }}
                onDrop={(e) => {
                  setImageDragOver(false)
                  const files = imageFilesFromDataTransfer(e.dataTransfer)
                  if (files.length === 0) return

                  const handledByEditor = e.isDefaultPrevented()
                  e.preventDefault()
                  if (handledByEditor || !editor) return
                  if (editor.view.dom.contains(e.target as Node)) {
                    insertImageFilesAtCoords(editor, files, { left: e.clientX, top: e.clientY })
                  }
                }}
              >
                {doc ? (
                  <div
                    className={docZoomClass}
                    onMouseDownCapture={preserveAuthoredCitationSelection}
                    onClick={onDocClick}
                    onContextMenu={onDocContextMenu}
                    onDoubleClick={onDocDoubleClick}
                    style={
                      multipage && mpLayout
                        ? { ...docZoomStyle, width: mpLayout.width, height: mpLayout.height }
                        : docZoomStyle
                    }
                  >
                    <div
                      className="doc-live"
                      style={
                        multipage && mpLayout
                          ? {
                              left: mpLayout.slots[mpActiveIdx].left,
                              top: mpLayout.slots[mpActiveIdx].top,
                              width: mpLayout.slots[mpActiveIdx].width,
                              height: mpLayout.slots[mpActiveIdx].height,
                            }
                          : undefined
                      }
                    >
                      {showRuler && rulerSection && !multipage && (
                        <Ruler
                          section={rulerSection}
                          editor={editor}
                          onTabStopsChange={(stops) => {
                            if (!editor) return
                            setParaAttrs(editor, { tabStops: stops ? JSON.stringify(stops) : null })
                          }}
                          onIndentsChange={(attrs) => {
                            if (editor) setParaAttrs(editor, { ...attrs })
                          }}
                          onMarginsChange={({ left, right }) => {
                            const sec = sections[activeSection]?.settings ?? section
                            ribbonActions.onSection({
                              ...sec,
                              marginLeft: rulerSwap ? right : left,
                              marginRight: rulerSwap ? left : right,
                            })
                          }}
                        />
                      )}
                      <div
                        className={`${mixedPaper ? 'page-wrap paper-mixed' : 'page-wrap'}${hfEditing ? ' hf-editing' : ''}`}
                        style={
                          multipage
                            ? {
                                marginTop: -mpFrames[mpActiveIdx].top,
                                clipPath: `inset(${mpFrames[mpActiveIdx].top}px 0 calc(100% - ${mpFrames[mpActiveIdx].bottom}px) 0)`,
                              }
                            : undefined
                        }
                      >
                        {/* Boolean(): a trailing 0 (empty non-floating image list) must not render as a literal "0" text node */}
                        {Boolean(
                          multiHf ||
                          headerAreaView !== 'default' ||
                          (hfEditing?.kind === 'header' && hfEditing.pageIdx === 0) ||
                          hfAreaEditRequest?.kind === 'header' ||
                          hfHasVisibleContent(shownHeader, hfImagesOf('header')),
                        ) && (
                          <HeaderFooterArea
                            kind="header"
                            value={shownHeader ?? { text: '' }}
                            images={hfImagesOf('header')}
                            readOnly={isProtected || readMode}
                            onCommit={(next) => {
                              const target = edgeHfTarget('header', headerAreaView)
                              commitHfAt(0, 'header', target.variant, next, target.owner)
                            }}
                            pageNo={firstPageNoText}
                            pageTotal={pageInfo.total}
                            sectionPages={edgeSectionPages?.first}
                            sectionLabel={hfSectionLabel('header', 0)}
                            editRequest={
                              hfAreaEditRequest?.kind === 'header' ? hfAreaEditRequest.nonce : null
                            }
                            onEditingChange={(editing, handle) => {
                              hfEditorRef.current = editing ? handle : null
                              if (editing) setHfSessionTransfer(null)
                              if (!editing) setHfAreaEditRequest(null)
                              setHfEditing(
                                editing
                                  ? {
                                      kind: 'header',
                                      section: 0,
                                      variant: headerAreaView,
                                      pageIdx: 0,
                                      owner: hfResolveAt(0, 'header', headerAreaView).owner,
                                    }
                                  : null,
                              )
                            }}
                            style={edgeHeaderStyle}
                            boxGeom={
                              canvasSection && canvasBox
                                ? {
                                    ...hfStripGeom(canvasSection, legacyBands),
                                    stripLeft: edgeHeaderStyle
                                      ? twipsToPx(firstPageMargins!.left)
                                      : (paperW - canvasBox.contentWidth) / 2,
                                  }
                                : undefined
                            }
                          />
                        )}
                        <EditorContent editor={editor} />
                        {/* footnotes already shown per page in page gaps aren't repeated at the end (last page's footnotes still live here) */}
                        <PageFootnotes
                          notes={footnotes}
                          skipIds={gapNoteIds}
                          numberOf={(n, i) => noteNo('footnote', n.id, i)}
                          onEdit={(id) => editNote('footnote', id)}
                          onDelete={(id) => deleteNote('footnote', id)}
                        />
                        <PageEndnotes
                          notes={endnotes}
                          top={endnotesAreaTop}
                          numberOf={(n, i) => noteNo('endnote', n.id, i)}
                          onEdit={(id) => editNote('endnote', id)}
                          onDelete={(id) => deleteNote('endnote', id)}
                        />
                        {Boolean(
                          multiHf ||
                          footerAreaView !== 'default' ||
                          (hfEditing?.kind === 'footer' && hfEditing.pageIdx === lastPageIdx) ||
                          hfAreaEditRequest?.kind === 'footer' ||
                          hfHasVisibleContent(shownFooter, hfImagesOf('footer')),
                        ) && (
                          <HeaderFooterArea
                            kind="footer"
                            value={shownFooter ?? { text: '' }}
                            images={hfImagesOf('footer')}
                            readOnly={isProtected || readMode}
                            onCommit={(next) => {
                              const target = edgeHfTarget('footer', footerAreaView)
                              commitHfAt(
                                lastSectionIdx,
                                'footer',
                                target.variant,
                                next,
                                target.owner,
                              )
                            }}
                            pageNo={lastPageNoText}
                            pageTotal={pageInfo.total}
                            sectionPages={edgeSectionPages?.last}
                            linked={hfLinkedAt(lastSectionIdx, 'footer', footerAreaView)}
                            sectionLabel={hfSectionLabel('footer', lastSectionIdx)}
                            editRequest={
                              hfAreaEditRequest?.kind === 'footer' ? hfAreaEditRequest.nonce : null
                            }
                            onEditingChange={(editing, handle) => {
                              hfEditorRef.current = editing ? handle : null
                              if (editing) setHfSessionTransfer(null)
                              if (!editing) setHfAreaEditRequest(null)
                              setHfEditing(
                                editing
                                  ? {
                                      kind: 'footer',
                                      section: lastSectionIdx,
                                      variant: footerAreaView,
                                      pageIdx: lastPageIdx,
                                      owner: hfResolveAt(lastSectionIdx, 'footer', footerAreaView)
                                        .owner,
                                    }
                                  : null,
                              )
                            }}
                            style={edgeFooterStyle}
                            boxGeom={
                              lastSection && lastBox
                                ? {
                                    ...hfStripGeom(lastSection, legacyBands),
                                    stripLeft: edgeFooterStyle
                                      ? twipsToPx(lastPageMargins!.left)
                                      : (paperW - lastBox.contentWidth) / 2,
                                  }
                                : undefined
                            }
                          />
                        )}
                        {(inkAnnotations.length > 0 || inkTool !== 'select') && !readMode && (
                          <InkOverlay
                            tool={isProtected ? 'select' : inkTool}
                            color={inkActive.color}
                            width={inkActive.width}
                            zoom={zoom}
                            annotations={inkAnnotations}
                            onAdd={addInk}
                            onRemove={removeInks}
                          />
                        )}
                      </div>
                    </div>
                    {/* after the live editor in DOM order: first-match lookups of
                        .ProseMirror / .doc-page / .page-wrap must find the editor */}
                    {multipage && mpLayout && (
                      <MultipageGrid
                        frames={mpFrames}
                        layout={mpLayout}
                        active={mpActiveIdx}
                        snap={mpSnap}
                        scroller={scrollContainerRef.current}
                        onPick={onMpPick}
                      />
                    )}
                  </div>
                ) : (
                  <div className="start-screen start-booting">
                    {docLoading || docPwdPrompt?.busy
                      ? t('appStartOpening')
                      : status || (bootHandledRef.current ? t('appReady') : t('appStartOpening'))}
                  </div>
                )}
              </main>
              {doc && splitView && (
                <div className="split-pane">
                  <div className="split-pane-bar">
                    <span>{t('appSplitPaneLabel')}</span>
                    <button
                      className="split-pane-close"
                      data-tip={t('appRemoveSplit')}
                      aria-label={t('appRemoveSplit')}
                      onClick={() => setSplitView(false)}
                    >
                      ×
                    </button>
                  </div>
                  <div className="split-pane-scroll">
                    <div className={docZoomClass.replace(' multipage', '')} style={docZoomStyle}>
                      <div className="page-wrap">
                        <div
                          className="doc-page ProseMirror split-doc"
                          dangerouslySetInnerHTML={{ __html: splitHtml }}
                        />
                      </div>
                    </div>
                  </div>
                </div>
              )}
            </div>
            {readMode && (
              <button className="read-exit" onClick={() => setReadMode(false)}>
                {t('appExitReadMode')}
              </button>
            )}
            {doc && commentsUi.panel && (
              <CommentsPanel
                comments={comments}
                docNode={editor.state.doc}
                composing={commentComposing}
                onSubmitNew={submitNewComment}
                onReply={replyToComment}
                onEdit={editComment}
                onResolve={resolveComment}
                onCancelNew={cancelNewComment}
                onDelete={deleteComment}
                onClose={closeCommentsPanel}
                focus={commentFocus}
              />
            )}
            {doc && showStylesPane && (
              <StylesPane
                editor={editor}
                styles={ribbonStyles}
                docDefaults={doc.parsed.docDefaults}
                fs={formatState}
                canEdit={formatState.editable}
                pending={styleUpserts}
                onUpsert={upsertStyleDef}
                onNotice={setStatus}
                onClose={() => setShowStylesPane(false)}
              />
            )}
            {doc && compareResult && (
              <ComparePanel
                otherName={compareResult.otherName}
                entries={compareResult.entries}
                onClose={() => setCompareResult(null)}
              />
            )}
            {doc && showReviewPane && (
              <ReviewingPane
                entries={reviewEntries}
                hiddenCount={allRevisions.length - shownRevisions.length}
                authors={reviewAuthors.map((name) => ({
                  name,
                  inkIndex: authorInkIndex(reviewAuthors, name),
                }))}
                openComments={comments.filter((c) => !c.parentId && !c.done).length}
                activeIndex={activeReviewIndex}
                canEdit={!isProtected && !trackChangesForced}
                onSelect={showRevision}
                onAccept={(rev) => handleRevisionRange('accept', rev)}
                onReject={(rev) => handleRevisionRange('reject', rev)}
                onClose={() => setShowReviewPane(false)}
              />
            )}
          </div>

          <footer className="status-bar">
            <div className="status-left">
              {doc && (
                <>
                  <button
                    className="status-item status-btn status-page"
                    data-tip={t('appGoToTitle')}
                    onClick={() => {
                      setShowFind(true)
                      setFindFocusGoTo((n) => n + 1)
                    }}
                  >
                    {t('appPageOf', { current: pageInfo.current, total: pageInfo.total })}
                  </button>
                  <button
                    className="status-item status-btn status-wordcount"
                    data-tip={t('appWordCountTitle')}
                    onClick={openStats}
                  >
                    {selectionWordCount > 0
                      ? t('appWordCountSelection', {
                          selected: selectionWordCount,
                          total: wordCount,
                        })
                      : t('appWordCountN', { n: wordCount })}
                  </button>
                  <button
                    className={`status-item status-btn status-track${trackChanges ? ' on' : ''}`}
                    data-tip={t('ribbonTrackChangesTip')}
                    aria-pressed={trackChanges}
                    disabled={isProtected || trackChangesForced}
                    onClick={toggleTrackChangesByUser}
                  >
                    {t(trackChanges ? 'appTrackChangesOn' : 'appTrackChangesOff')}
                  </button>
                </>
              )}
              {!doc && t('appReady')}
              <span
                className={
                  typeof statusNotice === 'string' ? 'status-msg' : 'status-msg is-revision-accepted'
                }
                role="status"
              >
                {status && <> — {status}</>}
              </span>
            </div>
            <div className="status-right">
              {doc && (
                <div className="status-views" role="group">
                  <button
                    className={`status-view-btn${viewMode === 'print' && !readMode ? ' on' : ''}`}
                    data-tip={t('ribbonPrintLayout')}
                    aria-label={t('ribbonPrintLayout')}
                    onClick={() => {
                      setViewMode('print')
                      setReadMode(false)
                    }}
                  >
                    <IconPrintLayout size={20} />
                  </button>
                  <button
                    className={`status-view-btn${viewMode === 'web' ? ' on' : ''}`}
                    data-tip={t('ribbonWebLayout')}
                    aria-label={t('ribbonWebLayout')}
                    onClick={() => setViewMode('web')}
                  >
                    <IconWebLayout size={20} />
                  </button>
                  <button
                    className={`status-view-btn${viewMode === 'outline' ? ' on' : ''}`}
                    data-tip={t('ribbonOutlineView')}
                    aria-label={t('ribbonOutlineView')}
                    onClick={() => setViewMode('outline')}
                  >
                    <IconOutlineView size={20} />
                  </button>
                  <button
                    className={`status-view-btn${readMode ? ' on' : ''}`}
                    data-tip={t('ribbonReadMode')}
                    aria-label={t('ribbonReadMode')}
                    onClick={() => setReadMode((v) => !v)}
                  >
                    <IconReadMode size={20} />
                  </button>
                </div>
              )}
              <button
                className="zoom-btn"
                aria-label={t('ribbonZoomOut')}
                onClick={() => setZoom((z) => stepDocsZoom(z, -1))}
              >
                −
              </button>
              <input
                className="zoom-slider"
                type="range"
                aria-label={t('ribbonZoomDialog')}
                min={DOCS_ZOOM_MIN}
                max={DOCS_ZOOM_MAX}
                step={10}
                value={Math.round(zoom)}
                onChange={(e) => setZoom(Number(e.target.value))}
              />
              <button
                className="zoom-btn"
                aria-label={t('ribbonZoomIn')}
                onClick={() => setZoom((z) => stepDocsZoom(z, 1))}
              >
                +
              </button>
              <button
                className="zoom-value"
                data-tip={t('ribbonZoomDialog')}
                disabled={!doc}
                onClick={() => setShowZoomDialog(true)}
              >
                {Math.round(zoom)}%
              </button>
            </div>
          </footer>
        </div>
      </div>

      {showShortcuts && <ShortcutsDialog onClose={() => setShowShortcuts(false)} />}
      {showLinkModal && <LinkInsertModal editor={editor} onClose={() => setShowLinkModal(false)} />}
      {fieldEdit && (
        <FieldDialog
          instr={fieldEdit.instr}
          onClose={() => setFieldEdit(null)}
          onSubmit={(instr) => setFieldInstr(editor, fieldEdit, instr, fieldValue(instr))}
        />
      )}
      {showTableModal && (
        <TableInsertModal
          editor={editor}
          onClose={() => setShowTableModal(false)}
          onInserted={() => setRibbonTabRequest({ tab: 'tableDesign', nonce: Date.now() })}
        />
      )}
      {showZoomDialog && (
        <ZoomDialog
          zoom={zoom}
          fitValue={fitZoomFor}
          onApply={(target) => (typeof target === 'number' ? setZoom(target) : zoomFit(target))}
          onClose={() => setShowZoomDialog(false)}
        />
      )}
      {showTcOptions && (
        <TrackChangesOptionsDialog
          options={tcOptions}
          onApply={setTcOptions}
          onClose={() => setShowTcOptions(false)}
        />
      )}
      {showEquationModal && editor && (
        <EquationModal editor={editor} onClose={() => setShowEquationModal(false)} />
      )}
      {eqEditTarget && editor && (
        <EquationModal
          editor={editor}
          editTarget={eqEditTarget}
          onClose={() => setEqEditTarget(null)}
        />
      )}

      {doc && ctxMenu && (
        <EditorContextMenu
          key={ctxMenu.seq}
          editor={editor}
          menu={ctxMenu}
          onInsertIntoChat={aiSidebarEnabled ? () => {
            if (editor.state.selection.empty || !agentAccessRef.current.ready) return
            const { from, to } = wordSelectionBounds(editor)
            const text = projectedSelectionText(editor, from, to, doc.parsed.blocks)
            if (!text.trim()) return
            const focusToken = agentFocusCaptureRef.current?.()
            if (!focusToken) return
            setChatSelection({ text, focusToken, preview: wordSelectionPreview(editor, from, to, text, doc.parsed.blocks) })
            setShowAi(true)
            requestAnimationFrame(() => document.querySelector<HTMLTextAreaElement>('.ai-dock .ai-v3-textarea')?.focus())
          } : undefined}
          onClose={() => setCtxMenu(null)}
          onFontDialog={() => setShowFontDialog(true)}
          onParagraphDialog={() => setShowParaDialog(true)}
          onLink={() => setShowLinkModal(true)}
          onNewComment={startNewComment}
          onRedact={startRedaction}
          onUnredact={clearRedaction}
          onViewImage={setViewImage}
          onSaveImageAs={saveImageAs}
          onAiPreset={(text) => {
            setShowAi(true)
            setAiPreset({ text, nonce: Date.now(), autoRun: true })
          }}
          onRestartNumbering={restartNumbering}
          onContinueNumbering={continueNumbering}
          onSetNumberingValue={() => setListDialog('value')}
          onAdjustListIndents={() => setListDialog('indents')}
          onChangeListLevel={changeListLevel}
          onUpdateFields={updateFields}
          onEditField={setFieldEdit}
          onOpenLink={(href) => openLink(href, ctxMenu.link?.tocTitle)}
          onRespell={() => requestAnimationFrame(() => setRespellNonce((n) => n + 1))}
          onTableDialog={ribbonActions.onTableDialog}
          sectionContentWidthPx={tableSectionWidthPx}
          revisions={
            isProtected || trackChangesForced
              ? null
              : {
                  at: revisionsAtCtx(
                    liveRevisions,
                    ctxMenu.pos ?? editor.state.selection.from,
                    !!ctxMenu.balloon,
                  ),
                  any: liveRevisions.length > 0,
                  onRange: handleRevisionRange,
                  onAll: (action) => handleRevision(action, 'all'),
                }
          }
          comment={{
            id: ctxCommentId,
            onReply: (id) => {
              setShowComments(true)
              setCommentFocus({ id, nonce: Date.now(), reply: true })
            },
            onDelete: deleteComment,
            onResolve: (id) => resolveComment(id, true),
          }}
          trackChanges={
            isProtected || trackChangesForced
              ? null
              : { on: trackChanges, onToggle: toggleTrackChangesByUser }
          }
        />
      )}
      {viewImage && (
        <ImageViewer
          src={viewImage}
          lang={lang}
          labels={{
            zoomIn: t('ribbonZoomIn'),
            zoomOut: t('ribbonZoomOut'),
            actualSize: t('appImgActualSize'),
            fitToWindow: t('appImgFitWindow'),
            save: t('appSaveImageAs'),
            close: t('appCloseEsc'),
          }}
          onClose={() => setViewImage(null)}
          onSave={() => saveImageAs(viewImage)}
        />
      )}
      {doc && showFontDialog && (
        <FontDialog editor={editor} onClose={() => setShowFontDialog(false)} />
      )}
      {doc && showParaDialog && (
        <ParagraphDialog
          editor={editor}
          styles={ribbonStyles}
          pageWidth={section?.pageWidth}
          onClose={() => setShowParaDialog(false)}
        />
      )}
      {doc && redactTarget && (
        <RedactDialog
          seed={redactTarget.seed}
          onCancel={() => setRedactTarget(null)}
          onSubmit={(label) => {

            if (editor)
              editor
                .chain()
                .setTextSelection({ from: redactTarget.from, to: redactTarget.to })
                .setRedaction(label)
                .run()
            setRedactTarget(null)
          }}
        />
      )}
      {doc && tableDialog === 'properties' && (
        <TablePropertiesDialog
          editor={editor}
          sectionContentWidthPx={tableSectionWidthPx}
          onClose={() => setTableDialog(null)}
        />
      )}
      {doc && tableDialog === 'splitCells' && (
        <SplitCellsDialog editor={editor} onClose={() => setTableDialog(null)} />
      )}
      {doc && tableDialog === 'insertCells' && (
        <InsertCellsDialog
          editor={editor}
          sectionContentWidthPx={tableSectionWidthPx}
          onClose={() => setTableDialog(null)}
        />
      )}
      {doc && tableDialog === 'deleteCells' && (
        <DeleteCellsDialog editor={editor} onClose={() => setTableDialog(null)} />
      )}
      {doc && tableDialog === 'cellMargins' && (
        <CellMarginsDialog
          editor={editor}
          sectionContentWidthPx={tableSectionWidthPx}
          onClose={() => setTableDialog(null)}
        />
      )}
      {doc && listDialog === 'bullet' && (
        <DefineBulletDialog
          ilvl={listTarget?.ilvl ?? 0}
          onApply={(levels, picture) => {
            if (picture) {
              const id = addPictureBullet(numberingCtxRef.current, picture)
              const at = listTarget?.ilvl ?? 0
              levels = levels.map((l, i) => (i === at ? { ...l, picBulletId: id } : l))
            }
            applyDefinedList(levels, 'bullets')
          }}
          onClose={() => setListDialog(null)}
        />
      )}
      {doc && listDialog === 'number' && (
        <DefineNumberFormatDialog
          ilvl={listTarget?.ilvl ?? 0}
          onApply={(levels) => applyDefinedList(levels, 'numbers')}
          onClose={() => setListDialog(null)}
        />
      )}
      {doc && listDialog === 'multi' && (
        <DefineMultilevelDialog
          styles={[...doc.parsed.styles.values()]}
          onApply={(levels) => applyDefinedList(levels, 'multi')}
          onClose={() => setListDialog(null)}
        />
      )}
      {doc && listDialog === 'value' && listTarget && (
        <SetNumberingValueDialog
          numFmt={listTarget.level?.numFmt ?? 'decimal'}
          lvlText={listTarget.level?.lvlText ?? '%1.'}
          currentValue={currentListValue(editor, listTarget.numId, listTarget.ilvl)}
          canContinue={hasPreviousList(editor, listTarget.numId)}
          onApply={(mode, value) => {
            setNumberingValueImpl(numberingCtxRef.current, { mode, value })
            setListDialog(null)
            editor?.commands.focus()
          }}
          onClose={() => setListDialog(null)}
        />
      )}
      {doc && listDialog === 'indents' && listTarget && (
        <AdjustListIndentsDialog
          level={
            listTarget.level
              ? customLevelFromNumberingLevel(listTarget.level)
              : { numFmt: 'decimal', lvlText: '%1.', indentLeft: 720, hanging: 360 }
          }
          onApply={(patch) => {
            editListLevelImpl(numberingCtxRef.current, patch)
            setListDialog(null)
            editor?.commands.focus()
          }}
          onClose={() => setListDialog(null)}
        />
      )}

      {doc && notePrompt && (
        <PromptModal
          title={
            notePrompt.id !== undefined
              ? notePrompt.kind === 'footnote'
                ? t('appEditFootnote')
                : t('appEditEndnote')
              : notePrompt.kind === 'footnote'
                ? t('appInsertFootnote')
                : t('appInsertEndnote')
          }
          placeholder={
            notePrompt.kind === 'footnote'
              ? t('appFootnotePlaceholder')
              : t('appEndnotePlaceholder')
          }
          initial={
            notePrompt.id !== undefined
              ? ((notePrompt.kind === 'footnote' ? footnotes : endnotes).find(
                  (n) => n.id === notePrompt.id,
                )?.text ?? '')
              : ''
          }
          multiline
          onSubmit={submitNote}
          onClose={() => setNotePrompt(null)}
        />
      )}

      {doc && showPagePreview && section && (
        <PaginationPreview
          loadNativeWordPdf={/^win/i.test(navigator.platform) ? async () => {
            const bytes = await buildDocBytes(fileCtxRef.current)
            if (!bytes) throw new Error(t('appPreviewUnavailable'))
            return renderWordSnapshot(bytes)
          } : undefined}
          section={section}
          canvasTop={canvasTop}
          layout={layoutNow}
          blockPlans={blockPlans}
          sections={sections}
          mirrorMargins={mirrorMargins}
          delSectBreaks={delSectBreaks}
          hfParts={doc.parsed.hfParts ?? {}}
          legacyBands={legacyBands}
          colFlow={viewMode === 'print' ? colFlow : null}
          colMode={viewMode === 'print' ? colMode : 'none'}
          hf={{
            header: hfPhantom ? hfWithPhantom(header, hfPhantom, doc.parsed.headerImages) : header,
            footer: hfPhantom ? hfFooterLine(footer, hfPhantom) : footer,
            ...hfVariants,
            ...(hfPhantom
              ? {
                  footerFirst: hfFooterLine(hfVariants.footerFirst, hfPhantom),
                  footerEven: hfFooterLine(hfVariants.footerEven, hfPhantom),
                  headerFirst: hfWithPhantom(
                    hfVariants.headerFirst,
                    hfPhantom,
                    doc.parsed.headerFirst?.images,
                  ),
                  headerEven: hfWithPhantom(
                    hfVariants.headerEven,
                    hfPhantom,
                    doc.parsed.headerEven?.images,
                  ),
                }
              : {}),
            titlePg,
            evenOddHf,
            images: {
              header: doc.parsed.headerImages ?? undefined,
              footer: doc.parsed.footerImages ?? undefined,
              headerFirst: doc.parsed.headerFirst?.images,
              footerFirst: doc.parsed.footerFirst?.images,
              headerEven: doc.parsed.headerEven?.images,
              footerEven: doc.parsed.footerEven?.images,
            },
          }}
          watermarkDirty={watermarkDirty}
          pendingWatermark={pendingWatermarkImage}
          blockMetaOf={blockMetaOf}
          pageFootnotesOf={pageFootnotesOf}
          footnotesBeneathText={doc.parsed.footnoteProps?.pos === 'beneathText'}
          endnoteItems={endnoteItems}
          resolveHf={(secs, si, kind, variant) =>
            hfLayoutResolved(
              kind,
              resolveHf({ ...hfState, sections: secs }, si, kind, variant),
              hfPhantom,
            )
          }
          comments={commentsUi.cards ? comments : []}
          anchorBlocks={doc.parsed.blocks}
          revisionView={balloonsActive && balloonMode !== 'inline' ? editor?.view : null}
          balloonKinds={balloonRevKinds(balloonMode)}
          clearPageGaps={() => {

            if (editor) setPageGaps(editor.view, [])
            const wrap = document.querySelector('.editor-scroll .page-wrap')
            if (wrap) {
              syncCutOverlays(wrap as HTMLElement, [], 1)
              syncPageBorders(wrap as HTMLElement, null, 1)
              syncLineNumbers(wrap as HTMLElement, wrap as HTMLElement, [], [], 1)
              syncPageSheets(wrap as HTMLElement, 1, null)
              clearMarginAnnotations(wrap as HTMLElement)
              clearFloatShifts(wrap as HTMLElement)
            }
          }}
          onExportPdf={() => void exportPdf()}
          onClose={() => {
            if (!exportLocksPreview) setShowPagePreview(false)
          }}
          suppressEscape={showPrintDialog || exportLocksPreview}
        />
      )}

      {doc && showPrintDialog && <PrintDialog onClose={closePrintDialog} setStatus={setStatus} />}

      {stats && <WordCountDialog stats={stats} onClose={() => setStats(null)} />}

      {showAutoCorrect && <AutoCorrectDialog onClose={() => setShowAutoCorrect(false)} />}
      {showPreferences && <PreferencesDialog onClose={() => setShowPreferences(false)} />}

      {docPwdPrompt && (
        <PasswordDialog
          title={t('appDocPwdTitle')}
          body={t('appDocPwdBody', { name: docPwdPrompt.name })}
          label={t('appDocPwdLabel')}
          placeholder={t('appDocPwdPlaceholder')}
          value={docPwdPrompt.value}
          error={docPwdPrompt.errorKey ? t(docPwdPrompt.errorKey) : ''}
          busy={docPwdPrompt.busy}
          submitLabel={docPwdPrompt.busy ? t('appStartOpening') : t('appOk')}
          cancelLabel={t('appCancel')}
          onChange={(value) => setDocPwdPrompt({ ...docPwdPrompt, value, errorKey: '' })}
          onSubmit={() => void submitDocPwd()}
          onCancel={cancelDocPwd}
        />
      )}

      {showProtectDialog && (
        <ProtectDialog
          encrypted={doc?.encrypted ?? false}
          writeProtection={writeProtection}
          protection={protection}
          removePersonalInfo={removePersonalInfo}
          onCancel={() => setShowProtectDialog(false)}
          onApply={(result) => void applyProtectDialog(result)}
        />
      )}

      {modifyPwdPrompt && doc && (
        <PasswordDialog
          title={t('appModifyPwdTitle')}
          body={t('appModifyPwdBody', { name: doc.fileName })}
          label={t('appDocPwdLabel')}
          placeholder={t('appModifyPwdPlaceholder')}
          value={modifyPwdPrompt.value}
          error={modifyPwdPrompt.errorKey ? t(modifyPwdPrompt.errorKey) : ''}
          submitLabel={t('appOk')}
          cancelLabel={t('appOpenReadOnly')}
          onChange={(value) => setModifyPwdPrompt({ value, errorKey: '' })}
          onSubmit={() => void submitModifyPwd()}
          onCancel={() => setModifyPwdPrompt(null)}
        />
      )}
      {pgNumModal && (
        <div
          className="modal-backdrop as-v2-backdrop"
          onKeyDown={(e) => e.key === 'Escape' && setPgNumModal(null)}
          onMouseDown={(e) => e.target === e.currentTarget && setPgNumModal(null)}
        >
          <div className="modal as-v2-modal" role="dialog" aria-modal="true">
            <h2>{t('appPageNumFormatTitle')}</h2>
            <label className="pgnum-row">
              {t('appNumberFormat')}
              <Dropdown
                value={pgNumModal.fmt}
                ariaLabel={t('appNumberFormat')}
                options={[
                  { value: 'decimal', label: '1, 2, 3, …' },
                  { value: 'numberInDash', label: '- 1 -, - 2 -, - 3 -, …' },
                  { value: 'lowerLetter', label: 'a, b, c, …' },
                  { value: 'upperLetter', label: 'A, B, C, …' },
                  { value: 'lowerRoman', label: 'i, ii, iii, …' },
                  { value: 'upperRoman', label: 'I, II, III, …' },
                  { value: 'chineseCounting', label: '一, 二, 三, …' },
                ]}
                onPick={(v) => setPgNumModal({ ...pgNumModal, fmt: v })}
              />
            </label>
            <label className="pgnum-row">
              {t('appStartAt')}
              <input
                type="number"
                min={0}
                placeholder={t('appContinueFromPrev')}
                value={pgNumModal.start}
                onChange={(e) => setPgNumModal({ ...pgNumModal, start: e.target.value })}
              />
            </label>
            <p className="pgnum-hint">
              {t('appPgNumHintBlank')}
              {sections.length > 1
                ? t('appPgNumAppliesTo', { n: Math.min(activeSection, sections.length - 1) + 1 })
                : ''}
            </p>
            <div className="modal-actions">
              <button onClick={() => setPgNumModal(null)}>{t('appCancel')}</button>
              <button className="btn-primary" onClick={applyPgNumFormat}>
                {t('appOk')}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  )
}
