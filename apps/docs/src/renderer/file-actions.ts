import type { Editor } from '@tiptap/core'
import { history } from '@tiptap/pm/history'
import { DOCS_FORMAT_SAVE_REBASE, acknowledgeFormatTaskSave, formatTaskNeedsManualSave } from './ai/format-task'
import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import { Selection } from '@tiptap/pm/state'
import type { Transaction } from '@tiptap/pm/state'
import { suggestFileName } from '@neuprose/ui'
import { modelTextOf, type RedactableNode } from './ai/redact-view'
import {
  applyPageNumType,
  applySectionSettings,
  applyTitlePg,
  applySectionStartType,
  BLANK_BULLET_NUM_ID,
  BLANK_ORDERED_NUM_ID,
  buildBlankDocx,
  paperSizeForLocale,
  findChartWorkbookPath,
  parseChartPartXml,
  parseDocx,
  patchChartPartXml,
  patchChartWorkbookXlsxBase64,
  readDocxPartBase64,
  readPageColor,
  readSections,
  readSectionSettings,
  saveDocx,
  type Block,
  type CommentInfo,
  type DocProtection,
  type DefaultFonts,
  type HeaderFooter,
  type NoteInfo,
  type ParsedDocFull,
  type SectionInfo,
  type SectionSettings,
  type SourceInfo,
  type StyleUpsert,
  type ThemeColors,
  type ThemeFonts,
  type WriteProtection,
  type PictureWatermarkSpec,
  type WatermarkSpec,
} from '@neuprose/docx-engine'
import type { Dispatch, SetStateAction } from 'react'
import type { AiDocContent, OpenDocxResult } from '../shared/ipc'
import {
  hfVariantsFromParsed,
  openedFileStartsDirty,
  type DocState,
  type HfVariantKey,
  type HfVariantsState,
  type PendingNumbering,
} from './doc-state'
import { hfSaveOptions } from './hf-sections'
import { fetchDocBytes } from './doc-bytes'
import { parseDocxOffThread } from './parse-off-thread'
import { PHASED_APPEND } from './editor/streaming-tail-guard'
import { docTextLength, docWeight, openTierFor } from './large-document'
import { documentToMarkdown } from './export-markdown'
import { docStyleCss } from './doc-style-css'
import { documentTextContext } from './text-layout/document-context'
import { setNoteNumFmts } from './note-format'
import type { CompareEntry } from './editor/compare'
import { blocksToPmDoc, pmDocOptions, pmDocToSavePlan, type PmNode } from './editor/convert'
import { TABLE_TRAILING_SKIP, setLazyMediaHashes } from './editor/extensions'
import { setStaticAsciiResolver } from './editor/protected-render'
import { FORMAT_MARKS, serializeMarks } from './editor/caret-marks'
import { TRACK_IGNORE } from './editor/revisions'
import {
  cancelPhasedContent,
  isPhasedContentPending,
  setContentPhased,
  waitForFullContent,
  type PhasedContentHost,
} from './phased-content'
import {
  annotationsFromParsed,
  buildInkImages,
  type InkAnnotation,
  type InkTool,
} from './editor/ink'
import { t, getLang } from './i18n/locale'
import { isBlankDocument, parseHtmlFragment, replaceBlockRange } from './ai/protocol'
import { carryDocSeen } from './ai/tools'
import { isDocDirty, resetCrossDocEditState } from './doc-dirty'
import { pruneUnreferencedNumbering } from './numbering-actions'
import { applySectPrRewrites, type SectPrRewrite } from './sectpr-rewrite'
import { createCommittedWordSaveFence, createSaveSerializer } from './save-until-persisted'
import { captureSaveSideState } from './save-side-state'
import { checkMissingFonts, collectDocFonts } from './font-check'
import { loadSystemFontFamilies, resolveFontAliases } from './system-fonts'
import {
  isBundledFont,
  isFontAvailable,
  loadBundledStandIns,
  setAdditiveParagraphSpacing,
  setDocFontTable,
  setBalancedSpaceWidening,
  setLatinViaEastAsiaSlot,
} from './line-metrics'
import { prepareEmbeddedFonts } from './embedded-fonts'
import { prefetchFaces } from './font-resolve'
import { defaultEastAsiaFontFor } from './font-list'
import { clearPrintZoom, setPrintZoom } from './print-zoom'
import { collectPdfInternalLinks } from './pdf-internal-links'
import type { PdfInternalLink } from '../shared/ipc'
import { showToast } from './components/toast-bus'
import { buildStandaloneHtml } from './html-export'
import { aiPanelInitiallyOpen } from '@neuprose/ui'

export type PendingPdfExport = {
  outPath?: string
  resolve: (ok: boolean) => void

  closePreview: boolean
}

export interface FileActionContext {
  editor: Editor | null
  doc: DocState | null
  dirtyRef: { current: boolean }
  saveInFlightRef: { current: boolean }
  saveIncompleteRef: { current: boolean }
  pendingMixedExportRef: { current: PendingPdfExport | false }

  bumpPendingExportTick: () => void

  printAutoOpenedPreviewRef: { current: boolean }
  setShowPrintDialog: (show: boolean) => void
  setStatus: (status: string) => void
  setRecent: (paths: string[]) => void
  setShowAi: (show: boolean) => void
  setDoc: Dispatch<SetStateAction<DocState | null>>
  setAiPanelKey: Dispatch<SetStateAction<number>>
  setDocCss: (css: string) => void

  setDocLoading: (loading: boolean) => void

  setReadMode: (readMode: boolean) => void

  setLargeDocSpellOff: (off: boolean) => void
  setShowPagePreview: (show: boolean) => void
  section: SectionSettings | null
  sectionDirty: boolean
  sections: SectionInfo[]
  sectionsDirty: number[]
  trailingStartType: SectionInfo['startType'] | null
  setSection: (value: SectionSettings | null) => void
  setSections: (value: SectionInfo[]) => void
  setSectionDirty: (dirty: boolean) => void
  setSectionsDirty: (value: number[]) => void
  setTrailingStartType: (value: SectionInfo['startType'] | null) => void
  pageColor: string | null
  pageColorDirty: boolean
  setPageColor: (value: string | null) => void
  setPageColorDirty: (dirty: boolean) => void
  header: HeaderFooter | null
  headerDirty: boolean
  footer: HeaderFooter | null
  footerDirty: boolean
  setHeader: (value: HeaderFooter | null) => void
  setHeaderDirty: (dirty: boolean) => void
  setFooter: (value: HeaderFooter | null) => void
  setFooterDirty: (dirty: boolean) => void
  hfVariants: HfVariantsState
  hfVariantsDirty: HfVariantKey[]
  setHfVariants: (value: HfVariantsState) => void
  setHfVariantsDirty: (value: HfVariantKey[]) => void
  sectionHfEdits: Record<string, HeaderFooter>
  setSectionHfEdits: (value: Record<string, HeaderFooter>) => void

  pageCount?: number

  hfLinks: Record<string, true>
  setHfLinks: (value: Record<string, true>) => void
  titlePg: boolean
  titlePgDirty: boolean
  evenOddHf: boolean
  evenOddHfDirty: boolean
  mirrorMargins: boolean
  mirrorMarginsDirty: boolean
  setTitlePg: (value: boolean) => void
  setTitlePgDirty: (dirty: boolean) => void
  setEvenOddHf: (value: boolean) => void
  setEvenOddHfDirty: (dirty: boolean) => void
  setMirrorMargins: (on: boolean) => void
  setMirrorMarginsDirty: (dirty: boolean) => void
  pgNumEdit: { fmt?: string; start?: number } | null
  pgNumDirtySections: number[]
  setPgNumEdit: (value: { fmt?: string; start?: number } | null) => void
  setPgNumDirtySections: (value: number[]) => void
  pendingNumbering: PendingNumbering
  numberingDirty: boolean
  setPendingNumbering: (value: PendingNumbering) => void
  defaultFonts?: DefaultFonts
  setDefaultFonts?: (fonts: DefaultFonts | undefined) => void
  fontSettingsVersionRef?: { current: number }
  currentSaveContext?: () => FileActionContext
  settleFontSettings?: () => Promise<FileActionContext>
  styleUpserts: Record<string, StyleUpsert>
  setStyleUpserts: (value: Record<string, StyleUpsert>) => void
  comments: CommentInfo[]
  commentsDirty: boolean
  setComments: (value: CommentInfo[]) => void
  setCommentsDirty: (dirty: boolean) => void
  setShowComments: (show: boolean) => void

  setCommentPanelOpen: (open: boolean) => void
  setCommentPopup: (id: string | null) => void
  setCommentComposing: (composing: boolean) => void
  watermark: string | null
  watermarkDirty: boolean
  setWatermark: (value: string | null) => void
  setWatermarkDirty: (dirty: boolean) => void

  watermarkStyle: Omit<WatermarkSpec, 'text'> | null
  setWatermarkStyle: (value: Omit<WatermarkSpec, 'text'> | null) => void

  watermarkPicture: PictureWatermarkSpec | null
  setWatermarkPicture: (value: PictureWatermarkSpec | null) => void
  inkAnnotations: InkAnnotation[]
  inksDirty: boolean
  setInkAnnotations: (value: InkAnnotation[]) => void
  setInksDirty: (dirty: boolean) => void
  setInkTool: (tool: InkTool) => void
  footnotes: NoteInfo[]
  endnotes: NoteInfo[]
  notesDirty: boolean
  setFootnotes: (value: NoteInfo[]) => void
  setEndnotes: (value: NoteInfo[]) => void
  setNotesDirty: (dirty: boolean) => void
  sources: SourceInfo[]
  sourcesDirty: boolean
  setSources: (value: SourceInfo[]) => void
  setSourcesDirty: (dirty: boolean) => void
  zoteroDocumentData: string
  zoteroDocumentDataDirty: boolean
  setZoteroDocumentData: (value: string) => void
  setZoteroDocumentDataDirty: (dirty: boolean) => void
  themeFonts: ThemeFonts | null
  themeFontsDirty: boolean
  themeColors: ThemeColors | null
  themeColorsDirty: boolean
  setThemeFonts: (value: ThemeFonts | null) => void
  setThemeFontsDirty: (dirty: boolean) => void
  setThemeColors: (value: ThemeColors | null) => void
  setThemeColorsDirty: (dirty: boolean) => void
  trackChanges: boolean
  setTrackChanges: (on: boolean) => void
  trackRevisionsDirty: boolean
  setTrackRevisionsDirty: (dirty: boolean) => void
  protection: DocProtection | null
  protectionDirty: boolean
  setProtection: (value: DocProtection | null) => void
  setProtectionDirty: (dirty: boolean) => void
  writeProtection: WriteProtection | null
  writeProtectionDirty: boolean
  setWriteProtection: (value: WriteProtection | null) => void
  setWriteProtectionDirty: (dirty: boolean) => void
  removePersonalInfo: boolean
  removePersonalInfoDirty: boolean
  setRemovePersonalInfo: (value: boolean) => void
  setRemovePersonalInfoDirty: (dirty: boolean) => void

  onWriteProtectionLoaded: (wp: WriteProtection | null) => void
  setCompareResult: (value: { otherName: string; entries: CompareEntry[] } | null) => void

  promptDocxPassword: (info: { path: string; name: string }) => void
}

export function hasUnanchoredComments(comments: CommentInfo[], blocks: Block[]): boolean {
  if (comments.length === 0) return false
  const anchored = new Set<string>()
  for (const b of blocks) {
    for (const id of [...(b.commentStarts ?? []), ...(b.commentEnds ?? [])]) anchored.add(id)
    for (const r of b.runs ?? []) for (const id of r.commentIds ?? []) anchored.add(id)
    for (const row of b.table?.rows ?? [])
      for (const cell of row)
        for (const p of cell.richParas ?? [])
          for (const r of p.runs) for (const id of r.commentIds ?? []) anchored.add(id)

    if (b.originalXml) {
      for (const m of b.originalXml.matchAll(
        /<w:comment(?:Reference|RangeStart)\b[^>]*w:id="([^"]+)"/g,
      ))
        anchored.add(m[1])
    }
  }
  return comments.some(
    (c) => !c.done && !anchored.has(c.id) && !(c.parentId && anchored.has(c.parentId)),
  )
}

function resetEditorHistory(editor: Editor): void {
  const plugin = editor.state.plugins.find((p) =>
    String((p as unknown as { key: string }).key).startsWith('history$'),
  )
  if (!plugin) return
  editor.unregisterPlugin('history')
  editor.registerPlugin(history((plugin.spec as { config?: object }).config))
}

function caretMarksSnapshot(editor: Editor): string | null {
  const { state } = editor
  const { $from } = state.selection

  if (state.storedMarks) return serializeMarks(state.storedMarks) ?? '[]'
  return serializeMarks($from.marks())
}

export function restoreMarksAfterDocRewrite(editor: Editor, snapshot: string | null): boolean {
  if (!snapshot) return false
  let entries: Array<{ type: string; attrs: Record<string, unknown> }>
  try {
    entries = JSON.parse(snapshot) as typeof entries
  } catch {
    return false
  }
  const marks = entries.flatMap((entry) => {
    const type = editor.schema.marks[entry.type]
    return type && FORMAT_MARKS.has(entry.type) ? [type.create(entry.attrs)] : []
  })
  if (marks.length === 0 && entries.length > 0) return false
  editor.view.dispatch(editor.state.tr.setStoredMarks(marks))
  return true
}

function applyDocLayoutSettings(editor: Editor, parsed: ParsedDocFull): void {
  setNoteNumFmts({ footnote: parsed.footnoteProps, endnote: parsed.endnoteProps })
  editor.storage.tabStops.defaultTabStopTwips = parsed.defaultTabStopTwips ?? null
  editor.storage.listNumbering.defaultTabTwips = parsed.defaultTabStopTwips ?? 720
  editor.storage.listNumbering.indentNotTabStop = parsed.indentNotNumberingTabStop === true

  editor.storage.justifyShrink.enabled = (parsed.compatibilityMode ?? 0) >= 15

  editor.storage.justifyShrink.expandBreakLines = parsed.doNotExpandShiftReturn !== true
  setAdditiveParagraphSpacing(parsed.doNotUseHTMLParagraphAutoSpacing === true)
  editor.storage.cjkPunctShrink.enabled = parsed.compressPunctuation === true
  editor.storage.cjkPunctShrink.hangPunct = parsed.compressPunctuation !== true
  editor.storage.cjkPunctShrink.legacyLayout = (parsed.compatibilityMode ?? 0) < 15
  editor.storage.cjkPunctShrink.docEastAsiaLang = parsed.docDefaults?.eastAsiaLang ?? null
  const textCtx = documentTextContext(parsed)
  setBalancedSpaceWidening(textCtx.balancedSpaces)
  setLatinViaEastAsiaSlot(textCtx.latinViaEaSlot, textCtx.bodyEaSlot)
  setStaticAsciiResolver(() => editor.storage.listNumbering)

  const lang = parsed.autoHyphenation ? parsed.docDefaults?.lang : undefined
  if (lang) editor.view.dom.setAttribute('lang', lang)
  else editor.view.dom.removeAttribute('lang')
}

export type LoadFileOutcome = 'ok' | 'canceled' | 'password' | 'failed' | 'superseded'

export function appendStreamedNodes(editor: Editor, nodes: PmNode[]): void {
  const before = editor.state.doc
  const tr = editor.state.tr.insert(
    before.content.size,
    nodes.map((n) => editor.schema.nodeFromJSON(n)),
  )
  tr.setMeta('addToHistory', false)
  tr.setMeta(PHASED_APPEND, true)

  tr.setMeta(TRACK_IGNORE, true)
  tr.setMeta(TABLE_TRAILING_SKIP, true)
  editor.view.dispatch(tr)
  carryDocSeen(editor, before)
}

function phasedHostFor(ctx: FileActionContext): PhasedContentHost {
  return {

    setContent: (doc) =>
      ctx.editor
        ?.chain()
        .setMeta('addToHistory', false)
        .setMeta(TRACK_IGNORE, true)
        .setMeta(TABLE_TRAILING_SKIP, true)
        .setMeta(PHASED_APPEND, true)
        .setContent(doc as never)
        .run(),
    appendNodes: (nodes) => {
      if (ctx.editor) appendStreamedNodes(ctx.editor, nodes)
    },
    isDestroyed: () => !ctx.editor || ctx.editor.isDestroyed,
    resetHistory: () => {
      if (ctx.editor) resetEditorHistory(ctx.editor)
    },
    setLoading: ctx.setDocLoading,
    getDirty: () => ctx.dirtyRef.current,
    setDirty: (dirty) => {
      ctx.dirtyRef.current = dirty
    },
  }
}

function focusDocumentStart(editor: Editor): void {
  const startedAt = performance.now()
  const openingSelection = editor.state.selection
  const attempt = (): void => {
    // A citation jump or a user click can arrive while the tab is becoming visible.
    if (editor.isDestroyed || !editor.state.selection.eq(openingSelection)) return
    const active = document.activeElement
    if (active && active !== document.body) return
    const dom = editor.view.dom as HTMLElement

    if (dom.isConnected && dom.offsetParent !== null) {
      editor.commands.focus('start', { scrollIntoView: false })
      if (document.activeElement !== document.body) return
    }
    if (performance.now() - startedAt < 10_000) requestAnimationFrame(attempt)
  }
  attempt()
}

let openGeneration = 0

function requestFontAliases(declared: readonly string[]): void {
  void resolveFontAliases(declared.filter((name) => !isBundledFont(name) && !isFontAvailable(name)))
}

export async function loadFile(
  ctx: FileActionContext,
  result: OpenDocxResult,
): Promise<LoadFileOutcome> {
  if (!result || !ctx.editor) return 'canceled'
  if ('needsPassword' in result) {
    ctx.promptDocxPassword({ path: result.path, name: result.name })
    return 'password'
  }
  const generation = ++openGeneration
  let bound = false
  try {
    const bytes = await fetchDocBytes(result.dataUrl)
    const parsed = await parseDocxOffThread(bytes, { owned: true })
    if (generation !== openGeneration) return 'superseded'
    const tier = openTierFor(docWeight(parsed.blocks))
    if (tier === 'refuse') {
      const msg = t('appDocTooLargeBlocks', {
        name: result.name,
        blocks: parsed.blocks.length,
        chars: docTextLength(parsed.blocks),
      })
      ctx.setStatus(msg)
      showToast(msg, 'error')

      return 'failed'
    }
    const content = blocksToPmDoc(parsed.blocks, readSections(parsed), pmDocOptions(parsed))
    const applyEmbeddedFonts = await prepareEmbeddedFonts(parsed.embeddedFonts)
    if (generation !== openGeneration) return 'superseded'

    void loadSystemFontFamilies()

    const declaredFonts = collectDocFonts(parsed)
    requestFontAliases(declaredFonts)
    await prefetchFaces(declaredFonts)
    await loadBundledStandIns(declaredFonts)
    if (generation !== openGeneration) return 'superseded'
    if (!(await window.desktop.confirmDocumentReplace(result.dataUrl))) return 'canceled'
    if (generation !== openGeneration) return 'superseded'
    bound = window.desktop.finishDocxOpen(result.dataUrl, true)
    if (!bound) return 'superseded'
    applyEmbeddedFonts()
    setDocFontTable(parsed.fontTable)
    setLazyMediaHashes(parsed.extras.lazyMediaHashes)
    ctx.editor.storage.listNumbering.styles = parsed.styles
    ctx.editor.storage.listNumbering.docDefaults = parsed.docDefaults
    ctx.editor.storage.listNumbering.defs = parsed.numbering
    applyDocLayoutSettings(ctx.editor, parsed)
    setContentPhased(phasedHostFor(ctx), content)
    resetEditorHistory(ctx.editor)
    if (tier !== 'readOnly') focusDocumentStart(ctx.editor)
    noteDocumentSwapped()
    ctx.setDoc({
      parsed,
      filePath: result.path,
      fileName: result.name,
      hash: result.hash,
      encrypted: result.encrypted,
      sourcePreview: result.sourcePreview,
      evidenceOpen: result.evidenceOpen,
    })

    discardStalePasswordIntents()
    ctx.setAiPanelKey((k) => k + 1)
    ctx.setDocCss(docStyleCss(parsed))
    ctx.setSection(readSectionSettings(parsed))
    ctx.setSections(readSections(parsed))
    ctx.setSectionDirty(false)
    ctx.setPageColor(readPageColor(parsed))
    ctx.setPageColorDirty(false)
    ctx.setHeader(
      parsed.headerText || parsed.headerHasPageNumber || parsed.headerParas?.length
        ? {
            text: parsed.headerText ?? '',
            pageNumber: parsed.headerHasPageNumber,
            paras: parsed.headerParas ?? undefined,
          }
        : null,
    )
    ctx.setHeaderDirty(false)
    ctx.setFooter(
      parsed.footerText || parsed.footerHasPageNumber || parsed.footerParas?.length
        ? {
            text: parsed.footerText ?? '',
            pageNumber: parsed.footerHasPageNumber,
            paras: parsed.footerParas ?? undefined,
          }
        : null,
    )
    ctx.setFooterDirty(false)
    ctx.setHfVariants(hfVariantsFromParsed(parsed))
    ctx.setHfVariantsDirty([])
    resetCrossDocEditState(ctx)
    ctx.setTitlePg(parsed.titlePg ?? false)
    ctx.setTitlePgDirty(false)
    ctx.setEvenOddHf(parsed.evenAndOddHeaders ?? false)
    ctx.setEvenOddHfDirty(false)
    ctx.setMirrorMargins(parsed.mirrorMargins ?? false)
    ctx.setMirrorMarginsDirty(false)
    ctx.setShowComments(true)
    ctx.setCommentPanelOpen(hasUnanchoredComments(parsed.comments, parsed.blocks))
    ctx.setCommentPopup(null)
    ctx.setReadMode(tier === 'readOnly')
    ctx.setLargeDocSpellOff(tier !== 'normal')
    ctx.setComments(parsed.comments)
    ctx.setCommentsDirty(false)
    ctx.setWatermark(parsed.watermarkText ?? null)
    ctx.setWatermarkDirty(false)
    ctx.setWatermarkStyle(null)
    ctx.setWatermarkPicture(null)
    ctx.setInkAnnotations(annotationsFromParsed(parsed.inks))
    ctx.setInksDirty(false)
    ctx.setInkTool('select')
    ctx.setFootnotes(parsed.footnotes)
    ctx.setEndnotes(parsed.endnotes)
    ctx.setNotesDirty(false)
    ctx.setSources(parsed.sources)
    ctx.setSourcesDirty(false)
    ctx.setZoteroDocumentData(parsed.zoteroDocumentData)
    ctx.setZoteroDocumentDataDirty(false)
    ctx.setThemeFonts(parsed.themeFonts ?? null)
    ctx.setThemeFontsDirty(false)
    ctx.setThemeColors(parsed.themeColors ?? null)
    ctx.setThemeColorsDirty(false)
    ctx.setCommentComposing(false)
    ctx.setTrackChanges(parsed.trackRevisions ?? false)
    ctx.setTrackRevisionsDirty(false)
    ctx.setProtection(parsed.protection)
    ctx.setProtectionDirty(false)
    ctx.setWriteProtection(parsed.writeProtection)
    ctx.setWriteProtectionDirty(false)
    ctx.setRemovePersonalInfo(parsed.removePersonalInfo)
    ctx.setRemovePersonalInfoDirty(false)
    ctx.onWriteProtectionLoaded(parsed.writeProtection)
    ctx.setCompareResult(null)

    ctx.dirtyRef.current = openedFileStartsDirty(result)
    const missing = checkMissingFonts(collectDocFonts(parsed))

    if (tier === 'readOnly') {
      ctx.setStatus(t('appDocLargeReadOnly', { blocks: parsed.blocks.length }))
    } else if (tier === 'lite') {
      ctx.setStatus(t('appDocLargeSpellOff', { blocks: parsed.blocks.length }))
    } else if (missing.length > 0) {
      const names = missing
        .slice(0, 3)
        .map((m) => (m.substitute ? `${m.name} → ${m.substitute}` : m.name))
        .join(', ')
      ctx.setStatus(t('appFontsMissing', { names: missing.length > 3 ? `${names}…` : names }))
    } else {
      ctx.setStatus(t('appOpenedFile', { name: result.name }))
    }
    void window.desktop.getRecentFiles().then(ctx.setRecent)
    return 'ok'
  } catch (err) {
    if (generation !== openGeneration) return 'superseded'

    const msg = t('appOpenFailed', { error: `${result.name} — ${String(err)}` })
    ctx.setStatus(msg)
    showToast(msg, 'error')
    return 'failed'
  } finally {
    if (!bound) window.desktop.finishDocxOpen(result.dataUrl, false)
  }
}

async function systemLocale(): Promise<string> {
  try {
    return (await window.desktop.getSystemLocale?.()) || navigator.language
  } catch {
    return navigator.language
  }
}

async function blankDocxBytes(): Promise<Uint8Array> {
  return buildBlankDocx({
    eastAsiaFont: defaultEastAsiaFontFor(getLang()),
    paperSize: paperSizeForLocale(await systemLocale()),
  })
}

export async function newFile(ctx: FileActionContext): Promise<boolean | undefined> {
  if (!ctx.editor) return
  const generation = ++openGeneration
  try {
    const bytes = await blankDocxBytes()
    const parsed = await parseDocx(bytes)
    if (generation !== openGeneration) return
    const applyEmbeddedFonts = await prepareEmbeddedFonts(parsed.embeddedFonts)
    if (generation !== openGeneration) return

    void loadSystemFontFamilies()

    const declaredFonts = collectDocFonts(parsed)
    requestFontAliases(declaredFonts)
    await prefetchFaces(declaredFonts)
    await loadBundledStandIns(declaredFonts)
    if (generation !== openGeneration) return
    ctx.editor.storage.listNumbering.styles = parsed.styles
    ctx.editor.storage.listNumbering.docDefaults = parsed.docDefaults
    ctx.editor.storage.listNumbering.defs = parsed.numbering
    applyDocLayoutSettings(ctx.editor, parsed)

    if (!window.desktop.bindBlankSaveContext()) return false
    applyEmbeddedFonts()
    setDocFontTable(parsed.fontTable)
    setLazyMediaHashes([])
    cancelPhasedContent()
    ctx.editor.commands.setContent(
      blocksToPmDoc(parsed.blocks, readSections(parsed), pmDocOptions(parsed)) as never,
    )
    resetEditorHistory(ctx.editor)
    focusDocumentStart(ctx.editor)
    noteDocumentSwapped()
    ctx.setDoc({ parsed, filePath: null, fileName: t('appUntitledDocx'), hash: '', isBlank: true })

    ctx.setReadMode(false)
    ctx.setLargeDocSpellOff(false)

    discardStalePasswordIntents()
    ctx.setAiPanelKey((k) => k + 1)
    ctx.setDocCss(docStyleCss(parsed))
    ctx.setSection(readSectionSettings(parsed))
    ctx.setSections(readSections(parsed))
    ctx.setSectionDirty(false)
    ctx.setPageColor(readPageColor(parsed))
    ctx.setPageColorDirty(false)
    ctx.setHeader(null)
    ctx.setHeaderDirty(false)
    ctx.setFooter(null)
    ctx.setFooterDirty(false)
    ctx.setHfVariants(hfVariantsFromParsed(parsed))
    ctx.setHfVariantsDirty([])
    resetCrossDocEditState(ctx)
    ctx.setShowComments(true)
    ctx.setCommentPanelOpen(false)
    ctx.setCommentPopup(null)
    ctx.setComments([])
    ctx.setCommentsDirty(false)
    ctx.setWatermark(null)
    ctx.setWatermarkDirty(false)
    ctx.setWatermarkPicture(null)
    ctx.setInkAnnotations([])
    ctx.setInksDirty(false)
    ctx.setInkTool('select')
    ctx.setFootnotes(parsed.footnotes)
    ctx.setEndnotes(parsed.endnotes)
    ctx.setNotesDirty(false)
    ctx.setSources([])
    ctx.setSourcesDirty(false)
    ctx.setZoteroDocumentData(parsed.zoteroDocumentData)
    ctx.setZoteroDocumentDataDirty(false)
    ctx.setThemeFonts(parsed.themeFonts ?? null)
    ctx.setThemeFontsDirty(false)
    ctx.setThemeColors(parsed.themeColors ?? null)
    ctx.setThemeColorsDirty(false)
    ctx.setCommentComposing(false)
    ctx.setTrackChanges(false)
    ctx.setTrackRevisionsDirty(false)
    ctx.setProtection(null)
    ctx.setProtectionDirty(false)
    ctx.setWriteProtection(null)
    ctx.setWriteProtectionDirty(false)
    ctx.setRemovePersonalInfo(false)
    ctx.setRemovePersonalInfoDirty(false)
    ctx.onWriteProtectionLoaded(null)
    ctx.setCompareResult(null)
    ctx.dirtyRef.current = false

    ctx.setShowAi(aiPanelInitiallyOpen('aidocs.showAi'))
    ctx.setStatus(t('appNewDocCreated'))
    return true
  } catch (err) {
    if (generation !== openGeneration) return
    ctx.setStatus(t('appNewFailed', { error: String(err) }))
    return false
  }
}

function pmNodeText(node: PmNode): string {
  if (node.text) return node.text
  return (node.content ?? []).map(pmNodeText).join('')
}

export function sanitizeFileBaseName(raw: string): string | null {
  const cleaned = raw
    // eslint-disable-next-line no-control-regex -- stripping control chars is the point here
    .replace(/[\\/:*?"<>|\u0000-\u001f]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()

    .replace(/^\.+|\.+$/g, '')
    .trim()
  if (!cleaned) return null

  if (/^(con|prn|aux|nul|com[1-9]|lpt[1-9])$/i.test(cleaned)) return null
  return cleaned.length > 40 ? cleaned.slice(0, 40).trim() : cleaned
}

function deriveAutoFileName(editor: Editor): string | null {
  const body = (editor.getJSON() as PmNode).content ?? []
  for (const node of body) {
    if (node.type !== 'docHeading') continue
    const base = sanitizeFileBaseName(pmNodeText(node))
    if (base) return `${base}.docx`
  }
  return null
}

function modelTextOfDocument(editor: Editor): string {

  return modelTextOf(editor.getJSON() as RedactableNode, { maxChars: 8000 })
}

function docxNameFromStem(stem: string): string | null {
  const base = sanitizeFileBaseName(stem)
  return base ? `${base}.docx` : null
}

export async function suggestedSaveAsName(ctx: FileActionContext): Promise<string> {
  const { editor } = ctx
  if (!editor) return ''
  const stem = await suggestFileName({ content: modelTextOfDocument(editor) })

  return docxNameFromStem(stem) ?? ''
}

export async function buildDocBytes(
  ctx: FileActionContext,
  pmOverride?: PmNode,
): Promise<Uint8Array | null> {
  const generation = docGeneration
  if (ctx.settleFontSettings) ctx = await ctx.settleFontSettings()
  if (docGeneration !== generation) return null
  const { doc, editor } = ctx
  if (!doc || !editor) return null
  const pmJson = pmOverride ?? (editor.getJSON() as PmNode)
  const plan = pmDocToSavePlan(pmJson, doc.parsed.blocks)

  const partXml: Record<string, string> = {}
  const partBinary: Record<string, string> = {}
  for (const { partPath, patch } of plan.chartPatches) {
    const originalPart = doc.parsed.extras.chartParts[partPath]
    if (originalPart) {
      const patchedXml = patchChartPartXml(originalPart, patch)
      partXml[partPath] = patchedXml

      const wbPath = await findChartWorkbookPath(doc.parsed.internal.originalBytes, partPath)
      if (wbPath) {
        const existingBase64 = await readDocxPartBase64(doc.parsed.internal.originalBytes, wbPath)
        if (existingBase64) {
          const display = parseChartPartXml(patchedXml, partPath)
          if (display) {
            const namedSeries = display.series.map((s, i) => ({
              name: s.name ?? `Series${i + 1}`,
              values: s.values as (number | null)[],
            }))
            const updated = await patchChartWorkbookXlsxBase64(
              existingBase64,
              display.categories,
              namedSeries,
            )
            if (updated) partBinary[wbPath] = updated
          }
        }
      }
    }
  }

  const inks =
    ctx.inksDirty || ctx.inkAnnotations.length > 0
      ? buildInkImages(ctx.inkAnnotations, plan.saveBlockIndexByDocx)
      : undefined

  let saveBlocks = plan.saveBlocks
  const dirtySectionIdxs = [...new Set([...ctx.sectionsDirty, ...ctx.pgNumDirtySections])]
  if (dirtySectionIdxs.length > 0) {
    const rewrites = new Map<number, SectPrRewrite>()
    for (const si of dirtySectionIdxs) {
      const sec = ctx.sections[si]
      if (!sec || si === ctx.sections.length - 1) continue
      const blk = doc.parsed.blocks.find((b) => b.docxIndex === sec.lastBlockIndex)
      if (!blk?.originalXml || !sec.sectPrXml) continue
      let sectPr = applySectionSettings(sec.sectPrXml, sec.settings)
      sectPr = applySectionStartType(sectPr, sec.startType)
      sectPr = applyTitlePg(sectPr, sec.titlePg)

      if (ctx.pgNumDirtySections.includes(si)) {
        sectPr = applyPageNumType(sectPr, sec.pageNumberFmt, sec.pageNumberStart)
      }
      rewrites.set(sec.lastBlockIndex, {
        from: sec.sectPrXml,
        to: sectPr,
        originalXml: blk.originalXml,
      })
    }
    saveBlocks = applySectPrRewrites(saveBlocks, plan.saveBlockIndexByDocx, rewrites)
  }
  const hfOptions = hfSaveOptions({
    sections: ctx.sections,
    edits: ctx.sectionHfEdits,
    links: ctx.hfLinks,
  })
  const bytes = await saveDocx(doc.parsed, saveBlocks, {
    pageCount: ctx.pageCount,
    newPictures: Object.keys(plan.newPictures).length > 0 ? plan.newPictures : undefined,
    trailingSectPrChange: plan.trailingSectPrChange,
    sectionLineNumbering: ctx.sections.some(s => s.lineNumberingOverride !== undefined)
      ? ctx.sections.map(s => s.lineNumberingOverride) : undefined,
    section: ctx.sectionDirty && ctx.section ? ctx.section : undefined,
    sectionStartType: ctx.trailingStartType ?? undefined,
    pgNumType: ctx.pgNumEdit ?? undefined,
    ...hfOptions,
    numbering: ctx.numberingDirty
      ? pruneUnreferencedNumbering(ctx.pendingNumbering, pmJson)
      : undefined,
    defaultFonts: ctx.defaultFonts,
    styleUpserts:
      Object.keys(ctx.styleUpserts).length > 0 ? Object.values(ctx.styleUpserts) : undefined,
    pageColor: ctx.pageColorDirty ? ctx.pageColor : undefined,
    titlePg: ctx.titlePgDirty ? ctx.titlePg : undefined,
    evenAndOddHeaders: ctx.evenOddHfDirty ? ctx.evenOddHf : undefined,
    mirrorMargins: ctx.mirrorMarginsDirty ? ctx.mirrorMargins : undefined,
    trackRevisions: ctx.trackRevisionsDirty ? ctx.trackChanges : undefined,
    partXml: Object.keys(partXml).length > 0 ? partXml : undefined,
    partBinary: Object.keys(partBinary).length > 0 ? partBinary : undefined,
    comments: ctx.commentsDirty ? ctx.comments : undefined,
    protection: ctx.protectionDirty ? ctx.protection : undefined,
    writeProtection: ctx.writeProtectionDirty ? ctx.writeProtection : undefined,
    removePersonalInfo: ctx.removePersonalInfoDirty ? ctx.removePersonalInfo : undefined,
    inks,
    watermark: ctx.watermarkDirty
      ? (ctx.watermarkPicture ??
        (ctx.watermark ? { text: ctx.watermark, ...(ctx.watermarkStyle ?? {}) } : null))
      : undefined,
    footnotes: ctx.notesDirty ? ctx.footnotes : undefined,
    endnotes: ctx.notesDirty ? ctx.endnotes : undefined,
    sources: ctx.sourcesDirty ? ctx.sources : undefined,
    zoteroDocumentData: ctx.zoteroDocumentDataDirty ? ctx.zoteroDocumentData : undefined,
    themeFonts: ctx.themeFontsDirty && ctx.themeFonts ? ctx.themeFonts : undefined,
    themeColors: ctx.themeColorsDirty && ctx.themeColors ? ctx.themeColors : undefined,
  })
  return bytes
}

export async function writeRecoveryCopy(ctx: FileActionContext): Promise<void> {
  const { doc, editor } = ctx
  if (!doc || !editor || ctx.saveInFlightRef.current || !isDocDirty(ctx)) return

  if (isPhasedContentPending()) return
  if (!doc.filePath) {
    if (committedWordSave.blockedPath() || isBlankDocument(editor)) return
    if (editor.view.composing) return
    const active = document.activeElement as HTMLElement | null
    if (active?.closest('td[contenteditable], .doc-textbox')) return
    await save(ctx, false, true)
    return
  }
  try {
    const generation = docGeneration
    const snapshot = editor.state.doc
    const sideStillCurrent = captureSaveSideState(ctx)
    const bytes = await buildDocBytes(ctx)
    const live = ctx.currentSaveContext?.() ?? ctx
    if (!bytes || generation !== docGeneration || live.doc !== doc ||
        live.saveInFlightRef.current || !isDocDirty(live) ||
        snapshot !== editor.state.doc || !sideStillCurrent()) return
    const buffer = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer
    await window.desktop.writeRecoveryCopy(doc.filePath, buffer)
  } catch {

  }
}

const runSerializedSave = createSaveSerializer()

function discardStalePasswordIntents(): void {

  const throughRevision = window.desktop.docPasswordIntentRevision()
  void runSerializedSave(
    async () => {
      await window.desktop.discardDocPasswordIntents(await throughRevision)
      return false
    },
    () => false,
  )
}

let pathlessDocSavedPath: string | null = null
const committedWordSave = createCommittedWordSaveFence()

let docGeneration = 0

export function noteDocumentSwapped(): void {
  pathlessDocSavedPath = null
  committedWordSave.reset()
  docGeneration++
}

export function currentDocGeneration(): number {
  return docGeneration
}

export function dialogNameFor(
  proposed: string | undefined,
  derived: string | null,
  current: string,
): string {
  return proposed ?? derived ?? current
}

export function save(
  ctx: FileActionContext,
  saveAs: boolean,
  auto = false,
  newDocName?: string,
  explicitTarget?: ExplicitSaveTarget,
): Promise<boolean> {
  if (ctx.doc?.sourcePreview && !saveAs) return Promise.resolve(false)
  const generation = docGeneration
  return runSerializedSave(
    async () => {
      const settled = ctx.settleFontSettings ? await ctx.settleFontSettings() : ctx
      if (docGeneration !== generation) return false
      return saveOnce(settled, saveAs, auto, newDocName, explicitTarget)
    },

    () => !saveAs && !explicitTarget && !ctx.saveIncompleteRef.current && !isDocDirty(ctx),
  )
}

export interface ExplicitSaveTarget {
  path: string
  overwrite: boolean

  onError?: (message: string) => void
}

function stripAiChanged(node: PmNode): PmNode {
  const next: PmNode = { ...node }
  if (next.attrs && 'aiChanged' in next.attrs) next.attrs = { ...next.attrs, aiChanged: false }
  if (next.content) next.content = next.content.map(stripAiChanged)
  return next
}

export function aiDocContentNodes(html: string): PmNode[] {
  const numIds = { bullet: BLANK_BULLET_NUM_ID, ordered: BLANK_ORDERED_NUM_ID }
  try {
    const nodes = parseHtmlFragment(html, numIds)
    if (nodes.length > 0) return nodes.map(stripAiChanged)
  } catch {
    /* fall through to the plain-text salvage */
  }
  try {

    const spaced = html
      .replace(/<\/(?:td|th)>/gi, ' $&')
      .replace(/<\/(?:p|h[1-6]|li|div|pre|blockquote|tr)>/gi, '$&\n\n')
    const text = new DOMParser().parseFromString(spaced, 'text/html').body.textContent ?? ''
    if (!text.trim()) return []
    return parseHtmlFragment(text, numIds).map(stripAiChanged)
  } catch {
    return []
  }
}

export async function applyAiDocContent(
  ctx: FileActionContext,
  content: AiDocContent,
): Promise<void> {
  const { editor, doc } = ctx
  if (!editor || !doc) return
  const nodes = aiDocContentNodes(content.html)
  if (nodes.length > 0) {
    replaceBlockRange(editor, 0, editor.state.doc.childCount - 1, nodes)

    resetEditorHistory(editor)
  }
  await save(ctx, false, true, `${content.title}.docx`)
}

function inlineShapeSignature(node: ProseMirrorNode): string {
  const parts: string[] = []
  node.forEach((child) => {
    if (child.isText) parts.push(`t:${child.text ?? ''}`)
    else if (child.isLeaf) parts.push(`l:${child.type.name}`)
    else parts.push(`n:${child.type.name}(${inlineShapeSignature(child)})`)
  })
  return parts.join('\u0000')
}

function canRebaseNodeInPlace(cur: ProseMirrorNode, reb: ProseMirrorNode): boolean {
  if (cur.type !== reb.type) return false
  if (cur.isLeaf) return true
  if (cur.isTextblock) {
    return (
      cur.textContent === reb.textContent &&
      inlineShapeSignature(cur) === inlineShapeSignature(reb)
    )
  }
  if (cur.childCount !== reb.childCount) return false
  for (let i = 0; i < cur.childCount; i++) {
    if (!canRebaseNodeInPlace(cur.child(i), reb.child(i))) return false
  }
  return true
}

function applyRebaseInPlace(
  tr: Transaction,
  cur: ProseMirrorNode,
  reb: ProseMirrorNode,
  pos: number,
): void {
  if (cur.isTextblock) {
    if (!cur.content.eq(reb.content)) {
      tr.replaceWith(pos + 1, pos + cur.nodeSize - 1, reb.content)
    }
    if (!cur.sameMarkup(reb)) {
      tr.setNodeMarkup(pos, undefined, reb.attrs, reb.marks)
    }
    return
  }
  if (cur.isLeaf) {
    if (!cur.sameMarkup(reb)) {
      tr.setNodeMarkup(pos, undefined, reb.attrs, reb.marks)
    }
    return
  }
  const offsets: number[] = []
  let childPos = pos + 1
  for (let i = 0; i < cur.childCount; i++) {
    offsets.push(childPos)
    childPos += cur.child(i).nodeSize
  }
  for (let i = cur.childCount - 1; i >= 0; i--) {
    applyRebaseInPlace(tr, cur.child(i), reb.child(i), offsets[i]!)
  }
  if (!cur.sameMarkup(reb)) {
    tr.setNodeMarkup(pos, undefined, reb.attrs, reb.marks)
  }
}

export function acknowledgeDocSaveSnapshot(
  ctx: FileActionContext,
  reparsed: ParsedDocFull,
  savedPath: string | null,
  options: { auto?: boolean; notify?: boolean } = {},
): void {
  const editor = ctx.editor
  if (!editor || !ctx.doc)
    throw new Error('DOCUMENT_CLOSED: Word save acknowledgement has no native document')
  const auto = options.auto ?? false

  setLazyMediaHashes(reparsed.extras.lazyMediaHashes)
  setDocFontTable(reparsed.fontTable)
  editor.storage.listNumbering.styles = reparsed.styles
  editor.storage.listNumbering.docDefaults = reparsed.docDefaults
  editor.storage.listNumbering.defs = reparsed.numbering
  applyDocLayoutSettings(editor, reparsed)
  const rebasedPm = blocksToPmDoc(reparsed.blocks, readSections(reparsed), pmDocOptions(reparsed))
  let rebasedNode: ReturnType<typeof editor.schema.nodeFromJSON> | null
  try {
    rebasedNode = editor.schema.nodeFromJSON(rebasedPm)
  } catch {
    rebasedNode = null
  }

  if (rebasedNode && editor.state.doc.childCount === rebasedNode.childCount) {
    const curDoc = editor.state.doc
    let structuralMatch = true
    for (let i = 0; i < curDoc.childCount; i++) {
      if (!canRebaseNodeInPlace(curDoc.child(i), rebasedNode.child(i))) {
        structuralMatch = false
        break
      }
    }
    if (structuralMatch) {
      const tr = editor.state.tr
      const offsets: number[] = []
      let pos = 0
      for (let i = 0; i < curDoc.childCount; i++) {
        offsets.push(pos)
        pos += curDoc.child(i).nodeSize
      }
      for (let i = curDoc.childCount - 1; i >= 0; i--) {
        applyRebaseInPlace(tr, curDoc.child(i), rebasedNode.child(i), offsets[i]!)
      }
      if (tr.docChanged) {
        tr.setMeta('addToHistory', false).setMeta(TRACK_IGNORE, true).setMeta(DOCS_FORMAT_SAVE_REBASE, true)
        tr.setMeta('aiReviewRebase', true)
        editor.view.dispatch(tr)
      }
    }
  }
  let unchanged = false
  try {
    unchanged = rebasedNode ? editor.state.doc.eq(rebasedNode) : false
  } catch {

  }

  if (!unchanged) {

    const selectionPos = editor.state.selection.from
    const selectionJson = editor.state.selection.toJSON()
    const caretMarks = caretMarksSnapshot(editor)

    editor
      .chain()
      .setMeta(TRACK_IGNORE, true)
      .setMeta('aiReviewRebase', true)
      .setContent(rebasedPm as never)
      .run()
    resetEditorHistory(editor)
    try {
      editor.view.dispatch(
        editor.state.tr.setSelection(Selection.fromJSON(editor.state.doc, selectionJson)),
      )
    } catch {
      editor.commands.setTextSelection(Math.min(selectionPos, editor.state.doc.content.size))
    }
    if (!auto) editor.commands.scrollIntoView()
    restoreMarksAfterDocRewrite(editor, caretMarks)
  }
  ctx.setDocCss(docStyleCss(reparsed))
  ctx.setDoc((prev) =>
    prev
      ? {
          ...prev,
          parsed: reparsed,
          filePath: savedPath,
          fileName: savedPath?.split(/[\\/]/).pop() ?? prev.fileName,
        }
      : prev,
  )
  ctx.setSection(readSectionSettings(reparsed))
  ctx.setSections(readSections(reparsed))
  ctx.setSectionDirty(false)
  ctx.setPageColor(readPageColor(reparsed))
  ctx.setPageColorDirty(false)
  ctx.setHeader(
    reparsed.headerText || reparsed.headerHasPageNumber || reparsed.headerParas?.length
      ? {
          text: reparsed.headerText ?? '',
          pageNumber: reparsed.headerHasPageNumber,
          paras: reparsed.headerParas ?? undefined,
        }
      : null,
  )
  ctx.setHeaderDirty(false)
  ctx.setFooter(
    reparsed.footerText || reparsed.footerHasPageNumber || reparsed.footerParas?.length
      ? {
          text: reparsed.footerText ?? '',
          pageNumber: reparsed.footerHasPageNumber,
          paras: reparsed.footerParas ?? undefined,
        }
      : null,
  )
  ctx.setFooterDirty(false)
  ctx.setHfVariants(hfVariantsFromParsed(reparsed))
  resetCrossDocEditState(ctx)
  ctx.setHfVariantsDirty([])
  ctx.setTitlePg(reparsed.titlePg ?? false)
  ctx.setTitlePgDirty(false)
  ctx.setEvenOddHf(reparsed.evenAndOddHeaders ?? false)
  ctx.setEvenOddHfDirty(false)
  ctx.setMirrorMargins(reparsed.mirrorMargins ?? false)
  ctx.setMirrorMarginsDirty(false)
  ctx.setTrackRevisionsDirty(false)
  ctx.setComments(reparsed.comments)
  ctx.setCommentsDirty(false)
  ctx.setWatermark(reparsed.watermarkText ?? null)
  ctx.setWatermarkDirty(false)
  ctx.setWatermarkStyle(null)
  ctx.setWatermarkPicture(null)
  ctx.setInkAnnotations(annotationsFromParsed(reparsed.inks))
  ctx.setInksDirty(false)
  ctx.setFootnotes(reparsed.footnotes)
  ctx.setEndnotes(reparsed.endnotes)
  ctx.setNotesDirty(false)
  ctx.setSources(reparsed.sources)
  ctx.setSourcesDirty(false)
  ctx.setZoteroDocumentData(reparsed.zoteroDocumentData)
  ctx.setZoteroDocumentDataDirty(false)
  ctx.setThemeFonts(reparsed.themeFonts ?? null)
  ctx.setThemeFontsDirty(false)
  ctx.setThemeColors(reparsed.themeColors ?? null)
  ctx.setThemeColorsDirty(false)
  ctx.setProtection(reparsed.protection)
  ctx.setProtectionDirty(false)

  ctx.setWriteProtection(reparsed.writeProtection)
  ctx.setWriteProtectionDirty(false)
  ctx.setRemovePersonalInfo(reparsed.removePersonalInfo)
  ctx.setRemovePersonalInfoDirty(false)
  ctx.dirtyRef.current = false
  ctx.setStatus(
    auto ? t('appAutoSavedAt', { time: new Date().toLocaleTimeString() }) : t('appSaved'),
  )
  if (!auto) {
    acknowledgeFormatTaskSave(editor)
    if (options.notify !== false) showToast(t('appSaved'))
  }
}

async function saveOnce(
  ctx: FileActionContext,
  saveAs: boolean,
  auto: boolean,
  newDocName?: string,
  explicitTarget?: ExplicitSaveTarget,
): Promise<boolean> {
  const { doc, editor } = ctx
  if (!doc || !editor || (auto && formatTaskNeedsManualSave(editor))) return false
  const notifyCommittedSavePath = (path: string) => {
    const message = t('appSaveFailed', { error: `Word already saved the file at ${path}. Reopen it before saving again.` })
    ctx.setStatus(message)
    if (!auto) showToast(message, 'error')
    explicitTarget?.onError?.(message)
  }
  const blockedPath = committedWordSave.blockedPath()
  if (blockedPath) {
    if (!auto) notifyCommittedSavePath(blockedPath)
    return false
  }
  const rememberCommit = (result: { ok: boolean; committed?: true; path?: string }, knownPath?: string | null) => {
    committedWordSave.record(result, knownPath)
    const path = committedWordSave.blockedPath()
    if (!path) return false
    ctx.saveIncompleteRef.current = true
    ctx.dirtyRef.current = true
    notifyCommittedSavePath(path)
    return true
  }
  ctx.saveInFlightRef.current = true
  if (!saveAs) ctx.saveIncompleteRef.current = false
  const generation = docGeneration
  let publishedPath: string | null = null
  try {
    await waitForFullContent()

    if (docGeneration !== generation) return false

    window.dispatchEvent(new Event('ai-docs-commit-tables'))

    const fontSettingsVersion = ctx.fontSettingsVersionRef?.current
    const sideSnapshotStillCurrent = captureSaveSideState(ctx)
    const docSnapshot = editor.state.doc
    const bytes = await buildDocBytes(ctx)
    if (!bytes || docGeneration !== generation || (auto && formatTaskNeedsManualSave(editor))) return false
    const buffer = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer

    let savedPath = doc.filePath ?? pathlessDocSavedPath
    let passwordIntentPending = false
    let fullBytes: Uint8Array | undefined
    if (explicitTarget) {

      const result = await window.desktop.saveDocxTo(
        explicitTarget.path,
        buffer,
        explicitTarget.overwrite,
      )
      if (docGeneration !== generation || rememberCommit(result, explicitTarget.path)) return false
      if (!result.ok) {
        ctx.setStatus(t('appSaveFailed', { error: result.error ?? '' }))
        showToast(t('appSaveFailed', { error: result.error ?? '' }), 'error')
        explicitTarget.onError?.(result.error ?? '')
        return false
      }
      savedPath = result.path!
      publishedPath = savedPath
      passwordIntentPending = result.passwordIntentPending === true
      if (result.dataUrl) fullBytes = await fetchDocBytes(result.dataUrl)
      if (docGeneration === generation && !doc.filePath) pathlessDocSavedPath = savedPath
    } else if (saveAs || !savedPath) {

      const autoName =
        !newDocName && !doc.filePath && doc.fileName === t('appUntitledDocx') && ctx.editor
          ? deriveAutoFileName(ctx.editor)
          : null

      const result = saveAs
        ? await window.desktop.saveDocxAs(
            dialogNameFor(newDocName, autoName, doc.fileName),
            buffer,
            doc.filePath,
          )
        : await window.desktop.saveDocxNew(
            dialogNameFor(newDocName, autoName, doc.fileName),
            buffer,
          )
      if (docGeneration !== generation || rememberCommit(result)) return false
      if (!result.ok) {
        if (result.error) {
          ctx.setStatus(t('appSaveFailed', { error: result.error }))
          if (!auto) showToast(t('appSaveFailed', { error: result.error }), 'error')
        }
        return false
      }
      if ('savedAsCopy' in result && result.savedAsCopy === true) {
        if (docGeneration === generation) {
          ctx.setStatus(t('appSaved'))
          if (!auto) showToast(t('appSaved'))
        }
        return true
      }
      if (saveAs) ctx.saveIncompleteRef.current = false
      savedPath = result.path!
      publishedPath = savedPath
      passwordIntentPending = result.passwordIntentPending === true
      if (result.dataUrl) fullBytes = await fetchDocBytes(result.dataUrl)
      if (docGeneration === generation && !doc.filePath) pathlessDocSavedPath = savedPath
    } else {
      const result = await window.desktop.saveDocx(savedPath, buffer, auto)
      if (docGeneration !== generation || rememberCommit(result, savedPath)) return false
      if (!result.ok) {

        if (result.reason !== 'external-modified') {
          ctx.setStatus(t('appSaveFailed', { error: result.error ?? '' }))
          if (!auto) showToast(t('appSaveFailed', { error: result.error ?? '' }), 'error')
        }
        return false
      }
      publishedPath = savedPath
      passwordIntentPending = result.passwordIntentPending === true
      if (result.dataUrl) fullBytes = await fetchDocBytes(result.dataUrl)
    }

    const reparsed = await parseDocxOffThread(fullBytes ?? bytes)
    if (docGeneration !== generation) return false
    if (
      editor.state.doc !== docSnapshot ||
      !sideSnapshotStillCurrent() ||
      passwordIntentPending ||
      ctx.fontSettingsVersionRef?.current !== fontSettingsVersion
    ) {

      ctx.dirtyRef.current = true
      ctx.saveIncompleteRef.current = true
      ctx.setDoc((prev) =>
        prev
          ? {
              ...prev,
              filePath: savedPath,
              fileName: savedPath?.split(/[\\/]/).pop() ?? prev.fileName,
            }
          : prev,
      )
      ctx.setStatus(
        auto ? t('appAutoSavedAt', { time: new Date().toLocaleTimeString() }) : t('appSaved'),
      )

      return true
    }
    acknowledgeDocSaveSnapshot(ctx, reparsed, savedPath, { auto })
    return true
  } catch (err) {
    if (docGeneration !== generation) return false
    if (publishedPath && rememberCommit({ ok: false, committed: true }, publishedPath)) return false
    ctx.setStatus(t('appSaveFailed', { error: String(err) }))
    if (!auto) showToast(t('appSaveFailed', { error: String(err) }), 'error')
    return false
  } finally {
    ctx.saveInFlightRef.current = false
  }
}

export function printDoc(ctx: FileActionContext): void {
  if (!ctx.doc) return

  if (isPhasedContentPending()) {
    void waitForFullContent().then(() => printDoc(ctx))
    return
  }
  if (!document.querySelector('.pagination-preview')) {
    ctx.printAutoOpenedPreviewRef.current = true
    ctx.setShowPagePreview(true)
  }
  ctx.setShowPrintDialog(true)
}

type PrintGroup = { w: number; h: number; from: number; to: number }

function chunkPrintGroups(groups: PrintGroup[], size: number): PrintGroup[] {
  const chunked: PrintGroup[] = []
  for (const g of groups) {
    for (let s = g.from; s <= g.to; s += size) {
      chunked.push({ w: g.w, h: g.h, from: s, to: Math.min(s + size - 1, g.to) })
    }
  }
  return chunked
}

async function printGroupsMerged(
  ctx: FileActionContext,
  fileName: string,
  pvPages: HTMLElement[],
  groups: PrintGroup[],
  scale: number,
  outPath: string | undefined,
  links: PdfInternalLink[],
): Promise<boolean> {
  const parts: string[] = []

  const appRoot = document.querySelector('.app')
  appRoot?.classList.add('pv-exporting')
  try {
    const queue = [...groups]
    while (queue.length > 0) {
      const g = queue.shift() as PrintGroup
      pvPages.forEach((page, i) => {
        page.classList.toggle('pv-print-skip', i < g.from || i > g.to)
        page.classList.toggle('pv-print-tail', i === g.to)
      })
      const part = await window.desktop.printPdfBuffer(g.w, g.h, scale)
      if (part.ok && part.base64) {
        parts.push(part.base64)
        continue
      }
      if (g.to > g.from) {

        const mid = Math.floor((g.from + g.to) / 2)
        queue.unshift({ ...g, to: mid }, { ...g, from: mid + 1 })
        continue
      }
      ctx.setStatus(t('appExportPdfFailed', { error: part.error ?? t('appPrintGroupFailed') }))
      return false
    }
  } finally {
    appRoot?.classList.remove('pv-exporting')
    pvPages.forEach((page) => page.classList.remove('pv-print-skip', 'pv-print-tail'))
  }
  const result = await window.desktop.saveMergedPdf(fileName, parts, outPath, links)
  const mixed = groups.some((g) => g.w !== groups[0].w || g.h !== groups[0].h)
  ctx.setStatus(
    result.ok
      ? mixed
        ? t('appExportedPdfMixed', { path: result.path ?? '', n: parts.length })
        : t('appExportedPdf', { path: result.path ?? '' })
      : result.error
        ? t('appExportPdfFailed', { error: result.error })
        : t('appExportPdfCanceled'),
  )
  return result.ok
}

function deferExportToPreview(ctx: FileActionContext, outPath?: string): Promise<boolean> {
  return new Promise<boolean>((resolve) => {
    const closePreview = !document.querySelector('.pagination-preview')
    ctx.pendingMixedExportRef.current = { outPath, resolve, closePreview }
    ctx.setShowPagePreview(true)
    ctx.bumpPendingExportTick()
  })
}

let printJobActive = false

export async function exportPdf(ctx: FileActionContext, outPath?: string): Promise<boolean> {
  const { doc } = ctx
  if (!doc) return false
  await waitForFullContent()
  if (printJobActive || ctx.pendingMixedExportRef.current) {
    ctx.setStatus(t('appExportingPdf'))
    return false
  }
  printJobActive = true
  try {
    ctx.setStatus(t('appExportingPdf'))

    const pvPages = [...document.querySelectorAll('.pv-page')] as HTMLElement[]
    if (pvPages.length > 0) {

      const links = collectPdfInternalLinks(pvPages, doc.parsed.blocks)
      const scale = setPrintZoom()
      const pxToTwips = (px: number) => Math.round((px / 96) * 1440)
      let groups: PrintGroup[] = []
      pvPages.forEach((page, i) => {
        const w = pxToTwips(parseFloat(page.style.width))
        const h = pxToTwips(parseFloat(page.style.height))
        const last = groups[groups.length - 1]
        if (last && last.w === w && last.h === h) last.to = i
        else groups.push({ w, h, from: i, to: i })
      })

      const PRINT_CHUNK = 10
      if (pvPages.length > PRINT_CHUNK) groups = chunkPrintGroups(groups, PRINT_CHUNK)
      if (groups.length > 1) {
        return await printGroupsMerged(ctx, doc.fileName, pvPages, groups, scale, outPath, links)
      }

      const g = groups[0]
      if (g) {
        const result = await window.desktop.exportPdf(doc.fileName, g.w, g.h, outPath, scale, links)
        if (result.ok) {
          ctx.setStatus(t('appExportedPdf', { path: result.path ?? '' }))
          return true
        }
        if (!result.error) {
          ctx.setStatus(t('appExportPdfCanceled'))
          return false
        }

        const retryPath = outPath ?? result.path
        if (pvPages.length > 1 && retryPath) {
          ctx.setStatus(t('appExportingPdf'))
          return await printGroupsMerged(
            ctx,
            doc.fileName,
            pvPages,
            chunkPrintGroups([g], PRINT_CHUNK / 2),
            scale,
            retryPath,
            links,
          )
        }
        ctx.setStatus(t('appExportPdfFailed', { error: result.error }))
        return false
      }
    }

    const sizes = new Set(
      (ctx.sections.length > 0
        ? ctx.sections.map((sec) => sec.settings)
        : ctx.section
          ? [ctx.section]
          : []
      ).map((st) => `${st.pageWidth}x${st.pageHeight}`),
    )
    if (sizes.size > 1) ctx.setStatus(t('appMixedExportOpening'))
    return deferExportToPreview(ctx, outPath)
  } finally {
    clearPrintZoom()
    printJobActive = false
  }
}

const IMAGE_EXPORT_DPI = 192

export async function exportImages(ctx: FileActionContext): Promise<boolean> {
  const { doc } = ctx
  if (!doc) return false
  const target = await window.desktop.pickExportImagesTarget()
  if (!target) return false
  ctx.setStatus(t('appExportingImages'))
  const fail = (error: string) => {
    ctx.setStatus(t('appExportImagesFailed', { error }))
    return false
  }

  const esc = (x: string) => x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  const pdfDone = [
    new RegExp(`^${esc(t('appExportedPdf', { path: target.pdfPath }))}$`),
    new RegExp(
      `^${esc(t('appExportedPdfMixed', { path: target.pdfPath, n: '@N@' })).replace('@N@', '\\d+')}$`,
    ),
  ]
  const staged: FileActionContext = {
    ...ctx,
    setStatus: (s) => {
      if (!pdfDone.some((re) => re.test(s))) ctx.setStatus(s)
    },
  }
  if (!(await exportPdf(staged, target.pdfPath))) {
    void window.desktop.takeExportPdf(target.pdfPath)
    return false
  }
  const pdf = await window.desktop.takeExportPdf(target.pdfPath)
  if (!pdf.ok || !pdf.base64) return fail(pdf.error ?? '')
  const baseName = doc.fileName.replace(/\.docx$/i, '')
  try {
    const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs')
    const { default: workerUrl } = await import('pdfjs-dist/legacy/build/pdf.worker.min.mjs?url')
    pdfjs.GlobalWorkerOptions.workerSrc = workerUrl
    const bytes = Uint8Array.from(atob(pdf.base64), (c) => c.charCodeAt(0))
    const task = pdfjs.getDocument({ data: bytes, useWasm: false })
    const pdfDoc = await task.promise
    try {
      const count = pdfDoc.numPages
      ctx.setStatus(t('appExportImagesProgress', { count }))
      const pad = count >= 100 ? 3 : 2
      const canvas = document.createElement('canvas')
      for (let i = 1; i <= count; i++) {
        const page = await pdfDoc.getPage(i)
        const viewport = page.getViewport({ scale: IMAGE_EXPORT_DPI / 72 })
        canvas.width = Math.round(viewport.width)
        canvas.height = Math.round(viewport.height)
        await page.render({ canvas, viewport }).promise
        page.cleanup()
        const blob = await new Promise<Blob | null>((r) => canvas.toBlob(r, 'image/png'))
        if (!blob) return fail('PNG encoding failed')
        const png = await blob.arrayBuffer()
        let b64 = ''
        const u8 = new Uint8Array(png)
        for (let o = 0; o < u8.length; o += 0x8000) {
          b64 += String.fromCharCode(...u8.subarray(o, o + 0x8000))
        }
        const r = await window.desktop.writeExportImage(
          target.dir,
          `${baseName}-${String(i).padStart(pad, '0')}.png`,
          btoa(b64),
        )
        if (!r.ok) return fail(r.error ?? '')
      }
      ctx.setStatus(t('appExportImagesDone', { count, dir: target.dir }))
      return true
    } finally {
      await task.destroy()
    }
  } catch (err) {
    return fail(String(err))
  }
}

export async function exportHtml(ctx: FileActionContext, outPath?: string): Promise<boolean> {
  const { doc, editor } = ctx
  if (!doc || !editor) return false
  await waitForFullContent()
  ctx.setStatus(t('appExportingHtml'))
  const root = editor.view.dom as HTMLElement
  const textWidthPx = Number.parseFloat(
    getComputedStyle(root).getPropertyValue('--section-content-w'),
  )
  const html = buildStandaloneHtml(root, {
    title: doc.fileName.replace(/\.docx$/i, ''),
    lang: getLang(),
    textWidthPx: Number.isFinite(textWidthPx) ? textWidthPx : root.clientWidth,
  })
  const result = await window.desktop.exportHtml(doc.fileName, html, outPath)
  ctx.setStatus(
    result.ok
      ? t('appExportedHtml', { path: result.path ?? '' })
      : result.error
        ? t('appExportHtmlFailed', { error: result.error })
        : t('appExportHtmlCanceled'),
  )
  return result.ok
}

export async function exportMarkdown(ctx: FileActionContext, outPath?: string): Promise<boolean> {
  const { doc, editor } = ctx
  if (!doc || !editor) return false
  await waitForFullContent()
  ctx.setStatus(t('appExportingMarkdown'))
  const { markdown, images } = documentToMarkdown(editor)
  const result = await window.desktop.exportMarkdown(doc.fileName, markdown, images, outPath)
  const dropped = result.imagesDropped ?? 0
  ctx.setStatus(
    result.ok
      ? t('appExportedMarkdown', { path: result.path ?? '' }) +
          (dropped > 0 ? ` ${t('appExportMarkdownImagesDropped', { count: dropped })}` : '')
      : result.error
        ? t('appExportMarkdownFailed', { error: result.error })
        : t('appExportMarkdownCanceled'),
  )
  return result.ok
}
