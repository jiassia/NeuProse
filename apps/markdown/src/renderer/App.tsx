import {
  captureMarkdownSource,
  roundTripMarkdownEnabled,
  serializeMarkdown,
  type MarkdownSourceSnapshot,
} from './markdown/roundtripSerializer'
import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { flushSync } from 'react-dom'
import {
  ImageViewer,
  ContextMenu,
  aiPanelInitiallyOpen,
  rememberAiPanelOpen,
  useAutoSavePref,
  useAiSidebarEnabled,
} from '@neuprose/ui'
import { attachTiptapInlineCompletion, inlineCompletionContentBox, type InlineCompletionHandle } from '@neuprose/ui/inline-completion'
import {
  pollUntilReady,
  runHeadlessRendererExport,
} from '@neuprose/electron-utils/headless-export'
import { EditorContent, useEditor } from '@tiptap/react'
import { FindPanel, openAuthoredCitation, preserveAuthoredCitationSelection, type FindFocusRequest, type FindPanelStrings } from '@neuprose/ui'
import type { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import { closeHistory } from '@tiptap/pm/history'
import { exportImages } from './export/imageExport'
import type { StringKey } from './i18n/locale'
import { countWords } from '../../../docs/src/renderer/word-count'
import { t as translate, useI18n } from './i18n/locale'
import {
  buildFrontmatterRaw,
  frontmatterInner,
  parseDocText,
  stripLegacyFencedDivs,
  type DocEnvelope,
} from './markdown/docText'
import { buildSourceMap, spliceMarkdown, type SourceMap } from './markdown/sourceSplice'
import { applySourceText, readEditorSource, saveBeforeClose } from './markdown/sourceView'
import { markdownCompletionContext, normalizeMarkdownCompletion } from './markdown/inlineCompletion'
import { applyVisualSourceInsertion, mapVisualSourcePosition, preserveVisualTypingSource, type VisualSourcePosition } from './markdown/inlineVisualSource'
import { isSourceMode, textModeForPath, type TextMode } from '../shared/text-mode'
import { renameAction } from '../shared/rename-mode'
import { readSourceText, writeSourceText, type SourceTextFormat } from '../shared/source-text'
import { PlainTextEditor, type PlainTextEditorHandle } from './source/PlainTextEditor'
import { buildExtensions } from './editor/extensions'
import { markdownSourceSelectionPreview, markdownVisualSelectionPreview } from './ai/selection-preview'
import { tiptapFindTarget } from './editor/findTarget'
import { collectOutline, type OutlineItem } from './editor/outline'
import { buildSlashItems } from './editor/slashCommand'
import type { SlashController, SlashMenuState } from './editor/slashCommand'
import { wikiFragmentPosition, wikiTargetOf } from './editor/wikilink'
import type { WikiSuggestController, WikiSuggestState } from './editor/wikiSuggest'
import { invalidateWikiHeads } from './editor/wikiSuggest'
import { dirOf, setImageBaseDir, VIEW_IMAGE_EVENT } from './editor/localImage'
import { ResourceCheckDialog } from './components/ResourceCheckDialog'
import { Ribbon } from './components/Ribbon'
import { deriveAutoFileName } from './auto-file-name'
import { proposedSaveName } from './file-naming'
import type { MarkdownTheme } from '../shared/markdown-theme'
import { ImageHostDialog } from './components/ImageHostDialog'
import { RedactMenu } from './components/RedactMenu'
import { EditorContextMenu, insertIntoChatLabel } from './components/EditorContextMenu'
import { OutlinePane } from './components/OutlinePane'
import { SourcePane } from './components/SourcePane'
import { mapViewSelection } from './markdown/view-selection'
import { SlashMenu, type SlashMenuHandle } from './components/SlashMenu'
import { WikiSuggestMenu, type WikiSuggestMenuHandle } from './components/WikiSuggestMenu'
import { BacklinksPane } from './components/BacklinksPane'
import { TagsPane } from './components/TagsPane'
import { GraphView } from './components/GraphView'
import { ToastHost } from './components/toast'
import { showToast } from './components/toast-bus'
import { TableMenu } from './components/TableMenu'
import { FrontmatterPanel } from './components/FrontmatterPanel'
import { AiPanel, type AiPreset, type MarkdownAiDeps } from './ai/AiPanel'
import { MdStreamHud } from './ai/MdStreamHud'
import { selectionForAnchor, type EditQueueItem } from './ai/edit-queue'
import { clearQueueAnchors, removeQueueAnchors } from './editor/aiQueueAnchors'
import { DOCX_MAX_IMAGE_PX, exportDocxBytes } from './export/docxExport'
import { decodeImageDataUrl, toDocxImage } from './export/exportImage'
import { buildPrintHtml } from './export/printHtml'
import { diagramSvgToPng, renderDiagram } from './editor/diagrams'
import type { DiagramLanguage } from './editor/diagrams'
import type { ExportFormat, SaveMode } from '../shared/ipc'
import { uiOp } from './editor/ops'
import { commitMarkdownDocument, createMarkdownWorkspaceAuthority } from './ai/workspace-authority'
import { getMarkdownSourceAssets } from './ai/source-assets'
import { createMarkdownSaveAdapter } from './ai/native-save'
import { AgentWorkspaceAuthorityError } from '@neuprose/electron-utils/agent-workspace-wire'
import { registerAgentWorkspaceAuthority } from '@neuprose/electron-utils/agent-workspace-live'

type LoadStatus = 'loading' | 'ready' | 'error'
type SaveState = 'idle' | 'saving' | 'saved' | 'failed'

const MIN_ZOOM = 50
const MAX_ZOOM = 200
const ZOOM_STEP = 10
const SOURCE_APPLY_DEBOUNCE_MS = 150

const EMPTY_ENVELOPE: DocEnvelope = {
  frontmatter: '',
  body: '',
  eol: '\n',
  trailingNewline: true,
  bom: false,
}

function bytesToBase64(bytes: Uint8Array): string {
  let binary = ''
  const CHUNK = 0x8000
  for (let i = 0; i < bytes.length; i += CHUNK) {
    binary += String.fromCharCode(...bytes.subarray(i, i + CHUNK))
  }
  return btoa(binary)
}

function imageSourcesFromEditor(editor: Editor): string[] {
  const sources: string[] = []
  editor.state.doc.descendants((node) => {
    if (node.type.name === 'image' && typeof node.attrs.src === 'string') {
      sources.push(node.attrs.src)
    }
  })
  return sources
}

function applyImageRewrites(
  editor: Editor,
  rewrites: ReadonlyArray<{ from: string; to: string }>,
): void {
  const bySource = new Map(rewrites.map(({ from, to }) => [from, to]))
  if (bySource.size === 0) return
  let transaction = editor.state.tr
  let changed = false
  editor.state.doc.descendants((node, pos) => {
    if (node.type.name !== 'image') return
    const replacement = bySource.get(String(node.attrs.src ?? ''))
    if (!replacement || replacement === node.attrs.src) return
    transaction = transaction.setNodeMarkup(pos, undefined, { ...node.attrs, src: replacement })
    changed = true
  })
  if (!changed) return
  transaction.setMeta('addToHistory', false).setMeta('uiOnly', true)
  editor.view.dispatch(transaction)
}

export { deriveAutoFileName } from './auto-file-name'

export default function App() {
  const { lang, t } = useI18n()
  const [status, setStatus] = useState<LoadStatus>('loading')
  const [filePath, setFilePath] = useState<string | null>(null)

  const [textMode, setTextMode] = useState<TextMode>('markdown')
  const sourceRef = useRef<PlainTextEditorHandle | null>(null)
  const [agentSelection, setAgentSelection] = useState<{ text: string; focusToken: string; expires: number; surface: string; preview: React.ReactNode } | null>(null)
  const sourceTextRef = useRef('')
  const sourceFormatRef = useRef<SourceTextFormat>({ bom: false, eol: '\n', trailingNewline: true })
  const exactPlainSourceRef = useRef<{ raw: string; normalized: string } | null>(null)
  const textModeRef = useRef(textMode)
  textModeRef.current = textMode
  const documentGenerationRef = useRef(0)
  const [sourceQuoteMenu, setSourceQuoteMenu] = useState<{ x: number; y: number; surface: 'source' | 'frontmatter' | 'plain'; target: HTMLElement } | null>(null)
  const sourceMode = isSourceMode(textMode)

  const [sourceRev, setSourceRev] = useState(0)

  const [dirty, setDirty] = useState(false)
  const [saveState, setSaveState] = useState<SaveState>('idle')
  const exportingImagesRef = useRef(false)
  const [imageExportStatus, setImageExportStatus] = useState<{
    key: StringKey
    params?: Record<string, string | number>
  } | null>(null)
  const [slashState, setSlashState] = useState<SlashMenuState | null>(null)
  const [wikiSuggestState, setWikiSuggestState] = useState<WikiSuggestState | null>(null)
  const slashStateRef = useRef(slashState)
  const wikiSuggestStateRef = useRef(wikiSuggestState)
  slashStateRef.current = slashState
  wikiSuggestStateRef.current = wikiSuggestState
  const [fmOpen, setFmOpen] = useState(false)
  const fmOpenRef = useRef(fmOpen)
  fmOpenRef.current = fmOpen
  const [fmText, setFmText] = useState('')

  const [aiOpen, setAiOpen] = useState(
    () =>
      aiPanelInitiallyOpen('mdapp.showAi') && localStorage.getItem('mdapp.showAi') === '1',
  )

  const aiSidebarEnabled = useAiSidebarEnabled(setAiOpen)
  const [aiPreset, setAiPreset] = useState<AiPreset | null>(null)
  const [editQueue, setEditQueue] = useState<EditQueueItem[]>([])
  const [autoSave, setAutoSave] = useAutoSavePref('mdapp.autoSave', window.markdownApi)
  const [showFind, setShowFind] = useState(false)
  const [findFocus, setFindFocus] = useState<FindFocusRequest>({ field: 'find', nonce: 0 })
  const [outlineOpen, setOutlineOpen] = useState(false)
  const [outlineWidth, setOutlineWidth] = useState(
    () => Number(localStorage.getItem('mdapp.outlineWidth')) || undefined,
  )
  const [audit, setAudit] = useState<{ source: string; generation: number } | null>(null)
  const [auditReveal, setAuditReveal] = useState<{ from: number; to: number; source: string; scrollTop?: number; scrollLeft?: number } | null>(null)
  const sourceBookmark = useRef<(NonNullable<typeof auditReveal> & { visualFrom: number; visualTo: number }) | null>(null)
  const [backlinksOpen, setBacklinksOpen] = useState(false)
  const [tagsOpen, setTagsOpen] = useState(false)
  const [graphOpen, setGraphOpen] = useState(false)
  const [sourceViewOpen, setSourceViewOpen] = useState(false)
  const [sourceText, setSourceText] = useState('')
  const sourceViewOpenRef = useRef(false)
  const sourcePaneSelectionRef = useRef({ from: 0, to: 0 })
  const lastEditingSurfaceRef = useRef<'visual' | 'source' | 'frontmatter'>('visual')
  const frontmatterSelectionRef = useRef({ from: 0, to: 0 })
  const pendingSourceRef = useRef<string | null>(null)
  const sourceApplyTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null)
  const syncSourceFromEditorRef = useRef<() => void>(() => {})
  const [spellcheck, setSpellcheck] = useState(
    () => localStorage.getItem('mdapp.spellcheck') !== '0',
  )

  const [mdTheme, setMdTheme] = useState<MarkdownTheme>('default')
  useEffect(() => {
    window.markdownApi
      .getMarkdownTheme?.()
      .then(setMdTheme)
      .catch(() => {})
  }, [])
  const pickMarkdownTheme = (theme: MarkdownTheme): void => {
    setMdTheme(theme)

    if (theme === 'default') document.documentElement.removeAttribute('data-markdown-theme')
    else document.documentElement.setAttribute('data-markdown-theme', theme)
    window.markdownApi.setMarkdownTheme(theme).catch(() => {})
  }

  const [redactEnabled, setRedactEnabled] = useState(
    () => localStorage.getItem('mdapp.redact') === '1',
  )
  const [viewImage, setViewImage] = useState<string | null>(null)
  useEffect(() => {
    const onEvent = (e: Event) => setViewImage((e as CustomEvent<{ src: string }>).detail.src)
    window.addEventListener(VIEW_IMAGE_EVENT, onEvent)
    const off = window.markdownApi.onViewImage((src) => setViewImage(src))
    return () => {
      window.removeEventListener(VIEW_IMAGE_EVENT, onEvent)
      off()
    }
  }, [])
  const [outlineItems, setOutlineItems] = useState<OutlineItem[]>([])
  const outlineItemsRef = useRef(outlineItems)
  outlineItemsRef.current = outlineItems
  const [zoom, setZoom] = useState(100)

  const statusRef = useRef<LoadStatus>('loading')
  const dirtyRef = useRef(false)
  const editRevision = useRef(0)
  const savingRef = useRef(false)
  const [roundTripEnabled] = useState(roundTripMarkdownEnabled)
  const originalSourceRef = useRef<MarkdownSourceSnapshot | undefined>(undefined)
  const completionSourcesRef = useRef<MarkdownSourceSnapshot[]>([])
  const visualCompletionRef = useRef<InlineCompletionHandle | null>(null)
  const envelopeRef = useRef<DocEnvelope>(EMPTY_ENVELOPE)
  const editorRef = useRef<Editor | null>(null)

  const sourceMapRef = useRef<SourceMap | null>(null)

  const restoreCompletionSource = (current: Editor): void => {
    const envelope = envelopeRef.current
    const snapshot = [...completionSourcesRef.current].reverse().find((item) => item.doc.eq(current.state.doc) &&
      item.envelope.frontmatter === envelope.frontmatter && item.envelope.eol === envelope.eol &&
      item.envelope.bom === envelope.bom && item.envelope.trailingNewline === envelope.trailingNewline)
    if (!snapshot || originalSourceRef.current === snapshot) return
    originalSourceRef.current = snapshot
    sourceMapRef.current = buildSourceMap(current, current.state.doc, stripLegacyFencedDivs(parseDocText(snapshot.source).body))
  }

  const bodyMarkdown = (current: Editor): string => {
    const map = sourceMapRef.current
    return map ? spliceMarkdown(current, current.state.doc, map) : current.getMarkdown()
  }
  const filePathRef = useRef<string | null>(null)

  const diskTextRef = useRef<string | null>(null)
  const overwriteRef = useRef(false)
  const [diskNotice, setDiskNoticeState] = useState<'changed' | 'conflict' | null>(null)
  const diskNoticeRef = useRef<'changed' | 'conflict' | null>(null)
  const setDiskNotice = (next: 'changed' | 'conflict' | null) => {
    diskNoticeRef.current = next
    setDiskNoticeState(next)
  }
  const slashMenuRef = useRef<SlashMenuHandle>(null)
  const wikiSuggestMenuRef = useRef<WikiSuggestMenuHandle>(null)
  const scrollRef = useRef<HTMLDivElement>(null)

  const zoomOut = useCallback(
    () => setZoom((value) => Math.max(MIN_ZOOM, Math.round(value) - ZOOM_STEP)),
    [],
  )
  const zoomIn = useCallback(
    () => setZoom((value) => Math.min(MAX_ZOOM, Math.round(value) + ZOOM_STEP)),
    [],
  )

  const markDirty = useCallback(() => {
    if (statusRef.current !== 'ready') return
    editRevision.current++
    if (dirtyRef.current) return
    dirtyRef.current = true
    setDirty(true)
    setSaveState('idle')
    window.markdownApi.setDirty(true)
  }, [])

  const [imageHostOpen, setImageHostOpen] = useState(false)

  const insertImage = useCallback(() => {
    void (async () => {
      const relPath = await window.markdownApi.pickImage()
      const current = editorRef.current
      if (relPath && current) uiOp(current, { op: 'insertImage', after: 'selection', src: relPath })
    })()
  }, [])

  const jumpToWikiFragment = useCallback((path: string): void => {
    const current = editorRef.current
    if (!current) return

    if (typeof window.markdownApi.takeWikiFragment !== 'function') return
    void window.markdownApi.takeWikiFragment(path).then((fragment) => {
      if (!fragment || filePathRef.current !== path) return
      const pos = wikiFragmentPosition(current.state.doc, fragment)
      if (pos === null) return
      const selection = TextSelection.near(current.state.doc.resolve(pos))
      current.view.dispatch(current.state.tr.setSelection(selection).scrollIntoView())
      current.view.focus()
    })
  }, [])

  const createWikiNoteAndOpen = useCallback(
    (target: string): void => {

      if (typeof window.markdownApi.createWikiNote !== 'function') return
      void window.markdownApi.createWikiNote({ target }).then((result) => {
        if (!result.ok) {
          showToast(translate('wikiLinkUnresolved', { target }), 'error')
          return
        }
        void window.markdownApi.rememberWikiFragment(result.path, result.fragment)
        void window.markdownApi.openSourcePath(result.path)

        if (filePathRef.current === result.path) jumpToWikiFragment(result.path)
      })
    },
    [jumpToWikiFragment],
  )

  const extensions = useMemo(() => {
    const controller: SlashController = {
      onOpen: setSlashState,
      onUpdate: setSlashState,
      onKeyDown: (event) => slashMenuRef.current?.handleKey(event) ?? false,
      onClose: () => setSlashState(null),
    }
    const wikiSuggestController: WikiSuggestController = {
      onOpen: setWikiSuggestState,
      onUpdate: setWikiSuggestState,
      onKeyDown: (event) => wikiSuggestMenuRef.current?.handleKey(event) ?? false,
      onClose: () => setWikiSuggestState(null),
    }
    return buildExtensions({
      slashController: controller,
      slashItems: () =>
        buildSlashItems({ insertImage: filePathRef.current ? insertImage : undefined }),
      wikiSuggestController,
      wikiLink: {
        getDocumentPath: () => filePathRef.current ?? '',
        onOpen: (path, fragment) => {
          void window.markdownApi.rememberWikiFragment(path, fragment)
          void window.markdownApi.openSourcePath(path)

          if (filePathRef.current === path) jumpToWikiFragment(path)
        },

        onUnresolved: (target, embed) => {

          if (embed) {
            showToast(translate('wikiLinkUnresolved', { target }), 'error')
            return
          }
          createWikiNoteAndOpen(wikiTargetOf(target))
        },
      },
      blockLink: {
        getDocumentPath: () => filePathRef.current ?? '',
        onCopied: (link) => showToast(translate('blockLinkCopied', { link })),
        onNothing: () => showToast(translate('blockLinkNone'), 'error'),
      },
    })
  }, [createWikiNoteAndOpen, insertImage, jumpToWikiFragment])

  const [docStats, setDocStats] = useState<{ words: number; chars: number } | null>(null)
  // Keep full-document text extraction off the typing path. Only the latest
  // source or visual update in a burst should feed the status bar.
  const statsTimer = useRef<number | undefined>(undefined)
  const updateStats = useCallback((source: Editor | string, immediate = false) => {
    window.clearTimeout(statsTimer.current)
    const refresh = () => {
      if (typeof source !== 'string' && source.isDestroyed) return
      const text = typeof source === 'string' ? source : source.getText()
      const words = countWords(text)
      // Count Unicode code points without materializing a character array.
      let chars = 0
      for (let i = 0; i < text.length; i++, chars++) {
        if (text.codePointAt(i)! > 0xffff) i++
      }
      setDocStats(prev => prev?.words === words && prev.chars === chars ? prev : { words, chars })
    }
    if (immediate) refresh()
    else {
      // Let a pending source-to-editor sync supersede the raw count first.
      const delay = typeof source === 'string' ? SOURCE_APPLY_DEBOUNCE_MS + 20 : 120
      statsTimer.current = window.setTimeout(refresh, delay)
    }
  }, [])
  useEffect(() => () => window.clearTimeout(statsTimer.current), [])

  const editor = useEditor({
    extensions,
    content: '',
    autofocus: true,
    editorProps: { attributes: { class: 'doc-editor', spellcheck: String(spellcheck) } },

    onUpdate: ({ editor: updated, transaction }) => {
      if (transaction.docChanged) {
        const previousSource = originalSourceRef.current
        restoreCompletionSource(updated)
        if (statusRef.current === 'ready' && !sourceViewOpenRef.current &&
            updated.view.hasFocus() && previousSource === originalSourceRef.current &&
            previousSource?.doc.eq(transaction.before) && previousSource.envelope.frontmatter === envelopeRef.current.frontmatter) {
          const edit = preserveVisualTypingSource(updated, previousSource.source, transaction, sourceMapRef.current)
          if (edit) {
            originalSourceRef.current = captureMarkdownSource(edit.source, envelopeRef.current, updated.state.doc)
            if (edit.map) sourceMapRef.current = edit.map
          }
        }
      }
      if (!transaction.getMeta('uiOnly')) markDirty()
      const outline = collectOutline(updated)
      setOutlineItems(prev => prev.length === outline.length && prev.every((item, i) =>
        item.pos === outline[i]!.pos && item.level === outline[i]!.level && item.text === outline[i]!.text
      ) ? prev : outline)
      updateStats(updated)
      syncSourceFromEditorRef.current()
    },
  })
  editorRef.current = editor
  filePathRef.current = filePath

  const dismissAgentSelection = useCallback(() => setAgentSelection(null), [])
  useEffect(() => {
    if (!agentSelection) return
    const timer = window.setTimeout(dismissAgentSelection, Math.max(0, agentSelection.expires - Date.now()))
    return () => window.clearTimeout(timer)
  }, [agentSelection, dismissAgentSelection])
  useEffect(() => {
    if (!editor) return
    const invalidate = ({ transaction }: { transaction: import('@tiptap/pm/state').Transaction }) => { if (transaction.docChanged) dismissAgentSelection() }
    editor.on('transaction', invalidate)
    return () => { editor.off('transaction', invalidate) }
  }, [editor, dismissAgentSelection])
  useEffect(() => {
    if (!fmOpen && lastEditingSurfaceRef.current === 'frontmatter') lastEditingSurfaceRef.current = 'visual'
    setAgentSelection(quote => quote?.surface === 'frontmatter' && !fmOpen ? null : quote)
  }, [fmOpen])
  useEffect(() => {
    localStorage.setItem('mdapp.spellcheck', spellcheck ? '1' : '0')
    editor?.setOptions({
      editorProps: { attributes: { class: 'doc-editor', spellcheck: String(spellcheck) } },
    })
  }, [editor, spellcheck])

  useEffect(() => {
    if (outlineWidth) localStorage.setItem('mdapp.outlineWidth', String(outlineWidth))
  }, [outlineWidth])
  const tiptapTarget = useMemo(() => (editor ? tiptapFindTarget(editor) : null), [editor])

  const findTarget = sourceMode ? (sourceRef.current?.findTarget() ?? null) : tiptapTarget

  useEffect(() => {
    setImageBaseDir(filePath ? dirOf(filePath) : null)
  }, [filePath])

  const loadFromPath = useCallback(
    (path: string, raw: string) => {
      visualCompletionRef.current?.invalidate()
      completionSourcesRef.current = []
      documentGenerationRef.current++
      dismissAgentSelection()
      lastEditingSurfaceRef.current = 'visual'
      sourcePaneSelectionRef.current = { from: 0, to: 0 }
      sourceBookmark.current = null
      setAuditReveal(null)
      frontmatterSelectionRef.current = { from: 0, to: 0 }
      sourceViewOpenRef.current = false
      filePathRef.current = path
      diskTextRef.current = raw
      overwriteRef.current = false
      setDiskNotice(null)
      const mode = textModeForPath(path)
      textModeRef.current = mode
      setTextMode(mode)
      if (sourceApplyTimerRef.current) clearTimeout(sourceApplyTimerRef.current)
      sourceApplyTimerRef.current = null
      pendingSourceRef.current = null
      setSourceViewOpen(false)
      if (isSourceMode(mode)) {

        const { text, format } = readSourceText(raw)
        sourceTextRef.current = text
        exactPlainSourceRef.current = { raw, normalized: text }
        sourceFormatRef.current = format
        updateStats(text, true)
        setFilePath(path)
        setFmText('')
        setFmOpen(false)
        setOutlineItems([])
        return
      }
      const envelope = parseDocText(raw)
      envelopeRef.current = envelope
      setImageBaseDir(dirOf(path))

      const body = stripLegacyFencedDivs(envelope.body)
      editor
        ?.chain()
        .setMeta('addToHistory', false)
        .setContent(body, { contentType: 'markdown' })
        .setTextSelection(1)
        .run()
      if (editor) {
        sourceMapRef.current = buildSourceMap(editor, editor.state.doc, body)
        originalSourceRef.current = captureMarkdownSource(raw, envelope, editor.state.doc)
      }
      setFilePath(path)
      const inner = frontmatterInner(envelope.frontmatter)
      setFmText(inner)
      setFmOpen(inner !== '')
    },
    [editor, dismissAgentSelection, updateStats],
  )

  useEffect(() => {
    if (!editor) return
    let cancelled = false
    void (async () => {
      try {
        const path = await window.markdownApi.consumePending()
        if (cancelled) return
        if (path) {
          const raw = await window.markdownApi.readFile(path)
          if (cancelled) return
          loadFromPath(path, raw)
          jumpToWikiFragment(path)
        } else {
          envelopeRef.current = { ...EMPTY_ENVELOPE }
        }
        statusRef.current = 'ready'
        setStatus('ready')
      } catch (err) {
        console.error('[markdown] load failed:', err)
        if (!cancelled) {
          statusRef.current = 'error'
          setStatus('error')
        }
      }
    })()
    return () => {
      cancelled = true
    }
  }, [editor, roundTripEnabled, loadFromPath, jumpToWikiFragment])

  const onFrontmatterChange = useCallback(
    (inner: string) => {
      dismissAgentSelection()
      setFmText(inner)
      envelopeRef.current.frontmatter = buildFrontmatterRaw(inner)
      markDirty()
    },
    [markDirty],
  )

  const doSaveSource = useCallback(async (mode: SaveMode): Promise<boolean> => {
    if (statusRef.current !== 'ready' || savingRef.current) return false
    if (mode !== 'saveAs' && diskNoticeRef.current && !overwriteRef.current) {

      setDiskNotice('conflict')
      return false
    }
    savingRef.current = true
    setSaveState('saving')
    const revisionAtSave = editRevision.current
    const textAtSave = sourceTextRef.current
    try {
      const exact = exactPlainSourceRef.current
      const written = exact?.normalized === textAtSave ? exact.raw : writeSourceText(textAtSave, sourceFormatRef.current)
      const result = await window.markdownApi.save({
        text: written,
        imageSources: [],
        mode,
        overwrite: mode === 'save' && overwriteRef.current,
        preserveOriginal: mode === 'saveAs' && diskNoticeRef.current !== null,
      })
      if (result.ok && 'path' in result) {
        diskTextRef.current = written
        overwriteRef.current = false
        setDiskNotice(null)

        const unchanged = editRevision.current === revisionAtSave && sourceTextRef.current === textAtSave
        setFilePath(result.path)
        if (unchanged) {
          dirtyRef.current = false
          setDirty(false)
          window.markdownApi.setDirty(false)
          setSaveState('saved')
        } else {
          dirtyRef.current = true
          setDirty(true)
          window.markdownApi.setDirty(true)
          setSaveState('idle')
        }
        return true
      }
      if (!result.ok && result.conflict) setDiskNotice('conflict')
      setSaveState(result.ok ? 'idle' : 'failed')
      return false
    } catch (err) {
      console.error('[markdown] save failed:', err)
      setSaveState('failed')
      return false
    } finally {
      savingRef.current = false
    }
  }, [])

  const currentFileText = useCallback((): string | null => {
    const current = editorRef.current
    if (!current || statusRef.current !== 'ready') return null
    return serializeMarkdown(
      envelopeRef.current,
      current.state.doc,
      () => bodyMarkdown(current),
      originalSourceRef.current,
    )
  }, [])

  const openSource = useCallback(() => {
    visualCompletionRef.current?.invalidate()
    const text = currentFileText()
    if (text === null) return
    setSourceText(text)
    const source = text.replace(/\r\n?/g, '\n')
    const current = editorRef.current!
    const mapped = mapViewSelection(current.state.doc, sourceMapRef.current, source, current.state.selection, 'visual')
    const saved = sourceBookmark.current
    const reuse = saved?.source === source && current.state.selection.from === saved.visualFrom && current.state.selection.to === saved.visualTo
    setAuditReveal(reuse ? saved : { source, ...(mapped ?? { from: 0, to: 0 }) })

    setShowFind(false)
    sourceViewOpenRef.current = true
    setSourceViewOpen(true)
  }, [currentFileText])

  const flushSource = useCallback(() => {
    if (sourceApplyTimerRef.current) clearTimeout(sourceApplyTimerRef.current)
    sourceApplyTimerRef.current = null
    const text = pendingSourceRef.current
    if (text === null) return
    pendingSourceRef.current = null
    completionSourcesRef.current = []
    const current = editorRef.current
    if (!current || statusRef.current !== 'ready') return
    const hadFrontmatter = envelopeRef.current.frontmatter !== ''
    const applied = applySourceText(current, text)
    envelopeRef.current = applied.envelope
    sourceMapRef.current = applied.sourceMap
    originalSourceRef.current = captureMarkdownSource(text, applied.envelope, current.state.doc)
    const inner = frontmatterInner(applied.envelope.frontmatter)
    setFmText(inner)
    if (inner && !hadFrontmatter) setFmOpen(true)
  }, [])

  const closeSource = useCallback(() => {
    visualCompletionRef.current?.invalidate()
    flushSource()
    const field = document.querySelector<HTMLTextAreaElement>('.source-textarea')
    const current = editorRef.current
    if (field && current) {
      const range = { from: field.selectionStart, to: field.selectionEnd }
      const visual = mapViewSelection(current.state.doc, sourceMapRef.current, field.value, range, 'source')
      if (visual && (visual.from !== current.state.selection.from || visual.to !== current.state.selection.to)) {
        current.commands.setTextSelection(visual)
        requestAnimationFrame(() => { if (!sourceViewOpenRef.current && !current.isDestroyed) current.commands.scrollIntoView() })
      }
      sourceBookmark.current = { ...range, source: field.value, scrollTop: field.scrollTop, scrollLeft: field.scrollLeft,
        visualFrom: current.state.selection.from, visualTo: current.state.selection.to }
      requestAnimationFrame(() => { if (!sourceViewOpenRef.current && !current.isDestroyed) current.view.focus() })
    }
    sourceViewOpenRef.current = false
    if (lastEditingSurfaceRef.current === 'source') {
      lastEditingSurfaceRef.current = 'visual'
    }
    setAgentSelection(quote => quote?.surface === 'source' ? null : quote)
    setSourceViewOpen(false)
  }, [flushSource])

  useEffect(() => {
    const surface = window as unknown as Record<string, unknown>
    surface.__neuproseControl = (request: { cmd: string; target?: { kind?: string; quote?: string; line?: number } }) => {
      if (statusRef.current !== 'ready') return { status: 'not_ready' }
      const plain = isSourceMode(textModeRef.current)
      const raw = plain ? sourceTextRef.current : pendingSourceRef.current ?? currentFileText()
      if (raw === null) return { status: 'not_ready' }
      const text = raw.replace(/\r\n?/g, '\n')
      if (request.cmd === 'selection') {
        const area = sourceViewOpenRef.current ? document.querySelector<HTMLTextAreaElement>('.source-textarea') : null
        const range = plain ? sourceRef.current?.selection() : area ? { from: area.selectionStart, to: area.selectionEnd } : sourcePaneSelectionRef.current
        if (range && (plain || sourceViewOpenRef.current))
          return { status: 'ok', result: { text: text.slice(range.from, range.to), ...range } }
        const state = editorRef.current?.state
        return { status: 'ok', result: { text: state?.doc.textBetween(state.selection.from, state.selection.to, '\n') ?? '' } }
      }
      const quote = request.target?.quote
      let from: number, to: number
      if (request.cmd === 'goto' && request.target?.kind === 'line') {
        const n = request.target.line, lines = text.split('\n')
        if (typeof n !== 'number' || !Number.isSafeInteger(n) || n < 1 || n > lines.length)
          return { status: 'error', error: { reason: 'out_of_range', message: 'Source line is not available.' } }
        from = lines.slice(0, n - 1).reduce((p, s) => p + s.length + 1, 0)
        to = from + lines[n - 1]!.length
      } else {
        from = quote ? text.indexOf(quote) : -1
        if (request.cmd !== 'goto' || request.target?.kind !== 'quote' || !quote || from < 0 || text.indexOf(quote, from + 1) >= 0)
          return { status: 'error', error: { reason: 'out_of_range', message: 'The passage has no unique location in this document.' } }
        to = from + quote.length
      }
      if (plain) {
        if (!sourceRef.current?.reveal(from, to)) return { status: 'not_ready' }
      } else {
        if (!sourceViewOpenRef.current) openSource()
        sourcePaneSelectionRef.current = { from, to }
        setAuditReveal({ from, to, source: text })
      }
      return { status: 'ok', result: { text: text.slice(from, to), from, to } }
    }
    return () => { delete surface.__neuproseControl }
  }, [currentFileText, openSource])

  const toggleSource = useCallback(() => {
    if (sourceViewOpenRef.current) closeSource()
    else openSource()
  }, [closeSource, openSource])

  const onSourceChange = useCallback(
    (text: string) => {
      dismissAgentSelection()
      const raw = envelopeRef.current.eol === '\r\n' ? text.replace(/\r\n/g, '\n').replace(/\n/g, '\r\n') : text
      setSourceText(raw)
      pendingSourceRef.current = raw
      updateStats(raw)
      markDirty()
      if (sourceApplyTimerRef.current) clearTimeout(sourceApplyTimerRef.current)
      sourceApplyTimerRef.current = setTimeout(flushSource, SOURCE_APPLY_DEBOUNCE_MS)
    },
    [flushSource, markDirty, updateStats],
  )

  const onSourceFocusChange = useCallback(() => {
    flushSource()
    const text = currentFileText()
    if (text !== null) setSourceText(text)
  }, [currentFileText, flushSource])

  syncSourceFromEditorRef.current = () => {
    if (!sourceViewOpenRef.current || pendingSourceRef.current !== null) return
    if (document.activeElement?.classList.contains('source-textarea')) return
    const text = currentFileText()
    if (text !== null) setSourceText(text)
  }

  useEffect(() => {
    sourceViewOpenRef.current = sourceViewOpen
  }, [sourceViewOpen])

  useEffect(() => () => clearTimeout(sourceApplyTimerRef.current ?? undefined), [])

  useEffect(() => {
    if (!editor || !window.inlineCompletion) return
    let cached: { doc: typeof editor.state.doc; pos: number; source: string; mapping: VisualSourcePosition | null } | undefined
    let prepared: { source: string; previous: string } | undefined
    const mapping = () => {
      const source = currentFileText()
      if (source === null) return null
      const doc = editor.state.doc, pos = editor.state.selection.from
      if (!cached || cached.doc !== doc || cached.pos !== pos || cached.source !== source) {
        cached = { doc, pos, source, mapping: mapVisualSourcePosition(editor, source, editor.state, sourceMapRef.current) }
      }
      return cached.mapping
    }
    const handle = attachTiptapInlineCompletion({
      editor,
      getTextBounds: (_editor, _position, element) => {
        const page = element.closest<HTMLElement>('.doc-page')
        return page ? inlineCompletionContentBox(page) : null
      },
      api: window.inlineCompletion,
      mode: 'markdown',
      closeHistory,
      allowMultiline: true,
      getDocumentKey: () => `${documentGenerationRef.current}:${filePathRef.current ?? ''}`,
      hasPriorityInteraction: () => !!slashStateRef.current || !!wikiSuggestStateRef.current,
      canSuggest: (current) => {
        if (statusRef.current !== 'ready' || isSourceMode(textModeRef.current) || sourceViewOpenRef.current) return false
        const parent = current.state.selection.$from.parent
        return parent.isTextblock && !!parent.textContent && parent.content.content.every(node => node.isText)
      },
      getContext: (current) => {
        const { $from } = current.state.selection
        const path: string[] = []
        for (let depth = 1; depth <= $from.depth; depth++) {
          const node = $from.node(depth)
          path.push(node.type.name === 'codeBlock' ? `codeBlock(${String(node.attrs.language ?? '')})` : node.type.name)
        }
        const headings: string[] = []
        for (const item of outlineItemsRef.current) {
          if (item.pos >= $from.pos) break
          headings.length = item.level - 1
          headings.push(item.text)
        }
        return `Markdown visual node path: ${path.join(' / ')}.\nHeading path: ${headings.join(' / ')}.\nContinue the current text without changing its structure.`
      },
      normalizeSuggestion: (text) => {
        const mapped = mapping()
        if (!mapped) return ''
        const context = markdownCompletionContext(mapped.body, mapped.bodyOffset)
        if (!context) return ''
        const normalized = normalizeMarkdownCompletion(text, context)
        return normalized && applyVisualSourceInsertion(editor, mapped, normalized) ? normalized : ''
      },
      prepareInsert: (current, text) => {
        const mapped = mapping()
        if (!mapped) return false
        const source = applyVisualSourceInsertion(current, mapped, text)
        if (!source) return false
        prepared = { source, previous: mapped.source }
        return true
      },
      onInsert: (current, _text, _snapshot, beforeState) => {
        if (!prepared) return
        const before = captureMarkdownSource(prepared.previous, envelopeRef.current, beforeState.doc)
        const after = captureMarkdownSource(prepared.source, envelopeRef.current, current.state.doc)
        completionSourcesRef.current = [...completionSourcesRef.current, before, after].slice(-80)
        originalSourceRef.current = after
        sourceMapRef.current = buildSourceMap(current, current.state.doc, parseDocText(prepared.source).body)
        prepared = undefined
      },
    })
    visualCompletionRef.current = handle
    return () => { handle.destroy(); if (visualCompletionRef.current === handle) visualCompletionRef.current = null }
  }, [editor, currentFileText])

  const markdownAuthorityRef = useRef<ReturnType<typeof createMarkdownWorkspaceAuthority> | null>(null)
  const insertIntoChat = (surface: 'visual' | 'plain' | 'source' | 'frontmatter', target?: HTMLElement) => {
    if (!aiSidebarEnabled || !editor || status !== 'ready' || (target && !target.isConnected)) return
    if (surface !== 'plain') lastEditingSurfaceRef.current = surface
    if (surface === 'source' || surface === 'frontmatter') {
      if (!(target instanceof HTMLTextAreaElement)) return
      const range = { from: target.selectionStart, to: target.selectionEnd }
      if (surface === 'source') sourcePaneSelectionRef.current = range
      else frontmatterSelectionRef.current = range
      if (pendingSourceRef.current !== null) flushSource()
    }
    if (surface === 'frontmatter' && target instanceof HTMLTextAreaElement && target.value !== frontmatterInner(envelopeRef.current.frontmatter)) return
    const quote = markdownAuthorityRef.current?.captureReference(surface === 'visual' ? 'prosemirror' : 'source')
    if (!quote) return
    const preview = surface === 'visual' ? markdownVisualSelectionPreview(editor, quote.from, quote.to, quote.text) : markdownSourceSelectionPreview(quote.text)
    setAgentSelection({ ...quote, surface, preview })
    setAiOpen(true)
    requestAnimationFrame(() => document.querySelector<HTMLTextAreaElement>('.ai-dock .ai-v3-textarea')?.focus())
  }
  const openSourceQuoteMenu = (event: React.MouseEvent) => {
    if (!aiSidebarEnabled || status !== 'ready' || !(event.target instanceof HTMLElement)) return
    const target = event.target
    const surface = target.closest('.cm-content') ? 'plain' : target.matches('.source-textarea') ? 'source' : target.matches('.fm-textarea') ? 'frontmatter' : undefined
    if (!surface) return
    const range = surface === 'plain' ? sourceRef.current?.selection() : target instanceof HTMLTextAreaElement ? { from: target.selectionStart, to: target.selectionEnd } : undefined
    if (!range || range.from >= range.to) return
    event.preventDefault()
    setSourceQuoteMenu({ x: event.clientX, y: event.clientY, target, surface })
  }
  const liveSource = useCallback(() => readEditorSource(
    isSourceMode(textModeRef.current)
      ? { text: sourceTextRef.current, exact: exactPlainSourceRef.current, format: sourceFormatRef.current } : null,
    pendingSourceRef.current, currentFileText,
  ), [currentFileText])

  useEffect(() => {
    if (!editor || status !== 'ready') return
    const source = liveSource
    const commit = (text: string, next?: import('@tiptap/pm/model').Node, runId?: string) => {
      if (sourceApplyTimerRef.current) clearTimeout(sourceApplyTimerRef.current)
      sourceApplyTimerRef.current = null
      pendingSourceRef.current = null
      flushSync(() => {
        if (isSourceMode(textModeRef.current)) {
          const parsed = readSourceText(text)
          sourceFormatRef.current = parsed.format
          exactPlainSourceRef.current = { raw: text, normalized: parsed.text }
          sourceRef.current?.applyText(parsed.text)
          sourceTextRef.current = parsed.text
          dismissAgentSelection()
          setSourceRev(value => value + 1)
        } else {
          if (!next) throw new Error('INVALID_ARGUMENT: native Markdown document is required')
          const envelope = parseDocText(text)
          envelopeRef.current = envelope
          sourceMapRef.current = buildSourceMap(editor, next, stripLegacyFencedDivs(envelope.body))
          originalSourceRef.current = captureMarkdownSource(text, envelope, next)
          commitMarkdownDocument(editor, next, runId)
          setFmText(frontmatterInner(envelope.frontmatter))
          setSourceText(text)
        }
        updateStats(text, true)
        markDirty()
      })
    }
    const authority = createMarkdownWorkspaceAuthority({
      getEditor: () => editorRef.current,
      mode: () => textModeRef.current,
      identity: () => `${documentGenerationRef.current}`,
      ready: () => statusRef.current === 'ready',
      source,
      hasPendingSource: () => pendingSourceRef.current !== null,
      sourceSelection: (capturedSource) => {
        const plain = isSourceMode(textModeRef.current)
        const frontmatter = !plain && lastEditingSurfaceRef.current === 'frontmatter' && fmOpenRef.current && envelopeRef.current.frontmatter !== ''
        const selection = plain ? sourceRef.current?.selection() : frontmatter ? frontmatterSelectionRef.current : sourceViewOpenRef.current && lastEditingSurfaceRef.current === 'source' ? sourcePaneSelectionRef.current : undefined
        if (!selection) return undefined
        const raw = capturedSource ?? source()
        const sourceStart = frontmatter ? raw.indexOf('\n') + 1 : plain && raw.startsWith('\uFEFF') ? 1 : 0
        const toRaw = (offset: number) => {
          let index = sourceStart
          for (let count = 0; count < offset && index < raw.length; count++) index += raw[index] === '\r' && raw[index + 1] === '\n' ? 2 : 1
          return index
        }
        return { from: toRaw(selection.from), to: toRaw(selection.to) }
      },
      envelope: () => envelopeRef.current,
      filePath: () => filePathRef.current,
      title: () =>
        (filePathRef.current
          ? filePathRef.current.replace(/^.*[/\\]/, '').replace(/\.(md|markdown|txt|json)$/i, '')
          : deriveAutoFileName(editor)) || 'Untitled',
      wiki: {
        resolveLinks: (request) => window.markdownApi.resolveWikiLinks(request),
        backlinks: (path) => window.markdownApi.wikiBacklinks(path),
      },
      commit,
      serialize: (shadow, envelope) => {
        if (!sourceMapRef.current && originalSourceRef.current) throw new AgentWorkspaceAuthorityError('CAPABILITY_UNSUPPORTED', 'Use an exact source_patch because this source has no lossless native block mapping')
        return serializeMarkdown(envelope, shadow.state.doc, () => bodyMarkdown(shadow), originalSourceRef.current)
      },
      assets: (binding, revision) => getMarkdownSourceAssets(editor, binding, revision),
      save: currentRevision => createMarkdownSaveAdapter({
        currentRevision,
        snapshot: () => {
          if (pendingSourceRef.current !== null) throw new Error('REVISION_CONFLICT: source parsing is pending')
          return { source: source(), nativeDocument: isSourceMode(textModeRef.current) ? null : editor.getJSON(), imageSources: isSourceMode(textModeRef.current) ? [] : imageSourcesFromEditor(editor), mode: textModeRef.current, identity: `${documentGenerationRef.current}`, path: filePathRef.current }
        },
        dirty: () => dirtyRef.current,
        reserve: () => {
          if (savingRef.current) throw new Error('WRITE_IN_PROGRESS: a native Markdown save is already preparing')
          savingRef.current = true
          return () => { savingRef.current = false }
        },
        acknowledge: (saved, matches) => {
          diskTextRef.current = saved.source
          overwriteRef.current = false
          setDiskNotice(null)
          flushSync(() => {
            if (matches) {
              if (isSourceMode(textModeRef.current)) exactPlainSourceRef.current = { raw: saved.source, normalized: sourceTextRef.current }
              else {
                const envelope = parseDocText(saved.source)
                envelopeRef.current = envelope
                sourceMapRef.current = buildSourceMap(editor, editor.state.doc, stripLegacyFencedDivs(envelope.body))
                originalSourceRef.current = captureMarkdownSource(saved.source, envelope, editor.state.doc)
              }
              dirtyRef.current = false
              setDirty(false)
              setSaveState('saved')
              window.markdownApi.setDirty(false)
            } else {
              dirtyRef.current = true
              setDirty(true)
              setSaveState('idle')
              window.markdownApi.setDirty(true)
            }
          })
        },
      }),
      checkpoint: {
        adapterVersion: 'markdown-native-v1',
        components: ['canonical-source', 'markdown-prosemirror', 'source-format'],
        capture: () => {
          if (pendingSourceRef.current !== null) throw new Error('REVISION_CONFLICT: source parsing is pending')
          const state = { mode: textModeRef.current, source: source(), doc: isSourceMode(textModeRef.current) ? undefined : editor.getJSON(), format: { ...sourceFormatRef.current }, envelope: { ...envelopeRef.current } }
          return { state: structuredClone(state), fingerprint: { mode: state.mode, source: state.source, doc: state.doc, format: state.format }, complete: true }
        },
        validate: value => {
          const state = value as { mode?: unknown; source?: unknown; doc?: object; format?: Partial<SourceTextFormat> }
          if (!state || state.mode !== textModeRef.current || typeof state.source !== 'string' || !state.format || typeof state.format.bom !== 'boolean' || !['\n', '\r\n'].includes(state.format.eol ?? '') || typeof state.format.trailingNewline !== 'boolean') throw new Error('CHECKPOINT_INVALID: Markdown native source state is incomplete')
          if (!isSourceMode(textModeRef.current)) {
            if (!state.doc) throw new Error('CHECKPOINT_INVALID: Markdown native body is missing')
            editor.schema.nodeFromJSON(state.doc).check()
          }
        },
        restore: value => {
          const state = value as { mode: string; source: string; doc?: object; format: SourceTextFormat }
          if (state.mode !== textModeRef.current || typeof state.source !== 'string') throw new Error('CHECKPOINT_INCOMPATIBLE: Markdown editor mode changed')
          commit(state.source, state.doc ? editor.schema.nodeFromJSON(state.doc) : undefined)
          sourceFormatRef.current = { ...state.format }
        },
      },
    })
    markdownAuthorityRef.current = authority
    const unsubscribe = window.agentWorkspace
      ? registerAgentWorkspaceAuthority(
          window.agentWorkspace,
          authority.handler,
          () => authority.dispose(),
        )
      : undefined
    return () => { setAgentSelection(null); setSourceQuoteMenu(null); unsubscribe?.(); authority.dispose(); if (markdownAuthorityRef.current === authority) markdownAuthorityRef.current = null }

    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editor, status, liveSource, updateStats])

  const doSave = useCallback(
    async (mode: SaveMode, suggestedName?: string, proposedName?: string): Promise<boolean> => {
      if (sourceMode) return doSaveSource(mode)
      flushSource()
      const current = editorRef.current
      if (!current || statusRef.current !== 'ready' || savingRef.current) return false
      if (mode !== 'saveAs' && diskNoticeRef.current && !overwriteRef.current) {
        setDiskNotice('conflict')
        return false
      }
      savingRef.current = true
      setSaveState('saving')
      try {

        const revisionAtSave = editRevision.current
        const docAtSave = current.state.doc
        const fmAtSave = envelopeRef.current.frontmatter
        const sourceAtSave = originalSourceRef.current
        let body: string | undefined
        const text = serializeMarkdown(
          envelopeRef.current,
          current.state.doc,
          () => (body = bodyMarkdown(current)),
          sourceAtSave,
        )
        const imageSources = imageSourcesFromEditor(current)

        const defaultName = await proposedSaveName(current, {
          filePath: filePathRef.current,
          suggestedName,
          proposedName,
        })
        const result = await window.markdownApi.save({
          text,
          imageSources,
          mode,
          suggestedName,
          overwrite: mode === 'save' && overwriteRef.current,
          preserveOriginal: mode === 'saveAs' && diskNoticeRef.current !== null,
          ...(defaultName ? { defaultName } : {}),
        })
        if (result.ok && 'path' in result) {
          diskTextRef.current = result.writtenText ?? text
          overwriteRef.current = false
          setDiskNotice(null)

          invalidateWikiHeads()
          const unchanged =
            editRevision.current === revisionAtSave && pendingSourceRef.current === null &&
            editorRef.current?.state.doc === docAtSave &&
            envelopeRef.current.frontmatter === fmAtSave

          if (result.imageRewrites?.length) originalSourceRef.current = undefined
          if (result.imageRewrites?.length && editorRef.current) {
            applyImageRewrites(editorRef.current, result.imageRewrites)
          }

          // A stale acknowledgement must not replace the current editor's map.
          // It remains the base for splicing newer edits, including unchanged markup
          // that ProseMirror cannot serialize verbatim.
          if (unchanged) {
            sourceMapRef.current = result.writtenText === undefined
              ? buildSourceMap(current, docAtSave, body ?? stripLegacyFencedDivs(parseDocText(text).body))
              : buildSourceMap(current, current.state.doc, stripLegacyFencedDivs(parseDocText(result.writtenText).body))
          }
          if (
            unchanged &&
            sourceAtSave?.source === text &&
            result.writtenText !== undefined &&
            editorRef.current
          ) {
            originalSourceRef.current = captureMarkdownSource(
              result.writtenText,
              envelopeRef.current,
              editorRef.current.state.doc,
            )
          }
          setImageBaseDir(dirOf(result.path))
          setFilePath(result.path)
          if (unchanged) {
            dirtyRef.current = false
            setDirty(false)
            window.markdownApi.setDirty(false)
            setSaveState('saved')
          } else {

            dirtyRef.current = true
            setDirty(true)
            window.markdownApi.setDirty(true)
            setSaveState('idle')
          }
          return true
        }
        if (!result.ok && result.conflict) setDiskNotice('conflict')
        setSaveState(result.ok ? 'idle' : 'failed')
        return false
      } catch (err) {
        console.error('[markdown] save failed:', err)
        setSaveState('failed')
        return false
      } finally {
        savingRef.current = false
      }
    },
    [flushSource, sourceMode, doSaveSource],
  )

  const reloadFromDisk = useCallback(
    (path: string, raw: string) => {
      const current = editorRef.current
      const caret = current?.state.selection.from ?? 1
      const scrollTop = scrollRef.current?.scrollTop ?? 0

      statusRef.current = 'loading'
      try {
        loadFromPath(path, raw)
        if (isSourceMode(textModeForPath(path))) sourceRef.current?.setDoc(readSourceText(raw).text)
      } finally {
        statusRef.current = 'ready'
      }
      if (current && !isSourceMode(textModeForPath(path))) {
        current
          .chain()
          .setMeta('addToHistory', false)
          .setMeta('uiOnly', true)
          .setTextSelection(Math.min(caret, current.state.doc.content.size))
          .run()
      }
      requestAnimationFrame(() => {
        if (scrollRef.current) scrollRef.current.scrollTop = scrollTop
      })
      dirtyRef.current = false
      setDirty(false)
      window.markdownApi.setDirty(false)
      setSaveState('idle')
    },
    [loadFromPath],
  )

  const reloadNow = useCallback(async () => {
    const path = filePathRef.current
    if (!path) return
    try {
      window.markdownApi.ackFileChangedOnDisk()
      reloadFromDisk(path, await window.markdownApi.readFile(path))
    } catch (err) {
      console.error('[markdown] reload from disk failed:', err)
    }
  }, [reloadFromDisk])

  const keepMine = useCallback(() => {
    overwriteRef.current = true
    setDiskNotice(null)
    window.markdownApi.ackFileChangedOnDisk()
  }, [])

  const overwriteNow = useCallback(() => {
    overwriteRef.current = true
    setDiskNotice(null)
    void doSave('save')
  }, [doSave])

  const runExport = useCallback(
    async (format: ExportFormat, outPath?: string) => {

      if (sourceMode) return false
      flushSource()
      const current = editorRef.current
      if (!current || statusRef.current !== 'ready') return false
      const suggestedName =
        (filePathRef.current
          ? filePathRef.current.replace(/^.*[/\\]/, '').replace(/\.(md|markdown)$/i, '')
          : deriveAutoFileName(current)) || 'Untitled'
      if (format === 'png') {
        if (exportingImagesRef.current) return false
        exportingImagesRef.current = true
        setImageExportStatus({ key: 'appExportingImages' })
        try {
          const html = buildPrintHtml(current.view.dom, suggestedName)
          await document.fonts.ready
          await Promise.all(
            [
              ...current.view.dom.querySelectorAll<HTMLImageElement>(
                'img[src]:not(.ProseMirror-separator)',
              ),
            ].map((image) => image.decode().catch(() => {})),
          )
          const result = await exportImages(
            html,
            suggestedName,
            (count) => setImageExportStatus({ key: 'appExportImagesProgress', params: { count } }),
          )
          if (!result.ok) throw new Error(result.error)
          if ('canceled' in result) {
            setImageExportStatus(null)
            return false
          }
          setImageExportStatus({
            key: 'appExportImagesDone',
            params: { count: result.count ?? 0, dir: result.path },
          })
          return true
        } catch (err) {
          setImageExportStatus({
            key: 'appExportImagesFailed',
            params: { error: err instanceof Error ? err.message : String(err) },
          })
          return false
        } finally {
          exportingImagesRef.current = false
        }
      }
      try {
        if (format === 'pdf') {
          const html = buildPrintHtml(current.view.dom, suggestedName)
          const result = await window.markdownApi.exportPdf({
            html,
            suggestedName,
            ...(outPath ? { outPath } : {}),
          })
          if (!result.ok) showToast(result.error, 'error')
          return result.ok && !('canceled' in result)
        }
        const loadImage = async (src: string) => {
          const data = decodeImageDataUrl(src) ?? (await window.markdownApi.readImage(src))
          return data ? toDocxImage(data, DOCX_MAX_IMAGE_PX) : null
        }
        const rasterizeDiagram = async (source: string, language: DiagramLanguage) => {
          const result = await renderDiagram(language, source)
          return result.ok ? diagramSvgToPng(result.svg, DOCX_MAX_IMAGE_PX) : null
        }
        const bytes = await exportDocxBytes(current.getJSON(), loadImage, rasterizeDiagram)
        const result = await window.markdownApi.exportDocx({
          base64: bytesToBase64(bytes),
          suggestedName,
          mode: format === 'docs' ? 'openInDocs' : 'dialog',
        })
        if (!result.ok) showToast(result.error, 'error')
        return result.ok && !('canceled' in result)
      } catch (err) {
        console.error('[markdown] export failed:', err)
        return false
      }
    },
    [sourceMode, flushSource],
  )

  const headlessExportStartedRef = useRef(false)
  useEffect(() => {
    if (headlessExportStartedRef.current) return
    headlessExportStartedRef.current = true
    void (async () => {
      const outPath = await window.markdownApi.consumeHeadlessExport()
      if (!outPath) return
      const report = await runHeadlessRendererExport(
        outPath,
        () =>
          pollUntilReady(() => {
            if (statusRef.current === 'error') throw new Error('the input document did not open')
            return statusRef.current === 'ready'
          }, 'no document opened'),
        (target) => runExport('pdf', target),
      )
      window.markdownApi.headlessExportDone(report)
    })()
  }, [runExport])

  const sourceHistory = useMemo(
    () => ({
      canUndo: sourceRef.current?.canUndo() ?? false,
      canRedo: sourceRef.current?.canRedo() ?? false,
      undo: () => {
        sourceRef.current?.undo()
        sourceRef.current?.focus()
      },
      redo: () => {
        sourceRef.current?.redo()
        sourceRef.current?.focus()
      },
    }),

    // eslint-disable-next-line react-hooks/exhaustive-deps
    [sourceRev, sourceMode],
  )

  const printingRef = useRef(false)
  const printDoc = useCallback(async () => {
    if (!sourceMode) flushSource()
    const current = editorRef.current
    if (!current || statusRef.current !== 'ready' || printingRef.current) return
    printingRef.current = true
    const title =
      (filePathRef.current
        ? filePathRef.current.replace(/^.*[/\\]/, '').replace(/\.(md|markdown|txt|json)$/i, '')
        : deriveAutoFileName(current)) || 'Untitled'
    let printRoot: HTMLElement = current.view.dom
    if (sourceMode) {
      printRoot = document.createElement('div')
      const pre = document.createElement('pre')
      pre.textContent = sourceTextRef.current
      printRoot.appendChild(pre)
    }
    const frame = document.createElement('iframe')
    frame.style.position = 'fixed'
    frame.style.right = '100%'
    frame.style.bottom = '100%'
    frame.style.width = '0'
    frame.style.height = '0'
    frame.style.border = '0'
    try {
      await new Promise<void>((resolve) => {
        frame.onload = () => resolve()
        frame.srcdoc = buildPrintHtml(printRoot, title)
        document.body.appendChild(frame)
      })
      const fdoc = frame.contentDocument
      const fwin = frame.contentWindow
      if (!fdoc || !fwin) return

      const pageStyle = fdoc.createElement('style')
      pageStyle.textContent = '@page { margin: 0.6in; }'
      fdoc.head.appendChild(pageStyle)
      await Promise.all([...fdoc.images].map((img) => img.decode().catch(() => {})))

      await new Promise<void>((resolve) => {
        fwin.addEventListener('afterprint', () => resolve())
        fwin.print()
      })
    } catch (err) {
      console.error('[markdown] print failed:', err)
    } finally {
      frame.remove()
      printingRef.current = false
    }
  }, [sourceMode, flushSource])

  useEffect(() => {
    const offExport = window.markdownApi.onExportRequest((format) => void runExport(format))
    const offPrint = window.markdownApi.onPrintRequest(() => void printDoc())
    return () => {
      offExport()
      offPrint()
    }
  }, [runExport, printDoc])

  const openFind = useCallback((replace: boolean) => {
    if (statusRef.current !== 'ready') return
    setShowFind(true)
    setFindFocus((f) => ({ field: replace ? 'replace' : 'find', nonce: f.nonce + 1 }))
  }, [])

  useEffect(() => {
    const offSave = window.markdownApi.onSaveRequest((mode) => {
      void (async () => {

        while (savingRef.current) {
          await new Promise((resolve) => setTimeout(resolve, 50))
        }
        window.markdownApi.sendSaveRequestAck(await doSave(mode))
      })()
    })

    const offReadText = window.markdownApi.onReadTextRequest(() => {
      const current = editorRef.current
      if (!current || statusRef.current !== 'ready') return
      try {
        window.markdownApi.sendReadTextResult({ text: liveSource() })
      } catch (err) {
        window.markdownApi.sendReadTextResult({
          error: err instanceof Error ? err.message : String(err),
        })
      }
    })
    const offClose = window.markdownApi.onCloseSaveRequest(() => {
      void (async () => {

        while (savingRef.current) {
          await new Promise((resolve) => setTimeout(resolve, 50))
        }

        // Count a pending source-to-visual flush before taking the close checkpoint.
        flushSource()
        const safe = await saveBeforeClose(
          () => editRevision.current,
          () => dirtyRef.current || pendingSourceRef.current !== null,
          () => doSave('save'),
        )
        window.markdownApi.sendCloseSaveResult(safe)
      })()
    })
    const offDisk = window.markdownApi.onFileChangedOnDisk((changedPath) => {

      let awaitingUser = false
      let adopted: { path: string; text: string } | undefined
      void (async () => {
        try {
          if (changedPath !== filePathRef.current || statusRef.current !== 'ready') return
          const raw = await window.markdownApi.readFile(changedPath, true)
          if (changedPath !== filePathRef.current || raw === diskTextRef.current) return
          const dirtyNow = dirtyRef.current || savingRef.current
          if (dirtyNow) {
            setDiskNotice('changed')
            awaitingUser = true
            return
          }
          reloadFromDisk(changedPath, raw)
          adopted = { path: changedPath, text: raw }
        } catch (err) {
          console.error('[markdown] reload after external change failed:', err)
        } finally {
          if (!awaitingUser) window.markdownApi.ackFileChangedOnDisk(adopted)
        }
      })()
    })
    const offRenamed = window.markdownApi.onFileRenamed((newPath) => {

      const action = renameAction(filePathRef.current, newPath, dirtyRef.current)
      if (action === 'keep') {
        setFilePath(newPath)
        return
      }
      if (action === 'block-dirty') {
        showToast(t('renameNeedsSave'), 'error')
        return
      }
      void (async () => {
        try {
          const raw = await window.markdownApi.readFile(newPath)

          loadFromPath(newPath, raw)
        } catch (err) {
          console.error('[markdown] reload after rename failed:', err)
        }
      })()
    })
    const onKeyDown = (event: KeyboardEvent) => {
      if (!(event.metaKey || event.ctrlKey) || event.altKey) return
      const key = event.key.toLowerCase()
      if (key === 's') {
        event.preventDefault()
        void doSave(event.shiftKey ? 'saveAs' : 'save')
      } else if (key === 'p' && !event.shiftKey) {
        event.preventDefault()
        void printDoc()
      } else if (key === 'f' && !event.shiftKey) {
        event.preventDefault()
        openFind(false)
      } else if (key === 'h' && !event.shiftKey) {

        event.preventDefault()
        openFind(true)
      } else if (key === 'e' && !event.shiftKey) {

        event.preventDefault()
        toggleSource()
      } else if (key === '=' || key === '+') {
        event.preventDefault()
        zoomIn()
      } else if (key === '-' || key === '_') {
        event.preventDefault()
        zoomOut()
      } else if (key === '0') {
        event.preventDefault()
        setZoom(100)
      }
    }
    window.addEventListener('keydown', onKeyDown, true)
    return () => {
      offSave()
      offReadText()
      offClose()
      offDisk()
      offRenamed()
      window.removeEventListener('keydown', onKeyDown, true)
    }
  }, [doSave, printDoc, zoomIn, zoomOut, openFind, toggleSource, loadFromPath, reloadFromDisk, liveSource, flushSource, t])

  useEffect(() => {
    const onWheel = (event: WheelEvent) => {
      if (!event.ctrlKey && !event.metaKey) return
      if (!(event.target as HTMLElement | null)?.closest?.('.editor-scroll')) return
      event.preventDefault()
      setZoom((value) => Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, value - event.deltaY * 0.6)))
    }
    window.addEventListener('wheel', onWheel, { passive: false })
    return () => window.removeEventListener('wheel', onWheel)
  }, [])

  useEffect(() => {
    rememberAiPanelOpen('mdapp.showAi', aiOpen)
  }, [aiOpen])

  useEffect(() => {
    if (!autoSave || !filePath) return
    const tick = () => {
      if (!dirtyRef.current) return
      if (editorRef.current?.view.composing) return
      void doSave('save')
    }
    const id = window.setInterval(tick, 30_000)
    window.addEventListener('blur', tick)
    return () => {
      window.clearInterval(id)
      window.removeEventListener('blur', tick)
    }
  }, [autoSave, filePath, doSave])

  const queueUpdate = useCallback(
    (qid: string, instruction: string): void =>
      setEditQueue((queue) => queue.map((i) => (i.qid === qid ? { ...i, instruction } : i))),
    [],
  )
  const queueRemove = useCallback((qid: string): void => {
    if (editorRef.current) removeQueueAnchors(editorRef.current, [qid])
    setEditQueue((queue) => queue.filter((i) => i.qid !== qid))
  }, [])
  const queueClear = useCallback((): void => {
    if (editorRef.current) clearQueueAnchors(editorRef.current)
    setEditQueue([])
  }, [])

  const queueConsume = useCallback((qids: string[]): void => {
    if (editorRef.current) removeQueueAnchors(editorRef.current, qids)
    setEditQueue((queue) => queue.filter((i) => !qids.includes(i.qid)))
  }, [])
  const queueFocus = useCallback((qid: string): void => {
    const current = editorRef.current
    if (!current) return
    const selection = selectionForAnchor(current, qid)
    if (!selection) return
    current.view.dispatch(current.state.tr.setSelection(selection).scrollIntoView())
    current.view.focus()
  }, [])

  const jumpToOutline = useCallback((pos: number): void => {
    const current = editorRef.current
    if (!current) return
    // Dragging the outline divider can clear the DOM selection. ProseMirror
    // only scrolls a selection whose focus node is already inside the editor.
    current.view.focus()
    const selection = TextSelection.near(current.state.doc.resolve(pos))
    current.view.dispatch(current.state.tr.setSelection(selection).scrollIntoView())
  }, [])
  const aiDeps: MarkdownAiDeps = {
    getEditor: () => editorRef.current,

    getFrontmatter: () => frontmatterInner(envelopeRef.current.frontmatter),
    setFrontmatter: (inner) => {
      onFrontmatterChange(inner)
      setFmOpen(inner.trim() !== '')
    },

    getSnapshot: () => ({
      body: editorRef.current ? bodyMarkdown(editorRef.current) : '',
      frontmatter: envelopeRef.current.frontmatter,
    }),
    restoreSnapshot: (snapshot) => {
      const current = editorRef.current
      if (!current) return
      envelopeRef.current.frontmatter = snapshot.frontmatter
      const inner = frontmatterInner(snapshot.frontmatter)
      setFmText(inner)
      setFmOpen(inner !== '')
      current.commands.setContent(snapshot.body, { contentType: 'markdown' })
      sourceMapRef.current = buildSourceMap(current, current.state.doc, snapshot.body)
      markDirty()
    },
    onRunDone: (mutated) => {

      if (!mutated || filePathRef.current || !editorRef.current) return
      const name = deriveAutoFileName(editorRef.current)
      if (name) void doSave('save', name)
    },
  }

  const fileName = filePath ? filePath.replace(/^.*[/\\]/, '') : null
  const statusText =
    saveState === 'saving'
      ? t('saving')
      : saveState === 'failed'
        ? t('saveFailed')
        : dirty
          ? t('unsaved')
          : saveState === 'saved'
            ? t('savedOk')
            : ''

  const findStrings: FindPanelStrings = {
    findPlaceholder: t('findPlaceholder'),
    replacePlaceholder: t('replacePlaceholder'),
    matchCase: t('matchCase'),
    wholeWord: t('wholeWord'),
    noResults: t('noResults'),
    prevMatch: t('prevMatch'),
    nextMatch: t('nextMatch'),
    closeEsc: t('closeEsc'),
    replace: t('replace'),
    replaceAll: t('replaceAll'),
  }

  if (status === 'error') {
    return (
      <div className="app">
        <div className="center-note">{t('loadError')}</div>
      </div>
    )
  }

  return (
    <div className="app">
      <Ribbon
        editor={editor}
        disabled={status !== 'ready'}
        dirty={dirty}
        onSave={() => void doSave('save')}
        onSaveAs={() => void doSave('saveAs')}
        onFind={() => openFind(false)}
        autoSave={autoSave}
        onToggleAutoSave={setAutoSave}
        imageEnabled={Boolean(filePath)}
        mdTheme={mdTheme}
        onMarkdownTheme={pickMarkdownTheme}
        onInsertImage={insertImage}
        onImageHost={() => setImageHostOpen(true)}
        frontmatterOpen={fmOpen}
        onToggleFrontmatter={() => setFmOpen((v) => !v)}
        sourceViewOpen={sourceViewOpen}
        onToggleSource={toggleSource}
        outlineOpen={outlineOpen}
        onToggleOutline={() => setOutlineOpen((v) => !v)}
        hasOutline={outlineItems.length > 0}
        backlinksOpen={backlinksOpen}
        tagsOpen={tagsOpen}
        onToggleBacklinks={() => setBacklinksOpen((v) => !v)}
        onToggleTags={() => setTagsOpen((v) => !v)}
        onOpenGraph={() => setGraphOpen(true)}
        onCheckResources={() => {
          const source = pendingSourceRef.current ?? currentFileText()
          if (source !== null) setAudit({ source, generation: documentGenerationRef.current })
        }}
        onCopyBlockLink={() => editor?.commands.copyBlockLink()}
        spellcheck={spellcheck}
        onToggleSpellcheck={() => setSpellcheck((v) => !v)}
        sourceMode={sourceMode}
        sourceHistory={sourceMode ? sourceHistory : undefined}
        aiOpen={aiOpen}
        onToggleAi={() => setAiOpen((v) => !v)}
        onAiPreset={(text) => {
          setAiOpen(true)
          setAiPreset((prev) => ({ text, nonce: (prev?.nonce ?? 0) + 1 }))
        }}
        redactEnabled={redactEnabled}
        onToggleRedact={(on) => {
          setRedactEnabled(on)
          localStorage.setItem('mdapp.redact', on ? '1' : '0')
        }}
      />
      {status === 'loading' && <div className="center-note">{t('loading')}</div>}
      {audit && audit.generation === documentGenerationRef.current && editor &&
        <ResourceCheckDialog editor={editor} source={audit.source} onClose={() => setAudit(null)} onLocate={issue => {
          const current = pendingSourceRef.current ?? currentFileText()
          if (current === null) { setAudit(null); return }
          if (current !== audit.source) { setAudit({ source: current, generation: documentGenerationRef.current }); return }
          setAudit(null)
          if (!sourceViewOpenRef.current) openSource()
          setAuditReveal({ from: issue.from, to: issue.to, source: current.replace(/\r\n?/g, '\n') })
        }} />}
      <div className="app-main" onContextMenu={openSourceQuoteMenu} style={status === 'ready' ? undefined : { display: 'none' }}>
        <div className={`ai-dock${aiOpen ? '' : ' collapsed ai-dock-off'}`}>
          {/* mounted only after the file is loaded so chat history resolves against the real path */}
          {status === 'ready' && (
            <AiPanel
              open={aiOpen}
              hideRail
              deps={aiDeps}
              focusToken={agentSelection?.focusToken}
              selectedText={agentSelection?.text ?? null}
              selectionPreview={agentSelection?.preview}
              onDismissSelection={dismissAgentSelection}
              filePath={filePath}
              preset={aiPreset}
              onCollapse={() => setAiOpen(false)}
              editQueue={editQueue}
              onQueueEditInstruction={queueUpdate}
              onQueueRemove={queueRemove}
              onQueueClear={queueClear}
              onQueueFocus={queueFocus}
              onQueueConsume={queueConsume}
            />
          )}
        </div>
        {outlineOpen && !sourceMode && (
          <OutlinePane
            items={outlineItems}
            onJump={jumpToOutline}
            width={outlineWidth}
            onResize={setOutlineWidth}
          />
        )}
        {backlinksOpen && !sourceMode && (
          <BacklinksPane
            path={filePath}
            onOpen={(path) => void window.markdownApi.openSourcePath(path)}
          />
        )}
        {tagsOpen && !sourceMode && (
          <TagsPane onOpen={(path) => void window.markdownApi.openSourcePath(path)} />
        )}
        <div className="app-content">
          {diskNotice && (
            <div className="disk-notice" role="status">
              <span>{t(diskNotice === 'changed' ? 'diskChangedMsg' : 'diskConflictMsg')}</span>
              <button type="button" onClick={() => void doSave('saveAs')}>
                {t('saveAs')}
              </button>
              <button type="button" onClick={() => void reloadNow()}>
                {t('diskReload')}
              </button>
              <button type="button" onClick={diskNotice === 'changed' ? keepMine : overwriteNow}>
                {t(diskNotice === 'changed' ? 'diskKeepMine' : 'diskOverwrite')}
              </button>
            </div>
          )}
          {showFind && findTarget && (
            <FindPanel
              target={findTarget}
              strings={findStrings}
              onClose={() => setShowFind(false)}
              focusRequest={findFocus}
            />
          )}
          {/* Two different things, three branches. A .txt/.json has no block
              document behind it at all, so its source text replaces the canvas
              outright. The markdown source view is a different case: there the
              editor still owns a live ProseMirror view, and unmounting
              EditorContent tears it down, so the canvas stays mounted and only
              hidden while SourcePane sits beside it. */}
          {sourceMode ? (
            <div
              className="source-editor"
            >
              <MdStreamHud />
              <PlainTextEditor
                ref={sourceRef}
                initialText={sourceTextRef.current}
                mode={textMode === 'json' ? 'json' : 'plain'}
                spellcheck={spellcheck}
                onChange={(text) => {
                  dismissAgentSelection()
                  sourceTextRef.current = text
                  setSourceRev((n) => n + 1)
                  markDirty()
                }}
              />
            </div>
          ) : (
            <>
              <div
                className={`editor-scroll${sourceViewOpen ? ' source-off' : ''}`}
                ref={scrollRef}
              >
                <div
                  className="doc-page"
                  style={{ zoom: zoom / 100 }}
                  onFocusCapture={(event) => {
                    const target = event.target
                    if (target instanceof HTMLTextAreaElement && target.classList.contains('fm-textarea')) {
                      const { selectionStart: from, selectionEnd: to } = target
                      frontmatterSelectionRef.current = { from, to }
                      lastEditingSurfaceRef.current = 'frontmatter'
                    }
                  }}
                >
                  {fmOpen && <FrontmatterPanel value={fmText} onChange={onFrontmatterChange} onSelectionChange={(from, to) => { frontmatterSelectionRef.current = { from, to }; lastEditingSurfaceRef.current = 'frontmatter' }} />}
                  <EditorContent editor={editor} onFocusCapture={() => { lastEditingSurfaceRef.current = 'visual' }}
                    onMouseDownCapture={preserveAuthoredCitationSelection}
                    onClickCapture={event => {
                      const link = (event.target as HTMLElement).closest('a[href]')
                      if (link && (event.ctrlKey || event.metaKey || event.detail === 0) &&
                          openAuthoredCitation(link.getAttribute('href') ?? '', message => showToast(message, 'error'))) event.preventDefault()
                    }} />
                </div>
              </div>
              {sourceViewOpen && (
                <SourcePane
                  reveal={auditReveal}
                  value={sourceText}
                  onChange={onSourceChange}
                  documentKey={() => `${documentGenerationRef.current}:${filePathRef.current ?? ''}`}
                  onFocusChange={() => {
                    const field = document.activeElement
                    if (field instanceof HTMLTextAreaElement && field.classList.contains('source-textarea')) {
                      const { selectionStart: from, selectionEnd: to } = field
                      sourcePaneSelectionRef.current = { from, to }
                      lastEditingSurfaceRef.current = 'source'
                    }
                    onSourceFocusChange()
                  }}
                  onSelectionChange={(from, to) => { sourcePaneSelectionRef.current = { from, to }; lastEditingSurfaceRef.current = 'source' }}
                />
              )}
            </>
          )}
          <footer className="status-bar">
            <div className="status-left">
              {imageExportStatus && (
                <span className="status-item status-export" role="status">
                  {t(imageExportStatus.key, imageExportStatus.params)}
                </span>
              )}
              {fileName && <span className="status-item status-file">{fileName}</span>}
              {fileName && docStats && (
                <span className="status-item status-stats">
                  {t('statusWords', { n: docStats.words })} ·{' '}
                  {t('statusChars', {
                    n: docStats.chars,
                  })}
                </span>
              )}
            </div>
            <div className="status-right">
              {statusText && (
                <span className={`status-save status-${saveState}`}>{statusText}</span>
              )}
              <button
                type="button"
                className="zoom-btn"
                aria-label={t('zoomOut')}
                onClick={zoomOut}
                disabled={zoom <= MIN_ZOOM}
              >
                −
              </button>
              <input
                className="zoom-slider"
                type="range"
                min={MIN_ZOOM}
                max={MAX_ZOOM}
                step={ZOOM_STEP}
                value={Math.round(zoom)}
                aria-label={t('zoom')}
                onChange={(event) => setZoom(Number(event.target.value))}
              />
              <button
                type="button"
                className="zoom-btn"
                aria-label={t('zoomIn')}
                onClick={zoomIn}
                disabled={zoom >= MAX_ZOOM}
              >
                +
              </button>
              <span className="zoom-value">{Math.round(zoom)}%</span>
            </div>
          </footer>
        </div>
      </div>
      {!sourceMode && (
        <SlashMenu ref={slashMenuRef} state={slashState} onDismiss={() => setSlashState(null)} />
      )}
      {!sourceMode && (
        <WikiSuggestMenu
          ref={wikiSuggestMenuRef}
          state={wikiSuggestState}
          onDismiss={() => setWikiSuggestState(null)}
        />
      )}
      {sourceQuoteMenu && <ContextMenu keepFocus x={sourceQuoteMenu.x} y={sourceQuoteMenu.y} onClose={() => setSourceQuoteMenu(null)} items={[
        { id: 'insert-into-chat', label: insertIntoChatLabel(lang), onSelect: () => insertIntoChat(sourceQuoteMenu.surface, sourceQuoteMenu.target) },
        { type: 'separator' },
        ...(['cut', 'copy', 'paste', 'selectAll'] as const).map(command => ({
          id: command, label: t(command), onSelect: () => {
            if (sourceQuoteMenu.surface === 'plain') sourceRef.current?.focus()
            else sourceQuoteMenu.target.focus()
            if (command === 'paste' && !document.execCommand('paste')) {
              const field = document.activeElement
              void navigator.clipboard.readText().then(text => {
                if (field === document.activeElement) document.execCommand('insertText', false, text)
              }).catch(() => {})
            } else if (command !== 'paste') document.execCommand(command)
          },
        })),
      ]} />}
      <RedactMenu editor={editor} enabled={redactEnabled && !sourceMode} onInsertIntoChat={aiSidebarEnabled ? () => insertIntoChat('visual') : undefined} />
      {!sourceMode && (
        <EditorContextMenu
          editor={editor}
          disabled={status !== 'ready' || sourceViewOpen}
          onInsertIntoChat={aiSidebarEnabled ? () => insertIntoChat('visual') : undefined}
          imageEnabled={Boolean(filePath)}
          onInsertImage={insertImage}
          onImageHost={() => setImageHostOpen(true)}
          onFind={() => openFind(false)}
          onCopyBlockLink={() => editor?.commands.copyBlockLink()}
          onViewImage={(src) => setViewImage(src)}
          onSaveImageAs={(src) => void window.markdownApi.saveImageAs(src)}
        />
      )}
      <ToastHost />
      {graphOpen && (
        <GraphView
          current={filePath}
          onClose={() => setGraphOpen(false)}
          onOpen={(path) => {
            setGraphOpen(false)
            void window.markdownApi.openSourcePath(path)
          }}
        />
      )}
      {imageHostOpen && (
        <ImageHostDialog onClose={() => setImageHostOpen(false)} onSaved={() => {}} />
      )}
      {viewImage && (
        <ImageViewer
          src={viewImage}
          lang={lang}
          labels={{
            zoomIn: t('zoomIn'),
            zoomOut: t('zoomOut'),
            actualSize: t('imageActualSize'),
            fitToWindow: t('imageFitWindow'),
            save: t('saveImageAs'),
            close: t('closeEsc'),
          }}
          onClose={() => setViewImage(null)}
          onSave={() => void window.markdownApi.saveImageAs(viewImage)}
        />
      )}
      {!sourceMode && <TableMenu editor={editor} scrollRef={scrollRef} zoom={zoom} />}
    </div>
  )
}
