import {
  VIEWPORT_SAFE_MARGIN, V2Icon, clampMenuPosition, clampSubmenuPosition,
  useDismissablePopover, useEscapeToClose,
} from '@neuprose/ui'
import {
  createContext,
  useCallback,
  useContext,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type ReactNode,
} from 'react'
import { createPortal } from 'react-dom'
import type { Editor } from '@tiptap/core'
import type { Command } from '@tiptap/pm/state'
import { NodeSelection, TextSelection } from '@tiptap/pm/state'
import {
  addColumnAfter,
  addColumnBefore,
  addRowAfter,
  addRowBefore,
  deleteRow,
  deleteTable,
  mergeCells,
  splitCell,
} from '@tiptap/pm/tables'
import { platformShortcuts } from '@neuprose/i18n'
import { redactTextBetween, type RedactableNode } from '../ai/redact-view'
import type { TextboxDisplay } from '@neuprose/docx-engine'

import { useI18n, type StringKey } from '../i18n/locale'
import { wordRangeAtCaret } from '../editor/comments'
import {
  bringForward,
  bringToFront,
  sendBackward,
  sendToBack,
  setFloatingWrap,
  shapeWrapOf,
} from '../editor/floating-z-order'
import { pasteFromClipboard } from '../editor/paste-actions'
import { setTableAutoFit } from '../editor/table-properties'
import { distributeSelectedColumns } from '../editor/table-sizing'
import {
  deleteTableColumn,
  distributeRowsEvenly,
  inTableOrSelected,
  selectTablePart,
  enterSelectedTable,
  setCellAlignment,
  setCellTextDirection,
  splitTableAtSelection,
  type CellHAlign,
  type CellTextDirection,
  type CellVAlign,
  type TableSelectKind,
} from '../editor/table-ops'
import type { TableDialogKind } from './TableDialogs'
import { IconCellAlign } from './table-icons'
import { spellcheckEnabled } from '../spellcheck-pref'
import { applySpellingSuggestion } from '../editor/spell-replace'
import { linkRangeAt, linkTarget, removeLink } from '../editor/link-actions'
import { fieldRangeAt, toggleFieldCodes, type FieldRange } from '../editor/field-codes'
import { hasRedactionIn } from '../editor/redaction'
import type { SpellLanguages } from '../../shared/ipc'
import { TRANSLATE_LANGS, appLangKey } from './translate-langs'
import type { RevisionRange } from '../editor/revisions'

export { FontDialog } from './FontDialog'

export interface ContextMenuState {
  x: number
  y: number

  imageSrc?: string | null

  seq?: number

  pos?: number | null

  spell?: { word: string; suggestions: string[] } | null

  link?: { href: string; toc?: boolean; tocTitle?: string } | null

  commentId?: string | null

  balloon?: boolean
}

interface EditorContextMenuProps {
  editor: Editor
  menu: ContextMenuState
  onClose: () => void
  onFontDialog: () => void
  onParagraphDialog: () => void
  onLink: () => void
  onNewComment: () => void
  onViewImage: (src: string) => void
  onSaveImageAs: (src: string) => void
  onInsertIntoChat?: (() => void) | undefined
  onAiPreset: (instruction: string) => void

  onRestartNumbering?: () => void
  onContinueNumbering?: () => void
  onSetNumberingValue?: () => void
  onAdjustListIndents?: () => void
  onChangeListLevel?: (ilvl: number) => void

  onUpdateFields?: () => void

  onEditField?: (field: FieldRange) => void

  onOpenLink?: (href: string) => void

  onRedact?: () => void

  onUnredact?: () => void

  onTableDialog?: (kind: TableDialogKind) => void

  sectionContentWidthPx?: number

  onRespell?: () => void

  revisions?: {
    at: RevisionRange[]
    any: boolean
    onRange: (action: 'accept' | 'reject', target: RevisionRange) => void
    onAll: (action: 'accept' | 'reject') => void
  } | null

  comment?: {
    id: string | null
    onReply: (id: string) => void
    onDelete: (id: string) => void
    onResolve: (id: string) => void
  } | null

  trackChanges?: { on: boolean; onToggle: () => void } | null
}

const MENU_WIDTH = 240
const MENU_MAX_WIDTH = 320
const SUBMENU_CLOSE_DELAY_MS = 140

interface SubmenuPortalContextValue {
  registerSubmenuEl: (el: HTMLDivElement | null) => void
  cancelSubmenuClose: () => void
  scheduleSubmenuClose: () => void
}

const SubmenuPortalContext = createContext<SubmenuPortalContextValue | null>(null)

function CtxSubmenu({ className, children }: { className?: string; children: ReactNode }) {
  const ctx = useContext(SubmenuPortalContext)
  const anchorMarkerRef = useRef<HTMLSpanElement>(null)
  const subRef = useRef<HTMLDivElement>(null)
  const [box, setBox] = useState<{ left: number; top: number; origin?: string; ready: boolean }>({
    left: 8,
    top: 8,
    ready: false,
  })

  useLayoutEffect(() => {
    const el = subRef.current
    const wrap = anchorMarkerRef.current?.parentElement
    if (!el || !wrap) return
    ctx?.registerSubmenuEl(el)
    const itemRect = wrap.getBoundingClientRect()
    const clamped = clampSubmenuPosition(
      {
        left: itemRect.left,
        right: itemRect.right,
        top: itemRect.top,
        bottom: itemRect.bottom,
      },
      // Layout size, not the rect: the submenu is mid-way through its scale-in when measured.
      { width: el.offsetWidth, height: el.offsetHeight },
      { width: window.innerWidth, height: window.innerHeight },
      { gap: 4 },
    )
    setBox({ left: clamped.left, top: clamped.top, origin: clamped.transformOrigin, ready: true })
    return () => {
      ctx?.registerSubmenuEl(null)
    }
  }, [ctx])

  const portalTarget = typeof document !== 'undefined' ? document.body : null
  const submenuNode = (
    <div
      ref={subRef}
      role="menu"
      className={`ctx-submenu as-v2-menu as-v2-context-submenu${className ? ` ${className}` : ''}`}
      style={{
        left: box.left,
        top: box.top,
        transformOrigin: box.origin,
        visibility: box.ready ? 'visible' : 'hidden',
      }}
      onContextMenu={(e) => e.preventDefault()}
      onMouseEnter={() => ctx?.cancelSubmenuClose()}
      onMouseLeave={() => ctx?.scheduleSubmenuClose()}
    >
      {children}
    </div>
  )

  return (
    <>
      <span ref={anchorMarkerRef} hidden aria-hidden="true" />
      {portalTarget ? createPortal(submenuNode, portalTarget) : submenuNode}
    </>
  )
}

const CTX_CELL_ALIGN: Array<[CellVAlign, CellHAlign, StringKey]> = [
  ['top', 'left', 'ribbonAlignTopLeft'],
  ['top', 'center', 'ribbonAlignTopCenter'],
  ['top', 'right', 'ribbonAlignTopRight'],
  ['center', 'left', 'ribbonAlignMiddleLeft'],
  ['center', 'center', 'ribbonAlignMiddleCenter'],
  ['center', 'right', 'ribbonAlignMiddleRight'],
  ['bottom', 'left', 'ribbonAlignBottomLeft'],
  ['bottom', 'center', 'ribbonAlignBottomCenter'],
  ['bottom', 'right', 'ribbonAlignBottomRight'],
]

const CTX_TEXT_DIRECTIONS: Array<[CellTextDirection, StringKey]> = [
  ['lrTb', 'ribbonTextDirectionHorizontal'],
  ['tbRl', 'ribbonTextDirectionRotate90'],
  ['btLr', 'ribbonTextDirectionRotate270'],
]

export function EditorContextMenu({
  editor,
  menu,
  onClose,
  onFontDialog,
  onParagraphDialog,
  onLink,
  onNewComment,
  onViewImage,
  onSaveImageAs,
  onAiPreset,
  onInsertIntoChat,
  onRestartNumbering,
  onContinueNumbering,
  onSetNumberingValue,
  onAdjustListIndents,
  onChangeListLevel,
  onUpdateFields,
  onEditField,
  onOpenLink,
  onRedact,
  onUnredact,
  onTableDialog,
  sectionContentWidthPx = 624,
  onRespell,
  revisions,
  comment,
  trackChanges,
}: EditorContextMenuProps) {
  const { t, lang } = useI18n()
  const ref = useRef<HTMLDivElement>(null)
  const submenuElRef = useRef<HTMLDivElement | null>(null)
  const subCloseTimerRef = useRef<number | null>(null)
  const [submenu, setSubmenu] = useState<string | null>(null)

  const cancelSubmenuClose = useCallback(() => {
    if (subCloseTimerRef.current !== null) {
      window.clearTimeout(subCloseTimerRef.current)
      subCloseTimerRef.current = null
    }
  }, [])

  const scheduleSubmenuClose = useCallback(() => {
    cancelSubmenuClose()
    subCloseTimerRef.current = window.setTimeout(() => {
      subCloseTimerRef.current = null
      setSubmenu(null)
    }, SUBMENU_CLOSE_DELAY_MS)
  }, [cancelSubmenuClose])

  const openSubmenu = useCallback(
    (key: string) => {
      cancelSubmenuClose()
      setSubmenu(key)
    },
    [cancelSubmenuClose],
  )

  const registerSubmenuEl = useCallback((el: HTMLDivElement | null) => {
    submenuElRef.current = el
  }, [])

  const submenuPortalCtx = useMemo<SubmenuPortalContextValue>(
    () => ({ registerSubmenuEl, cancelSubmenuClose, scheduleSubmenuClose }),
    [registerSubmenuEl, cancelSubmenuClose, scheduleSubmenuClose],
  )

  useEffect(() => () => cancelSubmenuClose(), [cancelSubmenuClose])

  const spell = spellcheckEnabled() && editor.isEditable ? menu.spell : null
  const [spellLangs, setSpellLangs] = useState<SpellLanguages | null>(null)
  useEffect(() => {
    if (!spell) return
    let alive = true
    void window.desktop.spellLanguages?.().then((langs) => {
      if (alive) setSpellLangs(langs)
    })
    return () => {
      alive = false
    }
  }, [spell])
  const langNames = useMemo(() => {
    try {
      return new Intl.DisplayNames([lang], { type: 'language' })
    } catch {
      return null
    }
  }, [lang])

  const spellLangOrder = useMemo(() => {
    if (!spellLangs) return []
    const name = (code: string) => langNames?.of(code) ?? code
    const rest = spellLangs.available
      .filter((code) => !spellLangs.active.includes(code))
      .sort((a, b) => name(a).localeCompare(name(b), lang))
    return [...spellLangs.active, ...rest]
  }, [spellLangs, langNames, lang])
  const applySuggestion = (replacement: string) => {
    if (!spell) return
    applySpellingSuggestion(
      editor,
      menu.pos ?? null,
      spell.word,
      replacement,
      window.desktop.spellReplace,
    )
  }
  const addToDictionary = () => {
    if (spell) void window.desktop.spellAddWord?.(spell.word).then(() => onRespell?.())
  }
  const ignoreAll = () => {
    if (spell) void window.desktop.spellIgnoreWord?.(spell.word).then(() => onRespell?.())
  }
  const toggleLanguage = (code: string) => {
    if (!spellLangs) return
    const active = spellLangs.active.includes(code)
      ? spellLangs.active.filter((l) => l !== code)
      : [...spellLangs.active, code]
    if (!active.length) return

    onClose()
    void window.desktop.spellSetLanguages?.(active).then(() => onRespell?.())
  }

  const { from, to } = editor.state.selection
  const hasSelection = from !== to
  const clickPos = menu.pos ?? from

  const linkRange = linkRangeAt(editor.state, clickPos)
  const linkHref = menu.link?.href ?? linkRange?.href ?? null
  const onLinkRun = linkHref !== null
  const linkEditable = !!linkRange && !menu.link?.toc && editor.isEditable
  const editLink = () => {
    if (linkRange) editor.commands.setTextSelection({ from: linkRange.from, to: linkRange.to })
    onLink()
  }
  const copyLink = () => {
    if (linkHref) void navigator.clipboard.writeText(linkHref)
  }
  const field = fieldRangeAt(editor.state, clickPos)
  const canComment = hasSelection || wordRangeAtCaret(editor) !== null
  const canEdit = editor.isEditable

  const isRedactedSelection = hasRedactionIn(editor, from, to)

  const selectedText = hasSelection
    ? redactTextBetween(editor.getJSON() as RedactableNode, from, to, ' ').trim()
    : ''

  const synonymText = selectedText.length > 0 && selectedText.length <= 20 ? selectedText : ''

  const { x, y } = menu
  const [pos, setPos] = useState<{ left: number; top: number; maxWidth: number; maxHeight: number } | null>(null)
  useLayoutEffect(() => {
    const el = ref.current
    if (!el) return
    const viewport = { width: window.innerWidth, height: window.innerHeight }
    const clamped = clampMenuPosition(
      { x, y },
      { width: el.offsetWidth, height: el.offsetHeight },
      viewport,
    )
    // Spellcheck can add rows after opening. Let the menu scroll without moving its anchor.
    setPos({
      left: clamped.left,
      top: clamped.top,
      maxWidth: Math.min(MENU_MAX_WIDTH, viewport.width - clamped.left - VIEWPORT_SAFE_MARGIN),
      maxHeight: viewport.height - clamped.top - VIEWPORT_SAFE_MARGIN,
    })
  }, [x, y])

  const closeSubmenu = useCallback(() => {
    cancelSubmenuClose()
    setSubmenu(null)
  }, [cancelSubmenuClose])
  useDismissablePopover(true, onClose, {
    inside: () => [ref.current, submenuElRef.current],
    escape: true,
  })
  useEscapeToClose(submenu !== null, closeSubmenu)

  // A focused node view can change the selection before Escape bubbles to the shared stack.
  useEffect(() => {
    const onEditorEscape = (e: KeyboardEvent) => {
      if (e.key !== 'Escape' || e.defaultPrevented || e.isComposing || e.keyCode === 229) return
      if (!(e.target instanceof Node) || editor.isDestroyed || !editor.view.dom.contains(e.target)) return
      e.preventDefault()
      e.stopPropagation()
      if (submenu !== null) closeSubmenu()
      else onClose()
    }
    window.addEventListener('keydown', onEditorEscape, true)
    return () => window.removeEventListener('keydown', onEditorEscape, true)
  }, [editor, submenu, closeSubmenu, onClose])

  const run = (action: () => void) => () => {
    onClose()
    action()
  }

  const inTable = inTableOrSelected(editor.state)

  const enterFirstCell = () => {
    const sel = editor.state.selection
    if (sel instanceof NodeSelection && sel.node.type.name === 'docTable') {
      editor.view.dispatch(
        editor.state.tr.setSelection(TextSelection.near(editor.state.doc.resolve(sel.from + 1))),
      )
    }
  }
  const runTable = (command: Command) => {
    editor.view.focus()
    enterFirstCell()
    command(editor.state, editor.view.dispatch)
  }

  const runTableCells = (command: Command) => {
    editor.view.focus()
    enterSelectedTable(editor.state, editor.view.dispatch)
    command(editor.state, editor.view.dispatch)
  }

  const protAttrs =
    editor.state.selection instanceof NodeSelection &&
    editor.state.selection.node.type.name === 'docProtected'
      ? editor.state.selection.node.attrs
      : null
  const isImage = protAttrs?.blockType === 'image'
  const isFloating =
    isImage ||
    (Array.isArray(protAttrs?.textboxes) && (protAttrs.textboxes as unknown[]).length > 0)
  const boxes = protAttrs?.textboxes as TextboxDisplay[] | undefined

  const runPicture =
    editor.state.selection instanceof NodeSelection &&
    editor.state.selection.node.type.name === 'docInlineImage' &&
    !editor.state.selection.node.attrs.rule
      ? editor.state.selection.node
      : null

  const onPicture = !!menu.imageSrc || !!runPicture || isImage
  const currentWrap = runPicture
    ? ((runPicture.attrs.wrap as string | null) ?? null)
    : boxes?.length
      ? shapeWrapOf(boxes[0])
      : ((protAttrs?.imageWrap as string | null) ?? null)

  const clipboard = (action: 'cut' | 'copy') => {
    editor.commands.focus()
    document.execCommand(action)
  }

  const item = (
    label: string,
    opts: {
      key?: string
      disabled?: boolean
      onClick?: () => void
      submenuKey?: string
      ai?: boolean

      checked?: boolean
    },
  ) => (
    <button
      type="button"
      role="menuitem"
      aria-haspopup={opts.submenuKey ? 'menu' : undefined}
      aria-expanded={opts.submenuKey ? submenu === opts.submenuKey : undefined}
      className={`ctx-item as-v2-menu-item${opts.submenuKey && submenu === opts.submenuKey ? ' is-open' : ''}`}
      disabled={opts.disabled}
      onMouseEnter={() => {
        if (opts.submenuKey) {
          if (!opts.disabled) openSubmenu(opts.submenuKey)
        } else {
          closeSubmenu()
        }
      }}
      onClick={
        opts.submenuKey
          ? () => {
              if (!opts.disabled) openSubmenu(opts.submenuKey!)
            }
          : opts.onClick
      }
    >
      {opts.checked !== undefined && (
        <span className="as-v2-menu-check">
          {opts.checked ? <V2Icon name="check" size={14} /> : null}
        </span>
      )}
      <span className="ctx-label">{label}</span>
      {opts.ai && (
        <span className="copilot-badge copilot-badge-menu" aria-hidden="true">
          <V2Icon name="sparkles" size={13} />
        </span>
      )}
      {opts.key && <span className="ctx-key">{platformShortcuts(opts.key)}</span>}
      {opts.submenuKey && (
        <span className="ctx-arrow">
          <V2Icon name="chevron-right" size={12} />
        </span>
      )}
    </button>
  )

  return (
    <SubmenuPortalContext.Provider value={submenuPortalCtx}>
    <div
      ref={ref}
      role="menu"
      className="ctx-menu as-v2-menu as-v2-context-menu"
      style={{ ...pos, visibility: pos ? undefined : 'hidden', minWidth: MENU_WIDTH }}
      onContextMenu={(e) => e.preventDefault()}
      onMouseDown={(e) => { if ((e.target as Element).closest('button')) e.preventDefault() }}
      onScroll={closeSubmenu}
    >
      {spell && (
        <>
          {spell.suggestions.length === 0 && item(t('appSpellNoSuggestions'), { disabled: true })}
          {spell.suggestions.slice(0, 5).map((word) => (
            <button
              key={word}
              type="button"
              role="menuitem"
              className="ctx-item ctx-item-strong as-v2-menu-item"
              onClick={run(() => applySuggestion(word))}
            >
              <span className="ctx-label ctx-spell-suggestion">{word}</span>
            </button>
          ))}
          <div className="ctx-sep" />
          {item(t('appSpellIgnoreAll'), { onClick: run(ignoreAll) })}
          {item(t('appSpellAddToDictionary'), { onClick: run(addToDictionary) })}
          {spellLangs && spellLangs.available.length > 0 && (
            <div className="ctx-item-wrap" onMouseLeave={scheduleSubmenuClose}>
              {item(t('appSpellLanguage'), { submenuKey: 'spellLang' })}
              {submenu === 'spellLang' && (
                <CtxSubmenu className="ctx-submenu-scroll">
                  {spellLangOrder.map((code) => (
                    <button
                      key={code}
                      type="button"
                      role="menuitem"
                      className="ctx-item as-v2-menu-item"
                      onClick={() => toggleLanguage(code)}
                    >
                      <span className="as-v2-menu-check">
                        {spellLangs.active.includes(code) ? (
                          <V2Icon name="check" size={14} />
                        ) : null}
                      </span>
                      <span className="ctx-label">{langNames?.of(code) ?? code}</span>
                    </button>
                  ))}
                </CtxSubmenu>
              )}
            </div>
          )}
          <div className="ctx-sep" />
        </>
      )}
      {hasSelection && !menu.balloon && onInsertIntoChat && item(lang === 'zh-TW' ? '插入到對話' : lang === 'zh' ? '插入到对话' : 'Insert into chat', { onClick: run(onInsertIntoChat) })}
      {item(t('appCut'), {
        key: '⌘X',
        disabled: !hasSelection || !canEdit,
        onClick: run(() => clipboard('cut')),
      })}
      {item(t('appCopy'), {
        key: '⌘C',
        disabled: !hasSelection,
        onClick: run(() => clipboard('copy')),
      })}
      {item(t('appPaste'), {
        key: '⌘V',
        disabled: !canEdit,
        onClick: run(() => void pasteFromClipboard(editor)),
      })}
      {!onPicture &&
        item(t('appPastePlain'), {
          disabled: !canEdit,
          onClick: run(() => void pasteFromClipboard(editor, 'text')),
        })}
      {menu.imageSrc && (
        <>
          <div className="ctx-sep" />
          {item(t('appViewImage'), { onClick: run(() => onViewImage(menu.imageSrc!)) })}
          {item(t('appSaveImageAs'), { onClick: run(() => onSaveImageAs(menu.imageSrc!)) })}
        </>
      )}
      {!onPicture && (
        <>
          <div className="ctx-sep" />
          {item(t('appFontMenu'), { key: '⌘D', onClick: run(onFontDialog) })}
          {item(t('appParagraphMenu'), { key: '⌥⌘M', onClick: run(onParagraphDialog) })}
        </>
      )}
      {inTable && !onPicture && (
        <>
          <div className="ctx-sep" />
          <div className="ctx-item-wrap" onMouseLeave={scheduleSubmenuClose}>
            {item(t('ribbonInsert'), { submenuKey: 'tableInsert', disabled: !canEdit })}
            {submenu === 'tableInsert' && canEdit && (
              <CtxSubmenu>
                {(
                  [
                    ['ribbonInsertAbove', addRowBefore],
                    ['ribbonInsertBelow', addRowAfter],
                    ['ribbonInsertLeft', addColumnBefore],
                    ['ribbonInsertRight', addColumnAfter],
                  ] as Array<[StringKey, Command]>
                ).map(([labelKey, command]) => (
                  <button
                    key={labelKey}
                    type="button"
                    role="menuitem"
                    className="ctx-item as-v2-menu-item"
                    onClick={run(() => runTable(command))}
                  >
                    <span className="ctx-label">{t(labelKey)}</span>
                  </button>
                ))}
                {onTableDialog && (
                  <button
                    type="button"
                    role="menuitem"
                    className="ctx-item as-v2-menu-item"
                    onClick={run(() => onTableDialog('insertCells'))}
                  >
                    <span className="ctx-label">{t('ribbonInsertCells')}</span>
                  </button>
                )}
              </CtxSubmenu>
            )}
          </div>
          <div className="ctx-item-wrap" onMouseLeave={scheduleSubmenuClose}>
            {item(t('ribbonTableDeleteMenu'), { submenuKey: 'tableDelete', disabled: !canEdit })}
            {submenu === 'tableDelete' && canEdit && (
              <CtxSubmenu>
                {(
                  [
                    ['ribbonDeleteRow', deleteRow],
                    ['ribbonDeleteColumn', deleteTableColumn],
                    ['ribbonDeleteTable', deleteTable],
                  ] as Array<[StringKey, Command]>
                ).map(([labelKey, command]) => (
                  <button
                    key={labelKey}
                    type="button"
                    role="menuitem"
                    className="ctx-item as-v2-menu-item"
                    onClick={run(() => runTable(command))}
                  >
                    <span className="ctx-label">{t(labelKey)}</span>
                  </button>
                ))}
                {onTableDialog && (
                  <button
                    type="button"
                    role="menuitem"
                    className="ctx-item as-v2-menu-item"
                    onClick={run(() => onTableDialog('deleteCells'))}
                  >
                    <span className="ctx-label">{t('ribbonDeleteCells')}</span>
                  </button>
                )}
              </CtxSubmenu>
            )}
          </div>
          <div className="ctx-item-wrap" onMouseLeave={scheduleSubmenuClose}>
            {item(t('ribbonSelect'), { submenuKey: 'tableSelect' })}
            {submenu === 'tableSelect' && (
              <CtxSubmenu>
                {(
                  [
                    ['row', 'ribbonSelectRow'],
                    ['column', 'ribbonSelectColumn'],
                    ['table', 'ribbonSelectTable'],
                    ['cell', 'ribbonSelectCell'],
                  ] as Array<[TableSelectKind, StringKey]>
                ).map(([kind, labelKey]) => (
                  <button
                    key={kind}
                    type="button"
                    role="menuitem"
                    className="ctx-item as-v2-menu-item"
                    onClick={run(() => runTable(selectTablePart(kind)))}
                  >
                    <span className="ctx-label">{t(labelKey)}</span>
                  </button>
                ))}
              </CtxSubmenu>
            )}
          </div>
          {item(t('ribbonMergeCells'), {
            disabled: !canEdit || !mergeCells(editor.state),
            onClick: run(() => runTable(mergeCells)),
          })}
          {item(t('ribbonSplitCellsDialog'), {
            disabled: !canEdit,
            onClick: run(() => {
              enterFirstCell()
              if (onTableDialog) onTableDialog('splitCells')
              else runTable(splitCell)
            }),
          })}
          {item(t('ribbonSplitTable'), {
            disabled: !canEdit || !splitTableAtSelection()(editor.state),
            onClick: run(() => runTable(splitTableAtSelection())),
          })}
          <div className="ctx-item-wrap" onMouseLeave={scheduleSubmenuClose}>
            {item(t('ribbonDistribute'), { submenuKey: 'tableDistribute', disabled: !canEdit })}
            {submenu === 'tableDistribute' && canEdit && (
              <CtxSubmenu>
                <button
                  type="button"
                  role="menuitem"
                  className="ctx-item as-v2-menu-item"
                  onClick={run(() => {
                    enterFirstCell()
                    distributeRowsEvenly(editor.view)
                  })}
                >
                  <span className="ctx-label">{t('ribbonDistributeRows')}</span>
                </button>
                <button
                  type="button"
                  role="menuitem"
                  className="ctx-item as-v2-menu-item"
                  onClick={run(() => runTable(distributeSelectedColumns(sectionContentWidthPx)))}
                >
                  <span className="ctx-label">{t('ribbonDistributeColumns')}</span>
                </button>
              </CtxSubmenu>
            )}
          </div>
          <div className="ctx-item-wrap" onMouseLeave={scheduleSubmenuClose}>
            {item(t('ribbonCellAlignment'), { submenuKey: 'tableAlign', disabled: !canEdit })}
            {submenu === 'tableAlign' && canEdit && (
              <CtxSubmenu>
                {CTX_CELL_ALIGN.map(([v, h, labelKey]) => (
                  <button
                    key={`${v}-${h}`}
                    type="button"
                    role="menuitem"
                    className="ctx-item as-v2-menu-item"
                    onClick={run(() => runTableCells(setCellAlignment(v, h)))}
                  >
                    <span className="ctx-ico">
                      <IconCellAlign v={v} h={h} size={14} />
                    </span>
                    <span className="ctx-label">{t(labelKey)}</span>
                  </button>
                ))}
              </CtxSubmenu>
            )}
          </div>
          <div className="ctx-item-wrap" onMouseLeave={scheduleSubmenuClose}>
            {item(t('ribbonTextDirection'), { submenuKey: 'tableTextDir', disabled: !canEdit })}
            {submenu === 'tableTextDir' && canEdit && (
              <CtxSubmenu>
                {CTX_TEXT_DIRECTIONS.map(([dir, labelKey]) => (
                  <button
                    key={dir}
                    type="button"
                    role="menuitem"
                    className="ctx-item as-v2-menu-item"
                    onClick={run(() => runTableCells(setCellTextDirection(dir)))}
                  >
                    <span className="ctx-label">{t(labelKey)}</span>
                  </button>
                ))}
              </CtxSubmenu>
            )}
          </div>
          <div className="ctx-item-wrap" onMouseLeave={scheduleSubmenuClose}>
            {item(t('ribbonAutoFit'), { submenuKey: 'tableAutoFit', disabled: !canEdit })}
            {submenu === 'tableAutoFit' && canEdit && (
              <CtxSubmenu>
                {(
                  [
                    ['contents', 'ribbonAutoFitContents'],
                    ['window', 'ribbonAutoFitWindow'],
                    ['fixed', 'ribbonFixedColumnWidth'],
                  ] as Array<['contents' | 'window' | 'fixed', StringKey]>
                ).map(([mode, labelKey]) => (
                  <button
                    key={mode}
                    type="button"
                    role="menuitem"
                    className="ctx-item as-v2-menu-item"
                    onClick={run(() => runTable(setTableAutoFit(mode, sectionContentWidthPx)))}
                  >
                    <span className="ctx-label">{t(labelKey)}</span>
                  </button>
                ))}
              </CtxSubmenu>
            )}
          </div>
          {onTableDialog &&
            item(`${t('ribbonTableProperties')}…`, {
              disabled: !canEdit,
              onClick: run(() => {
                enterFirstCell()
                onTableDialog('properties')
              }),
            })}
        </>
      )}
      {!onPicture && (field || editor.isActive('instrField')) && onUpdateFields && (
        <>
          <div className="ctx-sep" />
          {item(t('appUpdateField'), { key: 'F9', onClick: run(() => onUpdateFields()) })}
          {field && (
            <>
              {item(t('appToggleFieldCodes'), {
                onClick: run(() => toggleFieldCodes(editor.view, field)),
              })}
              {item(t('appEditField'), {
                disabled: !canEdit || !onEditField,
                onClick: run(() => onEditField?.(field)),
              })}
            </>
          )}
        </>
      )}
      {!onPicture &&
        editor.isActive('docListItem') &&
        !!editor.getAttributes('docListItem').numId && (
          <>
            <div className="ctx-sep" />
            {item(t('appRestartNumbering'), {
              disabled: !onRestartNumbering,
              onClick: run(() => onRestartNumbering?.()),
            })}
            {item(t('appContinueNumbering'), {
              disabled: !onContinueNumbering,
              onClick: run(() => onContinueNumbering?.()),
            })}
            {item(t('appSetNumberingValue'), {
              disabled: !onSetNumberingValue || !canEdit,
              onClick: run(() => onSetNumberingValue?.()),
            })}
            {item(t('appAdjustListIndents'), {
              disabled: !onAdjustListIndents || !canEdit,
              onClick: run(() => onAdjustListIndents?.()),
            })}
            <div className="ctx-item-wrap" onMouseLeave={scheduleSubmenuClose}>
              {item(t('appChangeListLevel'), {
                disabled: !onChangeListLevel || !canEdit,
                submenuKey: 'listLevel',
              })}
              {submenu === 'listLevel' && onChangeListLevel && canEdit && (
                <CtxSubmenu>
                  {Array.from({ length: 9 }, (_, i) => {
                    const active = (Number(editor.getAttributes('docListItem').ilvl) || 0) === i
                    return (
                      <button
                        key={i}
                        type="button"
                        role="menuitem"
                        className="ctx-item as-v2-menu-item"
                        aria-current={active ? 'true' : undefined}
                        onClick={run(() => onChangeListLevel(i))}
                      >
                        <span className="as-v2-menu-check">
                          {active ? <V2Icon name="check" size={14} /> : null}
                        </span>
                        <span className="ctx-label" style={{ paddingLeft: i * 8 }}>
                          {t('appParaOutlineLevelN', { n: String(i + 1) })}
                        </span>
                      </button>
                    )
                  })}
                </CtxSubmenu>
              )}
            </div>
          </>
        )}
      {!onPicture && (
        <>
          <div className="ctx-sep" />
          {item(t('appSynonyms'), {
            disabled: !synonymText,
            ai: true,
            onClick: run(() => onAiPreset(t('appSynonymsPrompt', { text: synonymText }))),
          })}
          <div className="ctx-item-wrap" onMouseLeave={scheduleSubmenuClose}>
            {item(t('appTranslate'), {
              disabled: !hasSelection,
              submenuKey: 'translate',
              ai: true,
            })}
            {submenu === 'translate' && hasSelection && (
              <CtxSubmenu className="ctx-submenu-scroll">
                {TRANSLATE_LANGS.map(({ code }) => (
                  <button
                    key={code}
                    type="button"
                    role="menuitem"
                    className="ctx-item as-v2-menu-item"
                    onClick={run(() =>
                      onAiPreset(
                        t('appTranslateSelectionPrompt', {
                          lang: t(appLangKey(code)),
                          text: selectedText,
                        }),
                      ),
                    )}
                  >
                    <span className="ctx-label">
                      {t('appTranslateTo', { lang: t(appLangKey(code)) })}
                    </span>
                  </button>
                ))}
              </CtxSubmenu>
            )}
          </div>
          {/* Withholding a span. No AI badge: the item spends the words rather
          than using the model, and the badge would read "Uses AI".
          Text only, deliberately. A picture alone in a paragraph is a *block*
          node (docProtected), which takes no marks at all, and a picture
          beside text is an inline atom whose mark is dropped by the docx save
          (convert.ts reads the run's node attrs, never the node's marks) — so
          offering it for a picture would hide it for one session and then lose
          the decision on the next save, with nothing to tell the reader. */}
          {onRedact &&
            item(t('redactMenuLabel'), {
              disabled: !canEdit || !hasSelection,
              onClick: run(onRedact),
            })}
          {/* The other half of the item above, and its mirror: offered only when the
          selection really carries the mark. Without this the sole way to stop
          withholding a span was to delete the words, which loses the reader's
          own text to undo a decision they made in the editor. Same reason as
          the item beside it for no AI badge — this one only moves a mark. */}
          {onUnredact &&
            isRedactedSelection &&
            item(t('redactShowLabel'), {
              disabled: !canEdit,
              onClick: run(onUnredact),
            })}
        </>
      )}
      {(isFloating || runPicture) && (
        <>
          <div className="ctx-sep" />
          <div className="ctx-item-wrap" onMouseLeave={scheduleSubmenuClose}>
            {item(t('appWrapTextMenu'), { submenuKey: 'wrap' })}
            {submenu === 'wrap' && (
              <CtxSubmenu>
                {WRAP_OPTIONS.map((opt) => (
                  <button
                    key={String(opt.value)}
                    type="button"
                    role="menuitem"
                    className="ctx-item as-v2-menu-item"
                    onClick={run(() => setFloatingWrap(editor, opt.value))}
                  >
                    <span className="as-v2-menu-check">
                      {currentWrap === opt.value ? <V2Icon name="check" size={14} /> : null}
                    </span>
                    <span className="ctx-label">{t(opt.labelKey)}</span>
                  </button>
                ))}
              </CtxSubmenu>
            )}
          </div>
          {/* stacking ranks live on block anchors and shapes, not on run pictures */}
          {isFloating && (
            <div className="ctx-item-wrap" onMouseLeave={scheduleSubmenuClose}>
              {item(t('appArrangeMenu'), { submenuKey: 'arrange' })}
              {submenu === 'arrange' && (
                <CtxSubmenu>
                  <button
                    type="button"
                    role="menuitem"
                    className="ctx-item as-v2-menu-item"
                    onClick={run(() => bringToFront(editor))}
                  >
                    <span className="ctx-label">{t('appBringToFront')}</span>
                  </button>
                  <button
                    type="button"
                    role="menuitem"
                    className="ctx-item as-v2-menu-item"
                    onClick={run(() => bringForward(editor))}
                  >
                    <span className="ctx-label">{t('appBringForward')}</span>
                  </button>
                  <button
                    type="button"
                    role="menuitem"
                    className="ctx-item as-v2-menu-item"
                    onClick={run(() => sendBackward(editor))}
                  >
                    <span className="ctx-label">{t('appSendBackward')}</span>
                  </button>
                  <button
                    type="button"
                    role="menuitem"
                    className="ctx-item as-v2-menu-item"
                    onClick={run(() => sendToBack(editor))}
                  >
                    <span className="ctx-label">{t('appSendToBack')}</span>
                  </button>
                </CtxSubmenu>
              )}
            </div>
          )}
        </>
      )}
      <div className="ctx-sep" />
      {onLinkRun ? (
        <>
          {item(t('appEditHyperlink'), { disabled: !linkEditable, onClick: run(editLink) })}
          {item(t('appOpenHyperlink'), {
            disabled: !onOpenLink || !(linkTarget(linkHref) || menu.link?.toc),
            onClick: run(() => onOpenLink?.(linkHref)),
          })}
          {item(t('appCopyHyperlink'), { onClick: run(copyLink) })}
          {item(t('appRemoveHyperlink'), {
            disabled: !linkEditable,
            onClick: run(() => linkRange && removeLink(editor, linkRange)),
          })}
        </>
      ) : (
        item(t('appHyperlinkMenu'), { key: '⌘K', disabled: !canEdit, onClick: run(onLink) })
      )}
      {item(t('appNewComment'), { disabled: !canComment, onClick: run(onNewComment) })}
      {comment && !onPicture && (
        <>
          <div className="ctx-sep" />
          {item(t('appCtxReplyComment'), {
            disabled: !comment.id,
            onClick: run(() => comment.id && comment.onReply(comment.id)),
          })}
          {item(t('appCtxDeleteComment'), {
            disabled: !comment.id,
            onClick: run(() => comment.id && comment.onDelete(comment.id)),
          })}
          {item(t('appCtxResolveComment'), {
            disabled: !comment.id,
            onClick: run(() => comment.id && comment.onResolve(comment.id)),
          })}
        </>
      )}
      {!onPicture && (revisions?.any || trackChanges) && (
        <>
          <div className="ctx-sep" />
          {revisions && revisions.at.length > 0 && (
            <>
              {item(t('appCtxAcceptChange'), {
                onClick: run(() => revisions.onRange('accept', revisions.at[0])),
              })}
              {item(t('appCtxRejectChange'), {
                onClick: run(() => revisions.onRange('reject', revisions.at[0])),
              })}
            </>
          )}
          {revisions?.any && (
            <>
              {item(t('ribbonAcceptAll'), { onClick: run(() => revisions.onAll('accept')) })}
              {item(t('ribbonRejectAll'), { onClick: run(() => revisions.onAll('reject')) })}
            </>
          )}
          {trackChanges &&
            item(t('ribbonTrackChanges'), {
              checked: trackChanges.on,
              key: '⇧⌘E',
              onClick: run(trackChanges.onToggle),
            })}
        </>
      )}
    </div>
    </SubmenuPortalContext.Provider>
  )
}

export const WRAP_OPTIONS: Array<{ labelKey: StringKey; value: string | null }> = [
  { labelKey: 'appWrapInline', value: null },
  { labelKey: 'appWrapSquareLeft', value: 'square-left' },
  { labelKey: 'appWrapSquareRight', value: 'square-right' },
  { labelKey: 'appWrapTopBottom', value: 'topBottom' },
  { labelKey: 'appWrapBehind', value: 'behind' },
  { labelKey: 'appWrapFront', value: 'front' },
]

export { ParagraphDialog } from './ParagraphDialog'
