import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react'
import type { ReactNode } from 'react'
import { createPortal } from 'react-dom'
import type { Editor } from '@tiptap/core'
import { useEditorState } from '@tiptap/react'
import {
  Dropdown,
  RIBBON_TOGGLE_SHORTCUT,
  VIEWPORT_SAFE_MARGIN,
  V2Icon,
  clampAnchorMenuPosition,
  observeRibbonWidth,
  useDismissablePopover,
  useEscapeToClose,
  useRibbonCollapse,
  type ClampedMenuBox,
} from '@neuprose/ui'
import { resourceStrings } from '../i18n/resource-strings'
import { useI18n } from '../i18n/locale'
import { MARKDOWN_THEME_IDS, type MarkdownTheme } from '../../shared/markdown-theme'
import type { StringKey } from '../i18n/locale'
import { uiOp, type BlockType, type ListKind, type StylableMark } from '../editor/ops'
import {
  IconBacklinks,
  IconBlockLink,
  IconBold,
  IconBullets,
  IconChevronDown,
  IconChevronUp,
  IconCloudUpload,
  IconEyeOff,
  IconGraph,
  IconHighlight,
  IconHr,
  IconInlineCode,
  IconItalic,
  IconLink,
  IconMore,
  IconNumbered,
  IconOutlineView,
  IconPalette,
  IconPicture,
  IconProperties,
  IconRedo,
  IconSave,
  IconSaveAs,
  IconSearch,
  IconSourceCode,
  IconSparkles,
  IconSpellcheck,
  IconStrike,
  IconTable,
  IconTag,
  IconTaskList,
  IconUndo,
} from './icons'

interface Props {
  editor: Editor | null
  disabled: boolean
  dirty: boolean
  onSave: () => void
  onSaveAs: () => void

  onFind: () => void
  autoSave: boolean
  onToggleAutoSave: (on: boolean) => void
  imageEnabled: boolean
  onInsertImage: () => void

  onImageHost: () => void
  frontmatterOpen: boolean
  onToggleFrontmatter: () => void

  sourceViewOpen: boolean
  onToggleSource: () => void
  outlineOpen: boolean
  onToggleOutline: () => void
  hasOutline: boolean
  backlinksOpen: boolean
  tagsOpen: boolean
  onToggleTags: () => void
  onToggleBacklinks: () => void
  onOpenGraph: () => void
  onCheckResources?: () => void

  onCopyBlockLink: () => void
  spellcheck: boolean
  onToggleSpellcheck: () => void
  mdTheme: MarkdownTheme
  onMarkdownTheme: (theme: MarkdownTheme) => void
  aiOpen: boolean
  onToggleAi: () => void
  onAiPreset: (instruction: string) => void

  sourceMode?: boolean

  sourceHistory?: { canUndo: boolean; canRedo: boolean; undo(): void; redo(): void }

  redactEnabled: boolean
  onToggleRedact: (on: boolean) => void
}

type BlockStyle = 'paragraph' | 'h1' | 'h2' | 'h3' | 'h4' | 'h5' | 'h6' | 'quote' | 'codeBlock'

const STYLE_LABEL: Record<BlockStyle, StringKey> = {
  paragraph: 'styleParagraph',
  h1: 'styleH1',
  h2: 'styleH2',
  h3: 'styleH3',
  h4: 'styleH4',
  h5: 'styleH5',
  h6: 'styleH6',
  quote: 'styleQuote',
  codeBlock: 'styleCodeBlock',
}

function applyBlockStyle(editor: Editor, style: BlockStyle): void {
  const type: BlockType =
    style === 'quote'
      ? 'blockquote'
      : style === 'paragraph' || style === 'codeBlock'
        ? style
        : 'heading'
  const level = type === 'heading' ? Number(style.slice(1)) : undefined
  uiOp(editor, { op: 'setBlockType', target: 'selection', type, ...(level ? { level } : {}) })
}

const toggleStyle = (editor: Editor | null, style: StylableMark) =>
  editor && uiOp(editor, { op: 'setStyle', target: 'selection', style, mode: 'toggle' })

const toggleList = (editor: Editor | null, list: ListKind) =>
  editor && uiOp(editor, { op: 'toggleList', target: 'selection', list })

const MARKDOWN_THEME_LABELS: Record<Exclude<MarkdownTheme, 'default'>, string> = {
  'notion-light': 'Notion Light',
  'notion-dark': 'Notion Dark',
  'drake-dark': 'Drake Dark',
  blubook: 'Blubook',
  nord: 'Nord',
  newsprint: 'Newsprint',
}

function ThemePicker({
  mdTheme,
  disabled,
  onPick,
}: {
  mdTheme: MarkdownTheme
  disabled?: boolean
  onPick: (theme: MarkdownTheme) => void
}) {
  const { t } = useI18n()
  const [open, setOpen] = useState(false)
  const wrapRef = useRef<HTMLDivElement | null>(null)
  const menuRef = useRef<HTMLDivElement | null>(null)
  const [box, setBox] = useState<ClampedMenuBox | null>(null)

  const recomputeBox = useCallback(() => {
    const anchorEl = wrapRef.current
    if (!anchorEl) return
    const anchorRect = anchorEl.getBoundingClientRect()
    const menuRect = menuRef.current?.getBoundingClientRect()
    const vw = window.innerWidth > 0 ? window.innerWidth : 1024
    const vh = window.innerHeight > 0 ? window.innerHeight : 768
    const width = menuRect && menuRect.width > 0 ? menuRect.width : 210
    const height = menuRect && menuRect.height > 0 ? menuRect.height : 240
    setBox(
      clampAnchorMenuPosition(
        anchorRect,
        { width, height },
        { width: vw, height: vh },
        { align: 'end', gap: 6, margin: VIEWPORT_SAFE_MARGIN },
      ),
    )
  }, [])

  useLayoutEffect(() => {
    if (!open) {
      setBox(null)
      return
    }
    recomputeBox()
    window.addEventListener('resize', recomputeBox)
    window.addEventListener('scroll', recomputeBox, true)
    return () => {
      window.removeEventListener('resize', recomputeBox)
      window.removeEventListener('scroll', recomputeBox, true)
    }
  }, [open, recomputeBox])

  useDismissablePopover(open, () => setOpen(false), {
    inside: () => [wrapRef.current, menuRef.current],
    escape: true,
  })

  return (
    <div className="md-theme-wrap" ref={wrapRef}>
      <IconBtn
        title={t('mdThemeTitle')}
        active={open}
        hasPopup="menu"
        expanded={open}
        disabled={disabled}
        onClick={() => setOpen((v) => !v)}
      >
        <IconPalette size={16} />
      </IconBtn>
      {open &&
        createPortal(
          <div
            ref={menuRef}
            className="as-v2-menu as-v2-menu--fixed md-theme-menu"
            role="menu"
            aria-label={t('mdThemeTitle')}
            style={
              box
                ? {
                    left: box.left,
                    top: box.top,
                    maxWidth: box.maxWidth,
                    maxHeight: box.maxHeight,
                    transformOrigin: box.transformOrigin,
                  }
                : { left: VIEWPORT_SAFE_MARGIN, top: VIEWPORT_SAFE_MARGIN }
            }
            onMouseDown={(e) => e.preventDefault()}
          >
            {(
              ['default', ...MARKDOWN_THEME_IDS.filter((id) => id !== 'default')] as MarkdownTheme[]
            ).map((id) => {
              const checked = mdTheme === id
              return (
                <button
                  key={id}
                  type="button"
                  role="menuitemradio"
                  aria-checked={checked}
                  className={`as-v2-menu-item md-theme-item${checked ? ' on' : ''}`}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => {
                    setOpen(false)
                    if (id !== mdTheme) onPick(id)
                  }}
                >
                  <span className="as-v2-menu-check" aria-hidden="true">
                    {checked ? <V2Icon name="check" size={14} /> : null}
                  </span>
                  <span className="as-v2-menu-label">
                    {id === 'default' ? t('mdThemeDefault') : MARKDOWN_THEME_LABELS[id]}
                  </span>
                </button>
              )
            })}
          </div>,
          document.body,
        )}
    </div>
  )
}

function IconBtn({
  title,
  label = title,
  prominent,
  active,
  hasPopup,
  expanded,
  disabled,
  onClick,
  children,
}: {
  title: string
  label?: string
  prominent?: boolean
  active?: boolean
  hasPopup?: 'menu' | 'dialog'
  expanded?: boolean
  disabled?: boolean
  onClick: () => void
  children: ReactNode
}) {
  return (
    <button
      type="button"
      className={`rb-btn${active ? ' active' : ''}${prominent ? ' md-ribbon-prominent' : ''}`}
      data-tip={title}
      aria-label={title}
      aria-pressed={hasPopup ? undefined : active}
      aria-haspopup={hasPopup}
      aria-expanded={expanded}
      disabled={disabled}
      onMouseDown={hasPopup === 'dialog' ? undefined : (e) => e.preventDefault()}
      onClick={onClick}
    >
      <span className="md-ribbon-icon" aria-hidden="true">
        {children}
      </span>
      <span className="md-ribbon-button-label">{label}</span>
    </button>
  )
}

const RIBBON_GROUP_ICONS = {
  style: 'paragraph',
  text: 'font',
  lists: 'bullets',
  insert: 'plus',
  view: 'eye',
} as const

function RibbonGroup({
  id,
  label,
  collapsed,
  children,
}: {
  id: keyof typeof RIBBON_GROUP_ICONS
  label: string
  collapsed: boolean
  children: ReactNode
}) {
  const [open, setOpen] = useState(false)
  const wrapRef = useRef<HTMLDivElement | null>(null)
  const popupOpen = collapsed && open
  useDismissablePopover(popupOpen, () => setOpen(false), {
    inside: () => [
      wrapRef.current,
      id === 'view' ? document.querySelector('.md-theme-menu') : null,
    ],
  })
  useEscapeToClose(popupOpen, () => {
    setOpen(false)
    wrapRef.current?.querySelector<HTMLButtonElement>('.md-ribbon-group-trigger')?.focus({ preventScroll: true })
  })
  useEffect(() => {
    if (!collapsed) setOpen(false)
  }, [collapsed])

  return (
    <div
      ref={wrapRef}
      className={`ribbon-group${id === 'style' ? ' md-ribbon-style-group' : ''}`}
      data-ribbon-group={id}
      data-collapsed={collapsed ? 'true' : 'false'}
    >
      {collapsed ? (
        <button
          type="button"
          className="md-ribbon-group-trigger"
          data-tip={label}
          aria-label={label}
          aria-haspopup="dialog"
          aria-expanded={popupOpen}
          aria-controls={`md-ribbon-${id}-actions`}
          onMouseDown={(e) => e.preventDefault()}
          onKeyDown={(e) => {
            // Escape on the group trigger dismisses that group too. Leave
            // the event available for an open portalled menu to handle.
            if (popupOpen && e.key === 'Escape' && !e.nativeEvent.isComposing) setOpen(false)
          }}
          onClick={(event) => {
            // Keep the selection on mousedown, then give the group keyboard
            // ownership before ProseMirror can consume Escape.
            if (!popupOpen) event.currentTarget.focus({ preventScroll: true })
            setOpen((value) => !value)
          }}
        >
          <span className="md-ribbon-group-icon" aria-hidden="true">
            <V2Icon name={RIBBON_GROUP_ICONS[id]} size={20} />
          </span>
          <span className="md-ribbon-group-trigger-caption">
            <span>{label}</span>
            <V2Icon name="chevron-down" size={11} />
          </span>
        </button>
      ) : (
        <span className="md-ribbon-group-label">{label}</span>
      )}
      <div
        id={`md-ribbon-${id}-actions`}
        className="ribbon-group-items"
        hidden={collapsed && !popupOpen}
        role={popupOpen ? 'dialog' : undefined}
        aria-label={popupOpen ? label : undefined}
        onClick={popupOpen && id === 'insert' ? (event) => {
          // Insert commands return focus to the document or open a dialog.
          if ((event.target as Element).closest('button:enabled')) setOpen(false)
        } : undefined}
      >
        {children}
      </div>
    </div>
  )
}

export function Ribbon({
  editor,
  disabled,
  dirty,
  onSave,
  onSaveAs,
  onFind,
  autoSave,
  onToggleAutoSave,
  imageEnabled,
  onInsertImage,
  onImageHost,
  frontmatterOpen,
  onToggleFrontmatter,
  sourceViewOpen,
  onToggleSource,
  outlineOpen,
  onToggleOutline,
  hasOutline,
  backlinksOpen,
  tagsOpen,
  onToggleTags,
  onToggleBacklinks,
  onOpenGraph,
  onCheckResources,
  onCopyBlockLink,
  spellcheck,
  onToggleSpellcheck,
  mdTheme,
  onMarkdownTheme,
  aiOpen,
  onToggleAi,
  sourceMode = false,
  sourceHistory,
  redactEnabled,
  onToggleRedact,
}: Props) {
  const { lang, t } = useI18n()
  const collapse = useRibbonCollapse('mdapp.ribbonCollapsed', {
    collapse: t('ribbonCollapse'),
    expand: t('ribbonExpand'),
  })
  const [widthBand, setWidthBand] = useState(Infinity)
  const [quickOpen, setQuickOpen] = useState(false)
  const quickRef = useRef<HTMLDivElement | null>(null)
  const compactGroup = (threshold: number) => widthBand < threshold
  const compactQuick = compactGroup(1100)
  useDismissablePopover(compactQuick && quickOpen, () => setQuickOpen(false), {
    inside: () => [quickRef.current],
    escape: true,
  })
  useEffect(() => {
    if (!compactQuick) setQuickOpen(false)
  }, [compactQuick])
  useLayoutEffect(() => {
    const element = collapse.rootRef.current
    if (!element) return
    // Only crossing a threshold changes the rendered controls.
    let previous = Infinity
    return observeRibbonWidth(element, (width) => {
      const band = [1120, 1100, 940, 660, 620, 540].find(limit => width >= limit) ?? 0
      if (previous !== band) setWidthBand(band)
      previous = band
    }, () => element.getBoundingClientRect().width)
  }, [collapse.rootRef])
  const [linkOpen, setLinkOpen] = useState(false)
  const [linkUrl, setLinkUrl] = useState('')
  const linkInputRef = useRef<HTMLInputElement>(null)
  const linkAnchorRef = useRef<HTMLSpanElement>(null)

  const state = useEditorState({
    editor,
    selector: ({ editor: e }) => {
      if (!e) return null
      const style: BlockStyle = e.isActive('codeBlock')
        ? 'codeBlock'
        : e.isActive('blockquote')
          ? 'quote'
          : e.isActive('heading')
            ? (`h${e.getAttributes('heading').level}` as BlockStyle)
            : 'paragraph'
      return {
        style,
        empty: e.isEmpty,
        bold: e.isActive('bold'),
        italic: e.isActive('italic'),
        strike: e.isActive('strike'),
        highlight: e.isActive('highlight'),
        code: e.isActive('code'),
        link: e.isActive('link'),
        bullet: e.isActive('bulletList'),
        ordered: e.isActive('orderedList'),
        task: e.isActive('taskList'),
        canUndo: e.can().undo(),
        canRedo: e.can().redo(),
      }
    },
  })

  useEffect(() => {
    if (linkOpen) linkInputRef.current?.focus()
  }, [linkOpen])

  useDismissablePopover(linkOpen, () => setLinkOpen(false), {
    inside: () => [linkAnchorRef.current],
  })

  const off = disabled || sourceMode || sourceViewOpen || !editor || !state
  const findOff = disabled || sourceViewOpen

  const openLink = () => {
    if (!editor) return
    setLinkUrl(String(editor.getAttributes('link').href ?? ''))
    setLinkOpen((v) => !v)
  }

  const applyLink = () => {
    if (!editor) return
    uiOp(editor, { op: 'setLink', target: 'selection', href: linkUrl.trim() || null })
    setLinkOpen(false)
  }

  const ICON = 16
  const collapseLabel = collapse.collapsed ? t('ribbonExpand') : t('ribbonCollapse')
  const collapseTip = `${collapseLabel} (${RIBBON_TOGGLE_SHORTCUT})`

  return (
    <div
      className={`ribbon markdown-ribbon ${collapse.rootClass}`}
      data-compact={compactQuick ? 'true' : 'false'}
      data-minimal={compactGroup(540) ? 'true' : 'false'}
      ref={collapse.rootRef}
    >
      <div className="ribbon-tabs">
        <div className="md-ribbon-quick-actions">
          <button
            type="button"
            className="qa-btn qa-save"
            data-tip={t('save')}
            aria-label={t('save')}
            disabled={disabled || !dirty}
            onMouseDown={(e) => e.preventDefault()}
            onClick={onSave}
          >
            <IconSave size={ICON} />
            <span>{t('save').replace(/\s*\([^)]*\)\s*$/, '')}</span>
          </button>
          <button
            type="button"
            className="qa-btn qa-undo"
            data-tip={t('undo')}
            aria-label={t('undo')}
            disabled={sourceHistory ? !sourceHistory.canUndo : off || !state?.canUndo}
            onMouseDown={(e) => e.preventDefault()}
            onClick={() =>
              sourceHistory ? sourceHistory.undo() : editor?.chain().focus().undo().run()
            }
          >
            <IconUndo size={ICON} />
          </button>
          <button
            type="button"
            className="qa-btn qa-redo"
            data-tip={t('redo')}
            aria-label={t('redo')}
            disabled={sourceHistory ? !sourceHistory.canRedo : off || !state?.canRedo}
            onMouseDown={(e) => e.preventDefault()}
            onClick={() =>
              sourceHistory ? sourceHistory.redo() : editor?.chain().focus().redo().run()
            }
          >
            <IconRedo size={ICON} />
          </button>
          {!compactQuick && <span className="qa-sep" aria-hidden="true" />}
          <div className="md-ribbon-quick-extra" ref={quickRef}>
            {compactQuick && (
              <button
                type="button"
                className="md-ribbon-quick-trigger"
                data-tip={t('ribbonMoreActions')}
                aria-label={t('ribbonMoreActions')}
                aria-haspopup="dialog"
                aria-expanded={quickOpen}
                aria-controls="md-ribbon-quick-menu"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => setQuickOpen((value) => !value)}
              >
                <IconMore size={ICON} />
              </button>
            )}
            <div
              id="md-ribbon-quick-menu"
              className="md-ribbon-quick-panel"
              hidden={compactQuick && !quickOpen}
              role={compactQuick && quickOpen ? 'dialog' : undefined}
              aria-label={compactQuick && quickOpen ? t('ribbonMoreActions') : undefined}
              onClick={(e) => {
                if ((e.target as HTMLElement).closest('button')) setQuickOpen(false)
              }}
            >
              <button
                type="button"
                className="qa-btn qa-save-as"
                data-tip={t('saveAs')}
                aria-label={t('saveAs')}
                disabled={disabled}
                onMouseDown={(e) => e.preventDefault()}
                onClick={onSaveAs}
              >
                <IconSaveAs size={ICON} />
                <span>{t('saveAs')}</span>
              </button>
              {!compactQuick && <span className="qa-sep" aria-hidden="true" />}
              <button
                type="button"
                className="qa-btn qa-find"
                data-tip={t('findTip')}
                aria-label={t('findTip')}
                disabled={findOff}
                onMouseDown={(e) => e.preventDefault()}
                onClick={onFind}
              >
                <IconSearch size={ICON} />
                <span>{t('findTip').replace(/\s*\([^)]*\)\s*$/, '')}</span>
              </button>
              <label
                className={`autosave-toggle${autoSave ? ' on' : ''}`}
                data-tip={t('autoSaveTip')}
              >
                <span className="autosave-knob" />
                <span className="autosave-text">{t('autoSave')}</span>
                <input
                  type="checkbox"
                  checked={autoSave}
                  onChange={(e) => onToggleAutoSave(e.target.checked)}
                />
              </label>
            </div>
          </div>
        </div>
        <div className="ribbon-mode-cluster">
          <button
            type="button"
            className={`ribbon-agent-btn${aiOpen ? ' active' : ''}`}
            data-testid="agent-toggle"
            data-tip={t('aiOpenAssistant')}
            aria-label={t('aiOpenAssistant')}
            aria-pressed={aiOpen}
            disabled={disabled}
            onMouseDown={(e) => e.preventDefault()}
            onClick={onToggleAi}
          >
            <IconSparkles size={15} />
            <span>Agent</span>
          </button>
          <button
            type="button"
            className={collapse.collapsed ? 'ribbon-expand-btn' : 'ribbon-collapse-btn'}
            data-tip={collapseTip}
            aria-label={collapseTip}
            aria-expanded={!collapse.collapsed}
            aria-controls="markdown-ribbon-body"
            onMouseDown={(e) => e.preventDefault()}
            onClick={collapse.toggle}
          >
            {collapse.collapsed ? <IconChevronDown size={16} /> : <IconChevronUp size={16} />}
          </button>
        </div>
      </div>

      <div className="ribbon-body" id="markdown-ribbon-body" data-ribbon-body="">
        {!sourceMode && (
          <RibbonGroup id="style" label={t('ribbonStyleGroup')} collapsed={compactGroup(540)}>
            <Dropdown
              className="rb-style"
              ariaLabel={`${t('ribbonStyleGroup')}: ${t(STYLE_LABEL[state?.style ?? 'paragraph'])}`}
              value={state?.style ?? 'paragraph'}
              disabled={off}
              options={(Object.keys(STYLE_LABEL) as BlockStyle[]).map((s) => ({
                value: s,
                label: t(STYLE_LABEL[s]),
              }))}
              onPick={(s) => editor && applyBlockStyle(editor, s)}
            />
          </RibbonGroup>
        )}

        {!sourceMode && (
          <RibbonGroup id="text" label={t('ribbonTextGroup')} collapsed={compactGroup(620)}>
            <IconBtn
              title={t('bold')}
              active={state?.bold}
              disabled={off}
              onClick={() => toggleStyle(editor, 'bold')}
            >
              <IconBold size={ICON} />
            </IconBtn>
            <IconBtn
              title={t('italic')}
              active={state?.italic}
              disabled={off}
              onClick={() => toggleStyle(editor, 'italic')}
            >
              <IconItalic size={ICON} />
            </IconBtn>
            <IconBtn
              title={t('strike')}
              active={state?.strike}
              disabled={off}
              onClick={() => toggleStyle(editor, 'strike')}
            >
              <IconStrike size={ICON} />
            </IconBtn>
            <IconBtn
              title={t('highlight')}
              active={state?.highlight}
              disabled={off}
              onClick={() => toggleStyle(editor, 'highlight')}
            >
              <span className="md-highlight-glyph">
                <IconHighlight size={ICON} />
                <span className="md-highlight-bar" />
              </span>
            </IconBtn>
            <IconBtn
              title={t('inlineCode')}
              active={state?.code}
              disabled={off}
              onClick={() => toggleStyle(editor, 'code')}
            >
              <IconInlineCode size={ICON} />
            </IconBtn>
            <span className="rb-link-anchor" ref={linkAnchorRef}>
              <IconBtn title={t('link')} active={state?.link} disabled={off} onClick={openLink}>
                <IconLink size={ICON} />
              </IconBtn>
              {linkOpen && (
                <span className="rb-link-pop" onMouseDown={(e) => e.stopPropagation()}>
                  <input
                    ref={linkInputRef}
                    value={linkUrl}
                    placeholder={t('linkPlaceholder')}
                    onChange={(e) => setLinkUrl(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter' && linkUrl.trim()) applyLink()
                      if (e.key === 'Escape') setLinkOpen(false)
                    }}
                  />
                  <button type="button" disabled={!linkUrl.trim()} onClick={applyLink}>
                    {t('linkApply')}
                  </button>
                </span>
              )}
            </span>
            <IconBtn title={t('blockLink')} disabled={off} onClick={onCopyBlockLink}>
              <IconBlockLink size={ICON} />
            </IconBtn>
          </RibbonGroup>
        )}

        {!sourceMode && (
          <RibbonGroup id="lists" label={t('ribbonListGroup')} collapsed={compactGroup(660)}>
            <IconBtn
              title={t('bulletList')}
              active={state?.bullet}
              disabled={off}
              onClick={() => toggleList(editor, 'bullet')}
            >
              <IconBullets size={ICON} />
            </IconBtn>
            <IconBtn
              title={t('orderedList')}
              active={state?.ordered}
              disabled={off}
              onClick={() => toggleList(editor, 'ordered')}
            >
              <IconNumbered size={ICON} />
            </IconBtn>
            <IconBtn
              title={t('taskList')}
              active={state?.task}
              disabled={off}
              onClick={() => toggleList(editor, 'task')}
            >
              <IconTaskList size={ICON} />
            </IconBtn>
          </RibbonGroup>
        )}

        {!sourceMode && (
          <RibbonGroup id="insert" label={t('ribbonInsertGroup')} collapsed={compactGroup(940)}>
            <IconBtn
              title={t('insertTable')}
              disabled={off}
              onClick={() => editor && uiOp(editor, { op: 'insertTable', after: 'selection' })}
            >
              <IconTable size={ICON} />
            </IconBtn>
            <IconBtn
              title={t('insertImage')}
              label={compactGroup(940) ? t('insertImageMenu') : t('insertImage')}
              prominent
              disabled={off || !imageEnabled}
              onClick={onInsertImage}
            >
              <IconPicture size={ICON} />
            </IconBtn>
            <IconBtn
              title={t('imageHostTitle')}
              label={t('imageHostMenu')}
              hasPopup="dialog"
              onClick={onImageHost}
            >
              <IconCloudUpload size={ICON} />
            </IconBtn>
            <IconBtn
              title={t('insertHr')}
              disabled={off}
              onClick={() =>
                editor && uiOp(editor, { op: 'insertHorizontalRule', after: 'selection' })
              }
            >
              <IconHr size={ICON} />
            </IconBtn>
          </RibbonGroup>
        )}

        <RibbonGroup id="view" label={t('ribbonViewGroup')} collapsed={compactGroup(1120)}>
          {!sourceMode && (
            <IconBtn
              title={t('sourceView')}
              prominent
              active={sourceViewOpen}
              disabled={disabled}
              onClick={onToggleSource}
            >
              <IconSourceCode size={ICON} />
            </IconBtn>
          )}
          {!sourceMode && (
            <IconBtn
              title={t('fmProperties')}
              active={frontmatterOpen}
              disabled={disabled}
              onClick={onToggleFrontmatter}
            >
              <IconProperties size={ICON} />
            </IconBtn>
          )}
          {!sourceMode && (
            <IconBtn
              title={t('outline')}
              active={outlineOpen}
              disabled={disabled || (!hasOutline && !outlineOpen)}
              onClick={onToggleOutline}
            >
              <IconOutlineView size={ICON} />
            </IconBtn>
          )}
          <ThemePicker
            mdTheme={mdTheme}
            disabled={disabled || sourceMode || sourceViewOpen}
            onPick={onMarkdownTheme}
          />
          {!sourceMode && <span className="md-ribbon-subsep" aria-hidden="true" />}
          {!sourceMode && (
            <IconBtn
              title={t('backlinks')}
              active={backlinksOpen}
              disabled={disabled}
              onClick={onToggleBacklinks}
            >
              <IconBacklinks size={ICON} />
            </IconBtn>
          )}
          {!sourceMode && (
            <IconBtn title={t('tags')} active={tagsOpen} disabled={disabled} onClick={onToggleTags}>
              <IconTag size={ICON} />
            </IconBtn>
          )}
          {!sourceMode && onCheckResources && <IconBtn title={resourceStrings[lang].check} disabled={disabled} onClick={onCheckResources}>
            <V2Icon name="check" size={ICON} />
          </IconBtn>}
          {!sourceMode && (
            <IconBtn title={t('graph')} disabled={disabled} onClick={onOpenGraph}>
              <IconGraph size={ICON} />
            </IconBtn>
          )}
          {!sourceMode && <span className="md-ribbon-subsep" aria-hidden="true" />}
          <IconBtn
            title={t('spellcheck')}
            active={spellcheck}
            disabled={disabled}
            onClick={onToggleSpellcheck}
          >
            <IconSpellcheck size={ICON} />
          </IconBtn>
          {!sourceMode && (
            <IconBtn
              title={t('redactEnable')}
              label={t('ribbonRedact')}
              active={redactEnabled}
              disabled={disabled}
              onClick={() => onToggleRedact(!redactEnabled)}
            >
              <IconEyeOff size={ICON} />
            </IconBtn>
          )}
        </RibbonGroup>
      </div>
    </div>
  )
}
