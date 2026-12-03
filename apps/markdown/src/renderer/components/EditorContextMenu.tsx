import { useEffect, useState } from 'react'
import type { Editor } from '@tiptap/core'
import { ContextMenu, type MenuEntry, type SubmenuEntry } from '@neuprose/ui'
import { useI18n } from '../i18n/locale'
import { openMathCreate } from '../editor/mathEdit'
import { MERMAID_TEMPLATE } from '../editor/mermaid'
import { WAVEDROM_TEMPLATE } from '../editor/wavedrom'
import { insertFootnote } from '../editor/footnote'
import { uiOp } from '../editor/ops'

const IS_MAC = typeof navigator !== 'undefined' && navigator.platform.toLowerCase().includes('mac')
const MOD = IS_MAC ? '⌘' : 'Ctrl+'

interface ContextState {
  x: number
  y: number
  hasSelection: boolean
  selectedText: string
  imageSrc: string | null
  activeBlock: 'paragraph' | 'h1' | 'h2' | 'h3' | 'quote' | 'codeBlock'
}

export function insertIntoChatLabel(lang: string): string {
  return lang === 'zh-TW' ? '插入到對話' : lang === 'zh' ? '插入到对话' : 'Insert into chat'
}

interface Props {
  onInsertIntoChat?: (() => void) | undefined
  editor: Editor | null
  disabled?: boolean
  imageEnabled: boolean
  onInsertImage: () => void
  onImageHost: () => void
  onFind: () => void
  onCopyBlockLink: () => void
  onViewImage: (src: string) => void
  onSaveImageAs: (src: string) => void
}

export function EditorContextMenu({
  editor,
  disabled = false,
  imageEnabled,
  onInsertIntoChat,
  onInsertImage,
  onImageHost,
  onFind,
  onCopyBlockLink,
  onViewImage,
  onSaveImageAs,
}: Props) {
  const { t, lang } = useI18n()
  const [menu, setMenu] = useState<ContextState | null>(null)

  useEffect(() => {
    if (!editor || disabled) {
      setMenu(null)
      return
    }
    const dom = editor.view.dom
    const onContextMenu = (event: MouseEvent) => {

      if (event.defaultPrevented) return
      event.preventDefault()
      const { from, to, empty } = editor.state.selection
      const targetEl = event.target instanceof HTMLElement ? event.target : null
      const img = targetEl?.closest('img:not(.ProseMirror-separator)') as HTMLImageElement | null
      const imageSrc = img?.currentSrc || img?.getAttribute('src') || null
      const activeBlock: ContextState['activeBlock'] = editor.isActive('codeBlock')
        ? 'codeBlock'
        : editor.isActive('blockquote')
          ? 'quote'
          : editor.isActive('heading', { level: 1 })
            ? 'h1'
            : editor.isActive('heading', { level: 2 })
              ? 'h2'
              : editor.isActive('heading', { level: 3 })
                ? 'h3'
                : 'paragraph'

      setMenu({
        x: event.clientX,
        y: event.clientY,
        hasSelection: !empty,
        selectedText: empty ? '' : editor.state.doc.textBetween(from, to, '\n', '\n'),
        imageSrc,
        activeBlock,
      })
    }
    dom.addEventListener('contextmenu', onContextMenu)
    return () => dom.removeEventListener('contextmenu', onContextMenu)
  }, [editor, disabled])

  if (!menu || !editor) return null

  const copyText = () => {
    if (!menu.hasSelection) return
    editor.view.focus()
    if (!document.execCommand?.('copy') && menu.selectedText) {
      void navigator.clipboard?.writeText(menu.selectedText).catch(() => {})
    }
  }

  const cutText = () => {
    if (!menu.hasSelection) return
    editor.view.focus()
    if (!document.execCommand?.('cut')) {
      if (menu.selectedText) {
        void navigator.clipboard?.writeText(menu.selectedText).catch(() => {})
      }
      editor.chain().focus().deleteSelection().run()
    }
  }

  const pasteText = () => {
    editor.view.focus()
    void navigator.clipboard
      ?.readText()
      .then((text) => {
        if (text) editor.chain().focus().insertContent(text).run()
      })
      .catch(() => {
        document.execCommand?.('paste')
      })
  }

  const blockSubmenu: SubmenuEntry[] = [
    {
      id: 'ctx-p',
      label: t('styleParagraph'),
      checked: menu.activeBlock === 'paragraph',
      onSelect: () => uiOp(editor, { op: 'setBlockType', target: 'selection', type: 'paragraph' }),
    },
    {
      id: 'ctx-h1',
      label: t('styleH1'),
      checked: menu.activeBlock === 'h1',
      onSelect: () =>
        uiOp(editor, { op: 'setBlockType', target: 'selection', type: 'heading', level: 1 }),
    },
    {
      id: 'ctx-h2',
      label: t('styleH2'),
      checked: menu.activeBlock === 'h2',
      onSelect: () =>
        uiOp(editor, { op: 'setBlockType', target: 'selection', type: 'heading', level: 2 }),
    },
    {
      id: 'ctx-h3',
      label: t('styleH3'),
      checked: menu.activeBlock === 'h3',
      onSelect: () =>
        uiOp(editor, { op: 'setBlockType', target: 'selection', type: 'heading', level: 3 }),
    },
    {
      id: 'ctx-quote',
      label: t('styleQuote'),
      checked: menu.activeBlock === 'quote',
      onSelect: () =>
        uiOp(editor, { op: 'setBlockType', target: 'selection', type: 'blockquote' }),
    },
    {
      id: 'ctx-code',
      label: t('styleCodeBlock'),
      checked: menu.activeBlock === 'codeBlock',
      onSelect: () => uiOp(editor, { op: 'setBlockType', target: 'selection', type: 'codeBlock' }),
    },
  ]

  const insertSubmenu: SubmenuEntry[] = [
    {
      id: 'ctx-ins-table',
      label: t('insertTable'),
      icon: 'table',
      onSelect: () => uiOp(editor, { op: 'insertTable', after: 'selection' }),
    },
    {
      id: 'ctx-ins-hr',
      label: t('insertHr'),
      icon: 'horizontal-rule',
      onSelect: () => uiOp(editor, { op: 'insertHorizontalRule', after: 'selection' }),
    },
    {
      id: 'ctx-ins-math',
      label: t('insertMathMenu'),
      icon: 'equation',
      ariaHasPopup: 'dialog',
      onSelect: () => openMathCreate(editor),
    },
    {
      id: 'ctx-ins-diagram',
      label: t('insertDiagram'),
      icon: 'mermaid',
      onSelect: () =>
        uiOp(editor, { op: 'insertContent', after: 'selection', markdown: MERMAID_TEMPLATE }),
    },
    {
      id: 'ctx-ins-waveform',
      label: t('insertWaveform'),
      icon: 'timeline',
      onSelect: () =>
        uiOp(editor, { op: 'insertContent', after: 'selection', markdown: WAVEDROM_TEMPLATE }),
    },
    {
      id: 'ctx-ins-footnote',
      label: t('insertFootnote'),
      icon: 'footnote',
      onSelect: () => insertFootnote(editor),
    },
    { type: 'separator' },
    {
      id: 'ctx-ins-image',
      label: t('insertImageMenu'),
      icon: 'image',
      disabled: !imageEnabled,
      ariaHasPopup: 'dialog',
      onSelect: onInsertImage,
    },
  ]

  const items: MenuEntry[] = [
    ...(menu.hasSelection && onInsertIntoChat ? [{ id: 'insert-into-chat', label: insertIntoChatLabel(lang), onSelect: onInsertIntoChat }] : []),
    ...(menu.imageSrc
      ? ([
          {
            id: 'ctx-view-img',
            label: t('viewImage'),
            icon: 'eye',
            onSelect: () => onViewImage(menu.imageSrc!),
          },
          {
            id: 'ctx-save-img',
            label: t('saveImageAs'),
            icon: 'save-as',
            ariaHasPopup: 'dialog',
            onSelect: () => onSaveImageAs(menu.imageSrc!),
          },
          { type: 'separator' },
        ] satisfies MenuEntry[])
      : []),
    {
      id: 'ctx-cut',
      label: t('cut'),
      icon: 'cut',
      shortcut: `${MOD}X`,
      disabled: !menu.hasSelection,
      onSelect: cutText,
    },
    {
      id: 'ctx-copy',
      label: t('copy'),
      icon: 'copy',
      shortcut: `${MOD}C`,
      disabled: !menu.hasSelection,
      onSelect: copyText,
    },
    {
      id: 'ctx-paste',
      label: t('paste'),
      icon: 'paste',
      shortcut: `${MOD}V`,
      onSelect: pasteText,
    },
    {
      id: 'ctx-select-all',
      label: t('selectAll'),
      icon: 'select-all',
      shortcut: `${MOD}A`,
      onSelect: () => editor.chain().focus().selectAll().run(),
    },
    { type: 'separator' },
    {
      type: 'submenu',
      id: 'ctx-block',
      label: t('ribbonStyleGroup'),
      icon: 'paragraph',
      submenu: blockSubmenu,
    },
    {
      type: 'submenu',
      id: 'ctx-insert',
      label: t('ribbonInsertGroup'),
      icon: 'plus',
      submenu: insertSubmenu,
    },
    {
      id: 'ctx-block-link',
      label: t('blockLink'),
      icon: 'block-link',
      onSelect: onCopyBlockLink,
    },
    { type: 'separator' },
    {
      id: 'ctx-find',
      label: t('findMenu'),
      icon: 'search',
      shortcut: `${MOD}F`,
      ariaHasPopup: 'dialog',
      onSelect: onFind,
    },
    {
      id: 'ctx-image-host',
      label: t('imageHostMenu'),
      icon: 'cloud-upload',
      ariaHasPopup: 'dialog',
      onSelect: onImageHost,
    },
  ]

  return (
    <ContextMenu
      x={menu.x}
      y={menu.y}
      items={items}
      keepFocus
      className="md-editor-context-menu"
      onClose={() => setMenu(null)}
    />
  )
}
