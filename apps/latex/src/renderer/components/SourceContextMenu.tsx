import { useLayoutEffect, useRef, type RefObject } from 'react'
import { selectAll, redoDepth, undoDepth } from '@codemirror/commands'
import type { EditorState } from '@codemirror/state'
import type { Lang } from '@neuprose/i18n'
import { formatLabel } from '../format-strings'
import type { SourceEditorHandle } from '../SourceEditor'

export interface SourceMenuAnchor { x: number; y: number; state: EditorState }
export function SourceContextMenu({ anchor, editor, lang, undoLabel, redoLabel, editable, syncReady, close, onQuote, onSync, onRename, onError }: {
  anchor: SourceMenuAnchor; editor: RefObject<SourceEditorHandle | null>; lang: Lang; undoLabel: string; redoLabel: string;
  editable: boolean; syncReady: boolean; close: () => void; onQuote: () => void; onSync: () => void; onRename: () => void; onError: (error: unknown) => void
}) {
  const menu = useRef<HTMLDivElement>(null)
  const closeRef = useRef(close); closeRef.current = close
  useLayoutEffect(() => {
    const node = menu.current!
    node.style.left = `${Math.max(4, Math.min(anchor.x, innerWidth - node.offsetWidth - 4))}px`
    node.style.top = `${Math.max(4, Math.min(anchor.y, innerHeight - node.offsetHeight - 4))}px`
    node.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus({ preventScroll: true })
    const outside = (event: Event) => { if (!node.contains(event.target as Node)) closeRef.current() }
    const dismiss = () => closeRef.current()
    window.addEventListener('pointerdown', outside, true); window.addEventListener('focusin', outside); window.addEventListener('blur', dismiss); window.addEventListener('resize', dismiss)
    return () => { window.removeEventListener('pointerdown', outside, true); window.removeEventListener('focusin', outside); window.removeEventListener('blur', dismiss); window.removeEventListener('resize', dismiss) }
  }, [anchor])
  const selected = !anchor.state.selection.main.empty
  const invoke = (action: () => void | Promise<void>, restore = true) => {
    const view = editor.current?.getView()
    close()
    if (!view || view.state.doc !== anchor.state.doc || !view.state.selection.eq(anchor.state.selection)) return
    if (restore) view.focus()
    void Promise.resolve().then(action).catch(onError)
  }
  const clipboard = async (action: 'copy' | 'cut' | 'paste') => {
    const { from, to } = anchor.state.selection.main
    if (action === 'paste') {
      const text = await navigator.clipboard.readText()
      if (text) editor.current?.replaceIfCurrent(anchor.state, from, to, text.replace(/\r\n?/g, '\n'))
    } else {
      await navigator.clipboard.writeText(anchor.state.sliceDoc(from, to))
      if (action === 'cut') editor.current?.replaceIfCurrent(anchor.state, from, to, '')
    }
  }
  return <div ref={menu} role="menu" className="latex-source-menu" data-testid="latex-source-menu" onContextMenu={e => e.preventDefault()} onKeyDown={e => {
    if (e.key === 'Escape') { e.preventDefault(); close(); editor.current?.focus(); return }
    if (!['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(e.key)) return
    e.preventDefault()
    const buttons = Array.from(e.currentTarget.querySelectorAll<HTMLButtonElement>('button:not(:disabled)'))
    const i = buttons.indexOf(document.activeElement as HTMLButtonElement)
    buttons[e.key === 'Home' ? 0 : e.key === 'End' ? buttons.length - 1 : (i + (e.key === 'ArrowDown' ? 1 : -1) + buttons.length) % buttons.length]?.focus()
  }}>
    <button role="menuitem" disabled={!selected} data-testid="latex-insert-selection-chat" onClick={() => invoke(onQuote, false)}>{formatLabel(lang, 'insertChat')}</button>
    <button role="menuitem" disabled={!syncReady} onClick={() => invoke(onSync)}>{formatLabel(lang, 'locatePdf')}</button>
    <button role="menuitem" data-testid="latex-rename-references" disabled={!editable} onClick={() => invoke(onRename, false)}>{lang === 'zh' || lang === 'zh-TW' ? '重命名引用' : 'Rename references'}</button><hr />
    <button role="menuitem" disabled={!editable || !undoDepth(anchor.state)} onClick={() => invoke(() => editor.current?.undo())}>{undoLabel}</button>
    <button role="menuitem" disabled={!editable || !redoDepth(anchor.state)} onClick={() => invoke(() => editor.current?.redo())}>{redoLabel}</button>
    {(['cut', 'copy', 'paste'] as const).map(action => <button role="menuitem" key={action} disabled={action === 'paste' ? !editable : !selected || (action === 'cut' && !editable)} onClick={() => invoke(() => clipboard(action))}>{formatLabel(lang, action)}</button>)}
    <button role="menuitem" onClick={() => invoke(() => { const view = editor.current?.getView(); if (view) selectAll(view) })}>{formatLabel(lang, 'all')}</button>
  </div>
}
