import { useEffect, useLayoutEffect, useRef, useState } from 'react'
import type { ReactNode } from 'react'
import type { Editor } from '@tiptap/core'
import { useEditorState } from '@tiptap/react'
import { VIEWPORT_SAFE_MARGIN } from '@neuprose/ui'
import { useI18n } from '../i18n/locale'
import {
  IconColDelete,
  IconColInsertLeft,
  IconColInsertRight,
  IconHeaderRow,
  IconRowDelete,
  IconRowInsertAbove,
  IconRowInsertBelow,
  IconTableDelete,
} from './icons'
import { uiOp, type TableAction } from '../editor/ops'

interface Props {
  editor: Editor | null

  scrollRef: React.RefObject<HTMLElement | null>

  zoom: number
}

function Btn({
  title,
  danger,
  onClick,
  children,
}: {
  title: string
  danger?: boolean
  onClick: () => void
  children: ReactNode
}) {

  return (
    <button
      type="button"
      className={`tm-btn${danger ? ' danger' : ''}`}
      aria-label={title}
      data-tip={title}
      onMouseDown={(e) => e.preventDefault()}
      onClick={onClick}
    >
      {children}
    </button>
  )
}

export function TableMenu({ editor, scrollRef, zoom }: Props) {
  const { t } = useI18n()
  const menuRef = useRef<HTMLDivElement | null>(null)
  const [tableRect, setTableRect] = useState<{ top: number; bottom: number; right: number } | null>(
    null,
  )
  const [pos, setPos] = useState<{ top: number; left: number } | null>(null)

  const inTable = useEditorState({
    editor,
    selector: ({ editor: e }) => Boolean(e?.isActive('table')),
  })

  useEffect(() => {
    if (!editor || !inTable) {
      setTableRect(null)
      setPos(null)
      return
    }
    const reposition = () => {
      const { from } = editor.state.selection
      const dom = editor.view.domAtPos(from).node
      const el = dom instanceof HTMLElement ? dom : dom.parentElement
      const table = el?.closest('table')
      if (!table) {
        setTableRect(null)
        setPos(null)
        return
      }
      const r = table.getBoundingClientRect()
      setTableRect({ top: r.top, bottom: r.bottom, right: r.right })
    }
    reposition()
    editor.on('selectionUpdate', reposition)
    editor.on('update', reposition)
    const scroller = scrollRef.current
    scroller?.addEventListener('scroll', reposition, { passive: true })
    window.addEventListener('resize', reposition)
    return () => {
      editor.off('selectionUpdate', reposition)
      editor.off('update', reposition)
      scroller?.removeEventListener('scroll', reposition)
      window.removeEventListener('resize', reposition)
    }
  }, [editor, inTable, scrollRef, zoom])

  useLayoutEffect(() => {
    if (!tableRect) return
    const measured = menuRef.current?.getBoundingClientRect()
    const w = measured && measured.width > 0 ? measured.width : 260
    const h = measured && measured.height > 0 ? measured.height : 40
    const vw = window.innerWidth > 0 ? window.innerWidth : 1024
    const vh = window.innerHeight > 0 ? window.innerHeight : 768
    const left = Math.max(
      VIEWPORT_SAFE_MARGIN,
      Math.min(tableRect.right - w, vw - w - VIEWPORT_SAFE_MARGIN),
    )
    const rawAbove = tableRect.top - h - 6
    const top =
      rawAbove >= VIEWPORT_SAFE_MARGIN
        ? rawAbove
        : Math.min(vh - h - VIEWPORT_SAFE_MARGIN, Math.max(VIEWPORT_SAFE_MARGIN, tableRect.bottom + 6))
    setPos({ top, left })
  }, [tableRect])

  if (!editor || !inTable || !tableRect) return null
  const run = (action: TableAction) =>
    uiOp(editor, { op: 'editTable', target: 'selection', action })
  const ICON = 16

  return (
    <div
      ref={menuRef}
      role="toolbar"
      aria-label={t('insertTable')}
      className="table-menu"
      style={
        pos
          ? { position: 'fixed', top: pos.top, left: pos.left }
          : { position: 'fixed', top: VIEWPORT_SAFE_MARGIN, left: VIEWPORT_SAFE_MARGIN }
      }
      onMouseDown={(e) => e.preventDefault()}
    >
      <Btn title={t('tableRowAbove')} onClick={() => run('addRowBefore')}>
        <IconRowInsertAbove size={ICON} />
      </Btn>
      <Btn title={t('tableRowBelow')} onClick={() => run('addRowAfter')}>
        <IconRowInsertBelow size={ICON} />
      </Btn>
      <Btn title={t('tableDeleteRow')} danger onClick={() => run('deleteRow')}>
        <IconRowDelete size={ICON} />
      </Btn>
      <span className="tm-sep" aria-hidden="true" />
      <Btn title={t('tableColLeft')} onClick={() => run('addColumnBefore')}>
        <IconColInsertLeft size={ICON} />
      </Btn>
      <Btn title={t('tableColRight')} onClick={() => run('addColumnAfter')}>
        <IconColInsertRight size={ICON} />
      </Btn>
      <Btn title={t('tableDeleteCol')} danger onClick={() => run('deleteColumn')}>
        <IconColDelete size={ICON} />
      </Btn>
      <span className="tm-sep" aria-hidden="true" />
      <Btn title={t('tableToggleHeaderRow')} onClick={() => run('toggleHeaderRow')}>
        <IconHeaderRow size={ICON} />
      </Btn>
      <Btn title={t('tableDeleteTable')} danger onClick={() => run('deleteTable')}>
        <IconTableDelete size={ICON} />
      </Btn>
    </div>
  )
}
