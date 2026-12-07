import { insertIntoChatLabel } from './EditorContextMenu'
import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react'
import type { Editor } from '@tiptap/core'
import {
  VIEWPORT_SAFE_MARGIN,
  V2Icon,
  clampMenuPosition,
  type ClampedMenuBox,
} from '@neuprose/ui'
import { useI18n } from '../i18n/locale'
import { hasRedactionIn } from '../editor/Redaction'
import { RedactDialog } from '../editor/RedactDialog'

interface Props {
  editor: Editor | null
  enabled: boolean
  onInsertIntoChat?: (() => void) | undefined
}

export function RedactMenu({ editor, enabled, onInsertIntoChat }: Props) {
  const { t, lang } = useI18n()
  const [point, setPoint] = useState<{ x: number; y: number } | null>(null)
  const [seed, setSeed] = useState('')
  const [dialogOpen, setDialogOpen] = useState(false)
  const [isRedacted, setIsRedacted] = useState(false)
  const menuRef = useRef<HTMLDivElement | null>(null)
  const [box, setBox] = useState<ClampedMenuBox | null>(null)

  useEffect(() => {
    if (!editor) return
    const dom = editor.view.dom
    const onContextMenu = (event: MouseEvent) => {
      if (!enabled) return

      if (editor.state.selection.empty) return
      event.preventDefault()
      const { from, to } = editor.state.selection
      setSeed(editor.state.doc.textBetween(from, to, ' ').trim().slice(0, 24))
      setIsRedacted(hasRedactionIn(editor, from, to))
      setPoint({ x: event.clientX, y: event.clientY })
    }
    dom.addEventListener('contextmenu', onContextMenu)
    return () => dom.removeEventListener('contextmenu', onContextMenu)
  }, [editor, enabled])

  const recomputeBox = useCallback(() => {
    if (!point) return
    // Layout size, not the rect: the menu is mid-way through its scale-in when measured.
    const measured = menuRef.current
    const vw = window.innerWidth > 0 ? window.innerWidth : 1024
    const vh = window.innerHeight > 0 ? window.innerHeight : 768
    const width = measured && measured.offsetWidth > 0 ? measured.offsetWidth : 220
    const height = measured && measured.offsetHeight > 0 ? measured.offsetHeight : 96
    setBox(clampMenuPosition(point, { width, height }, { width: vw, height: vh }, VIEWPORT_SAFE_MARGIN))
  }, [point])

  useLayoutEffect(() => {
    if (!point) {
      setBox(null)
      return
    }
    recomputeBox()
    window.addEventListener('resize', recomputeBox)
    return () => window.removeEventListener('resize', recomputeBox)
  }, [point, recomputeBox, isRedacted])

  useEffect(() => {
    if (!point) return
    const close = () => setPoint(null)
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') close()
    }
    const timer = window.setTimeout(() => {
      window.addEventListener('mousedown', close)
      window.addEventListener('keydown', onKey)
    }, 0)
    return () => {
      window.clearTimeout(timer)
      window.removeEventListener('mousedown', close)
      window.removeEventListener('keydown', onKey)
    }
  }, [point])

  return (
    <>
      {point && (
        <div
          ref={menuRef}
          role="menu"
          aria-label={t('ribbonRedact')}
          className="as-v2-menu as-v2-context-menu redact-menu"
          style={
            box
              ? {
                  left: box.left,
                  top: box.top,
                  maxWidth: box.maxWidth,
                  maxHeight: box.maxHeight,
                  transformOrigin: box.transformOrigin,
                }
              : { left: point.x, top: point.y }
          }
          onMouseDown={(e) => {
            e.preventDefault()
            e.stopPropagation()
          }}
        >
          {onInsertIntoChat && <button type="button" role="menuitem" className="as-v2-menu-item redact-menu-item"
            onClick={() => { setPoint(null); onInsertIntoChat() }}>{insertIntoChatLabel(lang)}</button>}
          <button
            type="button"
            role="menuitem"
            aria-haspopup="dialog"
            className="as-v2-menu-item redact-menu-item"
            onClick={() => {
              setPoint(null)
              setDialogOpen(true)
            }}
          >
            <span className="as-v2-menu-icon" aria-hidden="true">
              <V2Icon name="eye-off" size={15} />
            </span>
            <span className="as-v2-menu-label">{t('redactMenuLabel')}</span>
          </button>
          {isRedacted && (
            <button
              type="button"
              role="menuitem"
              className="as-v2-menu-item redact-menu-item"
              onClick={() => {
                setPoint(null)
                editor!.chain().focus().unsetRedaction().run()
              }}
            >
              <span className="as-v2-menu-icon" aria-hidden="true">
                <V2Icon name="eye" size={15} />
              </span>
              <span className="as-v2-menu-label">{t('redactShowLabel')}</span>
            </button>
          )}
        </div>
      )}
      {dialogOpen && editor && (
        <RedactDialog
          seed={seed}
          onCancel={() => setDialogOpen(false)}
          onSubmit={(label) => {
            setDialogOpen(false)
            editor.chain().focus().setRedaction(label).run()
          }}
        />
      )}
    </>
  )
}
