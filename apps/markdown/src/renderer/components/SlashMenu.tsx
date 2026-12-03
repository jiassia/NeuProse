import {
  forwardRef,
  useEffect,
  useImperativeHandle,
  useLayoutEffect,
  useRef,
  useState,
} from 'react'
import {
  VIEWPORT_SAFE_MARGIN,
  V2Icon,
  clampAnchorMenuPosition,
  type ClampedMenuBox,
} from '@neuprose/ui'
import type { SlashMenuState } from '../editor/slashCommand'
import { useI18n } from '../i18n/locale'

export interface SlashMenuHandle {
  handleKey(event: KeyboardEvent): boolean
}

interface Props {
  state: SlashMenuState | null
  onDismiss: () => void
}

export const SlashMenu = forwardRef<SlashMenuHandle, Props>(function SlashMenu(
  { state, onDismiss },
  ref,
) {
  const { t } = useI18n()
  const [index, setIndex] = useState(0)
  const menuRef = useRef<HTMLDivElement | null>(null)
  const itemRefs = useRef<Map<number, HTMLButtonElement>>(new Map())
  const [box, setBox] = useState<ClampedMenuBox | null>(null)

  const count = state?.items.length ?? 0

  useEffect(() => {
    setIndex(0)
  }, [state?.items])

  useEffect(() => {
    itemRefs.current.get(index)?.scrollIntoView?.({ block: 'nearest' })
  }, [index])

  useLayoutEffect(() => {
    if (!state?.clientRect) {
      setBox(null)
      return
    }
    const rect = state.clientRect
    const measured = menuRef.current?.getBoundingClientRect()
    const vw = window.innerWidth > 0 ? window.innerWidth : 1024
    const vh = window.innerHeight > 0 ? window.innerHeight : 768
    const width = measured && measured.width > 0 ? measured.width : 210
    const height = measured && measured.height > 0 ? measured.height : 240
    setBox(
      clampAnchorMenuPosition(
        rect,
        { width, height },
        { width: vw, height: vh },
        { gap: 4, margin: VIEWPORT_SAFE_MARGIN },
      ),
    )
  }, [state?.clientRect, count])

  useImperativeHandle(
    ref,
    () => ({
      handleKey(event: KeyboardEvent): boolean {
        if (!state) return false
        if (event.key === 'ArrowDown') {
          setIndex((i) => (count === 0 ? 0 : (i + 1) % count))
          return true
        }
        if (event.key === 'ArrowUp') {
          setIndex((i) => (count === 0 ? 0 : (i - 1 + count) % count))
          return true
        }
        if (event.key === 'Enter') {
          const item = state.items[index]
          if (item) state.command(item)
          return true
        }
        if (event.key === 'Escape') {
          onDismiss()
          return true
        }
        return false
      },
    }),
    [state, index, count, onDismiss],
  )

  if (!state || !state.clientRect) return null

  return (
    <div
      ref={menuRef}
      role="menu"
      className="as-v2-menu as-v2-menu--fixed slash-menu"
      style={
        box
          ? {
              left: box.left,
              top: box.top,
              maxWidth: box.maxWidth,
              maxHeight: box.maxHeight,
              transformOrigin: box.transformOrigin,
            }
          : {
              left: Math.max(VIEWPORT_SAFE_MARGIN, state.clientRect.left),
              top: Math.max(VIEWPORT_SAFE_MARGIN, state.clientRect.bottom + 4),
            }
      }
      onMouseDown={(e) => e.preventDefault()}
    >
      {state.items.length === 0 ? (
        <div className="slash-empty">{t('slashNoResults')}</div>
      ) : (
        state.items.map((item, i) => (
          <button
            key={item.id}
            ref={(el) => {
              if (el) itemRefs.current.set(i, el)
              else itemRefs.current.delete(i)
            }}
            type="button"
            role="menuitem"
            aria-haspopup={item.opensDialog ? 'dialog' : undefined}
            className={`as-v2-menu-item slash-item${i === index ? ' is-active active' : ''}`}
            onMouseEnter={() => setIndex(i)}
            onClick={() => state.command(item)}
          >
            <span className="as-v2-menu-icon" aria-hidden="true">
              <V2Icon name={item.icon} size={15} />
            </span>
            <span className="as-v2-menu-label">{t(item.labelKey)}</span>
          </button>
        ))
      )}
    </div>
  )
})
