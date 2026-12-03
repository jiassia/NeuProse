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
  type V2IconName,
} from '@neuprose/ui'
import type { WikiSuggestState } from '../editor/wikiSuggest'
import { useI18n } from '../i18n/locale'

export interface WikiSuggestMenuHandle {
  handleKey(event: KeyboardEvent): boolean
}

interface Props {
  state: WikiSuggestState | null
  onDismiss: () => void
}

const NO_ITEMS: WikiSuggestState['items'] = []

export const WikiSuggestMenu = forwardRef<WikiSuggestMenuHandle, Props>(function WikiSuggestMenu(
  { state, onDismiss },
  ref,
) {
  const { t } = useI18n()
  const [index, setIndex] = useState(0)
  const menuRef = useRef<HTMLDivElement | null>(null)
  const itemRefs = useRef<Map<number, HTMLButtonElement>>(new Map())
  const [box, setBox] = useState<ClampedMenuBox | null>(null)

  const items = state?.items ?? NO_ITEMS
  const canCreate = (state?.createName ?? '') !== ''
  const createAt = items.length
  const count = items.length + (canCreate ? 1 : 0)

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
    const width = measured && measured.width > 0 ? measured.width : 240
    const height = measured && measured.height > 0 ? measured.height : 220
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
          const item = items[index]
          if (item) state.command(item)
          else if (canCreate) state.create()
          return true
        }
        if (event.key === 'Escape') {
          onDismiss()
          return true
        }
        return false
      },
    }),
    [state, index, count, items, canCreate, onDismiss],
  )

  if (!state || !state.clientRect) return null

  return (
    <div
      ref={menuRef}
      role="menu"
      className="as-v2-menu as-v2-menu--fixed slash-menu wiki-suggest"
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
      {count === 0 ? (
        <div className="slash-empty">{t('slashNoResults')}</div>
      ) : (
        <>
          {items.map((item, i) => {
            const row: { name: string; path: string; title: string; icon: V2IconName } =
              item.kind === 'note'
                ? {
                    name: item.entry.name,
                    path: item.entry.relPath,
                    title: item.entry.relPath,
                    icon: 'file-markdown',
                  }
                : item.kind === 'heading'
                  ? {
                      name: item.text,
                      path: '#'.repeat(item.level),
                      title: item.text,
                      icon: 'heading',
                    }
                  : {
                      name: `^${item.id}`,
                      path: item.text,
                      title: item.text,
                      icon: 'block-link',
                    }
            return (
              <button
                key={`${item.kind}:${i}`}
                ref={(el) => {
                  if (el) itemRefs.current.set(i, el)
                  else itemRefs.current.delete(i)
                }}
                type="button"
                role="menuitem"
                className={`as-v2-menu-item slash-item wiki-suggest-item${i === index ? ' is-active active' : ''}`}
                title={row.title}
                onMouseEnter={() => setIndex(i)}
                onClick={() => state.command(item)}
              >
                <span className="as-v2-menu-icon" aria-hidden="true">
                  <V2Icon name={row.icon} size={15} />
                </span>
                <span className="as-v2-menu-label wiki-suggest-name">{row.name}</span>
                <span className="as-v2-menu-shortcut wiki-suggest-path">{row.path}</span>
              </button>
            )
          })}
          {canCreate && (
            <button
              ref={(el) => {
                if (el) itemRefs.current.set(createAt, el)
                else itemRefs.current.delete(createAt)
              }}
              type="button"
              role="menuitem"
              className={`as-v2-menu-item slash-item wiki-suggest-item${createAt === index ? ' is-active active' : ''}`}
              title={state.createName}
              onMouseEnter={() => setIndex(createAt)}
              onClick={() => state.create()}
            >
              <span className="as-v2-menu-icon" aria-hidden="true">
                <V2Icon name="file-plus" size={15} />
              </span>
              <span className="as-v2-menu-label wiki-suggest-name">{t('suggestCreateNote')}</span>
              <span className="as-v2-menu-shortcut wiki-suggest-path">{state.createName}</span>
            </button>
          )}
        </>
      )}
    </div>
  )
})
