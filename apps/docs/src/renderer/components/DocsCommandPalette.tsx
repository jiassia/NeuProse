import { useEffect, useMemo, useRef, useState } from 'react'
import type { ReactNode } from 'react'
import { Search, X } from 'lucide-react'

export interface CommandPaletteItem {
  readonly id: string
  readonly label: string
  readonly category: string
  readonly keywords?: string
  readonly shortcut?: string
  readonly disabled?: boolean
  readonly icon?: ReactNode
  readonly run: () => void
}

interface DocsCommandPaletteProps {
  open: boolean
  items: readonly CommandPaletteItem[]
  onClose: () => void
}

export function DocsCommandPalette({ open, items, onClose }: DocsCommandPaletteProps) {
  const [query, setQuery] = useState('')
  const [activeIdx, setActiveIdx] = useState(0)
  const inputRef = useRef<HTMLInputElement>(null)

  useEffect(() => {
    if (!open) return
    setQuery('')
    setActiveIdx(0)
    const id = window.setTimeout(() => inputRef.current?.focus(), 20)
    return () => window.clearTimeout(id)
  }, [open])

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase()
    if (!q) return items
    return items.filter(
      (item) =>
        item.label.toLowerCase().includes(q) ||
        item.category.toLowerCase().includes(q) ||
        (item.keywords && item.keywords.toLowerCase().includes(q)),
    )
  }, [items, query])

  useEffect(() => {
    setActiveIdx(0)
  }, [query])

  if (!open) return null

  const runItem = (item: CommandPaletteItem | undefined) => {
    if (!item || item.disabled) return
    onClose()
    item.run()
  }

  return (
    <div
      className="modal-backdrop as-v2-backdrop docs-cmd-palette-backdrop"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose()
      }}
    >
      <div
        className="docs-cmd-palette as-v2-modal"
        role="dialog"
        aria-modal="true"
        aria-label="快速命令面板"
        onKeyDown={(e) => {
          if (e.key === 'Escape') {
            e.preventDefault()
            onClose()
          } else if (e.key === 'ArrowDown') {
            e.preventDefault()
            setActiveIdx((i) => (filtered.length ? (i + 1) % filtered.length : 0))
          } else if (e.key === 'ArrowUp') {
            e.preventDefault()
            setActiveIdx((i) =>
              filtered.length ? (i - 1 + filtered.length) % filtered.length : 0,
            )
          } else if (e.key === 'Enter') {
            e.preventDefault()
            runItem(filtered[activeIdx])
          }
        }}
      >
        <div className="docs-cmd-palette-search">
          <Search size={16} strokeWidth={1.75} className="docs-cmd-palette-search-icon" aria-hidden />
          <input
            ref={inputRef}
            type="text"
            className="docs-cmd-palette-input"
            placeholder="搜索功能、排版工具、弹窗设置…"
            aria-label="搜索命令"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
          />
          {query && (
            <button
              type="button"
              className="docs-cmd-palette-clear"
              aria-label="清空搜索"
              onClick={() => setQuery('')}
            >
              <X size={14} strokeWidth={1.75} aria-hidden />
            </button>
          )}
          <span className="docs-cmd-palette-kbd" aria-hidden>
            Ctrl+Shift+P
          </span>
        </div>

        <div className="docs-cmd-palette-list" role="listbox" aria-label="命令列表">
          {filtered.length === 0 ? (
            <div className="docs-cmd-palette-empty">未找到匹配的功能命令</div>
          ) : (
            filtered.map((item, idx) => (
              <button
                key={item.id}
                type="button"
                role="option"
                aria-selected={idx === activeIdx}
                disabled={item.disabled}
                className={`docs-cmd-palette-item${idx === activeIdx ? ' active' : ''}`}
                onMouseEnter={() => setActiveIdx(idx)}
                onClick={() => runItem(item)}
              >
                <span className="docs-cmd-palette-item-icon" aria-hidden>
                  {item.icon}
                </span>
                <span className="docs-cmd-palette-item-label">{item.label}</span>
                <span className="docs-cmd-palette-item-cat">{item.category}</span>
                {item.shortcut && <kbd className="docs-cmd-palette-item-key">{item.shortcut}</kbd>}
              </button>
            ))
          )}
        </div>
      </div>
    </div>
  )
}
