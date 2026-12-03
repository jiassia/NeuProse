import { useState } from 'react'
import type { ReactElement } from 'react'
import { V2Icon } from '@neuprose/ui'

export interface OutlineNode {
  title: string
  bold?: boolean
  italic?: boolean
  dest?: unknown
  url?: string
  items?: OutlineNode[]
}

export const MAX_OUTLINE_DEPTH = 32

function Item({
  node,
  depth,
  currentDest,
  onGo,
}: {
  node: OutlineNode
  depth: number
  currentDest?: unknown
  onGo: (n: OutlineNode) => void
}): ReactElement {
  const hasChildren = (node.items?.length ?? 0) > 0
  const isCurrent = currentDest != null && node.dest != null && node.dest === currentDest
  return (
    <>
      <button
        type="button"
        role="treeitem"
        aria-level={depth + 1}
        aria-expanded={hasChildren ? true : undefined}
        aria-current={isCurrent ? true : undefined}
        className="pdf-outline-item"
        style={{
          paddingLeft: 10 + depth * 14,
          fontWeight: node.bold ? 600 : 400,
          fontStyle: node.italic ? 'italic' : undefined,
        }}
        data-tip={node.title}
        onClick={() => onGo(node)}
      >
        {node.title}
      </button>
      {depth < MAX_OUTLINE_DEPTH &&
        node.items?.map((c, i) => (
          <Item key={i} node={c} depth={depth + 1} currentDest={currentDest} onGo={onGo} />
        ))}
    </>
  )
}

export interface PendingBookmarkNode {
  title: string
  pageIndex: number
  top?: number | null
  children?: PendingBookmarkNode[]
}

function PendingItem({
  node,
  path,
  depth,
  editable,
  labels,
  onGoToPage,
  onRename,
  onDelete,
}: {
  node: PendingBookmarkNode
  path: string
  depth: number

  editable: boolean
  labels: { rename: string; delete: string }
  onGoToPage: (pageIndex: number) => void
  onRename: (path: string, title: string) => void
  onDelete: (path: string) => void
}): ReactElement {
  const [editing, setEditing] = useState(false)
  const [draft, setDraft] = useState(node.title)
  const commit = (): void => {
    setEditing(false)
    const trimmed = draft.trim()
    if (trimmed !== '' && trimmed !== node.title) onRename(path, trimmed)
  }
  return (
    <>
      <div className="pdf-outline-item pdf-bookmark-row" style={{ paddingLeft: 10 + depth * 14 }}>
        {editing ? (
          <input
            autoFocus
            className="pdf-modal-input"
            value={draft}
            onChange={(e) => setDraft(e.target.value)}
            onBlur={commit}
            onKeyDown={(e) => {
              if (e.key === 'Enter') commit()
              if (e.key === 'Escape') setEditing(false)
            }}
          />
        ) : (
          <>
            <button
              type="button"
              className="pdf-bookmark-title"
              onClick={() => onGoToPage(node.pageIndex)}
              data-tip={`p. ${node.pageIndex + 1}`}
            >
              {node.title}
            </button>
            {editable && (
              <span className="pdf-bookmark-actions">
                <button
                  type="button"
                  className="rb-icon"
                  aria-label={labels.rename}
                  data-tip={labels.rename}
                  onClick={() => setEditing(true)}
                >
                  <V2Icon name="pencil" size={14} />
                </button>
                <button
                  type="button"
                  className="rb-icon"
                  aria-label={labels.delete}
                  data-tip={labels.delete}
                  onClick={() => onDelete(path)}
                >
                  <V2Icon name="close" size={14} />
                </button>
              </span>
            )}
          </>
        )}
      </div>
      {node.children?.map((child, i) => (
        <PendingItem
          key={`${path}.${i}`}
          node={child}
          path={`${path}.${i}`}
          depth={depth + 1}
          editable={editable}
          labels={labels}
          onGoToPage={onGoToPage}
          onRename={onRename}
          onDelete={onDelete}
        />
      ))}
    </>
  )
}

export function OutlinePanel({
  outline,
  note,
  label,
  emptyLabel,
  currentDest,
  onGoToDest,
  pending,
  editing = false,
  labels,
  onGoToPage,
  onAdd,
  onRename,
  onDelete,
}: {
  outline: OutlineNode[]

  note?: string

  label?: string

  emptyLabel?: string

  currentDest?: unknown
  onGoToDest: (dest: unknown) => void

  pending?: PendingBookmarkNode[] | null

  editing?: boolean

  labels?: { add: string; rename: string; delete: string }
  onGoToPage?: (pageIndex: number) => void
  onAdd?: () => void
  onRename?: (path: string, title: string) => void
  onDelete?: (path: string) => void
}): ReactElement {
  const onGo = (n: OutlineNode) => {
    if (n.url) window.open(n.url, '_blank')
    else if (n.dest != null) onGoToDest(n.dest)
  }
  if (
    pending !== null &&
    pending !== undefined &&
    labels &&
    onGoToPage &&
    onAdd &&
    onRename &&
    onDelete
  ) {
    return (
      <div className="pdf-outline" role="tree" aria-label={label ?? 'Outline'}>
        {editing && (
          <button type="button" className="pdf-bookmark-add" onClick={onAdd}>
            {labels.add}
          </button>
        )}
        {pending.length === 0 ? (
          <div className="pdf-outline-empty" role="status">
            {emptyLabel ?? 'No results'}
          </div>
        ) : (
          pending.map((node, i) => (
            <PendingItem
              key={String(i)}
              node={node}
              path={String(i)}
              depth={0}
              editable={editing}
              labels={labels}
              onGoToPage={onGoToPage}
              onRename={onRename}
              onDelete={onDelete}
            />
          ))
        )}
      </div>
    )
  }
  return (
    <div className="pdf-outline" role="tree" aria-label={label ?? 'Outline'}>
      {note && <div className="pdf-outline-note">{note}</div>}
      {outline.length === 0 ? (
        <div className="pdf-outline-empty" role="status">
          {emptyLabel ?? 'No results'}
        </div>
      ) : (
        outline.map((n, i) => (
          <Item key={i} node={n} depth={0} currentDest={currentDest} onGo={onGo} />
        ))
      )}
    </div>
  )
}
