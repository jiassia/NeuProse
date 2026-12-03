import type { ReactNode } from 'react'
import { FindPanel, V2Icon, type FindFocusRequest, type FindTarget } from '@neuprose/ui'
import type { LxStrings } from '../workbench-strings'

export interface EditorTab {
  id: string
  name: string
  path: string
  dirty: boolean
  saving: boolean
}

export function EditorPane({ s, hidden, tabs, activeId, onOpen, onClose, finding, onCloseFind, findTarget,
  headerControls, paneClass, dropTarget, conflict, readOnly, status, syncStatus, syncReady, children }: {
  s: LxStrings; hidden: boolean; tabs: EditorTab[]; activeId: string | null
  onOpen: (id: string) => void; onClose: (id: string) => void
  finding: FindFocusRequest | null; onCloseFind: () => void; findTarget: FindTarget | null
  headerControls?: ReactNode; paneClass?: string; dropTarget?: boolean
  conflict?: ReactNode; readOnly?: string; status?: { path: string; state: string; readOnly: boolean; encoding?: string; endings?: string; cursor?: string; errors: number }
  syncStatus: string; syncReady: boolean; children: ReactNode
}) {
  return <main className={`main-pane ${paneClass ?? ''}`} data-pane-drop-target={dropTarget || undefined} id="latex-source-pane" hidden={hidden}>
    <div className="tabs" role="tablist" aria-label={s.files}>
      {headerControls}
      {tabs.map((tab, i) => <div key={tab.id} className={`tab${activeId === tab.id ? ' active' : ''}`}>
        <button type="button" role="tab" aria-selected={activeId === tab.id} aria-controls="latex-editor-area"
          id={`latex-editor-tab-${i}`} className="tab-select" tabIndex={activeId === tab.id || (!activeId && !i) ? 0 : -1}
          onClick={() => onOpen(tab.id)} title={tab.path} onKeyDown={(event) => {
            const delta = event.key === 'ArrowLeft' ? -1 : event.key === 'ArrowRight' ? 1 : 0
            if (!delta && event.key !== 'Home' && event.key !== 'End') return
            event.preventDefault()
            const next = event.key === 'Home' ? 0 : event.key === 'End' ? tabs.length - 1 : (i + delta + tabs.length) % tabs.length
            onOpen(tabs[next]!.id)
            document.getElementById(`latex-editor-tab-${next}`)?.focus()
          }}>
          <V2Icon name="file-code" size={14} /><span>{tab.name}</span>{tab.dirty && <i className="dirty-dot" aria-label={s.unsaved} />}
        </button>
        <button type="button" className="tab-close" aria-label={`${s.closeFile}: ${tab.name}`} disabled={tab.saving} onClick={() => onClose(tab.id)}><V2Icon name="close" size={14} /></button>
      </div>)}
    </div>
    {conflict}
    {readOnly && <div className="read-only-note"><V2Icon name="warning" size={16} />{readOnly}</div>}
    {finding && findTarget && !hidden && <FindPanel key={activeId} target={findTarget} focusRequest={finding} onClose={onCloseFind}
      strings={{ findPlaceholder: s.find, replacePlaceholder: s.replace, matchCase: s.matchCase, wholeWord: s.wholeWord, noResults: s.noResults,
        prevMatch: s.prevMatch, nextMatch: s.nextMatch, closeEsc: s.closeFind, replace: s.replace, replaceAll: s.replaceAll }} />}
    <div id="latex-editor-area" className="editor-area" role="tabpanel" aria-labelledby={activeId ? `latex-editor-tab-${tabs.findIndex((tab) => tab.id === activeId)}` : undefined}>{children}</div>
    <footer className="status-bar"><span title={status?.path}>{status?.path}</span><div>
      {status?.errors ? <span className="latex-count-error">{status.errors} {s.errors}</span> : null}
      <span className={`latex-sync-status${syncReady ? ' is-ready' : ''}`} title={syncStatus} data-testid="latex-source-sync-status"><V2Icon name="split-vertical" size={13} /><span>{syncStatus}</span></span>
      {status?.cursor && <span>{status.cursor}</span>}
      {status && <span>{status.state}</span>}
      {status?.readOnly && <span>{s.readOnly}</span>}
      {status?.encoding && <span>{status.encoding}</span>}
      {status?.endings && <span>{status.endings}</span>}
    </div></footer>
  </main>
}
