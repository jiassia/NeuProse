import { useState, type RefObject } from 'react'
import { V2Icon } from '@neuprose/ui'
import type { LatexCompileResult, LatexDiagnostic } from '../../shared/ipc'
import type { LxStrings } from '../workbench-strings'

type DrawerTab = 'problems' | 'log'
type SeverityFilter = 'all' | LatexDiagnostic['severity']

export function BottomDrawer({ s, open, tab, onTab, onToggle, result, status, detail, stalePreview, staleDiagnostics,
  canLocate, onJump, onAskAgent, repairFor, pathOf, height, bodyRef }: {
  s: LxStrings; open: boolean; tab: DrawerTab; onTab: (tab: DrawerTab) => void; onToggle: () => void
  result: LatexCompileResult | null; status: string; detail?: string; stalePreview: boolean; staleDiagnostics: boolean
  canLocate: (diagnostic: LatexDiagnostic) => boolean; onJump: (diagnostic: LatexDiagnostic) => void
  onAskAgent: (diagnostic?: LatexDiagnostic) => void; pathOf: (id: string) => string
  repairFor?: (diagnostic: LatexDiagnostic) => { preview: string; apply: () => void } | undefined
  height: number; bodyRef?: RefObject<HTMLDivElement | null>
}) {
  const [filter, setFilter] = useState<SeverityFilter>('all')
  const [copyState, setCopyState] = useState<{ text: string; ok: boolean } | null>(null)
  const diagnostics = result?.diagnostics ?? []
  const visible = filter === 'all' ? diagnostics : diagnostics.filter((item) => item.severity === filter)
  const errors = diagnostics.filter((item) => item.severity === 'error').length
  const canFix = errors > 0 || result?.status === 'failed' || result?.status === 'timed_out'
  const fixAll = canFix && <button type="button" className="rb-btn" onClick={() => onAskAgent()}><V2Icon name="sparkles" size={15} /> {s.askAgent}</button>
  const log = result?.rawLog ?? ''
  const copyLog = async () => {
    try {
      await navigator.clipboard.writeText(log)
      setCopyState({ text: log, ok: true })
    } catch {
      setCopyState({ text: log, ok: false })
    }
  }
  return <section className="latex-bottom" aria-label={s.diagnostics}>
    <header className="latex-bottom-bar">
      <button type="button" className="icon-button" aria-expanded={open} aria-controls="latex-drawer-content" aria-label={open ? s.collapse : s.expand} onClick={onToggle}>
        <V2Icon name={open ? 'chevron-down' : 'chevron-up'} size={15} />
      </button>
      <div className="latex-bottom-tabs" aria-label={s.diagnostics}>
        <button type="button" aria-pressed={open && tab === 'problems'} onClick={() => onTab('problems')}>{s.problems} <span>{diagnostics.length}</span></button>
        <button type="button" aria-pressed={open && tab === 'log'} onClick={() => onTab('log')}>{s.buildLog}</button>
      </div>
      <div className="latex-build-status" role="status" data-testid="latex-build-status">
        <span className={errors ? 'latex-count-error' : undefined}>{status}</span>
        {detail && <span title={detail}>{detail}</span>}
        {result?.durationMs !== undefined && <span>{(result.durationMs / 1000).toFixed(2)} s</span>}
        {stalePreview && <span title={s.previewOutdated}>{s.previewOutdated}</span>}
      </div>
    </header>
    <div id="latex-drawer-content" className="latex-bottom-body" ref={bodyRef} inert={!open} aria-hidden={!open} style={{ height: open ? height : 0 }}>
      {tab === 'problems' ? <>
        <div className="latex-drawer-tools">
          <select aria-label={s.severity} value={filter} onChange={(event) => setFilter(event.target.value as SeverityFilter)}>
            <option value="all">{s.allProblems}</option><option value="error">{s.errors}</option><option value="warning">{s.warnings}</option><option value="info">{s.info}</option>
          </select>
          {staleDiagnostics && <span>{s.staleDiagnostics}</span>}
          {fixAll}
        </div>
        <div className="latex-problem-list">
          {visible.length === 0 && <p className="muted-empty">{s.noProblems}</p>}
          {visible.map((item, i) => {
            const location = item.fileId ? `${pathOf(item.fileId)}${item.line ? `:${item.line}${item.column ? `:${item.column}` : ''}` : ''}` : ''
            const repair = item.severity === 'error' ? repairFor?.(item) : undefined
            return <div key={`${i}:${location}`} className={`latex-problem latex-problem-${item.severity}`}>
              <V2Icon name={item.severity === 'info' ? 'file' : 'warning'} size={15} />
              <button type="button" className="latex-problem-message" disabled={!canLocate(item)}
                onClick={() => onJump(item)} title={location || undefined}>
                {location && <strong>{location}</strong>}<span>{item.message}</span>
              </button>
              {repair && <button type="button" className="rb-btn" onClick={repair.apply}
                title={s.insertBeforeError}>{s.insertBeforeError} <code>{repair.preview}</code></button>}
              {item.severity === 'error' && <button type="button" className="icon-button" aria-label={s.askAgent} title={s.askAgent} onClick={() => onAskAgent(item)}><V2Icon name="sparkles" size={15} /></button>}
            </div>
          })}
        </div>
      </> : <>
        <div className="latex-drawer-tools">
          {fixAll}
          {result?.logTruncated && <span>{s.logTruncated}</span>}
          <button type="button" className="rb-btn" disabled={!log} onClick={() => void copyLog()}>{s.copyLog}</button>
          {copyState?.text === log && <span role="status">{copyState.ok ? s.logCopied : s.copyFailed}</span>}
        </div>
        <pre className="latex-raw-log">{log || s.noLog}</pre>
      </>}
    </div>
  </section>
}
