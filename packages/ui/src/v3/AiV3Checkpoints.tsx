import { useEffect, useMemo, useRef, useState } from 'react'
import type { Lang } from '@neuprose/i18n'
import { tV3Panel } from './i18n/strings-panel'
import type {
  AgentCheckpointProjection,
  AgentCheckpointInspectionProjection,
  AgentUiCommand,
  AgentUiReply,
} from '../../../../packages/agent-runtime/src/ui-contracts'

type Reply = Extract<AgentUiReply, { ok: true }>
type Label = Parameters<typeof tV3Panel>[1]
const inspectionText: Record<AgentCheckpointInspectionProjection['status'], Label> = {
  'already-applied': 'cpIncluded',
  'base-matches': 'cpReady',
  conflict: 'cpConflict',
  unsupported: 'cpUnsupported',
  unknown: 'cpUnknown',
}

function shortRevision(value: string): string {
  return value.length > 12 ? '…' + value.slice(-7) : value
}

export function AiV3Checkpoints({ lang = 'zh', conversationId, revision, runActive, invoke, onClose }: {
  lang?: Lang
  conversationId: string
  revision: string
  runActive: boolean
  invoke(command: AgentUiCommand): Promise<Reply | undefined>
  onClose(): void
}) {
  const label = (key: Label) => tV3Panel(lang, key)
  const format = useMemo(() => new Intl.DateTimeFormat(lang, {
    dateStyle: 'medium', timeStyle: 'medium',
  }), [lang])
  const dialog = useRef<HTMLDialogElement>(null)
  const request = useRef(0)
  const currentRevision = useRef(revision)
  currentRevision.current = revision
  const [items, setItems] = useState<AgentCheckpointProjection[]>([])
  const [selectedId, setSelectedId] = useState<string>()
  const [inspection, setInspection] = useState<AgentCheckpointInspectionProjection>()
  const [pending, setPending] = useState(false)
  const [notice, setNotice] = useState<Label | { message: string }>()

  const load = async () => {
    const current = ++request.current
    setPending(true)
    setInspection(undefined)
    setSelectedId(undefined)
    setNotice(undefined)
    try {
      const reply = await invoke({ type: 'checkpoints.list', conversationId })
      if (current !== request.current) return
      if (reply?.checkpoints) setItems(reply.checkpoints)
      else setNotice('cpLoadError')
    } catch {
      if (current === request.current) setNotice('cpLoadError')
    } finally {
      if (current === request.current) setPending(false)
    }
  }

  useEffect(() => {
    const node = dialog.current
    if (node && typeof node.showModal === 'function' && !node.open) node.showModal()
    else node?.setAttribute('open', '')
    void load()
    return () => { request.current++ }
  }, [conversationId, invoke])

  useEffect(() => {
    setInspection(undefined)
    setSelectedId(undefined)
  }, [revision])

  const inspect = async (checkpointId: string) => {
    const current = ++request.current
    const inspectedRevision = revision
    setSelectedId(checkpointId)
    setInspection(undefined)
    setPending(true)
    setNotice(undefined)
    try {
      const reply = await invoke({ type: 'checkpoints.inspect', conversationId, checkpointId })
      if (current !== request.current || inspectedRevision !== currentRevision.current) return
      const value = reply?.checkpointInspection
      if (value && (!value.checkpointId || value.checkpointId === checkpointId)) setInspection(value)
      else setNotice('cpInspectError')
    } catch {
      if (current === request.current) setNotice('cpInspectError')
    } finally {
      if (current === request.current) setPending(false)
    }
  }

  const canRestore = !pending && !runActive && !!selectedId && inspection?.status === 'base-matches' &&
    /^[a-f0-9]{64}$/.test(inspection.currentFingerprint ?? '')
  const restore = async () => {
    if (!canRestore || !selectedId || !inspection?.currentFingerprint) return
    const current = ++request.current
    setPending(true)
    setNotice(undefined)
    try {
      const reply = await invoke({ type: 'checkpoints.restore', conversationId,
        checkpointId: selectedId, expectedFingerprintHash: inspection.currentFingerprint })
      if (current !== request.current) return
      setInspection(undefined)
      setNotice(reply?.notice ? { message: reply.notice } : reply ? 'cpDone' : 'cpFailed')
    } catch {
      if (current === request.current) {
        setInspection(undefined)
        setNotice('cpFailed')
      }
    } finally {
      if (current === request.current) setPending(false)
    }
  }

  return (
    <dialog ref={dialog} className="ai-v3-legacy-dialog" aria-label={label('agentCheckpoints')}
      onCancel={(event) => { event.preventDefault(); onClose() }}>
      <header className="ai-v3-legacy-header">
        <h3>{label('agentCheckpoints')}</h3>
        <button type="button" className="ai-v3-icon-btn" onClick={onClose}>{label('cpClose')}</button>
      </header>
      <p>{label('cpHint')}</p>
      <button type="button" className="ai-v3-icon-btn" disabled={pending} onClick={() => void load()}>{label('cpRefresh')}</button>
      {!pending && !items.length && !notice && <p>{label('cpEmpty')}</p>}
      <div className="ai-v3-checkpoint-list">
        {items.map((item) => (
          <article key={item.checkpointId} className="ai-v3-checkpoint-item">
            <div>
              <time dateTime={item.createdAt}>
                {Number.isFinite(Date.parse(item.createdAt)) ? format.format(new Date(item.createdAt)) : item.createdAt}
              </time>
              <details>
                <summary>{label('cpVersion')} {shortRevision(item.previousRevision)} → {shortRevision(item.revision)}</summary>
                <code>{item.previousRevision} → {item.revision}</code>
              </details>
            </div>
            <button type="button" className="ai-v3-icon-btn" disabled={pending}
              aria-pressed={selectedId === item.checkpointId} onClick={() => void inspect(item.checkpointId)}>{label('cpCheck')}</button>
          </article>
        ))}
      </div>
      {pending && <p role="status">{label('cpBusy')}</p>}
      {inspection && <p role="status">{label(inspectionText[inspection.status])}</p>}
      {runActive && <p>{label('cpActive')}</p>}
      {notice && <p role="status">{typeof notice === 'string' ? label(notice) : notice.message}</p>}
      <button type="button" className="ai-v3-icon-btn primary" disabled={!canRestore} onClick={() => void restore()}>{label('cpRestore')}</button>
    </dialog>
  )
}
