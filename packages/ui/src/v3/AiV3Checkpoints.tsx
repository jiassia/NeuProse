import { useEffect, useRef, useState } from 'react'
import type {
  AgentCheckpointProjection,
  AgentCheckpointInspectionProjection,
  AgentUiCommand,
  AgentUiReply,
} from '../../../../packages/agent-runtime/src/ui-contracts'

type Reply = Extract<AgentUiReply, { ok: true }>
const inspectionText: Record<AgentCheckpointInspectionProjection['status'], string> = {
  'already-applied': '此检查点的内容已在文档中',
  'base-matches': '当前文档符合恢复条件',
  conflict: '当前文档已有其他修改，无法恢复此检查点',
  unsupported: '当前文档版本不支持恢复此检查点',
  unknown: '无法确认此检查点的恢复条件',
}

export function AiV3Checkpoints({ conversationId, revision, runActive, invoke, onClose }: {
  conversationId: string
  revision: string
  runActive: boolean
  invoke(command: AgentUiCommand): Promise<Reply | undefined>
  onClose(): void
}) {
  const dialog = useRef<HTMLDialogElement>(null)
  const request = useRef(0)
  const currentRevision = useRef(revision)
  currentRevision.current = revision
  const [items, setItems] = useState<AgentCheckpointProjection[]>([])
  const [selectedId, setSelectedId] = useState<string>()
  const [inspection, setInspection] = useState<AgentCheckpointInspectionProjection>()
  const [pending, setPending] = useState(false)
  const [notice, setNotice] = useState('')

  const load = async () => {
    const current = ++request.current
    setPending(true)
    setInspection(undefined)
    setSelectedId(undefined)
    setNotice('')
    try {
      const reply = await invoke({ type: 'checkpoints.list', conversationId })
      if (current !== request.current) return
      if (reply?.checkpoints) setItems(reply.checkpoints)
      else setNotice('无法读取检查点，请重试')
    } catch {
      if (current === request.current) setNotice('无法读取检查点，请重试')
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
    setNotice('')
    try {
      const reply = await invoke({ type: 'checkpoints.inspect', conversationId, checkpointId })
      if (current !== request.current || inspectedRevision !== currentRevision.current) return
      const value = reply?.checkpointInspection
      if (value && (!value.checkpointId || value.checkpointId === checkpointId)) setInspection(value)
      else setNotice('无法检查此检查点，请重试')
    } catch {
      if (current === request.current) setNotice('无法检查此检查点，请重试')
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
    setNotice('')
    try {
      const reply = await invoke({ type: 'checkpoints.restore', conversationId,
        checkpointId: selectedId, expectedFingerprintHash: inspection.currentFingerprint })
      if (current !== request.current) return
      setInspection(undefined)
      setNotice(reply ? (reply.notice ?? '检查点恢复完成') : '恢复未完成，请重新检查文档状态')
    } catch {
      if (current === request.current) {
        setInspection(undefined)
        setNotice('恢复未完成，请重新检查文档状态')
      }
    } finally {
      if (current === request.current) setPending(false)
    }
  }

  return (
    <dialog ref={dialog} className="ai-v3-legacy-dialog" aria-label="文档检查点"
      onCancel={(event) => { event.preventDefault(); onClose() }}>
      <header className="ai-v3-legacy-header">
        <h3>文档检查点</h3>
        <button type="button" className="ai-v3-icon-btn" onClick={onClose}>关闭</button>
      </header>
      <p>选择检查点并检查当前文档，符合条件后可恢复其内容。</p>
      <button type="button" className="ai-v3-icon-btn" disabled={pending} onClick={() => void load()}>刷新列表</button>
      {!pending && !items.length && !notice && <p>当前会话暂无检查点</p>}
      <div className="ai-v3-checkpoint-list">
        {items.map((item) => (
          <article key={item.checkpointId} className="ai-v3-checkpoint-item">
            <div><time>{item.createdAt}</time><div>版本 {item.previousRevision} → {item.revision}</div></div>
            <button type="button" className="ai-v3-icon-btn" disabled={pending}
              aria-pressed={selectedId === item.checkpointId} onClick={() => void inspect(item.checkpointId)}>检查</button>
          </article>
        ))}
      </div>
      {pending && <p role="status">正在处理检查点</p>}
      {inspection && <p role="status">{inspectionText[inspection.status]}</p>}
      {runActive && <p>任务运行期间无法恢复检查点</p>}
      {notice && <p role="status">{notice}</p>}
      <button type="button" className="ai-v3-icon-btn primary" disabled={!canRestore} onClick={() => void restore()}>恢复所选检查点</button>
    </dialog>
  )
}
