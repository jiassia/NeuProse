import { useEffect, useRef } from 'react'
import type { AgentUiReply } from '../../../../packages/agent-runtime/src/ui-contracts'

type Page = NonNullable<Extract<AgentUiReply, { ok: true }>['legacyPage']>

export function AiV3LegacyHistory({
  page,
  title,
  onClose,
  onMore,
}: {
  page: Page
  title: string
  onClose(): void
  onMore(): void
}) {
  const dialog = useRef<HTMLDialogElement>(null)
  useEffect(() => {
    const node = dialog.current
    if (!node) return
    if (typeof node.showModal === 'function' && !node.open) node.showModal()
    else node.setAttribute('open', '')
  }, [])
  return (
    <dialog
      ref={dialog}
      open={typeof HTMLDialogElement === 'undefined' ? true : undefined}
      className="ai-v3-legacy-dialog"
      aria-labelledby="agent-legacy-title"
      onCancel={(event) => {
        event.preventDefault()
        onClose()
      }}
    >
      <header className="ai-v3-legacy-header">
        <h3 id="agent-legacy-title">{title}</h3>
        <button type="button" className="ai-v3-icon-btn" onClick={onClose} aria-label="关闭旧会话">
          关闭
        </button>
      </header>
      <p>此历史仅供查阅，工具记录不会重新执行。</p>
      {page.missingFieldsNotice && <p role="note">{page.missingFieldsNotice}</p>}
      <div className="ai-v3-legacy-records">
        {page.records.map((record, index) => (
          <article key={index}>
            <strong>{typeof record.role === 'string' ? record.role : '原始记录'}</strong>
            <pre>
              {typeof record.text === 'string' ? record.text : JSON.stringify(record, null, 2)}
            </pre>
          </article>
        ))}
        {page.diagnostics.map((diagnostic, index) => (
          <p key={index}>
            第 {diagnostic.lineNumber} 行：{diagnostic.code}
          </p>
        ))}
      </div>
      {!page.complete && page.nextCursor && (
        <button type="button" className="ai-v3-icon-btn" onClick={onMore}>
          读取更多记录
        </button>
      )}
    </dialog>
  )
}
