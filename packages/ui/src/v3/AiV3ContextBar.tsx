import React from 'react'
import { V2Icon } from '../v2-sprite'
import type { ContextReference, DocumentScope } from './types'

export interface AiV3ContextBarProps {

  readonly document: DocumentScope

  readonly scopeQuote?:
    | {
        readonly label: string
        readonly excerpt?: string | undefined
        readonly locked?: boolean | undefined
        readonly onDismiss?: (() => void) | undefined
      }
    | undefined

  readonly references?: readonly ContextReference[] | undefined

  readonly onRemoveReference?: ((referenceId: string) => void) | undefined
  readonly onViewReference?: ((referenceId: string) => void) | undefined
}

const SOURCE_KIND_LABELS: Record<string, string> = {
  'document-snapshot': '文档快照',
  'conversation-excerpt': '会话摘要',
  'shared-preference': '共享偏好',
}

export function AiV3ContextBar({
  document,
  scopeQuote,
  references = [],
  onRemoveReference,
  onViewReference,
}: AiV3ContextBarProps): React.JSX.Element {
  return (
    <div className="ai-v3-context-bar" aria-label="当前文档上下文">
      <div className="ai-v3-scope-line">
        <span className="ai-v3-context-marker" aria-hidden="true">
          <V2Icon name="file-text" size={17} />
        </span>
        <div className="ai-v3-scope-label">
          <span className="ai-v3-context-doc-pill">
            <span className="ai-v3-context-prefix">当前文档</span>
            <span className="ai-v3-context-doc-title" title={document.title}>
              {document.title}
            </span>
          </span>
          <span className="ai-v3-context-scope-pill">
            {scopeQuote ? scopeQuote.label : '可读取当前文档'}
          </span>
        </div>

        {scopeQuote?.onDismiss && (
          <button
            type="button"
            className="ai-v3-icon-btn ai-v3-context-dismiss"
            onClick={scopeQuote.onDismiss}
            title="清除当前范围锁定"
            aria-label="清除当前范围锁定"
          >
            <V2Icon name="close" size={12} />
          </button>
        )}
      </div>

      {references.length > 0 && (
        <div className="ai-v3-references-strip">
          {references.map((ref) => (
            <div
              key={ref.referenceId}
              className="ai-v3-ref-chip"
              title={`来源: ${SOURCE_KIND_LABELS[ref.sourceKind] ?? ref.sourceKind}\n版本: ${
                ref.version ?? '未提供'
              }\n权限: 只读`}
            >
              <span style={{ opacity: 0.7 }}>[{SOURCE_KIND_LABELS[ref.sourceKind] ?? '引用'}]</span>
              {ref.status !== 'active' && (
                <span>{ref.status === 'revoked' ? '已撤销' : '已过期'}</span>
              )}
              <span
                style={{
                  maxWidth: '120px',
                  overflow: 'hidden',
                  textOverflow: 'ellipsis',
                  whiteSpace: 'nowrap',
                }}
              >
                {ref.title}
              </span>
              {onViewReference && ref.status === 'active' && (
                <button
                  type="button"
                  className="ai-v3-icon-btn"
                  onClick={() => onViewReference(ref.referenceId)}
                >
                  查看
                </button>
              )}
              {onRemoveReference && ref.status === 'active' && (
                <button
                  type="button"
                  className="ai-v3-ref-chip-remove"
                  onClick={() => onRemoveReference(ref.referenceId)}
                  title="移除此项引用"
                  aria-label="移除此项引用"
                >
                  <V2Icon name="close" size={12} />
                </button>
              )}
            </div>
          ))}
        </div>
      )}
    </div>
  )
}
