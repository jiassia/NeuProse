import React from 'react'
import type { Lang } from '@neuprose/i18n'
import type { AgentToolCallItem, AgentToolCallPhase } from '../../../../packages/agent-runtime/src/ui-contracts'
import { ActivityRing, PanelIcon, type PanelIconName } from './panel-icons'
import { extractToolFilePath, formatToolDisplay, type ToolStepCategory } from './tool-summary'
import { tV3Panel } from './i18n/strings-panel'
import { childToolLabel } from './subagent-group'
import type { AiToolActivity } from './types'

const CATEGORY_ICON: Record<ToolStepCategory, PanelIconName> = {
  read: 'eye',
  write: 'pencil',
  visual: 'photo',
  plan: 'list',
  search: 'search',
  system: 'gear',
  agents: 'person-2',
}

export function StepGlyph({
  phase,
  category,
}: {
  readonly phase: AgentToolCallPhase
  readonly category: ToolStepCategory
}): React.JSX.Element {
  if (phase === 'preparing' || phase === 'running') return <ActivityRing size={14} />
  return <PanelIcon name={CATEGORY_ICON[category]} size={15} />
}

function formatBoundedJson(raw?: string): string {
  if (!raw) return ''
  const trimmed = raw.trim()
  if (!trimmed) return ''
  if (trimmed.startsWith('{') || trimmed.startsWith('[')) {
    try {
      const pretty = JSON.stringify(JSON.parse(trimmed), null, 2)
      return pretty.length > 6000 ? `${pretty.slice(0, 6000)}\n…` : pretty
    } catch {

    }
  }
  return raw.length > 6000 ? `${raw.slice(0, 6000)}\n…` : raw
}

export function childToolItemToActivity(item: AgentToolCallItem, lang: Lang = 'zh'): AiToolActivity {
  const running = item.phase === 'preparing' || item.phase === 'running'
  const isError = item.phase === 'failed'
  const display = formatToolDisplay({
    name: item.toolName,
    running,
    isError,
    arguments: item.argsSummary,
    argumentsStreaming: item.phase === 'preparing',
  })
  return {
    id: item.toolCallId,
    name: item.toolName,
    label: childToolLabel(item.toolName, display, lang),
    summary: display.summary,
    phase: item.phase,
    running,
    isError,
    ...(item.argsSummary !== undefined ? { arguments: item.argsSummary } : {}),
    ...(item.phase === 'preparing' ? { argumentsStreaming: true } : {}),
    ...(item.resultSummary !== undefined ? { output: item.resultSummary } : {}),
    ...(item.error !== undefined ? { error: item.error } : {}),
  }
}

export function resolveToolPhase(tool: AiToolActivity): AgentToolCallPhase {
  return (
    tool.phase ??
    (tool.argumentsStreaming ? 'preparing' : tool.running ? 'running' : tool.isError ? 'failed' : 'done')
  )
}

export interface AiV3ToolCallRowProps {
  readonly rowKey: string
  readonly tool: AiToolActivity
  readonly expandedToolId: string | null
  readonly onToggleTool: (key: string) => void
  readonly onCopy?: ((text: string) => void) | undefined
  readonly onOpenFile?: ((filePath: string) => void) | undefined
  readonly lang?: Lang | undefined
  readonly depth?: number | undefined
}

export function AiV3ToolCallRow({
  rowKey,
  tool,
  expandedToolId,
  onToggleTool,
  onCopy,
  onOpenFile,
  lang = 'zh',
  depth = 0,
}: AiV3ToolCallRowProps): React.JSX.Element {
  const phase = resolveToolPhase(tool)
  const isActive = phase === 'preparing' || phase === 'running'
  const display = formatToolDisplay({
    name: tool.name,
    running: isActive,
    isError: phase === 'failed',
    arguments: tool.arguments,
    argumentsStreaming: phase === 'preparing',
  })
  const localizedChild = depth > 0 && lang !== 'zh'
  const action = localizedChild ? childToolLabel(tool.name, display, lang)
    : tool.label && !display.detail ? tool.label : display.action
  const detail = localizedChild ? undefined : display.detail
  const filePath =
    phase !== 'preparing' && phase !== 'failed'
      ? (tool.filePath ?? extractToolFilePath(tool.arguments))
      : undefined

  const isTodoUpdate = tool.name === 'todo_write'
  const formattedArgs = isTodoUpdate ? '' : formatBoundedJson(tool.arguments)
  const resultText = isTodoUpdate
    ? phase === 'failed' ? tool.error ?? tool.output : undefined
    : tool.output ?? tool.error
  const formattedOutput = formatBoundedJson(resultText)
  const hasDetails =
    phase !== 'preparing' && Boolean(formattedArgs || formattedOutput || resultText !== undefined)
  const isExpanded = hasDetails && expandedToolId === rowKey
  const subCalls = phase !== 'preparing' ? (tool.subCalls ?? []) : []
  const statusText =
    phase === 'preparing' ? tV3Panel(lang, 'subagentReady') : phase === 'running' ? tV3Panel(lang, 'subagentActive')
      : phase === 'failed' ? tV3Panel(lang, 'toolErrorBadge') : ''

  const rowClassName = [
    'ai-v3-tool-row',
    'asp-step',
    `phase-${phase}`,
    isActive ? 'is-sweep' : '',
    depth > 0 ? 'is-nested' : '',
  ]
    .filter(Boolean)
    .join(' ')

  const titleNode = (
    <>
      <span className={`ai-step-icon asp-step-glyph phase-${phase} ${isActive ? 'running' : phase === 'failed' ? 'error' : 'done'}`} aria-hidden="true">
        <StepGlyph phase={phase} category={display.category} />
      </span>
      <span className="asp-step-text">
        <span className="ai-v3-tool-row-title">{action}</span>
        {detail && <span className="asp-step-detail">{detail}</span>}
      </span>
      {phase === 'failed' ? (
        <span className="ai-v3-tool-error-capsule" data-phase="failed">
          <span className="ai-v3-tool-error-dot" aria-hidden="true" />
          <span>{statusText}</span>
        </span>
      ) : statusText ? (
        <span className="asp-step-status">{statusText}</span>
      ) : null}
      {hasDetails && (
        <span className={`asp-chevron${isExpanded ? ' is-open' : ''}`} aria-hidden="true">
          <PanelIcon name="chevron-right" size={12} />
        </span>
      )}
    </>
  )

  return (
    <div className={rowClassName} data-phase={phase} data-tool-name={tool.name}>
      <div className="asp-step-head">
        {hasDetails ? (
          <button
            type="button"
            className="ai-step-title clickable asp-step-line"
            title={tool.name}
            aria-expanded={isExpanded}
            onClick={() => onToggleTool(rowKey)}
          >
            {titleNode}
          </button>
        ) : (
          <div className="ai-step-title asp-step-line" title={tool.name}>
            {titleNode}
          </div>
        )}
        {filePath && onOpenFile && (
          <button
            type="button"
            className="ai-v3-tool-file-link asp-file-chip"
            title={filePath}
            onClick={(event) => {
              event.stopPropagation()
              onOpenFile(filePath)
            }}
          >
            {filePath.split(/[\\/]/).pop() || filePath}
          </button>
        )}
      </div>

      {isExpanded && (
        <div className="ai-v3-tool-details asp-step-details">
          {!isTodoUpdate && tool.arguments !== undefined && (
            <section className="asp-io">
              <div className="asp-io-head">
                <span>{tV3Panel(lang, tool.argumentsTruncated ? 'toolArgumentsTruncated' : 'toolArguments')}</span>
                <span className="asp-io-name">{tool.name}</span>
              </div>
              <pre className="asp-io-body" tabIndex={0}>
                {formattedArgs || tool.arguments}
              </pre>
            </section>
          )}
          {resultText !== undefined && (
            <section className="ai-v3-tool-output-details asp-io">
              <div className="asp-io-head">
                <span>{tV3Panel(lang, phase === 'failed' ? 'toolErrorDetails' : 'toolResult')}</span>
                {onCopy && resultText && (
                  <button
                    type="button"
                    className="ai-v3-msg-action-btn asp-text-btn"
                    onClick={() => onCopy(resultText)}
                  >
                    {tV3Panel(lang, 'toolCopy')}
                  </button>
                )}
              </div>
              <pre className="asp-io-body" tabIndex={0}>
                {formattedOutput || resultText}
              </pre>
            </section>
          )}
        </div>
      )}

      {subCalls.length > 0 && (
        <div className="ai-v3-tool-subcalls asp-step-children">
          {subCalls.map((sub, idx) => (
            <AiV3ToolCallRow
              key={`${rowKey}-sub-${sub.id ?? idx}`}
              rowKey={`${rowKey}-sub-${sub.id ?? idx}`}
              tool={sub}
              expandedToolId={expandedToolId}
              onToggleTool={onToggleTool}
              onCopy={onCopy}
              onOpenFile={onOpenFile}
              lang={lang}
              depth={depth + 1}
            />
          ))}
        </div>
      )}
    </div>
  )
}
