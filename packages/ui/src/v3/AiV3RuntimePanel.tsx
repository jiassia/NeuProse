import React, { useEffect, useState } from 'react'
import { History } from 'lucide-react'
import { AiV3Panel } from './AiV3Panel'
import { useAgentRuntime, type BackgroundDocumentWorkflow, type UseAgentRuntimeOptions } from './useAgentRuntime'
import type { AgentInteractionProjection, AgentTaskProjection } from '../../../../packages/agent-runtime/src/ui-contracts'
import { AiV3LegacyHistory } from './AiV3LegacyHistory'
import { AiV3ResourcePreview } from './AiV3ResourcePreview'
import { AiV3Checkpoints } from './AiV3Checkpoints'
import { AiV3ClarifyCard } from './AiV3ClarifyCard'
import { AgentDockContext, useAiPanelDock } from './useAiPanelDock'
import { Dropdown } from '../dropdown'
const EMPTY_INTERACTIONS: readonly AgentInteractionProjection[] = []

export interface BackgroundWorkflowControls {
  documentId?: string | undefined
  ready: boolean
  wordTemplateDraft?: string | undefined
  start(prompt: string, requestId: string, title: string): Promise<BackgroundDocumentWorkflow>
  read(run: BackgroundDocumentWorkflow): Promise<AgentTaskProjection | undefined>
  stop(run: BackgroundDocumentWorkflow): Promise<void>
}

export interface AiV3RuntimePanelProps extends UseAgentRuntimeOptions {
  readonly onBackgroundWorkflow?: (controls: BackgroundWorkflowControls) => void
  readonly backgroundWorkflowActive?: boolean
  readonly conversationExtra?: React.ReactNode | undefined
  readonly headerExtra?: React.ReactNode | undefined
  readonly topBanner?: React.ReactNode | undefined
  readonly renderDocumentWorkflow?: (controls: {
    start(prompt: string, requestId: string): Promise<string>
    steer(runId: string, message: string): Promise<void>
    stop(): void
    ready: boolean
    busy: boolean
    tasks: readonly AgentTaskProjection[]
  }) => React.ReactNode

  readonly [key: string]: unknown
}

export function AiV3RuntimePanel(props: AiV3RuntimePanelProps): React.JSX.Element {
  const runtime = useAgentRuntime(props)
  const dock = useAiPanelDock(props.open !== false)
  const { snapshot, panelProps, answerInteraction } = runtime
  const { beginBackgroundWorkflow, readBackgroundWorkflow, stopBackgroundWorkflow } = runtime
  const ready = Boolean(panelProps.canSend && !panelProps.busy)
  const documentId = snapshot?.document.documentId
  const onWorkflow = props.onBackgroundWorkflow
  const wordTemplateDraft = snapshot?.tasks.findLast(task => task.wordChatTemplateDraft)?.wordChatTemplateDraft
  useEffect(() => {
    onWorkflow?.({ documentId, ready, wordTemplateDraft, start: beginBackgroundWorkflow, read: readBackgroundWorkflow, stop: stopBackgroundWorkflow })
  }, [documentId, ready, wordTemplateDraft, onWorkflow, beginBackgroundWorkflow, readBackgroundWorkflow, stopBackgroundWorkflow])
  const interactions = snapshot?.interactions ?? EMPTY_INTERACTIONS
  const [checkpointScope, setCheckpointScope] = useState<string>()
  const currentScope = snapshot?.selectedConversationId
    ? JSON.stringify([snapshot.document.documentId, snapshot.selectedConversationId])
    : undefined
  useEffect(() => setCheckpointScope(undefined), [currentScope])

  const hasUtilityStrip = Boolean(
    runtime.nextHistoryCursor ||
    runtime.nextConversationCursor ||
    runtime.nextSkillOffset !== undefined ||
    snapshot?.legacyHistories?.length,
  )

  const checkpointBtn =
    props.open !== false && currentScope ? (
      <button
        type="button"
        className="ai-v3-icon-btn ai-v3-header-icon-only asp-bar-btn"
        onClick={() => setCheckpointScope(currentScope)}
        title="文档检查点"
        aria-label="文档检查点"
      >
        <History size={16} strokeWidth={1.75} aria-hidden />
      </button>
    ) : null

  const headerExtra =
    checkpointBtn || props.headerExtra ? (
      <>
        {props.headerExtra}
        {checkpointBtn}
      </>
    ) : undefined

  const utilityStrip =
    props.open !== false && hasUtilityStrip ? (
      <div className="ai-v3-history-toolbar">
        {runtime.nextHistoryCursor && (
          <button
            className="ai-v3-icon-btn ai-v3-utility-pill"
            type="button"
            onClick={() => void runtime.loadMoreHistory()}
          >
            更早消息
          </button>
        )}
        {runtime.nextConversationCursor && (
          <button
            className="ai-v3-icon-btn ai-v3-utility-pill"
            type="button"
            onClick={() => void runtime.loadMoreConversations()}
          >
            更多会话
          </button>
        )}
        {runtime.nextSkillOffset !== undefined && (
          <button
            className="ai-v3-icon-btn ai-v3-utility-pill"
            type="button"
            onClick={() => void runtime.loadMoreSkills()}
          >
            更多技能
          </button>
        )}
        {!!snapshot?.legacyHistories?.length && (
          <label className="ai-v3-legacy-select-wrap">
            <span>旧会话</span>
            <Dropdown
              ariaLabel="查阅旧会话"
              value=""
              onPick={(resourceId) => {
                if (resourceId) void runtime.readLegacy(resourceId)
              }}
              options={[
                { value: '', label: '选择只读历史' },
                ...snapshot.legacyHistories.map((item) => ({
                  value: item.resourceId,
                  label: item.title,
                })),
              ]}
            />
          </label>
        )}
      </div>
    ) : undefined

  const interactionDeck =
    interactions.length > 0 ? (
      <div className="ai-v3-interactions-deck" data-testid="agent-interactions">
        {interactions.map((it: AgentInteractionProjection) => (
          <AiV3ClarifyCard
            key={it.interactionId}
            interaction={it}
            onAnswer={answerInteraction}
          />
        ))}
      </div>
    ) : undefined

  return (
    <div
      ref={dock.containerRef}
      className={`ai-v3-runtime-container${dock.resizing ? ' ai-panel-resizing' : ''}`}
      data-testid="agent-runtime-wrapper"
      data-agent-placement={dock.controls ? dock.placement : undefined}
      style={{
        display: 'flex',
        flexDirection: 'column',
        height: '100%',
        width: '100%',
        ...dock.floatingStyle,
      }}
    >
      <AgentDockContext.Provider value={dock.controls}>
        <AiV3Panel
          {...panelProps}
          canSend={panelProps.canSend && !props.backgroundWorkflowActive}
          headerExtra={headerExtra}
          utilityStrip={utilityStrip}
          topBanner={props.renderDocumentWorkflow ? <>
            {props.topBanner ?? panelProps.topBanner}
            {props.renderDocumentWorkflow({
              start: runtime.startDocumentWorkflow, ready: Boolean(panelProps.canSend),
              steer: runtime.steerDocumentWorkflow,
              stop: () => { void panelProps.onStopTask?.() },
              busy: Boolean(panelProps.busy), tasks: snapshot?.tasks ?? [],
            })}
          </> : props.topBanner ?? panelProps.topBanner}
          conversationExtra={props.conversationExtra}
          projectFileTasks={snapshot?.tasks.filter(task => task.projectFiles?.length)}
          bottomBanner={interactionDeck}
        />
      </AgentDockContext.Provider>
      {dock.canResize && (
        <div
          className={`ai-v3-resize-handle is-${dock.placement}${dock.resizing ? ' is-dragging' : ''}`}
          role="separator"
          tabIndex={0}
          aria-orientation="vertical"
          aria-label="调整 Agent 面板宽度"
          aria-valuemin={280}
          aria-valuemax={720}
          aria-valuenow={Math.round(dock.panelWidth)}
          title="拖动调整宽度，双击恢复默认"
          data-testid="agent-resize-handle"
          onPointerDown={dock.beginResize}
          onDoubleClick={dock.resetWidth}
          onKeyDown={dock.onResizeKeyDown}
        />
      )}
      {runtime.legacyPage && (
        <AiV3LegacyHistory
          page={runtime.legacyPage}
          title={runtime.legacyTitle}
          onClose={runtime.closeLegacy}
          onMore={() => {
            const page = runtime.legacyPage
            if (page?.nextCursor) void runtime.readLegacy(page.resourceId, page.nextCursor)
          }}
        />
      )}
      {runtime.resourcePreview && (
        <AiV3ResourcePreview
          title={runtime.resourcePreview.title}
          dataUrl={runtime.resourcePreview.dataUrl}
          onClose={runtime.closeResourcePreview}
        />
      )}
      {checkpointScope && checkpointScope === currentScope && snapshot?.selectedConversationId && (
        <AiV3Checkpoints
          key={checkpointScope}
          conversationId={snapshot.selectedConversationId}
          revision={snapshot.document.revision}
          runActive={snapshot.tasks.some((task) =>
            ['queued', 'running', 'waiting', 'fencing'].includes(task.status),
          )}
          invoke={runtime.action}
          onClose={() => setCheckpointScope(undefined)}
        />
      )}
    </div>
  )
}
