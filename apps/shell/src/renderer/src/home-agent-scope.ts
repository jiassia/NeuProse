import { useCallback, useEffect, useRef, useState } from 'react'
import type {
  AgentRuntimeSnapshot,
  AgentUiCommand,
} from '../../../../../packages/agent-runtime/src/ui-contracts'

export interface HomeWorkspace {
  readonly id: string
  readonly title: string
  readonly directory: string
  /** True when the folder is known to be unreachable (moved, disconnected or deleted). */
  readonly unavailable: boolean
}

export interface HomeAgentScope {
  /** 'workspace' when the Home conversation is bound to a folder, otherwise the starred-files view. */
  readonly view: 'workspace' | 'document'
  readonly current: HomeWorkspace | null
  readonly workspaces: readonly HomeWorkspace[]
  readonly ready: boolean
  readonly draftTarget?: string | undefined
}

export function folderDraftTarget(snapshot: AgentRuntimeSnapshot | null) {
  if (snapshot?.conversationView !== 'workspace' || !snapshot.projectWorkspaceId) return
  const selected = snapshot.conversations.find(item => item.conversationId === snapshot.selectedConversationId)
  if (!selected || selected.sourceSelection) return
  return JSON.stringify([snapshot.document.documentId, snapshot.projectWorkspaceId, selected.conversationId])
}

const EMPTY: HomeAgentScope = { view: 'document', current: null, workspaces: [], ready: false }

function project(snapshot: AgentRuntimeSnapshot, available: ReadonlySet<string> | null): HomeAgentScope {
  const workspaces = (snapshot.workspaces ?? []).map((item) => ({
    id: item.projectWorkspaceId,
    title: item.title,
    directory: item.directory,
    unavailable: item.unavailable === true || (available !== null && !available.has(item.projectWorkspaceId)),
  }))
  const view = snapshot.conversationView === 'workspace' ? 'workspace' : 'document'
  const current =
    view === 'workspace'
      ? (workspaces.find((item) => item.id === snapshot.projectWorkspaceId) ?? null)
      : null
  return { view, current, workspaces, ready: true, draftTarget: folderDraftTarget(snapshot) }
}

/**
 * Mirrors the Home window's Agent runtime binding so the Home chrome (switcher, composer scope, workspace cards)
 * always describes the same folder and conversation view the Agent panel is actually using.
 */
export function useHomeAgentScope(): {
  scope: HomeAgentScope
  /** Latest projected scope, readable synchronously inside handlers after `run` resolves. */
  latest: () => HomeAgentScope
  run: (command: AgentUiCommand) => Promise<AgentRuntimeSnapshot | undefined>
  /** Re-reads folder availability, e.g. after a relink keeps the same workspace id. */
  refreshAvailability: () => Promise<void>
} {
  const [scope, setScope] = useState<HomeAgentScope>(EMPTY)
  const scopeRef = useRef<HomeAgentScope>(EMPTY)
  const snapshotRef = useRef<AgentRuntimeSnapshot | null>(null)
  const availableRef = useRef<ReadonlySet<string> | null>(null)
  const catalogKey = useRef('')

  const publish = useCallback(() => {
    if (!snapshotRef.current) return
    const next = project(snapshotRef.current, availableRef.current)
    scopeRef.current = next
    setScope(next)
  }, [])

  const loadAvailability = useCallback(async () => {
    if (!window.aiOffice.continuityCatalog) return
    try {
      const catalog = await window.aiOffice.continuityCatalog()
      availableRef.current = new Set(catalog.workspaces.map((item) => item.projectWorkspaceId))
      publish()
    } catch {
      // Availability is an enhancement; keep showing what the runtime reported.
    }
  }, [publish])

  const apply = useCallback(
    (snapshot: AgentRuntimeSnapshot) => {
      snapshotRef.current = snapshot
      publish()
      const key = (snapshot.workspaces ?? []).map((item) => item.projectWorkspaceId).join('|')
      if (key === catalogKey.current) return
      catalogKey.current = key
      void loadAvailability()
    },
    [publish, loadAvailability],
  )

  useEffect(() => {
    const bridge = window.agentRuntime
    if (!bridge) return
    let disposed = false
    void bridge
      .invoke({ type: 'bootstrap' })
      .then((reply) => {
        if (!disposed && reply.ok && reply.snapshot) apply(reply.snapshot)
      })
      .catch(() => {})
    const off = bridge.subscribe((event) => {
      if (!disposed && event.type === 'snapshot') apply(event.snapshot)
    })
    return () => {
      disposed = true
      off()
    }
  }, [apply])

  const run = useCallback(
    async (command: AgentUiCommand) => {
      const bridge = window.agentRuntime
      if (!bridge) throw new Error('Agent runtime unavailable')
      const reply = await bridge.invoke(command)
      if (!reply.ok) throw new Error(reply.error.message)
      if (reply.snapshot) apply(reply.snapshot)
      return reply.snapshot
    },
    [apply],
  )

  const latest = useCallback(() => scopeRef.current, [])

  return { scope, latest, run, refreshAvailability: loadAvailability }
}
