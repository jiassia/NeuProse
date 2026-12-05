import { projectCitationScheme } from '../../agent-runtime/src/ui-contracts'

/** Called from an explicit link gesture in an editor. The host resolves the document's workspace. */
export function openAuthoredCitation(href: string, onError: (message: string) => void): boolean {
  if (!href.startsWith(projectCitationScheme)) return false
  const bridge = window.agentRuntime
  if (!bridge) { onError('WORKSPACE_UNAVAILABLE'); return true }
  void bridge.invoke({ type: 'workspace.openAuthoredCitation', href }).then(reply => {
    if (!reply.ok) onError(reply.error.message)
  }).catch(error => onError(error instanceof Error ? error.message : String(error)))
  return true
}
