/// <reference types="vite/client" />

import type { DesktopApi } from '../shared/ipc'
import type { ProjectApi } from '@neuprose/project-store'
import type { AgentWorkspaceApi } from '../../../../packages/electron-utils/src/agent-workspace-wire'
import type { InlineCompletionApi } from '../../../../packages/electron-utils/src/inline-completion-wire'

declare global {
  interface Window {
    inlineCompletion: InlineCompletionApi
    desktop: DesktopApi
    projectApi: ProjectApi
    agentWorkspace?: AgentWorkspaceApi
  }
}

export {}
