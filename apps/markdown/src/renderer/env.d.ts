/// <reference types="vite/client" />

import type { ProjectApi } from '@neuprose/project-store'
import type { MarkdownApi } from '../shared/ipc'
import type { InlineCompletionApi } from '../../../../packages/electron-utils/src/inline-completion-wire'

declare global {
  interface Window {
    inlineCompletion: InlineCompletionApi
    agentWorkspace?: import('@neuprose/electron-utils/agent-workspace-wire').AgentWorkspaceApi
    markdownApi: MarkdownApi
    projectApi?: Pick<ProjectApi, 'resolveChat' | 'appendChat' | 'loadChat' | 'rebindChat'>
  }
}

export {}
