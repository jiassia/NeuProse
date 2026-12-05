export interface ContinuityWorkspaceOption {
  projectWorkspaceId: string
  directory: string
  name: string
}

export interface ContinuityCatalog {
  workspaces: ContinuityWorkspaceOption[]
  source?: ContinuityWorkspaceOption & {
    conversations: { id: string; title: string }[]
    hasBrief: boolean
  }
}

export interface ContinuityExport {
  projectWorkspaceId: string
  conversationId: string
  files: string[]
  includeBrief: boolean
}

export type ContinuityTarget =
  | { mode: 'existing'; projectWorkspaceId: string }
  | { mode: 'copy' }

export interface ContinuityImportResult {
  workspace: ContinuityWorkspaceOption
  conversationId: string
  files: { originalPath: string; path: string; version: string }[]
  briefConflict: boolean
  unavailableFiles?: { path: string; reason: 'missing' | 'changed' }[]
}
