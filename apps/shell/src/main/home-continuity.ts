import { basename, join } from 'node:path'
import { dialog, ipcMain, type BrowserWindow, type WebContents } from 'electron'
import type { ConversationIndex } from '@neuprose/project-store'
import type { ControlLedger } from '../../../../packages/agent-runtime/src/ledger'
import { HOME_CHANNELS } from '../shared/home-api'
import type { ContinuityCatalog, ContinuityExport, ContinuityTarget } from '../shared/project-continuity'
import { canonicalPath } from './agent-access-policy'
import type { AgentRuntimeService } from './agent-runtime-service'
import { createNewFile } from './atomic-write'
import {
  buildProjectContinuity, CONTINUITY_EXTENSION, openProjectContinuity, restoreProjectContinuity,
} from './project-continuity'
import { readSavedProjectFile } from './project-saved-file'

export function installHomeContinuity(options: {
  window: () => BrowserWindow | null
  runtime: () => { service: AgentRuntimeService; index: ConversationIndex; ledger: ControlLedger } | undefined
  openFolder: (path: string) => void
}) {
  function authorize(sender: WebContents) {
    const window = options.window()
    const runtime = options.runtime()
    if (!window || sender !== window.webContents || !runtime) throw new Error('Open the Home project folder view.')
    return { window, ...runtime }
  }

  ipcMain.handle(HOME_CHANNELS.continuityCatalog, async (event, root?: string): Promise<ContinuityCatalog> => {
    const { index, service } = authorize(event.sender)
    const owner = await service.continuityOwner(event.sender)
    const workspaces = index.listWorkspaces(owner.accountScope).filter(folder => index.directoryAvailable(folder))
    const result = {
      workspaces: workspaces.map(({ projectWorkspaceId, directory, name }) => ({ projectWorkspaceId, directory, name })),
    }
    if (typeof root !== 'string') return result
    const directory = canonicalPath(root)
    const folder = workspaces.find(item => item.directory === directory)
    if (!folder) return result
    const { projectWorkspaceId, name } = folder
    const workspaceScope = { ...owner, projectWorkspaceId }
    index.associateDocumentWorkspace(workspaceScope)
    const conversations: NonNullable<ContinuityCatalog['source']>['conversations'] = []
    let cursor: string | undefined
    do {
      const page = index.listConversations({ ...workspaceScope, includeArchived: true, limit: 200, cursor })
      for (const item of page.items) {
        if (item.status === 'active' || item.status === 'archived')
          conversations.push({ id: item.conversationId, title: item.title })
      }
      cursor = page.nextCursor
    } while (cursor)
    return { ...result, source: { projectWorkspaceId, directory, name, conversations, hasBrief: !!folder.brief } }
  })

  ipcMain.handle(HOME_CHANNELS.continuityExport, async (event, input: ContinuityExport) => {
    const { window, service, index } = authorize(event.sender)
    if (!input || typeof input.projectWorkspaceId !== 'string' || typeof input.conversationId !== 'string' ||
        !Array.isArray(input.files) || typeof input.includeBrief !== 'boolean')
      throw new Error('Select a project conversation and saved materials.')
    const cancelled = () => event.sender.isDestroyed()
    const owner = await service.continuityOwner(event.sender)
    const workspace = index.getWorkspace(owner.accountScope, input.projectWorkspaceId)
    index.taskDirectory(owner.accountScope, input.projectWorkspaceId, workspace.locationVersion)
    const history = await service.continuityHistory(owner, input.projectWorkspaceId, input.conversationId, cancelled)
    const bytes = await buildProjectContinuity(index, workspace, {
      conversationId: history.conversation.conversationId, title: history.conversation.title,
      messages: history.messages, files: input.files, includeBrief: input.includeBrief,
    }, cancelled)
    const picked = await dialog.showSaveDialog(window, {
      defaultPath: join(workspace.directory, (basename(workspace.directory) || 'Project') + CONTINUITY_EXTENSION),
      filters: [{ name: 'NeuProse', extensions: ['json'] }],
    })
    if (picked.canceled || !picked.filePath) return null
    const path = picked.filePath.toLowerCase().endsWith(CONTINUITY_EXTENSION) ? picked.filePath : picked.filePath.replace(/\.json$/i, '') + CONTINUITY_EXTENSION
    await createNewFile(path, bytes, () => {
      if (cancelled()) throw new Error('Continuation export cancelled.')
    })
    return path
  })

  let importing = false
  ipcMain.handle(HOME_CHANNELS.continuityOpen, async (event, projectWorkspaceId: unknown, conversationId: unknown) => {
    const { service } = authorize(event.sender)
    if (typeof projectWorkspaceId !== 'string' || typeof conversationId !== 'string')
      throw new Error('Select an imported conversation.')
    await service.activateContinuity(event.sender, projectWorkspaceId, conversationId)
  })

  ipcMain.handle(HOME_CHANNELS.continuityImport, async (event, input: ContinuityTarget) => {
    const { window, service, index, ledger } = authorize(event.sender)
    if (importing) throw new Error('A continuation import is already in progress.')
    importing = true
    try {
      const owner = await service.continuityOwner(event.sender)
      const cancelled = () => event.sender.isDestroyed()
      if (!input || (input.mode !== 'copy' && (input.mode !== 'existing' || typeof input.projectWorkspaceId !== 'string')))
        throw new Error('Choose an existing project or an empty folder.')
      const workspace = input.mode === 'existing' ? index.getWorkspace(owner.accountScope, input.projectWorkspaceId) : undefined
      if (workspace) index.taskDirectory(owner.accountScope, workspace.projectWorkspaceId, workspace.locationVersion)
      const files = await dialog.showOpenDialog(window, {
        properties: ['openFile'],
        filters: [{ name: 'NeuProse', extensions: ['json'] }],
      })
      if (files.canceled || !files.filePaths[0]) return null
      const bundle = openProjectContinuity(await readSavedProjectFile(files.filePaths[0], () => {
        if (cancelled()) throw new Error('Continuation import cancelled.')
      }))
      let newDirectory: string | undefined
      if (!workspace) {
        const folders = await dialog.showOpenDialog(window, { properties: ['openDirectory', 'createDirectory'] })
        if (folders.canceled || !folders.filePaths[0]) return null
        newDirectory = folders.filePaths[0]
      }
      const result = await restoreProjectContinuity(index, ledger, owner,
        workspace ? { existing: workspace } : { newDirectory: newDirectory! }, bundle, cancelled)
      options.openFolder(result.workspace.directory)
      return result
    } finally {
      importing = false
    }
  })
}
