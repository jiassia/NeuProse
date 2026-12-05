import { mkdirSync, mkdtempSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { parseAgentUiCommand } from '../../../packages/agent-runtime/src/ui-contracts'
import type { RuntimeToolContext } from '../../../packages/agent-runtime/src/types'
import { ConversationIndex } from '../../../packages/project-store/src/conversation-index'
import { projectFolderTools } from '../src/main/project-folder-tools'
import { selectedProjectPaths, selectedSourceReader } from '../src/main/project-source-selection'

describe('selected project sources', () => {
  it('offers and reads the chosen file and rejects an excluded file before any editor or disk read', async () => {
    const directory = mkdtempSync(join(tmpdir(), 'source-choice-')), material = join(directory, 'material')
    mkdirSync(material)
    const chosen = join(material, 'a.md'), excluded = join(directory, 'b.md')
    writeFileSync(chosen, 'allowed content')
    writeFileSync(excluded, 'excluded content')
    const accesses: string[] = []
    const reader = projectFolderTools({ directory: () => directory, liveSource: async file => {
      accesses.push(file)
      return undefined
    }, stagePath: () => '', commit: async () => { throw new Error('unexpected write') } }).find(tool => tool.name === 'folder_read')!
    const selection = selectedProjectPaths(directory, [chosen, chosen])
    expect(selection).toEqual(['material/a.md'])
    expect(() => selectedProjectPaths(material, [excluded])).toThrow()
    const scoped = selectedSourceReader(reader, selection)
    const context = { scope: {}, signal: new AbortController().signal } as RuntimeToolContext
    expect(scoped.inputSchema).toMatchObject({ properties: { path: { enum: ['material/a.md'] } } })
    await expect(scoped.execute({ path: 'material/a.md' }, context)).resolves.toMatchObject({ text: 'allowed content' })
    for (const path of ['b.md', 'material/../b.md', excluded])
      await expect(Promise.resolve().then(() => scoped.execute({ path }, context))).rejects.toThrow('outside')
    expect(accesses).toEqual([chosen])
  })

  it('requires a bound workspace and validates the list before creating a source chat', () => {
    const command = { type: 'conversations.create', creationKey: 'key', title: 'title' }
    expect(parseAgentUiCommand(command)).toEqual(command)
    expect(() => parseAgentUiCommand({ ...command, sourcePaths: ['a.md'] })).toThrow()
    expect(() => parseAgentUiCommand({ ...command, projectWorkspaceId: 'a', sourcePaths: [] })).toThrow()
    const selection = { ...command, projectWorkspaceId: 'a', sourcePaths: ['a.md'] }
    expect(parseAgentUiCommand(selection)).toEqual(selection)
  })

  it('persists the chosen paths on the new conversation and rejects a retry with a different selection', () => {
    const home = mkdtempSync(join(tmpdir(), 'source-chat-')), directory = join(home, 'docs')
    mkdirSync(directory)
    const index = new ConversationIndex(home)
    const document = index.openDocument({ accountScope: 'local', creationKey: 'editor', kind: 'docs', title: 'Manuscript' })
    const folder = index.createWorkspace({ accountScope: 'local', directory })
    const choice = { accountScope: 'local', documentId: document.documentId, projectWorkspaceId: folder.projectWorkspaceId,
      title: 'A', creationKey: 'choose', sourcePaths: ['a.md'] }
    const created = index.createConversation(choice)
    expect(index.createConversation(choice).conversationId).toBe(created.conversationId)
    expect(() => index.createConversation({ ...choice, sourcePaths: ['b.md'] })).toThrow('IDEMPOTENCY_CONFLICT')
    expect(() => index.createConversation({ ...choice, sourcePaths: ['../outside.md'] })).toThrow('INVALID_SOURCE_SELECTION')
    expect(new ConversationIndex(home).getConversation(created).sourceSelection).toEqual({
      projectWorkspaceId: folder.projectWorkspaceId, paths: ['a.md'],
    })
    const { sourcePaths: _paths, ...ordinary } = choice
    expect(index.createConversation({ ...ordinary, creationKey: 'other' }).sourceSelection).toBeUndefined()
  })
})
