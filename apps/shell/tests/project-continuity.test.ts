import { EventEmitter } from 'node:events'
import { createHash } from 'node:crypto'
import { cpSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { WebContents } from 'electron'
import { ConversationIndex } from '@neuprose/project-store'
import { afterEach, expect, it } from 'vitest'
import { ControlLedger } from '../../../packages/agent-runtime/src/ledger'
import { projectCitationHref, workspaceFactSourceKey } from '../../../packages/agent-runtime/src/ui-contracts'
import { AgentRuntimeService, type AgentRuntimeServiceHost } from '../src/main/agent-runtime-service'
import { HOME_KNOWLEDGE_WORKSPACE_KEY } from '../src/main/home-agent-workspace'
import {
  buildProjectContinuity, findContinuationCitation, openProjectContinuity, readContinuationHistory, restoreProjectContinuity,
} from '../src/main/project-continuity'

const cleanup: (() => void)[] = []
const active = () => false
afterEach(() => { while (cleanup.length) cleanup.pop()!() })

function fixtures() {
  const base = mkdtempSync(join(realpathSync(tmpdir()), 'neuprose-continuity-'))
  cleanup.push(() => rmSync(base, { recursive: true, force: true }))
  function profile(name: string) {
    const metadata = join(base, name, 'control')
    const index = new ConversationIndex(metadata)
    const ledgerPath = join(metadata, 'ledger.json')
    let ledger = new ControlLedger(ledgerPath)
    cleanup.push(() => ledger.close())
    const service = new AgentRuntimeService({
      index,
      describe: () => ({ kind: 'workspace', title: 'Home', stableCreationKey: HOME_KNOWLEDGE_WORKSPACE_KEY }),
      bind() {},
      runtime: () => ({
        replay: () => ({ runs: [], events: [] }),
        history: async (_scope, { cursor }) => cursor
          ? { messages: [{ role: 'assistant', text: 'Continue with this argument.', completed: true, messageId: 'a' }] }
          : { messages: [
              { role: 'user', text: 'Revise the introduction.', completed: true, messageId: 'u', toolCalls: [{ arguments: 'local-token' }] },
              { role: 'tool', text: 'tool-output-secret', completed: true, messageId: 't' },
              { role: 'system', text: 'system-instructions-secret', completed: true, messageId: 's' },
            ], nextCursor: 'page-2' },
      }),
      continuationHistory: scope => readContinuationHistory(index, ledger, scope),
    } as AgentRuntimeServiceHost)
    const wc = Object.assign(new EventEmitter(), { id: 1, isDestroyed: () => false }) as unknown as WebContents
    return {
      index, get ledger() { return ledger }, service, wc,
      reopen() {
        ledger.close()
        ledger = new ControlLedger(ledgerPath)
        return new ConversationIndex(metadata)
      },
    }
  }
  const source = profile('device-a'), destination = profile('device-b')
  const sourceFolder = join(base, 'draft'), destinationFolder = join(base, 'incoming')
  for (const folder of [sourceFolder, destinationFolder]) mkdirSync(join(folder, 'notes'), { recursive: true })
  writeFileSync(join(sourceFolder, 'notes', 'chapter.md'), 'revised introduction')
  writeFileSync(join(sourceFolder, 'unselected.md'), 'excluded material')
  writeFileSync(join(sourceFolder, 'credentials.txt'), 'test credential')
  const workspace = source.index.createWorkspace({ accountScope: 'local', directory: sourceFolder })
  source.index.saveWorkspaceBrief('local', workspace.projectWorkspaceId, 'Use plain language.', '')

  async function makeBundle() {
    const owner = await source.service.continuityOwner(source.wc)
    const { projectWorkspaceId } = workspace
    const thread = source.index.createConversation({ ...owner, projectWorkspaceId, creationKey: 'chosen', title: 'Introduction' })
    source.index.createConversation({ ...owner, projectWorkspaceId, creationKey: 'private', title: 'Unrelated conversation' })
    const history = await source.service.continuityHistory(owner, projectWorkspaceId, thread.conversationId, active)
    return buildProjectContinuity(source.index, source.index.getWorkspace('local', projectWorkspaceId), {
      conversationId: thread.conversationId, title: thread.title, messages: history.messages,
      files: ['notes/chapter.md'], includeBrief: true,
    }, active)
  }
  return { base, source, sourceFolder, destination, destinationFolder, workspace, makeBundle }
}

it('restores only selected history and materials into a separate offline profile and preserves local conflicts', async () => {
  const { sourceFolder, destination, destinationFolder, workspace, makeBundle } = fixtures()
  const bytes = await makeBundle()
  const serialized = bytes.toString('utf8')
  expect(serialized).toContain('Continue with this argument.')
  for (const excluded of ['unselected.md', 'credentials.txt', 'Unrelated conversation',
    'local-token', 'system-instructions-secret', 'tool-output-secret', sourceFolder]) {
    expect(serialized).not.toContain(excluded)
  }
  writeFileSync(join(destinationFolder, 'notes', 'chapter.md'), 'local introduction')
  const owner = await destination.service.continuityOwner(destination.wc)
  const existing = destination.index.createWorkspace({ accountScope: owner.accountScope, directory: destinationFolder })
  destination.index.saveWorkspaceBrief(owner.accountScope, existing.projectWorkspaceId, 'Local wording.', '')
  const target = { existing }
  const bundle = openProjectContinuity(bytes)
  const restored = await restoreProjectContinuity(destination.index, destination.ledger, owner, target, bundle, active)
  expect(restored.workspace.projectWorkspaceId).not.toBe(workspace.projectWorkspaceId)
  expect(restored).toMatchObject({ briefConflict: true, files: [{ originalPath: 'notes/chapter.md' }] })
  expect(readFileSync(join(destinationFolder, 'notes', 'chapter.md'), 'utf8')).toBe('local introduction')
  expect(readFileSync(join(destinationFolder, restored.files[0]!.path), 'utf8')).toBe('revised introduction')
  expect(readdirSync(join(destinationFolder, 'notes'))).toHaveLength(2)

  const index = destination.reopen()
  const retry = await restoreProjectContinuity(index, destination.ledger, owner, target, bundle, active)
  expect(retry).toEqual(restored)
  const scope = { ...owner, projectWorkspaceId: existing.projectWorkspaceId, conversationId: restored.conversationId }
  expect(index.getConversation(scope).title).toBe('Introduction')
  expect(index.listConversations({ ...scope, includeArchived: true }).items).toHaveLength(1)
  expect(index.getWorkspace(owner.accountScope, existing.projectWorkspaceId).brief).toBe('Local wording.')
  expect(index.getSegment(scope)).toBeUndefined()
  expect(destination.ledger.replay(scope).runs).toEqual([])
  const references = index.listReferences(scope)
  expect(references).toHaveLength(1)
  const resource = destination.ledger.getControl<{ text: string }>('context-resources', references[0]!.source.resourceId)!
  expect(resource.text).toContain('Use plain language.')
  expect(resource.text).toContain(restored.files[0]!.path)
  expect(readContinuationHistory(index, destination.ledger, scope).map(({ role, text }) => ({ role, text }))).toEqual([
    { role: 'user', text: 'Revise the introduction.' },
    { role: 'assistant', text: 'Continue with this argument.' },
  ])
  rmSync(join(destinationFolder, restored.files[0]!.path))
  expect((await restoreProjectContinuity(index, destination.ledger, owner, target, bundle, active)).unavailableFiles)
    .toEqual([{ path: restored.files[0]!.path, reason: 'missing' }])
})

it('makes an independent explicit copy and leaves a regular file copy without project history', async () => {
  const { base, sourceFolder, destination, destinationFolder, workspace, makeBundle } = fixtures()
  const normalCopy = join(base, 'ordinary-copy')
  cpSync(sourceFolder, normalCopy, { recursive: true })
  const owner = await destination.service.continuityOwner(destination.wc)
  const copied = destination.index.createWorkspace({ accountScope: 'local', directory: normalCopy })
  destination.index.associateDocumentWorkspace({ ...owner, projectWorkspaceId: copied.projectWorkspaceId })
  expect(copied.projectWorkspaceId).not.toEqual(workspace.projectWorkspaceId)
  expect(destination.index.listConversations({ ...owner, projectWorkspaceId: copied.projectWorkspaceId }).items).toEqual([])
  const bundle = openProjectContinuity(await makeBundle())
  await expect(restoreProjectContinuity(destination.index, destination.ledger, owner, { newDirectory: destinationFolder }, bundle, active)).rejects.toThrow('empty folder')
  const newDirectory = join(base, 'new project')
  mkdirSync(newDirectory)
  const result = await restoreProjectContinuity(destination.index, destination.ledger, owner, { newDirectory }, bundle, active)
  expect(await restoreProjectContinuity(destination.index, destination.ledger, owner, { newDirectory }, bundle, active)).toEqual(result)
  expect(destination.index.getWorkspace('local', result.workspace.projectWorkspaceId).brief).toBe('Use plain language.')
  expect(readFileSync(join(newDirectory, 'notes/chapter.md'), 'utf8')).toBe('revised introduction')
  expect(readdirSync(newDirectory)).toEqual(['notes'])

  const raw = JSON.parse((await makeBundle()).toString('utf8'))
  raw.files[0].path = '../chapter.md'
  expect(() => openProjectContinuity(Buffer.from(JSON.stringify(raw)))).toThrow('Unsupported continuation material path')
  raw.files[0].path = 'notes/chapter.md'
  raw.files[0].contents = Buffer.from('other version').toString('base64')
  expect(() => openProjectContinuity(Buffer.from(JSON.stringify(raw)))).toThrow('missing, too large, or changed')
})

it('rebinds a recorded citation to the preserved file version at the conflict path', async () => {
  const { source, destination, destinationFolder, workspace, makeBundle } = fixtures()
  const bytes = await makeBundle()
  const file = JSON.parse(bytes.toString('utf8')).files[0]
  const version = 'disk:' + createHash('sha256').update('revised introduction').digest('hex')
  const sourceOwner = await source.service.continuityOwner(source.wc)
  const thread = source.index.createConversation({ ...sourceOwner, projectWorkspaceId: workspace.projectWorkspaceId, creationKey: 'cite', title: 'Cited material' })
  const correctLink = projectCitationHref(file.path, version, 'quote: revised introduction')
  const staleLink = projectCitationHref(file.path, 'disk:' + '0'.repeat(64), 'quote: other version')
  const bundle = openProjectContinuity(await buildProjectContinuity(source.index, workspace, {
    conversationId: thread.conversationId, title: thread.title, includeBrief: false, files: [file.path],
    messages: [{ role: 'assistant', text: '[Current](' + correctLink + ')\n\n[Stale](' + staleLink + ')' }],
  }, active))
  writeFileSync(join(destinationFolder, 'notes/chapter.md'), 'conflicting local text')
  const owner = await destination.service.continuityOwner(destination.wc)
  const existing = destination.index.createWorkspace({ accountScope: owner.accountScope, directory: destinationFolder })
  const restored = await restoreProjectContinuity(destination.index, destination.ledger, owner, { existing }, bundle, active)
  const name = restored.files[0]!.path
  const scope = { ...owner, projectWorkspaceId: existing.projectWorkspaceId, conversationId: restored.conversationId }
  const citation = { name, version, anchor: 'quote: revised introduction' }
  expect(readContinuationHistory(destination.index, destination.ledger, scope)[0]?.text).toBe(
    '[Current](' + projectCitationHref(citation.name, citation.version, citation.anchor) + ')\n\n[Stale](' + staleLink + ')',
  )
  expect(findContinuationCitation(destination.index, destination.ledger, scope, workspaceFactSourceKey(citation))).toEqual(citation)
  expect(findContinuationCitation(destination.index, destination.ledger, scope, workspaceFactSourceKey({ ...citation, name: file.path }))).toBeUndefined()
})
