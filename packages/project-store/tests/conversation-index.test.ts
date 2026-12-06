import { afterEach, describe, expect, it } from 'vitest'
import { mkdirSync, mkdtempSync, readFileSync, renameSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { ConversationIndex } from '../src/conversation-index.js'
import { canonicalPathKey } from '../src/store.js'

const dirs: string[] = []
afterEach(() => {
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true })
})
function setup() {
  const directory = mkdtempSync(join(tmpdir(), 'conversation-index-'))
  dirs.push(directory)
  const index = new ConversationIndex(directory)
  const document = index.openDocument({
    accountScope: 'local',
    kind: 'docs',
    title: 'Untitled',
    creationKey: 'new-doc',
  })
  const conversation = index.createConversation({
    accountScope: 'local',
    documentId: document.documentId,
    title: 'Formatting',
    creationKey: 'new-chat',
  })
  const scope = {
    accountScope: 'local',
    documentId: document.documentId,
    conversationId: conversation.conversationId,
  }
  return { directory, index, document, conversation, scope }
}

describe('durable document and conversation metadata', () => {
  it('renames only the selected character and retains its recorded passages for review', () => {
    const { directory, index } = setup()
    const root = join(directory, 'novel')
    mkdirSync(root)
    const id = index.createWorkspace({ accountScope: 'local', directory: root }).projectWorkspaceId
    const character = { value: '记者', appliesTo: '章节.md', storyKind: 'character' as const, exceptions: '闪回.md | 学生' }
    index.updateWorkspaceFact('local', id, '林舒', '', character)
    index.updateWorkspaceFact('local', id, '同名角色', '', { ...character, value: '学生' })
    const [original, other] = index.getWorkspace('local', id).facts!
    const passage = { path: '章节.md', offset: 0, paragraphs: [2], version: 'disk:first', revision: original!.revision }
    index.recordFactPassages('local', id, '林舒', passage)
    expect(() => index.updateWorkspaceFact('local', id, '林舒', original!.revision, character, '同名角色')).toThrow('REVISION_CONFLICT')
    index.updateWorkspaceFact('local', id, '林舒', original!.revision, character, '林澄')
    const saved = new ConversationIndex(directory).getWorkspace('local', id).facts!
    expect(saved[0]).toMatchObject({ ...character, label: '林澄', passages: [passage] })
    expect(saved[0]!.revision).not.toBe(original!.revision)
    expect(saved[1]).toEqual(other)
    expect(() => index.updateWorkspaceFact('local', id, '林舒', original!.revision, character, '迟到的名字')).toThrow('REVISION_CONFLICT')
  })
  it('keeps confirmed terminology local, versioned and editable across restarts', () => {
    const { directory, index } = setup()
    const folders = ['甲', '乙'].map(name => {
      const root = join(directory, name)
      mkdirSync(root)
      return index.createWorkspace({ accountScope: 'local', directory: root }).projectWorkspaceId
    })
    const fact = { value: '259城', appliesTo: '正文', source: { path: '表.csv', version: 'disk:v1', anchor: 'A1' } }
    index.updateWorkspaceFact('local', folders[0]!, '范围', '', fact)
    index.updateWorkspaceFact('local', folders[1]!, '范围', '', { value: '254城', appliesTo: '' })
    const reopened = new ConversationIndex(directory)
    const original = reopened.getWorkspace('local', folders[0]!).facts![0]!
    expect(original).toMatchObject(fact)
    reopened.recordFactPassages('local', folders[0]!, '范围', { path: '稿.md', offset: 0, paragraphs: [2, 5], version: 'disk:first', revision: original.revision })
    reopened.updateWorkspaceFact('local', folders[0]!, '范围', original.revision, { ...fact, value: '260城' })
    expect(() => reopened.updateWorkspaceFact('local', folders[0]!, '范围', original.revision)).toThrow('REVISION_CONFLICT')
    const next = reopened.getWorkspace('local', folders[0]!).facts![0]!
    expect(next.value).toBe('260城')
    expect(next.passages?.[0]).toMatchObject({ revision: original.revision, paragraphs: [2, 5] })
    expect(next.revision).not.toBe(original.revision)
    reopened.recordFactPassages('local', folders[0]!, '范围', { path: '稿.md', offset: 0, endOffset: 3, paragraphs: [3], version: 'disk:second', revision: next.revision })
    const pending = new ConversationIndex(directory).getWorkspace('local', folders[0]!).facts![0]!.passages
    expect(pending?.map(p => [p.revision, p.paragraphs])).toEqual([[original.revision, [5]], [next.revision, [3]]])
    reopened.recordFactPassages('local', folders[0]!, '范围', { path: '稿.md', offset: 3, endOffset: null, paragraphs: [], version: 'disk:second', revision: next.revision })
    expect(new ConversationIndex(directory).getWorkspace('local', folders[0]!).facts![0]!.passages).toHaveLength(1)
    reopened.updateWorkspaceFact('local', folders[0]!, '范围', next.revision)
    expect(reopened.getWorkspace('local', folders[0]!).facts).toEqual([])
    expect(reopened.getWorkspace('local', folders[1]!).facts![0]!.value).toBe('254城')
  })
  it('pins work to a physical root across removal, rename and copies', () => {
    const { index, directory, scope } = setup()
    const original = join(directory, 'A'), moved = join(directory, 'renamed')
    mkdirSync(original)
    const folder = index.createWorkspace({ accountScope: scope.accountScope, directory: original })
    expect(index.taskDirectory('local', folder.projectWorkspaceId, folder.locationVersion)).toBe(canonicalPathKey(original))
    renameSync(original, moved)
    expect(index.directoryAvailable(folder)).toBe(false)
    expect(() => index.taskDirectory('local', folder.projectWorkspaceId, folder.locationVersion)).toThrow('WORKSPACE_UNAVAILABLE')
    const reopened = index.createWorkspace({ accountScope: 'local', directory: moved })
    expect(reopened.projectWorkspaceId).toBe(folder.projectWorkspaceId)
    expect(reopened.locationVersion).not.toBe(folder.locationVersion)
    mkdirSync(original)
    const copy = index.createWorkspace({ accountScope: 'local', directory: original })
    expect(copy.projectWorkspaceId).not.toBe(folder.projectWorkspaceId)
    expect(() => index.taskDirectory('local', folder.projectWorkspaceId, folder.locationVersion)).toThrow('WORKSPACE_UNAVAILABLE')
    expect(index.taskDirectory('local', folder.projectWorkspaceId, reopened.locationVersion)).toBe(canonicalPathKey(moved))
  })
  it('repeats migration without duplicating threads and leaves ambiguous history alone', () => {
    const { index, directory } = setup()
    const folder = join(directory, 'materials'), nested = join(folder, 'nested')
    mkdirSync(nested, { recursive: true })
    const project = index.createWorkspace({ accountScope: 'local', directory: folder })
    index.createWorkspace({ accountScope: 'local', directory: nested })
    const scopes = [folder, nested].map((dir, i) => {
      const location = join(dir, 'draft.md')
      writeFileSync(location, '稿件')
      const doc = index.openDocument({ accountScope: 'local', kind: 'markdown', title: '稿件', location, creationKey: String(i) })
      const thread = index.createConversation({ accountScope: 'local', documentId: doc.documentId, title: '修订', creationKey: 'history' + i })
      return { accountScope: 'local', documentId: doc.documentId, conversationId: thread.conversationId }
    })
    index.linkFolderHistories(project)
    index.linkFolderHistories(project)
    expect(index.conversationProjectWorkspaceId(scopes[0]!)).toBe(project.projectWorkspaceId)
    expect(index.conversationProjectWorkspaceId(scopes[1]!)).toBeUndefined()
    expect(index.listConversations({ ...scopes[0]!, projectWorkspaceId: project.projectWorkspaceId }).items).toHaveLength(1)
    expect(index.getConversation(scopes[1]!).title).toBe('修订')
  })
  it('leaves automatic empty conversations with their documents and migrates authored or used histories', () => {
    const { index, directory } = setup()
    const folder = join(directory, 'existing-workbooks')
    mkdirSync(folder)
    const project = index.createWorkspace({ accountScope: 'local', directory: folder })
    const scopes = ['only-prewarmed', 'has-run', 'linked-legacy', 'user-created'].map(name => {
      const location = join(folder, `${name}.xlsx`)
      writeFileSync(location, 'original worksheet')
      const doc = index.openDocument({ accountScope: 'local', kind: 'sheets', title: name, location, creationKey: name })
      const thread = index.createConversation({ accountScope: 'local', documentId: doc.documentId, title: '新会话',
        creationKey: name === 'user-created' ? 'clicked-new-thread' : 'initial-conversation' })
      return { accountScope: 'local', documentId: doc.documentId, workspaceId: doc.workspaceId, conversationId: thread.conversationId }
    })
    const [automatic, activeHistory, legacy, userCreated] = scopes
    index.ensureSegment(automatic, { provisioningKey: 'dsh-root-v1', storageHomeId: 'neuprose-runtime-v1' })
    index.linkLegacyHistory(legacy, { resourceId: 'older-project-notes', sourceHash: '8'.repeat(64) })
    index.linkFolderHistories(project, scope => scope.conversationId === activeHistory.conversationId)
    index.linkFolderHistories(project, scope => scope.conversationId === activeHistory.conversationId)
    expect(index.conversationProjectWorkspaceId(automatic)).toBeUndefined()
    expect(index.getConversation(automatic).title).toBe('新会话')
    expect(index.listConversations({ ...activeHistory, projectWorkspaceId: project.projectWorkspaceId }).items.map(item => item.conversationId).sort())
      .toEqual([activeHistory, legacy, userCreated].map(item => item.conversationId).sort())
  })
  it('reopens relinked workspaces by stable ID and rejects directory collisions', () => {
    const { directory, index, scope } = setup()
    const folder = join(directory, 'Project')
    const secondFolder = join(directory, 'Other')
    mkdirSync(folder)
    mkdirSync(secondFolder)
    const workspace = index.createWorkspace({ accountScope: scope.accountScope, directory: folder })
    const second = index.createWorkspace({
      accountScope: scope.accountScope,
      directory: secondFolder,
    })
    expect(index.createWorkspace({ accountScope: scope.accountScope, directory: folder })).toEqual(
      workspace,
    )
    expect(index.listWorkspaces('another-account')).toEqual([])
    index.associateConversation({
      scope,
      documentId: scope.documentId,
      projectWorkspaceId: workspace.projectWorkspaceId,
    })

    const moved = join(directory, 'Relocated')
    renameSync(folder, moved)
    expect(() => index.relinkWorkspace({ ...workspace, directory: second.directory })).toThrow(
      'PROJECT_WORKSPACE_DIRECTORY_CONFLICT',
    )
    const relinked = index.relinkWorkspace({ ...workspace, directory: moved })
    expect(relinked).toMatchObject({
      projectWorkspaceId: workspace.projectWorkspaceId,
      name: 'Project',
      directory: canonicalPathKey(moved),
    })
    const reopened = new ConversationIndex(directory)
    expect(reopened.getWorkspace(scope.accountScope, workspace.projectWorkspaceId)).toEqual(
      relinked,
    )
    expect(reopened.listDocumentWorkspaces(scope.accountScope, scope.documentId)).toEqual([
      relinked,
    ])
    expect(
      reopened.listConversations({ ...scope, projectWorkspaceId: workspace.projectWorkspaceId })
        .items,
    ).toMatchObject([{ conversationId: scope.conversationId }])
  })

  it('includes only explicitly assigned conversations in a workspace and verifies the active document', () => {
    const { directory, index, scope } = setup()
    const workspace = index.createWorkspace({ accountScope: scope.accountScope, directory })
    const otherWorkspaceFolder = join(directory, 'Other')
    mkdirSync(otherWorkspaceFolder)
    const otherWorkspace = index.createWorkspace({
      accountScope: scope.accountScope,
      directory: otherWorkspaceFolder,
    })
    const doc = index.openDocument({
      accountScope: scope.accountScope,
      kind: 'sheets',
      title: 'Second document',
      creationKey: 'second-doc',
    })
    const otherThread = index.createConversation({
      accountScope: doc.accountScope,
      documentId: doc.documentId,
      title: 'Second conversation',
      creationKey: 'second-chat',
    })
    const view = {
      ...scope,
      documentId: doc.documentId,
      workspaceId: doc.workspaceId,
      projectWorkspaceId: workspace.projectWorkspaceId,
    }
    index.associateConversation({
      scope,
      documentId: scope.documentId,
      projectWorkspaceId: workspace.projectWorkspaceId,
    })
    expect(() => index.getConversation(view)).toThrow('CONVERSATION_NOT_FOUND')
    expect(() => index.listConversations(view)).toThrow('DOCUMENT_NOT_IN_PROJECT_WORKSPACE')
    index.associateDocumentWorkspace(view)
    expect(index.getConversation(view)).toMatchObject(scope)
    expect(() => index.getConversation({ ...view, workspaceId: 'wrong-workspace' })).toThrow(
      'CONVERSATION_NOT_FOUND',
    )
    expect(() => index.getConversation({ ...view, projectWorkspaceId: undefined })).toThrow(
      'CONVERSATION_NOT_FOUND',
    )
    expect(index.listConversations(view).items).toMatchObject([
      { conversationId: scope.conversationId },
    ])
    expect(index.listConversations({ ...view, projectWorkspaceId: undefined }).items).toEqual([
      otherThread,
    ])

    expect(() =>
      index.associateConversation({
        scope: view,
        documentId: doc.documentId,
        projectWorkspaceId: otherWorkspace.projectWorkspaceId,
      }),
    ).toThrow('CONVERSATION_PROJECT_WORKSPACE_CONFLICT')
    expect(index.listDocumentWorkspaces(doc.accountScope, doc.documentId)).toEqual([workspace])
    const projectThread = index.createConversation({
      ...view,
      title: 'Project work',
      creationKey: 'project-chat',
    })
    expect(index.listConversations(view).items.map((item) => item.conversationId)).toEqual(
      expect.arrayContaining([scope.conversationId, projectThread.conversationId]),
    )
    index.selectConversation(view)
    expect(index.listConversations(view).selectedConversationId).toBe(scope.conversationId)
    expect(
      index.listConversations({ ...view, projectWorkspaceId: undefined }).selectedConversationId,
    ).toBe(projectThread.conversationId)
  })

  it('opens only the explicitly linked Save As conversation with the original session owner', () => {
    const { directory, index, document, scope } = setup()
    const segment = index.ensureSegment(scope, {
      provisioningKey: 'segment',
      storageHomeId: 'home',
    })
    index.bindSegment(scope, {
      segmentId: segment.segmentId,
      sessionId: 'session',
      runtimeInstanceId: 'runtime',
    })
    const sibling = index.createConversation({
      ...scope,
      title: 'Private',
      creationKey: 'sibling-chat',
    })
    const copy = index.openDocument({
      accountScope: scope.accountScope,
      kind: 'docs',
      title: 'Copy',
      creationKey: 'save-as',
      copy: true,
      location: join(directory, 'copy.docx'),
    })
    index.associateConversation({ scope, documentId: copy.documentId })
    const restarted = new ConversationIndex(directory)
    const copyScope = { ...scope, documentId: copy.documentId, workspaceId: copy.workspaceId }
    expect(restarted.getConversation(copyScope)).toEqual(restarted.getConversation(scope))
    expect(restarted.listConversations(copyScope).items).toMatchObject([
      { conversationId: scope.conversationId },
    ])
    expect(restarted.listDocumentWorkspaces(copy.accountScope, copy.documentId)).toEqual([])
    expect(restarted.getSegment(copyScope)).toMatchObject({
      documentId: scope.documentId,
      sessionId: 'session',
    })
    expect(restarted.resolveScope(copyScope)).toMatchObject({
      workspaceId: document.workspaceId,
      sessionId: 'session',
    })
    expect(() =>
      restarted.getConversation({ ...copyScope, conversationId: sibling.conversationId }),
    ).toThrow('CONVERSATION_NOT_FOUND')
    expect(restarted.listConversations(scope).items).toHaveLength(2)
  })

  it('keeps three independent conversations and selection through restart', () => {
    const { directory, index, document, scope } = setup()
    index.createConversation({ ...scope, title: 'References', creationKey: 'chat-2' })
    index.createConversation({ ...scope, title: 'Review', creationKey: 'chat-3' })
    index.selectConversation(scope)
    const restarted = new ConversationIndex(directory)
    const list = restarted.listConversations({
      accountScope: 'local',
      documentId: document.documentId,
    })
    expect(list.items).toHaveLength(3)
    expect(list.selectedConversationId).toBe(scope.conversationId)
    expect(restarted.resolveScope(scope)).toEqual({
      documentKind: 'docs',
      workspaceId: document.workspaceId,
    })
  })
  it('retains identity through first save and rename but gives a copy a new identity', () => {
    const { directory, index, document, scope } = setup()
    const first = join(directory, 'first.docx'),
      renamed = join(directory, 'renamed.docx')
    index.bindLocation({ ...scope, location: first })
    index.bindLocation({ ...scope, location: renamed, previousLocation: first, title: 'Renamed' })
    const reopened = index.openDocument({
      accountScope: 'local',
      kind: 'docs',
      title: 'Renamed',
      location: renamed,
      creationKey: 'reopen',
    })
    expect(reopened.documentId).toBe(document.documentId)
    const copy = index.openDocument({
      accountScope: 'local',
      kind: 'docs',
      title: 'Renamed',
      location: join(directory, 'copy.docx'),
      copy: true,
      creationKey: 'copy',
    })
    expect(copy.documentId).not.toBe(document.documentId)
    expect(
      index.listConversations({ accountScope: 'local', documentId: copy.documentId }).items,
    ).toEqual([])
    expect(index.getConversation(scope).conversationId).toBe(scope.conversationId)
  })
  it('does not merge same names and equal bytes or separate account scopes', () => {
    const { directory, index, document, scope } = setup()
    const first = join(directory, 'one.docx'),
      second = join(directory, 'two.docx')
    writeFileSync(first, 'same')
    writeFileSync(second, 'same')
    const a = index.openDocument({
      accountScope: 'local',
      kind: 'docs',
      title: 'Same',
      location: first,
      creationKey: 'a',
    })
    const b = index.openDocument({
      accountScope: 'local',
      kind: 'docs',
      title: 'Same',
      location: second,
      creationKey: 'b',
    })
    expect(a.documentId).not.toBe(b.documentId)
    const other = index.openDocument({
      accountScope: 'other',
      kind: 'docs',
      title: 'Same',
      location: first,
      creationKey: 'a',
    })
    expect(other.documentId).not.toBe(a.documentId)
    expect(() => index.getConversation({ ...scope, accountScope: 'other' })).toThrow(
      'CONVERSATION_NOT_FOUND',
    )
    expect(() => index.getConversation({ ...scope, documentId: b.documentId })).toThrow(
      'CONVERSATION_NOT_FOUND',
    )
    expect(document.documentId).not.toBe(a.documentId)
  })
  it('does not silently attach private history after an external file replacement', () => {
    const { directory, index } = setup()
    const location = join(directory, 'external.docx')
    writeFileSync(location, 'original')
    const original = index.openDocument({
      accountScope: 'local',
      kind: 'docs',
      title: 'External',
      location,
      creationKey: 'open-original',
    })
    renameSync(location, join(directory, 'original.docx'))
    writeFileSync(location, 'replacement')
    const replacement = index.openDocument({
      accountScope: 'local',
      kind: 'docs',
      title: 'External',
      location,
      creationKey: 'open-replacement',
    })
    expect(replacement.documentId).not.toBe(original.documentId)
    expect(replacement.lifecycle).toBe('pending-history-link')
    expect(replacement.historyLinkCandidateDocumentId).toBe(original.documentId)
    expect(
      index.listConversations({ accountScope: 'local', documentId: replacement.documentId }).items,
    ).toEqual([])
  })
  it('deduplicates creation and rejects same key with a changed request', () => {
    const { index, document, conversation } = setup()
    expect(
      index.createConversation({
        accountScope: 'local',
        documentId: document.documentId,
        title: 'Formatting',
        creationKey: 'new-chat',
      }),
    ).toEqual(conversation)
    expect(() =>
      index.createConversation({
        accountScope: 'local',
        documentId: document.documentId,
        title: 'Different',
        creationKey: 'new-chat',
      }),
    ).toThrow('IDEMPOTENCY_CONFLICT')
    expect(() =>
      index.openDocument({
        accountScope: 'local',
        kind: 'pdf',
        title: 'Untitled',
        creationKey: 'new-doc',
      }),
    ).toThrow('IDEMPOTENCY_CONFLICT')
  })
  it('pages by stable scope and expires a cursor after metadata changes', () => {
    const { index, scope } = setup()
    index.createConversation({ ...scope, title: 'Other', creationKey: 'other' })
    const page = index.listConversations({ ...scope, limit: 1 })
    expect(page.nextCursor).toBeTruthy()
    expect(
      index.listConversations({ ...scope, limit: 1, cursor: page.nextCursor }).items,
    ).toHaveLength(1)
    expect(() =>
      index.listConversations({ ...scope, limit: 1, cursor: page.nextCursor, titleQuery: 'Other' }),
    ).toThrow('CURSOR_SCOPE_MISMATCH')
    index.renameConversation(scope, 'New')
    expect(() => index.listConversations({ ...scope, limit: 1, cursor: page.nextCursor })).toThrow(
      'CURSOR_EXPIRED',
    )
  })
  it('archives without implying cancellation and branches without copying runtime permissions', () => {
    const { index, scope } = setup()
    index.ensureSegment(scope, { provisioningKey: 'segment', storageHomeId: 'product-home' })
    index.archiveConversation(scope, true)
    expect(index.listConversations(scope).items).toEqual([])
    expect(index.listConversations({ ...scope, includeArchived: true }).items[0].status).toBe(
      'archived',
    )
    index.archiveConversation(scope, false)
    const branch = index.createConversation({
      ...scope,
      title: 'Branch',
      creationKey: 'branch',
      parentConversationId: scope.conversationId,
      branchThroughMessageId: 'completed-message',
    })
    expect(branch.parentConversationId).toBe(scope.conversationId)
    expect(branch.currentSegmentId).toBeUndefined()
    expect(index.resolveScope(branch).sessionId).toBeUndefined()
  })
  it('provisions one root segment, pins ownership and refuses uncertain segment resume', () => {
    const { directory, index, scope } = setup()
    const segment = index.ensureSegment(scope, { provisioningKey: 's1', storageHomeId: 'home' })
    expect(index.ensureSegment(scope, { provisioningKey: 's1', storageHomeId: 'home' })).toEqual(
      segment,
    )
    expect(() =>
      index.ensureSegment(scope, { provisioningKey: 's2', storageHomeId: 'home' }),
    ).toThrow('ROOT_SEGMENT_ALREADY_EXISTS')
    expect(() => index.resolveScope(scope)).toThrow('SESSION_NEEDS_RECONCILIATION')
    index.bindSegment(scope, {
      segmentId: segment.segmentId,
      sessionId: 'dsh-1',
      runtimeInstanceId: 'runtime-1',
    })
    expect(new ConversationIndex(directory).resolveScope(scope).sessionId).toBe('dsh-1')
    expect(() =>
      index.bindSegment(scope, {
        segmentId: segment.segmentId,
        sessionId: 'dsh-2',
        runtimeInstanceId: 'runtime-1',
      }),
    ).toThrow('SESSION_BINDING_CONFLICT')
    index.markSegment(scope, segment.segmentId, 'needs-reconciliation')
    expect(() => index.resolveScope(scope)).toThrow('SESSION_NEEDS_RECONCILIATION')
  })
  it('does not bind one upstream session to two conversations', () => {
    const { index, scope } = setup()
    const a = index.ensureSegment(scope, { provisioningKey: 's1', storageHomeId: 'home' })
    index.bindSegment(scope, {
      segmentId: a.segmentId,
      sessionId: 'session',
      runtimeInstanceId: 'runtime',
    })
    const other = index.createConversation({ ...scope, title: 'Other', creationKey: 'other' })
    const b = index.ensureSegment(other, { provisioningKey: 's2', storageHomeId: 'home' })
    expect(() =>
      index.bindSegment(other, {
        segmentId: b.segmentId,
        sessionId: 'session',
        runtimeInstanceId: 'runtime',
      }),
    ).toThrow('SESSION_ALREADY_BOUND')
  })
  it('stores only scoped references, exposes revoked state and never grants write', () => {
    const { index, scope } = setup()
    const reference = index.attachReference(scope, {
      source: {
        kind: 'document-snapshot',
        resourceId: 'resource',
        contentHash: 'a'.repeat(64),
        version: 'r1',
      },
      purpose: 'comparison',
      scopeDescription: 'selected paragraphs',
      providerDisclosure: 'requires-approval',
    })
    expect(reference.canWrite).toBe(false)
    expect(index.listReferences(scope)).toEqual([reference])
    expect(index.revokeReference(scope, reference.referenceId).status).toBe('revoked')
    const other = index.createConversation({ ...scope, title: 'Other', creationKey: 'other' })
    expect(index.listReferences(other)).toEqual([])
    expect(() => index.revokeReference(other, reference.referenceId)).toThrow('REFERENCE_NOT_FOUND')
  })
  it('links a legacy resource exactly once without copying or altering its bytes', () => {
    const { directory, index, scope } = setup()
    const file = join(directory, 'legacy.jsonl'),
      content = '{"role":"user","text":"original"}\n'
    writeFileSync(file, content)
    const link = index.linkLegacyHistory(scope, {
      resourceId: 'legacy-resource',
      sourceHash: 'b'.repeat(64),
    })
    expect(
      index.linkLegacyHistory(scope, { resourceId: 'legacy-resource', sourceHash: 'b'.repeat(64) }),
    ).toEqual(link)
    expect(index.listLegacyHistory(scope)).toEqual([link])
    expect(readFileSync(file, 'utf8')).toBe(content)
    expect(() =>
      index.linkLegacyHistory(scope, { resourceId: 'legacy-resource', sourceHash: 'c'.repeat(64) }),
    ).toThrow('LEGACY_LINK_CONFLICT')
  })
  it('keeps deletion pending until fence and supported runtime purge have acknowledged', () => {
    const { index, scope } = setup()
    expect(() => index.acknowledgePurged(scope)).toThrow('DELETE_FENCE_REQUIRED')
    expect(index.requestDelete(scope).deletionState).toBe('pending-fence')
    expect(() => index.resolveScope(scope)).toThrow('CONVERSATION_NOT_ACTIVE')
    expect(index.acknowledgeDeletionFence(scope).deletionState).toBe('pending-purge')
    expect(index.getConversation(scope).status).toBe('deleting')
    expect(index.acknowledgePurged(scope).status).toBe('deleted')
    expect(() => index.getConversation(scope)).toThrow('CONVERSATION_NOT_FOUND')
  })
  it('serializes multiple store instances and rejects a live lock', () => {
    const { directory, index, scope } = setup()
    const second = new ConversationIndex(directory)
    second.renameConversation(scope, 'Updated')
    expect(index.getConversation(scope).title).toBe('Updated')
    writeFileSync(join(directory, 'conversation-index.lock'), JSON.stringify({ pid: process.pid }))
    expect(() => index.renameConversation(scope, 'Lost')).toThrow('CONVERSATION_INDEX_LOCKED')
    expect(() => index.recoverAbandonedLock()).toThrow('CONVERSATION_INDEX_LOCKED')
    expect(index.getConversation(scope).title).toBe('Updated')
  })
  it('creates cross-format target identity and conversation once without copying source history', () => {
    const { directory, index, scope } = setup()
    const input = {
      workflowId: 'flow',
      targetCreationKey: 'ppt',
      targetKind: 'slides' as const,
      title: 'Presentation',
      sourceResourceIds: ['source-snapshot'],
      userIntentEvidenceRef: 'explicit-create-ppt',
    }
    const result = index.ensureWorkflowTarget(scope, input)
    expect(new ConversationIndex(directory).ensureWorkflowTarget(scope, input)).toEqual(result)
    expect(result.target.documentId).not.toBe(scope.documentId)
    expect(result.target.conversationId).not.toBe(scope.conversationId)
    expect(index.getDocument('local', result.target.documentId).kind).toBe('slides')
    expect(index.getConversation(result.target).currentSegmentId).toBeUndefined()
    expect(index.listReferences(result.target)).toEqual([])
    expect(() => index.ensureWorkflowTarget(scope, { ...input, title: 'Different' })).toThrow(
      'IDEMPOTENCY_CONFLICT',
    )
    index.updateWorkflowTarget('local', 'flow', 'ppt', 'partial', ['receipt-1'])
    expect(index.listWorkflowTargets('local', 'flow')[0].receiptIds).toEqual(['receipt-1'])
    expect(index.listWorkflowTargets('other', 'flow')).toEqual([])
  })

  it('applies auto conversation title once on active unedited conversations and preserves manual renames', () => {
    const { index, scope } = setup()

    const applied = index.applyAutoConversationTitle(scope, '学术论文排版建议')
    expect(applied?.title).toBe('学术论文排版建议')
    expect(applied?.autoTitled).toBe(true)

    expect(index.applyAutoConversationTitle(scope, '重复覆盖标题')).toBeUndefined()
    expect(index.getConversation(scope).title).toBe('学术论文排版建议')

    const manualScope = index.createConversation({
      ...scope,
      title: '新对话',
      creationKey: 'manual-chat',
    })
    const renamed = index.renameConversation(manualScope, '我的自定义标题')
    expect(renamed.titleEditedByUser).toBe(true)
    expect(index.applyAutoConversationTitle(manualScope, '自动生成标题')).toBeUndefined()
    expect(index.getConversation(manualScope).title).toBe('我的自定义标题')

    const archivedScope = index.createConversation({
      ...scope,
      title: '待归档会话',
      creationKey: 'archived-chat',
    })
    index.archiveConversation(archivedScope, true)
    expect(index.applyAutoConversationTitle(archivedScope, '归档自动标题')).toBeUndefined()
  })
})
