import { afterEach, describe, expect, it, vi } from 'vitest'
import { EventEmitter } from 'node:events'
import { mkdtempSync, mkdirSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { basename, dirname, join } from 'node:path'
import type { WebContents } from 'electron'
import { ConversationIndex } from '@neuprose/project-store'
import {
  ControlLedger,
  RuntimeRouter,
  RuntimeError,
  type RuntimeAdapter,
  type RuntimeEvent,
  type ResolvedScope,
} from '../../../packages/agent-runtime/src/index'
import type {
  AgentMessageProjection,
  AgentToolArgumentProjection,
  AgentUsageProjection,
} from '../../../packages/agent-runtime/src/ui-contracts'
import { prepareAgentSelectionQuote } from '../../../packages/agent-runtime/src/ui-contracts'
import {
  AgentRuntimeService,
  type AgentRuntimeFacade,
  type AgentRuntimeServiceHost,
  type ShellRuntimeEvent,
  type ShellRuntimeSnapshot,
} from '../src/main/agent-runtime-service'
import { readAppSettings, readCommandModeSetting, writeCommandModeSetting } from '../src/main/app-settings'
import type { SkillCatalog } from '../src/main/skill-catalog'
import { createHomeAgentWorkspace, HOME_KNOWLEDGE_WORKSPACE_KEY } from '../src/main/home-agent-workspace'

class EditorWindow extends EventEmitter {
  constructor(readonly id: number) {
    super()
  }
  isDestroyed() {
    return false
  }
}
const disposals: (() => Promise<void>)[] = []
afterEach(async () => {
  for (const dispose of disposals.splice(0)) await dispose()
})

function fixture(
  options: {
    failProvider?: boolean
    commandModeSettings?: boolean
    untitledSlides?: boolean
    firstEditorDescriptor?: () => ReturnType<AgentRuntimeServiceHost['describe']>
    homeWorkspace?: boolean
    runtimeOverrides?: Partial<AgentRuntimeFacade>
    pickWorkspaceDirectory?: AgentRuntimeServiceHost['pickWorkspaceDirectory']
    pickResources?: AgentRuntimeServiceHost['pickResources']
    readSelectionQuote?: AgentRuntimeServiceHost['readSelectionQuote']
    generateConversationTitle?: AgentRuntimeServiceHost['generateConversationTitle']
  } = {},
) {
  const tempRoot = realpathSync(tmpdir())
  const directory = mkdtempSync(join(tempRoot, 'neuprose-service-'))
  const settingsPath = join(directory, 'app-settings.json')
  const setCommandMode = vi.fn<NonNullable<AgentRuntimeServiceHost['setCommandMode']>>(async (mode) => {
    await Promise.resolve()
    writeCommandModeSetting(settingsPath, mode)
  })
  const index = new ConversationIndex(join(directory, 'metadata'))
  const ledger = new ControlLedger(join(directory, 'ledger.json'))
  const paths = [join(directory, 'a', 'same.md'), join(directory, 'b', 'same.md')]
  for (const path of paths) {
    mkdirSync(join(path, '..'), { recursive: true })
    writeFileSync(path, 'Identical source text')
  }
  const windows = [new EditorWindow(1), new EditorWindow(2)] as unknown as WebContents[]
  const events: { wcId: number; event: ShellRuntimeEvent }[] = []
  const messages = new Map<string, AgentMessageProjection[]>()
  const emissions = new Map<string, (kind: RuntimeEvent['kind'], payload: unknown) => void>()
  const bind = vi.fn<AgentRuntimeServiceHost['bind']>()
  const steers: string[] = []
  const startedKinds: ResolvedScope['documentKind'][] = []
  let starts = 0,
    fence: 'revoked' | 'unknown' = 'revoked',
    describeCalls = 0
  const adapter: RuntimeAdapter = {
    async start(run, target, prompt, emit) {
      starts++
      startedKinds.push(target.documentKind)
      if (options.failProvider) throw new Error('MODEL_UNAVAILABLE: no configured test provider')
      messages.set(run.scope.conversationId, [
        {
          messageId: `user:${run.runId}`,
          role: 'user',
          text: prompt,
          completed: true,
          runId: run.runId,
        },
      ])
      emissions.set(run.runId, emit)
      emit('status', { status: 'running' })
      return {
        sessionId: `session:${run.scope.conversationId}`,
        upstreamMessageId: `user:${run.runId}`,
      }
    },
    async history(target) {
      return { messages: messages.get(target.conversationId) ?? [] }
    },
    async steer(run, text) {
      steers.push(text)
      const messageId = `steer:${run.runId}:${steers.length}`
      messages.get(run.scope.conversationId)?.push({ messageId, role: 'user', text, completed: true })
      return { messageId }
    },
    async cancel() {},
    async close() {},
  }
  const router = new RuntimeRouter({
    ledger,
    adapter,
    resolveScope: (scope) => service.resolveScope(scope),
    bindSession: (scope: ResolvedScope, sessionId) =>
      service.bindSession(scope, {
        segmentId: scope.segmentId,
        sessionId,
        runtimeInstanceId: 'test-runtime',
      }),
    fenceTargets: async () => ({ state: fence }),
  })
  const service = new AgentRuntimeService({
    index,
    ...(options.commandModeSettings
      ? { commandMode: () => readCommandModeSetting(settingsPath), setCommandMode }
      : {}),
    skills: { list: () => [] } as unknown as SkillCatalog,
    describe(wc) {
      describeCalls++
      if (options.firstEditorDescriptor && wc === windows[0]) return options.firstEditorDescriptor()
      if (options.homeWorkspace && wc === windows[0])
        return { kind: 'workspace', title: 'Knowledge workspace', stableCreationKey: HOME_KNOWLEDGE_WORKSPACE_KEY }
      return windows.includes(wc)
        ? options.untitledSlides
          ? { kind: 'slides', title: '未命名演示文稿', stableCreationKey: `slides-${wc.id}` }
          : { kind: 'markdown', title: 'same.md', filePath: paths[wc.id - 1] }
        : undefined
    },
    bind,
    readWorkspace: async () => ({ revision: 'live-1', value: { text: 'unsaved content' } }),
    ...(options.readSelectionQuote ? { readSelectionQuote: options.readSelectionQuote } : {}),
    runtime: () => Object.assign(router, options.runtimeOverrides),
    runtimeAvailability: () => ({ state: 'ready' }),
    ...(options.pickWorkspaceDirectory ? { pickWorkspaceDirectory: options.pickWorkspaceDirectory } : {}),
    ...(options.pickResources ? { pickResources: options.pickResources } : {}),
    ...(options.generateConversationTitle
      ? { generateConversationTitle: options.generateConversationTitle }
      : {}),
    admittedInput: (scope, runId) => ledger.getInput(scope, runId),
    publish(wc, event) {
      events.push({ wcId: wc.id, event })
    },
  })
  disposals.push(async () => {
    fence = 'revoked'
    try {
      await service.close()
    } finally {
      const target = realpathSync(directory)
      if (dirname(target) !== tempRoot || !basename(target).startsWith('neuprose-service-'))
        throw new Error('Unexpected test directory: ' + target)
      rmSync(target, { recursive: true, force: true })
    }
  })
  return {
    service,
    index,
    ledger,
    router,
    windows,
    events,
    settingsPath,
    setCommandMode,
    messages,
    emissions,
    steers,
    startedKinds,
    paths,
    bind,
    get starts() {
      return starts
    },
    get describeCalls() {
      return describeCalls
    },
    set fence(state: 'revoked' | 'unknown') {
      fence = state
    },
  }
}
async function boot(f: ReturnType<typeof fixture>, index = 0): Promise<ShellRuntimeSnapshot> {
  const reply = await f.service.invoke(f.windows[index]!, { type: 'bootstrap' })
  expect(reply.ok).toBe(true)
  if (!reply.ok || !reply.snapshot) throw new Error('Missing actual snapshot')
  return reply.snapshot
}

describe('host document Agent service', () => {
  it('keeps the two project conversations when an existing workbook finishes loading and the project is reopened', async () => {
    let root = '', workbookPath: string | undefined
    const f = fixture({
      pickWorkspaceDirectory: async () => root,
      firstEditorDescriptor: () => ({ kind: 'sheets', title: 'Existing.xlsx', filePath: workbookPath }),
    })
    root = dirname(f.paths[0]!)
    const first = await f.service.invoke(f.windows[1]!, { type: 'workspace.create' })
    if (!first.ok || !first.snapshot?.projectWorkspaceId) throw new Error('No project')
    const second = await f.service.invoke(f.windows[1]!, { type: 'conversations.create', title: 'Follow-up', creationKey: 'follow-up' })
    if (!second.ok || !second.snapshot?.selectedConversationId) throw new Error('No follow-up conversation')
    const loading = await boot(f)
    expect(loading.conversationView).toBe('document')
    const loadingScope = (await f.service.binding(f.windows[0]!)).scope!
    f.index.ensureSegment(loadingScope, { provisioningKey: 'dsh-root-v1', storageHomeId: 'neuprose-runtime-v1' })
    workbookPath = join(root, 'Existing.xlsx')
    writeFileSync(workbookPath, 'initial workbook bytes')
    await f.service.notifySaved(f.windows[0]!, workbookPath)
    expect(await boot(f)).toMatchObject({ conversationView: 'workspace', projectWorkspaceId: first.snapshot.projectWorkspaceId,
      selectedConversationId: second.snapshot.selectedConversationId })
    const reopened = await f.service.invoke(f.windows[1]!, { type: 'workspace.create' })
    if (!reopened.ok || !reopened.snapshot) throw new Error('Reopening the project failed')
    expect(reopened.snapshot.conversations.map(thread => thread.conversationId).sort())
      .toEqual([first.snapshot.selectedConversationId, second.snapshot.selectedConversationId].sort())
    expect(reopened.snapshot.selectedConversationId).toBe(second.snapshot.selectedConversationId)
    expect(f.index.getConversation(loadingScope).status).toBe('active')
  })

  it('retains the original automatic conversation when it has a real run from before the project was opened', async () => {
    let root = ''
    const f = fixture({ pickWorkspaceDirectory: async () => root })
    root = dirname(f.paths[0]!)
    const document = await boot(f)
    const conversationId = document.selectedConversationId!
    const run = await f.service.invoke(f.windows[0]!, {
      type: 'run.start', conversationId, requestId: 'before-project', prompt: 'Read the document before opening its project.',
    })
    if (!run.ok || !run.runId) throw new Error('Expected the old document run')
    await vi.waitFor(() => expect(f.emissions.has(run.runId!)).toBe(true))
    f.emissions.get(run.runId)!('status', { status: 'completed' })
    const project = await f.service.invoke(f.windows[1]!, { type: 'workspace.create' })
    expect(project).toMatchObject({ ok: true, snapshot: { conversationView: 'workspace', selectedConversationId: conversationId,
      conversations: [expect.objectContaining({ conversationId, documentId: document.document.documentId })],
      messages: [expect.objectContaining({ text: 'Read the document before opening its project.' })] } })
  })

  it.each(['native save notification', 'next editor bootstrap'])('joins the original project on first save through %s', async admission => {
    let root = '', path: string | undefined
    const f = fixture({
      pickWorkspaceDirectory: async () => root,
      firstEditorDescriptor: () => ({ kind: 'docs', title: path ? 'native.docx' : 'Untitled', filePath: path,
        ...(path ? {} : { stableCreationKey: 'native-untitled' }) }),
    })
    root = dirname(f.paths[0]!)
    const project = await f.service.invoke(f.windows[1]!, { type: 'workspace.create' })
    if (!project.ok || !project.snapshot?.projectWorkspaceId) throw new Error('No project')
    const empty = await boot(f)
    expect(empty.conversationView).toBe('document')
    expect(empty.selectedConversationId).not.toBe(project.snapshot.selectedConversationId)
    path = join(root, 'native.docx')
    writeFileSync(path, 'native save')
    if (admission === 'native save notification') await f.service.notifySaved(f.windows[0]!, path)
    const saved = await boot(f)
    expect(saved).toMatchObject({ conversationView: 'workspace', projectWorkspaceId: project.snapshot.projectWorkspaceId,
      selectedConversationId: project.snapshot.selectedConversationId, document: { documentId: empty.document.documentId } })
    await expect(f.service.invoke(f.windows[0]!, {
      type: 'run.start', conversationId: saved.selectedConversationId!, prompt: 'Inspect this saved document', requestId: 'saved-target',
    })).resolves.toMatchObject({ ok: true })
    expect(f.ledger.listRuns()).toContainEqual(expect.objectContaining({ requestId: 'saved-target',
      scope: expect.objectContaining({ projectWorkspaceId: project.snapshot.projectWorkspaceId, editTargetPath: path }) }))
  })

  it.each(['outside the project', 'another workspace is selected', 'explicit document conversation', 'existing document task'])(
    'keeps an untitled document in its own conversation when %s', async reason => {
      let directory = '', path: string | undefined
      const f = fixture({
        pickWorkspaceDirectory: async () => directory,
        firstEditorDescriptor: () => ({ kind: 'docs', title: path ? 'native.docx' : 'Untitled', filePath: path }),
      })
      directory = dirname(f.paths[0]!)
      const project = await f.service.invoke(f.windows[1]!, { type: 'workspace.create' })
      if (!project.ok || !project.snapshot?.projectWorkspaceId) throw new Error('No project')
      const empty = await boot(f)
      let chosen = empty.selectedConversationId
      if (reason === 'another workspace is selected') {
        directory = dirname(f.paths[1]!)
        await expect(f.service.invoke(f.windows[1]!, { type: 'workspace.create' })).resolves.toMatchObject({ ok: true })
      } else if (reason === 'explicit document conversation') {
        const reply = await f.service.invoke(f.windows[0]!, { type: 'conversations.create', title: 'Keep this conversation', creationKey: 'keep' })
        if (!reply.ok || !reply.snapshot?.selectedConversationId) throw new Error('No document conversation')
        chosen = reply.snapshot.selectedConversationId
      } else if (reason === 'existing document task') {
        await expect(f.service.invoke(f.windows[0]!, {
          type: 'run.start', conversationId: chosen!, prompt: 'Keep this document task', requestId: 'keep-task',
        })).resolves.toMatchObject({ ok: true })
      }
      path = join(dirname(f.paths[reason === 'outside the project' ? 1 : 0]!), 'native.docx')
      writeFileSync(path, 'native save')
      await f.service.notifySaved(f.windows[0]!, path, { preserveConversation: true })
      const saved = await boot(f)
      expect(saved).toMatchObject({ conversationView: 'document', selectedConversationId: chosen,
        document: { documentId: empty.document.documentId } })
      expect(saved.projectWorkspaceId).toBeUndefined()
    },
  )

  it('associates a LaTeX directory with the open workspace without treating the directory as a saved file', async () => {
    let root = ''
    const f = fixture({ pickWorkspaceDirectory: async () => root,
      firstEditorDescriptor: () => ({ kind: 'latex', title: 'Manuscript', projectDirectory: root, stableCreationKey: 'latex-directory' }) })
    root = dirname(f.paths[0]!)
    const project = await f.service.invoke(f.windows[1]!, { type: 'workspace.create' })
    if (!project.ok || !project.snapshot?.projectWorkspaceId) throw new Error('No project')
    expect(await boot(f)).toMatchObject({ conversationView: 'workspace', document: { kind: 'latex' },
      projectWorkspaceId: project.snapshot.projectWorkspaceId, selectedConversationId: project.snapshot.selectedConversationId })
    await expect(f.service.invoke(f.windows[0]!, {
      type: 'run.start', conversationId: project.snapshot.selectedConversationId!, prompt: 'Inspect this project', requestId: 'latex-project-target',
    })).resolves.toMatchObject({ ok: true })
    expect(f.ledger.listRuns()).toContainEqual(expect.objectContaining({ requestId: 'latex-project-target',
      scope: expect.objectContaining({ projectWorkspaceId: project.snapshot.projectWorkspaceId, editTargetPath: null }) }))
  })

  it('keeps LaTeX directory identities separate and renews the epoch on same-directory reopen', async () => {
    let directory = 'a'
    const f = fixture({ firstEditorDescriptor: () => ({ kind: 'latex', title: 'Project', stableCreationKey: `latex-directory:${directory}` }) })
    const wc = f.windows[0]!
    const first = await boot(f)
    const initialEpoch = f.bind.mock.lastCall![2]
    await f.service.notifyWorkspaceChanged(wc)
    const reopened = await boot(f)
    expect(f.bind.mock.lastCall![2]).toBeGreaterThan(initialEpoch)
    expect(reopened.document.documentId).toBe(first.document.documentId)
    expect(reopened.selectedConversationId).toBe(first.selectedConversationId)
    expect(reopened.projectionRevision).toBeGreaterThan(first.projectionRevision!)

    directory = 'b'
    await f.service.notifyWorkspaceChanged(wc)
    const second = await boot(f)
    expect(second.document.documentId).not.toBe(first.document.documentId)
    expect(second.selectedConversationId).not.toBe(first.selectedConversationId)
    expect(f.events).toContainEqual({ wcId: wc.id, event: expect.objectContaining({
      type: 'snapshot', documentId: second.document.documentId, replacesDocumentId: first.document.documentId,
    }) })
  })

  it('blocks LaTeX tool routing and binding until the old run fence is confirmed', async () => {
    let directory = 'a'
    const f = fixture({ firstEditorDescriptor: () => ({ kind: 'latex', title: 'Project', stableCreationKey: `latex-directory:${directory}` }) })
    const wc = f.windows[0]!
    const first = await boot(f)
    const scope = (await f.service.binding(wc)).scope!
    await f.router.start({ scope, requestId: 'old-latex-run', prompt: 'Edit current source', entryChannel: 'sidebar' })
    expect(f.service.webContentsFor(scope)).toBe(wc)

    f.fence = 'unknown'
    directory = 'b'
    const epoch = f.bind.mock.lastCall![2]
    const switching = f.service.notifyWorkspaceChanged(wc)
    expect(() => f.service.webContentsFor(scope)).toThrow('DOCUMENT_CLOSED')
    await expect(switching).rejects.toThrow('FENCE_PENDING')
    expect(f.bind.mock.lastCall![2]).toBe(epoch)
    expect(f.events.filter(({ event }) => event.type === 'snapshot' && event.documentId !== first.document.documentId)).toEqual([])
  })
  it('returns the saved mode to the sender and only pushes a snapshot to the other window', async () => {
    const f = fixture({ commandModeSettings: true })
    writeFileSync(f.settingsPath, JSON.stringify({ language: 'ja', commandMode: 'invalid' }))
    const first = await boot(f)
    const second = await boot(f, 1)
    expect(first.commandMode).toBe('auto')
    expect(second.commandMode).toBe('auto')
    expect(first.selectedConversationId).not.toBe(second.selectedConversationId)

    const sender = f.windows[0]!
    const other = f.windows[1]!
    const refresh = vi.spyOn(f.service, 'refreshAll')
    f.events.length = 0
    await expect(f.service.invoke(sender, { type: 'settings.commandMode', commandMode: 'ask' }))
      .resolves.toMatchObject({ ok: true, snapshot: {
        commandMode: 'ask', document: first.document, selectedConversationId: first.selectedConversationId,
      } })
    expect(refresh).toHaveBeenCalledExactlyOnceWith(sender.id)
    expect(f.setCommandMode).toHaveBeenCalledExactlyOnceWith('ask')
    expect(readAppSettings(f.settingsPath)).toEqual({ language: 'ja', commandMode: 'ask' })
    await vi.waitFor(() => {
      expect(f.events).toContainEqual({ wcId: other.id, event: expect.objectContaining({
        type: 'snapshot',
        snapshot: expect.objectContaining({
          document: second.document,
          selectedConversationId: second.selectedConversationId,
          commandMode: 'ask',
        }),
      }) })
    })
    expect(f.events.filter(({ wcId, event }) => wcId === sender.id && event.type === 'snapshot'))
      .toEqual([])

    expect(writeCommandModeSetting(f.settingsPath, 'full')).toBe(true)
    f.service.refreshAll()
    await vi.waitFor(() => {
      for (const wc of f.windows) {
        expect(f.events).toContainEqual({ wcId: wc.id, event: expect.objectContaining({
          type: 'snapshot', snapshot: expect.objectContaining({ commandMode: 'full' }),
        }) })
      }
    })
  })

  it('does not refresh or report success for invalid modes or synchronous write failures', async () => {
    const f = fixture({ commandModeSettings: true })
    const refresh = vi.spyOn(f.service, 'refreshAll')
    expect(writeCommandModeSetting(f.settingsPath, ['full'])).toBe(false)
    await expect(f.service.invoke(f.windows[0]!, { type: 'settings.commandMode', commandMode: ['full'] }))
      .resolves.toMatchObject({ ok: false, error: { code: 'INVALID_ARGUMENT' } })
    expect(f.setCommandMode).not.toHaveBeenCalled()

    f.setCommandMode.mockImplementationOnce(() => { throw new Error('unwritable settings') })
    await expect(f.service.invoke(f.windows[0]!, { type: 'settings.commandMode', commandMode: 'full' }))
      .resolves.toMatchObject({ ok: false, error: {
        code: 'WRITE_COMMAND_MODE_FAILED', message: expect.stringContaining('无法保存命令模式'),
      } })
    expect(refresh).not.toHaveBeenCalled()
    expect((await boot(f)).commandMode).toBe('auto')
    await expect(f.service.invoke(f.windows[0]!, { type: 'settings.commandMode', commandMode: 'ask' }))
      .resolves.toMatchObject({ ok: true, snapshot: { commandMode: 'ask' } })
  })

  it.each(['success', 'rejection'] as const)(
    'serializes concurrent mode writes after a delayed %s',
    async (outcome) => {
      const f = fixture({ commandModeSettings: true })
      await boot(f)
      await boot(f, 1)
      const refresh = vi.spyOn(f.service, 'refreshAll')
      let releaseFirst!: () => void
      const firstPending = new Promise<void>((resolve) => { releaseFirst = resolve })
      f.setCommandMode.mockImplementationOnce(async (mode) => {
        await firstPending
        if (outcome === 'rejection') throw new Error('asynchronous write failed')
        writeCommandModeSetting(f.settingsPath, mode)
      })
      let persistedBeforeSecond: ReturnType<typeof readCommandModeSetting> | undefined
      f.setCommandMode.mockImplementationOnce((mode) => {
        persistedBeforeSecond = readCommandModeSetting(f.settingsPath)
        writeCommandModeSetting(f.settingsPath, mode)
      })

      const first = f.service.invoke(f.windows[0]!, { type: 'settings.commandMode', commandMode: 'ask' })
      const second = f.service.invoke(f.windows[1]!, { type: 'settings.commandMode', commandMode: 'full' })
      try {
        await new Promise<void>((resolve) => setImmediate(resolve))
        expect(f.setCommandMode.mock.calls).toEqual([['ask']])
        expect(refresh).not.toHaveBeenCalled()
        expect(readCommandModeSetting(f.settingsPath)).toBe('auto')
      } finally {
        releaseFirst()
      }

      const [firstReply, secondReply] = await Promise.all([first, second])
      if (outcome === 'rejection') {
        expect(firstReply).toMatchObject({ ok: false, error: { code: 'WRITE_COMMAND_MODE_FAILED' } })
        expect(refresh.mock.calls).toEqual([[f.windows[1]!.id]])
      } else {
        expect(firstReply).toMatchObject({ ok: true })
        expect(refresh.mock.calls).toEqual([[f.windows[0]!.id], [f.windows[1]!.id]])
      }
      expect(secondReply).toMatchObject({ ok: true, snapshot: { commandMode: 'full' } })
      expect(f.setCommandMode.mock.calls).toEqual([['ask'], ['full']])
      expect(persistedBeforeSecond).toBe(outcome === 'success' ? 'ask' : 'auto')
      expect(readAppSettings(f.settingsPath)).toEqual({ commandMode: 'full' })
    },
  )

  it('routes knowledge Q&A as a workspace while restoring its old index, session and request identity', async () => {
    const f = fixture({ homeWorkspace: true })
    const oldDocument = f.index.openDocument({
      accountScope: 'local', kind: 'markdown', title: 'Knowledge workspace',
      creationKey: HOME_KNOWLEDGE_WORKSPACE_KEY,
    })
    const oldChat = f.index.createConversation({
      accountScope: 'local', documentId: oldDocument.documentId, title: 'Old chat', creationKey: 'old-chat',
    })
    const scope = { accountScope: 'local', documentId: oldDocument.documentId,
      workspaceId: oldDocument.workspaceId, conversationId: oldChat.conversationId }
    const segment = f.index.ensureSegment(scope, { provisioningKey: 'dsh-root-v1', storageHomeId: 'neuprose-runtime-v1' })
    f.service.bindSession(scope, { segmentId: segment.segmentId, sessionId: 'old-session', runtimeInstanceId: 'old-runtime' })
    const input = { scope, prompt: 'Find references', requestId: 'legacy-request', entryChannel: 'sidebar' as const }
    const legacyRun = f.ledger.admit(input, 'markdown').run
    f.ledger.update(scope, legacyRun.runId, { status: 'completed', dispatch: 'terminal' })
    f.messages.set(scope.conversationId, [
      { messageId: 'old-reply', role: 'assistant', text: 'Existing history', completed: true },
    ])

    const snapshot = await boot(f)
    expect(snapshot.document).toMatchObject({ kind: 'workspace', documentId: scope.documentId, workspaceId: scope.workspaceId })
    expect(snapshot.selectedConversationId).toBe(scope.conversationId)
    expect(snapshot.messages).toContainEqual(expect.objectContaining({ messageId: 'old-reply' }))
    expect(f.service.resolveScope(scope, 'history')).toMatchObject({ documentKind: 'workspace', sessionId: 'old-session' })
    expect(() => f.service.resolveScope({ ...scope, workspaceId: 'another-workspace' })).toThrow('CAPABILITY_DENIED')
    await expect(f.router.start(input)).resolves.toMatchObject({ runId: legacyRun.runId })
    await expect(f.router.start({ ...input, prompt: 'Different content' })).rejects.toMatchObject({ code: 'IDEMPOTENCY_MISMATCH' })
    expect(f.startedKinds).toEqual([])
    await expect(f.router.start({ ...input, requestId: 'new-workspace-request' })).resolves.toBeDefined()
    expect(f.startedKinds).toEqual(['workspace'])
    expect((await boot(f, 1)).document.kind).toBe('markdown')
  })

  it('keeps the home knowledge tools read-only and denies revoked sources', async () => {
    const f = fixture({ homeWorkspace: true })
    const snapshot = await boot(f)
    const file = { path: f.paths[0]!, name: 'same.md', folder: 'a', folderPath: join(f.paths[0]!, '..'), ext: '.md', sizeBytes: 21 }
    let listed = [file]
    const read = vi.fn(async () => 'Identical source text')
    const handle = createHomeAgentWorkspace({ list: () => listed, read, search: () => [] })
    expect(snapshot.document.kind).toBe('workspace')
    const [, { documentId, workspaceId, kind }, hostEpoch] = f.bind.mock.calls[0]!
    expect({ documentId, workspaceId }).toMatchObject({
      documentId: snapshot.document.documentId, workspaceId: snapshot.document.workspaceId,
    })
    const request = { requestId: 'test', binding: { documentId, workspaceId, hostEpoch, kind }, params: {} }
    await expect(handle({ ...request, method: 'snapshot' })).resolves.toMatchObject({ value: {
      readOnly: true,
      tools: ['knowledge_list', 'knowledge_search', 'knowledge_read', 'office_source_read'].map(name =>
        expect.objectContaining({ name, effect: 'read' })),
    } })
    const result = await handle({ ...request, method: 'read', params: { tool: 'knowledge_list', input: {} } })
    const { resourceId } = (result.value as { items: { resourceId: string }[] }).items[0]!
    const readRequest = { ...request, method: 'read' as const, params: { tool: 'knowledge_read', input: { resourceId } } }
    await expect(handle(readRequest)).resolves.toMatchObject({ value: { text: 'Identical source text' } })
    await expect(handle({ ...request, method: 'apply' })).rejects.toThrow('CAPABILITY_UNSUPPORTED')
    listed = []
    await expect(handle(readRequest)).rejects.toThrow('CAPABILITY_DENIED')
    expect(read).toHaveBeenCalledTimes(1)
  })
  it('recovers run identity only for history messages named by durable events', async () => {
    const f = fixture()
    const initial = await boot(f)
    const started = await f.service.invoke(f.windows[0]!, {
      type: 'run.start', conversationId: initial.selectedConversationId!,
      requestId: 'phase-correlation', prompt: '制作幻灯片',
    })
    if (!started.ok || !started.runId) throw new Error('Missing admitted run')
    await vi.waitFor(() => expect(f.emissions.has(started.runId!)).toBe(true))
    const emit = f.emissions.get(started.runId)!
    const history = f.messages.get(initial.selectedConversationId!)!
    history.push(
      { messageId: 'phase-reply', role: 'assistant', text: '暂时失败', completed: true },
      { messageId: 'repair-call', role: 'assistant', text: '', completed: true,
        toolCalls: [{ toolCallId: 'repair', toolName: 'ppt_patch_scene', arguments: '{}' }] },
      { messageId: 'repair-result', role: 'tool', text: 'ok', completed: true, toolCallId: 'repair' },
      { messageId: 'unmatched', role: 'assistant', text: '未知来源', completed: true },
    )
    emit('message', { kind: 'stream-settled', outcome: 'assistant/message', streamMessageId: 's1', committedMessageId: 'phase-reply' })
    emit('message', { event: { type: 'assistant/message', data: { message: { id: 'repair-call' } } } })
    emit('message', { event: { type: 'tool/result', data: { message: { id: 'repair-result' } } } })
    const snapshot = await boot(f)
    for (const id of ['phase-reply', 'repair-call', 'repair-result'])
      expect(snapshot.messages.find((message) => message.messageId === id)?.runId).toBe(started.runId)
    expect(snapshot.messages.find((message) => message.messageId === 'unmatched')?.runId).toBeUndefined()
    expect(history.find((message) => message.messageId === 'phase-reply')?.runId).toBeUndefined()
  })

  it('projects trusted presentation checks, preserving failures until a new check or edit', async () => {
    const f = fixture({ untitledSlides: true })
    const initial = await boot(f)
    const started = await f.service.invoke(f.windows[0]!, {
      type: 'run.start', conversationId: initial.selectedConversationId!,
      requestId: 'visual-review-projection', prompt: '制作演示文稿',
    })
    if (!started.ok || !started.runId) throw new Error('Missing admitted run')
    const runId = started.runId
    await vi.waitFor(() => expect(f.emissions.has(runId)).toBe(true))
    const emit = f.emissions.get(runId)!
    const quality = async () => (await boot(f)).tasks.find((task) => task.taskId === runId)?.quality
    const check = (checks: unknown[], issuedBy = 'host-verifier') => emit('tool', {
      stage: 'completed', toolName: 'ppt_check', result: { issuedBy, checks },
    })

    check([{ id: 'visual-review', status: 'passed' }], 'model')
    expect(await quality()).toBeUndefined()
    check([
      { id: 'native-readback', status: 'passed' },
      { id: 'visual-review', status: 'failed' },
      { id: 'reference-coverage', status: 'not-run' },
      { id: 'font-availability', status: 'unavailable' },
      { id: 'not-needed', status: 'not-applicable' },
      null, { id: 42, status: 'failed' },
    ])
    await vi.waitFor(async () => expect(await quality()).toEqual({
      checked: ['native-readback'], failed: ['visual-review'],
      notRun: ['reference-coverage', 'font-availability'],
    }))
    check([{ id: 'visual-review', status: 'passed' }])
    await vi.waitFor(async () => expect(await quality()).toEqual({
      checked: ['visual-review'], failed: [], notRun: [],
    }))
    emit('tool', { stage: 'completed', toolName: 'ppt_compile_scene', result: {} })
    await vi.waitFor(async () => expect(await quality()).toBeUndefined())
  })

  it('projects a verified image2ppt publication as a saved artifact', async () => {
    const f = fixture({ untitledSlides: true })
    const initial = await boot(f)
    const started = await f.service.invoke(f.windows[0]!, {
      type: 'run.start', conversationId: initial.selectedConversationId!,
      requestId: 'image2ppt-publication-projection', prompt: 'Publish the presentation',
    })
    if (!started.ok || !started.runId) throw new Error('Missing admitted run')
    const runId = started.runId
    await vi.waitFor(() => expect(f.emissions.has(runId)).toBe(true))
    const emit = f.emissions.get(runId)!
    const projectedTask = async () => (await boot(f)).tasks.find((task) => task.taskId === runId)
    const receipt = {
      state: 'saved',
      reviewedRevision: 'rev-1',
      targetRevision: 'rev-2',
      reopenedSuccessfully: true,
      operationId: 'publish-op',
      commitId: 'publish-op',
    }
    const publish = (status: string, receiptId: string, evidence = receipt) => emit('tool', {
      stage: 'completed', toolName: 'image2ppt_control', result: { status, receiptId, receipt: evidence },
    })

    publish('not_published', 'failed-publication')
    await vi.waitFor(async () => expect((await projectedTask())?.receiptIds).toContain('failed-publication'))
    expect(await projectedTask()).not.toMatchObject({ artifactState: 'saved' })

    publish('published', 'unverified-publication', { ...receipt, reopenedSuccessfully: false })
    await vi.waitFor(async () => expect((await projectedTask())?.receiptIds).toContain('unverified-publication'))
    expect(await projectedTask()).not.toMatchObject({ artifactState: 'saved' })

    publish('published', 'verified-publication')
    await vi.waitFor(async () => expect(await projectedTask()).toMatchObject({
      artifactState: 'saved', savedRevision: 'rev-2', stillDirty: false,
    }))
    const ids = (await projectedTask())!.receiptIds
    expect(ids).toEqual(expect.arrayContaining(['publish-op', 'rev-2', 'verified-publication']))
    expect(ids).toHaveLength(new Set(ids).size)
  })

  it('keeps the slides document kind when selecting a previous conversation on an untitled presentation', async () => {
    const f = fixture({ untitledSlides: true })
    const initial = await boot(f)
    expect(initial.document.kind).toBe('slides')
    const oldConversationId = initial.selectedConversationId!

    const created = await f.service.invoke(f.windows[0]!, {
      type: 'conversations.create',
      creationKey: 'second-presentation-conversation',
      title: '精修',
    })
    expect(created.ok).toBe(true)
    expect(created.snapshot?.document.kind).toBe('slides')
    expect(created.snapshot?.selectedConversationId).not.toBe(oldConversationId)

    const selected = await f.service.invoke(f.windows[0]!, {
      type: 'conversations.select',
      conversationId: oldConversationId,
    })
    expect(selected.ok).toBe(true)
    expect(selected.snapshot?.document).toMatchObject({
      documentId: initial.document.documentId,
      kind: 'slides',
      title: '未命名演示文稿',
    })
    expect(selected.snapshot?.selectedConversationId).toBe(oldConversationId)
  })

  it('accepts only the matching authority projection and preserves idempotent retries', async () => {
    let reference = { label:'文档选区', excerpt:'公开文字 {{private}}' }
    let checks = 0
    const f = fixture({ readSelectionQuote: async (wc, token, expected) => {
      checks++
      expect(wc).toBe(f.windows[0])
      expect(token).toBe('native-token')
      expect(expected).toMatchObject({ kind:'markdown', hostEpoch:1 })
      return reference
    } })
    const a = await boot(f)
    const command = { type:'run.start', conversationId:a.selectedConversationId!, requestId:'quoted', prompt:'分析选区', focusToken:'native-token', scopeQuote:reference }
    const denied = await f.service.invoke(f.windows[0]!, { ...command, scopeQuote:{ ...reference, excerpt:'隐藏的原文' } })
    expect(denied.ok).toBe(false)
    expect(f.starts).toBe(0)
    const first = await f.service.invoke(f.windows[0]!, command)
    expect(first.ok).toBe(true)
    if (!first.ok || !first.runId) throw new Error('Missing admitted run')
    const scope = (await f.service.binding(f.windows[0]!)).scope!
    expect(f.ledger.getInput(scope, first.runId)).toMatchObject({ prompt:'分析选区', scopeQuote:command.scopeQuote })
    await vi.waitFor(async () => {
      const snapshot = await boot(f)
      expect(snapshot.messages.find(message => message.role === 'user')).toMatchObject({ text:'分析选区', scopeQuote:command.scopeQuote })
    })
    reference = { label:'文档选区', excerpt:'新投影' }
    const beforeRetry = checks
    const retry = await f.service.invoke(f.windows[0]!, command)
    expect(retry.ok && retry.runId).toBe(first.runId)
    expect(checks).toBe(beforeRetry)
    expect((await f.service.invoke(f.windows[0]!, { ...command, scopeQuote:reference })).ok).toBe(false)
    const badSteer = await f.service.invoke(f.windows[0]!, { type:'run.steer', conversationId:a.selectedConversationId!, runId:first.runId, message:'补充', focusToken:'native-token', scopeQuote:{...reference,excerpt:'隐藏的原文'} })
    expect(badSteer.ok).toBe(false)
    expect(f.steers).toEqual([])
    const goodSteer = await f.service.invoke(f.windows[0]!, { type:'run.steer', conversationId:a.selectedConversationId!, runId:first.runId, message:'补充', focusToken:'native-token', scopeQuote:reference })
    expect(goodSteer.ok).toBe(true)
    expect(f.steers).toHaveLength(1)
    expect(f.steers[0]).toContain(reference.excerpt)
    expect(f.steers[0]).not.toContain('隐藏的原文')
    if (!goodSteer.ok || !goodSteer.snapshot) throw new Error('Missing steering snapshot')
    expect(goodSteer.snapshot.messages.filter(message => message.role === 'user').map(message => ({ text:message.text, scopeQuote:message.scopeQuote }))).toEqual([
      { text:'分析选区', scopeQuote:command.scopeQuote },
      { text:'补充', scopeQuote:reference },
    ])
    const plainSteer = await f.service.invoke(f.windows[0]!, { type:'run.steer', conversationId:a.selectedConversationId!, runId:first.runId, message:'无需引用' })
    expect(plainSteer.ok).toBe(true)
    expect(f.steers.at(-1)).toBe('无需引用')
  })
  it('retains the prepared reference on an admitted request when dispatch fails', async () => {
    const raw = { label:'当前选区', excerpt:`已脱敏 {{private}}\0${'测'.repeat(16_005)}末尾` }
    const quote = prepareAgentSelectionQuote(raw)
    const f = fixture({ failProvider:true, readSelectionQuote:async () => raw })
    const snapshot = await boot(f)
    const result = await f.service.invoke(f.windows[0]!, {
      type:'run.start', conversationId:snapshot.selectedConversationId, requestId:'not-dispatched',
      prompt:'分析引用', focusToken:'native-token', scopeQuote:quote,
    })
    expect(result.ok).toBe(true)
    await vi.waitFor(async () => {
      const current = await boot(f)
      const message = current.messages.find(item => item.messageId.startsWith('admitted-input:'))
      expect(message).toMatchObject({ text:'分析引用', scopeQuote:quote })
      expect(message?.scopeQuote?.excerpt).not.toContain('末尾')
      expect(message?.scopeQuote?.excerpt).not.toContain('\0')
      expect(current.tasks[0]?.status).toBe('failed')
    })
  })
  it('explains a known pre-dispatch process identity failure without exposing error details', async () => {
    const f = fixture({ failProvider:true })
    const initial = await boot(f)
    const result = await f.service.invoke(f.windows[0]!, {
      type:'run.start', conversationId:initial.selectedConversationId, requestId:'identity-error', prompt:'分析',
    })
    if (!result.ok || !result.runId) throw new Error('Missing admitted run')
    const scope = (await f.service.binding(f.windows[0]!)).scope!
    await vi.waitFor(() => expect(f.router.getRun(scope, result.runId!).status).toBe('failed'))
    const detail = 'Runtime process ownership could not be authenticated: 123:identity-changed'
    f.ledger.update(scope, result.runId, { status:'failed', dispatch:'terminal', error:detail })
    expect((await boot(f)).tasks[0]?.detail).toBe('无法验证运行进程，任务未发送至模型，请重试。')
    f.ledger.update(scope, result.runId, { status:'unknown', dispatch:'unknown', error:detail })
    expect((await boot(f)).tasks[0]?.detail).toBe('运行结果尚待核对。')
    f.ledger.update(scope, result.runId, { status:'failed', dispatch:'terminal', error:'provider failure with private fixture data' })
    expect((await boot(f)).tasks[0]?.detail).toBe('任务运行失败，请重试。')
  })
  it('rejects injected scope fields before resolving an editor', async () => {
    const f = fixture()
    const reply = await f.service.invoke(f.windows[0]!, { type: 'bootstrap', documentId: 'forged' })
    expect(reply.ok).toBe(false)
    expect(f.describeCalls).toBe(0)
    expect(
      (await f.service.invoke(new EditorWindow(7) as unknown as WebContents, { type: 'bootstrap' }))
        .ok,
    ).toBe(false)
  })

  it('keeps same-named and identical files and their multiple conversations independent', async () => {
    const f = fixture(),
      a = await boot(f),
      b = await boot(f, 1)
    expect(a.document.documentId).not.toBe(b.document.documentId)
    expect(a.selectedConversationId).not.toBe(b.selectedConversationId)
    for (const n of [1, 2])
      expect(
        (
          await f.service.invoke(f.windows[0]!, {
            type: 'conversations.create',
            creationKey: `new-${n}`,
            title: `Discussion ${n}`,
          })
        ).ok,
      ).toBe(true)
    const listedA = await boot(f),
      listedB = await boot(f, 1)
    expect(listedA.conversations).toHaveLength(3)
    expect(listedB.conversations).toHaveLength(1)
    const denied = await f.service.invoke(f.windows[1]!, {
      type: 'conversations.select',
      conversationId: a.selectedConversationId,
    })
    expect(denied.ok).toBe(false)
  })

  it('keeps the selected conversation and session shared by the source and saved copy', async () => {
    const f = fixture()
    const originalPath = f.paths[0]!
    const newPath = join(dirname(originalPath), 'saved-as.md')
    const initial = await boot(f)
    const created = await f.service.invoke(f.windows[0]!, {
      type: 'conversations.create',
      creationKey: 'save-as-selected',
      title: 'Selected discussion',
    })
    if (!created.ok || !created.snapshot?.selectedConversationId)
      throw new Error('Missing selected conversation')
    const conversationId = created.snapshot.selectedConversationId
    const started = await f.service.invoke(f.windows[0]!, {
      type: 'run.start', conversationId, requestId: 'before-save-as', prompt: 'Original question',
    })
    if (!started.ok || !started.runId) throw new Error('Missing admitted run')
    const scope = (await f.service.binding(f.windows[0]!)).scope!
    await vi.waitFor(() => expect(f.emissions.has(started.runId!)).toBe(true))
    f.messages.get(conversationId)!.push({
      messageId: 'original-answer', role: 'assistant', text: 'Original answer', completed: true,
    })
    f.emissions.get(started.runId)!('status', { status: 'completed' })
    await vi.waitFor(() => expect(f.router.getRun(scope, started.runId!).status).toBe('completed'))

    writeFileSync(newPath, 'Saved copy')
    f.paths[0] = newPath
    await f.service.notifySaved(f.windows[0]!, newPath, { preserveConversation: true })
    const saved = await boot(f)
    expect(saved.document.documentId).not.toBe(initial.document.documentId)
    expect(saved.document.workspaceId).not.toBe(initial.document.workspaceId)
    expect(saved.selectedConversationId).toBe(conversationId)
    expect(saved.messages).toContainEqual(expect.objectContaining({ messageId: 'original-answer', text: 'Original answer' }))
    const copyScope = (await f.service.binding(f.windows[0]!)).scope!
    expect(copyScope).toMatchObject({
      documentId: saved.document.documentId, workspaceId: saved.document.workspaceId,
      conversationDocumentId: initial.document.documentId,
      conversationWorkspaceId: initial.document.workspaceId, conversationId,
    })
    const sourceSession = f.service.resolveScope(scope, 'history')
    expect(f.service.resolveScope(copyScope, 'history')).toMatchObject({
      segmentId: sourceSession.segmentId, sessionId: `session:${conversationId}`,
    })

    vi.spyOn(f.windows[0]!, 'isDestroyed').mockReturnValue(true)
    f.windows[0]!.emit('destroyed')
    f.paths[1] = originalPath
    const reopenedOriginal = await boot(f, 1)
    expect(reopenedOriginal.document.documentId).toBe(initial.document.documentId)
    expect(reopenedOriginal.selectedConversationId).toBe(conversationId)
    expect(reopenedOriginal.messages).toContainEqual(expect.objectContaining({ messageId: 'original-answer' }))

    f.paths[1] = newPath
    const reopenedCopy = await boot(f, 1)
    expect(reopenedCopy.document).toMatchObject({
      documentId: saved.document.documentId, workspaceId: saved.document.workspaceId,
    })
    expect(reopenedCopy.selectedConversationId).toBe(conversationId)
    expect(reopenedCopy.messages).toEqual(expect.arrayContaining([
      expect.objectContaining({ role: 'user', text: 'Original question' }),
      expect.objectContaining({ role: 'assistant', text: 'Original answer' }),
    ]))
    const next = await f.service.invoke(f.windows[1]!, {
      type: 'run.start', conversationId, requestId: 'after-save-as', prompt: 'Continue the discussion',
      editTargetDocumentId: saved.document.documentId,
    })
    expect(next).toMatchObject({ ok: true, runId: expect.any(String) })
    expect(f.ledger.listRuns()).toContainEqual(expect.objectContaining({
      requestId: 'after-save-as', scope: expect.objectContaining({
        documentId: saved.document.documentId, workspaceId: saved.document.workspaceId,
        conversationDocumentId: initial.document.documentId,
        conversationWorkspaceId: initial.document.workspaceId, editTargetPath: newPath,
      }),
    }))
  })

  it('keeps the default save notification behavior when the editor changes files', async () => {
    const f = fixture()
    const originalPath = f.paths[0]!
    const newPath = join(dirname(originalPath), 'other.md')
    const initial = await boot(f)
    writeFileSync(newPath, 'Another file')
    f.paths[0] = newPath
    f.events.length = 0
    await f.service.notifySaved(f.windows[0]!, newPath)

    const current = await boot(f)
    expect(current.document.documentId).not.toBe(initial.document.documentId)
    expect(current.document.workspaceId).not.toBe(initial.document.workspaceId)
    expect(current.selectedConversationId).not.toBe(initial.selectedConversationId)
    await vi.waitFor(() => expect(f.events).toContainEqual({
      wcId: f.windows[0]!.id,
      event: expect.objectContaining({
        type: 'snapshot', documentId: current.document.documentId,
        replacesDocumentId: initial.document.documentId,
      }),
    }))
    f.paths[1] = originalPath
    const reopened = await boot(f, 1)
    expect(reopened.document.documentId).toBe(initial.document.documentId)
    expect(reopened.selectedConversationId).toBe(initial.selectedConversationId)
  })

  it('retains the target history and selects the source conversation when saving over a known file', async () => {
    const f = fixture()
    const originalPath = f.paths[0]!
    const targetPath = f.paths[1]!
    const source = await boot(f)
    const target = await boot(f, 1)
    f.messages.set(source.selectedConversationId!, [
      { messageId: 'source-history', role: 'assistant', text: 'Source history', completed: true },
    ])
    f.messages.set(target.selectedConversationId!, [
      { messageId: 'target-history', role: 'assistant', text: 'Target history', completed: true },
    ])
    writeFileSync(targetPath, 'Saved to the existing target')
    f.paths[0] = targetPath
    f.events.length = 0
    await f.service.notifySaved(f.windows[0]!, targetPath, { preserveConversation: true })

    const current = await boot(f)
    expect(current.document).toMatchObject({
      documentId: target.document.documentId, workspaceId: target.document.workspaceId,
    })
    expect(current.selectedConversationId).toBe(source.selectedConversationId)
    expect(current.messages).toEqual([
      expect.objectContaining({ messageId: 'source-history', text: 'Source history' }),
    ])
    expect(current.conversations.map((item) => item.conversationId)).toEqual(expect.arrayContaining([
      source.selectedConversationId, target.selectedConversationId,
    ]))
    const targetSelection = await f.service.invoke(f.windows[0]!, {
      type: 'conversations.select', conversationId: target.selectedConversationId!,
    })
    expect(targetSelection).toMatchObject({ ok: true, snapshot: {
      selectedConversationId: target.selectedConversationId,
      messages: [expect.objectContaining({ messageId: 'target-history', text: 'Target history' })],
    } })
    const sourceSelection = await f.service.invoke(f.windows[0]!, {
      type: 'conversations.select', conversationId: source.selectedConversationId!,
    })
    expect(sourceSelection).toMatchObject({ ok: true, snapshot: {
      selectedConversationId: source.selectedConversationId,
      messages: [expect.objectContaining({ messageId: 'source-history', text: 'Source history' })],
    } })
    await vi.waitFor(() => expect(f.events).toContainEqual({
      wcId: f.windows[0]!.id,
      event: expect.objectContaining({
        type: 'snapshot', documentId: target.document.documentId,
        replacesDocumentId: source.document.documentId,
      }),
    }))
    f.paths[1] = originalPath
    const reopenedSource = await boot(f, 1)
    expect(reopenedSource.document.documentId).toBe(source.document.documentId)
    expect(reopenedSource.selectedConversationId).toBe(source.selectedConversationId)
    expect(reopenedSource.messages).toEqual([
      expect.objectContaining({ messageId: 'source-history', text: 'Source history' }),
    ])
  })

  it('shares workspace conversations across documents while pinning each run to its edit target', async () => {
    let pickedDirectory: string | undefined
    const pickWorkspaceDirectory = vi.fn<NonNullable<AgentRuntimeServiceHost['pickWorkspaceDirectory']>>(
      async () => pickedDirectory,
    )
    const f = fixture({ pickWorkspaceDirectory })
    const source = await boot(f)
    const target = await boot(f, 1)
    const conversationId = source.selectedConversationId!
    f.messages.set(conversationId, [
      { messageId: 'workspace-history', role: 'assistant', text: 'Shared history', completed: true },
    ])
    await expect(f.service.invoke(f.windows[1]!, {
      type: 'conversations.select', conversationId,
    })).resolves.toMatchObject({ ok: false })

    await expect(f.service.invoke(f.windows[0]!, { type: 'workspace.create' })).resolves.toEqual({ ok: true })
    expect(f.index.listWorkspaces('local')).toEqual([])
    pickedDirectory = dirname(f.paths[0]!)
    const created = await f.service.invoke(f.windows[0]!, { type: 'workspace.create' })
    if (!created.ok || !created.snapshot?.projectWorkspaceId) throw new Error('Missing workspace')
    const projectWorkspaceId = created.snapshot.projectWorkspaceId
    expect(pickWorkspaceDirectory).toHaveBeenLastCalledWith(f.windows[0])
    expect(created.snapshot.workspaces).toContainEqual(expect.objectContaining({
      projectWorkspaceId, directory: realpathSync(pickedDirectory),
    }))
    await expect(f.service.invoke(f.windows[0]!, {
      type: 'workspace.attachConversation', projectWorkspaceId, conversationId,
    })).resolves.toMatchObject({ ok: true })
    const selectedWorkspace = await f.service.invoke(f.windows[1]!, {
      type: 'workspace.select', projectWorkspaceId, view: 'workspace',
    })
    expect(selectedWorkspace).toMatchObject({ ok: true, snapshot: {
      conversationView: 'workspace', projectWorkspaceId,
      conversations: expect.arrayContaining([expect.objectContaining({ conversationId })]),
    } })
    const selectedConversation = await f.service.invoke(f.windows[1]!, {
      type: 'conversations.select', conversationId,
    })
    expect(selectedConversation).toMatchObject({ ok: true, snapshot: {
      selectedConversationId: conversationId,
      document: { documentId: target.document.documentId },
      editTarget: { documentId: target.document.documentId },
      messages: [expect.objectContaining({ messageId: 'workspace-history', text: 'Shared history' })],
    } })

    await expect(f.service.invoke(f.windows[1]!, {
      type: 'run.start', conversationId, requestId: 'wrong-target', prompt: 'Edit',
      editTargetDocumentId: source.document.documentId,
    })).resolves.toMatchObject({ ok: false, error: { code: 'EDIT_TARGET_CHANGED' } })
    expect(f.ledger.listRuns()).toEqual([])
    const started = await f.service.invoke(f.windows[1]!, {
      type: 'run.start', conversationId, requestId: 'workspace-edit', prompt: 'Edit the target',
      editTargetDocumentId: target.document.documentId,
    })
    if (!started.ok || !started.runId) throw new Error('Missing workspace run')
    expect(f.ledger.listRuns()).toContainEqual(expect.objectContaining({
      requestId: 'workspace-edit', scope: expect.objectContaining({
        documentId: target.document.documentId, workspaceId: target.document.workspaceId,
        conversationDocumentId: source.document.documentId,
        conversationWorkspaceId: source.document.workspaceId, editTargetPath: f.paths[1],
      }),
    }))
    await vi.waitFor(() => expect(f.emissions.has(started.runId!)).toBe(true))
    await expect(f.service.invoke(f.windows[0]!, {
      type: 'run.steer', conversationId, runId: started.runId, message: 'Edit the source',
      editTargetDocumentId: source.document.documentId,
    })).resolves.toMatchObject({ ok: false, error: { code: 'EDIT_TARGET_CHANGED' } })
    f.emissions.get(started.runId)!('status', { status: 'completed' })
    const targetScope = (await f.service.binding(f.windows[1]!)).scope!
    await vi.waitFor(() => expect(f.router.getRun(targetScope, started.runId!).status).toBe('completed'))

    pickedDirectory = dirname(f.paths[1]!)
    const other = await f.service.invoke(f.windows[1]!, { type: 'workspace.create' })
    if (!other.ok || !other.snapshot?.projectWorkspaceId) throw new Error('Missing second workspace')
    const otherWorkspaceId = other.snapshot.projectWorkspaceId
    expect(otherWorkspaceId).not.toBe(projectWorkspaceId)
    await expect(f.service.invoke(f.windows[1]!, {
      type: 'workspace.select', projectWorkspaceId: otherWorkspaceId, view: 'workspace',
    })).resolves.toMatchObject({ ok: true })
    const otherConversation = await f.service.invoke(f.windows[1]!, {
      type: 'conversations.create', creationKey: 'other-workspace', title: 'Other workspace',
    })
    if (!otherConversation.ok || !otherConversation.snapshot?.selectedConversationId)
      throw new Error('Missing second workspace conversation')
    const otherConversationId = otherConversation.snapshot.selectedConversationId
    const firstView = await f.service.invoke(f.windows[0]!, {
      type: 'workspace.select', projectWorkspaceId, view: 'workspace',
    })
    expect(firstView).toMatchObject({ ok: true, snapshot: {
      conversations: expect.arrayContaining([expect.objectContaining({ conversationId })]),
    } })
    expect(firstView.snapshot?.conversations.map((item) => item.conversationId)).not.toContain(otherConversationId)
    await expect(f.service.invoke(f.windows[0]!, {
      type: 'conversations.select', conversationId: otherConversationId,
    })).resolves.toMatchObject({ ok: false })

    pickedDirectory = dirname(dirname(f.paths[0]!))
    const relinked = await f.service.invoke(f.windows[0]!, { type: 'workspace.relink', projectWorkspaceId })
    expect(relinked).toMatchObject({ ok: true, snapshot: {
      projectWorkspaceId,
      workspaces: expect.arrayContaining([expect.objectContaining({
        projectWorkspaceId, directory: realpathSync(pickedDirectory),
      })]),
      conversations: expect.arrayContaining([expect.objectContaining({ conversationId })]),
    } })
  })

  it('admits one run, returns immediately and preserves selected mode in the durable outbox', async () => {
    const f = fixture(),
      a = await boot(f)
    const command = {
      type: 'run.start',
      conversationId: a.selectedConversationId!,
      requestId: 'stable-request',
      prompt: '/permission is source text',
      presentationMode: 'native',
      skillIds: [],
    }
    const first = await f.service.invoke(f.windows[0]!, command)
    const duplicate = await f.service.invoke(f.windows[0]!, command)
    expect(first.ok && duplicate.ok && first.runId === duplicate.runId).toBe(true)
    expect(first.ok && first.snapshot).toBeUndefined()
    expect(f.starts).toBe(1)
    const binding = await f.service.binding(f.windows[0]!)
    const run = f.router.getRun(binding.scope!, first.ok ? first.runId! : '')
    expect(run.options).toEqual({ presentationMode: 'native', skillIds: [] })
    expect(f.ledger.getInput(binding.scope!, run.runId).prompt).toBe('/permission is source text')
    expect((await f.service.invoke(f.windows[0]!, { ...command, prompt: 'different' })).ok).toBe(
      false,
    )
  })

  it('reconciles interrupted restart dispatch before resume and leaves unknown barrier states blocked', async () => {
    const reconcile = vi.fn<NonNullable<AgentRuntimeFacade['reconcile']>>(async ({ scope, runId }) =>
      f.ledger.update(scope, runId, { status: 'interrupted', dispatch: 'terminal' }))
    const f = fixture({ runtimeOverrides: { reconcile } })
    const snapshot = await boot(f)
    const scope = (await f.service.binding(f.windows[0]!)).scope!
    const { run } = f.ledger.admit({ scope, requestId: 'previous', prompt: 'Edit', entryChannel: 'sidebar' }, 'markdown')
    const resume = () => f.service.invoke(f.windows[0]!, { type: 'run.resume', conversationId: snapshot.selectedConversationId!,
      previousRunId: run.runId, requestId: 'resume', prompt: 'Continue' })
    f.ledger.update(scope, run.runId, { status: 'unknown', dispatch: 'unknown' })
    await expect(resume()).resolves.toMatchObject({ ok: false, error: { code: 'COMMIT_OUTCOME_UNKNOWN' } })
    expect(reconcile).not.toHaveBeenCalled()
    f.ledger.update(scope, run.runId, { status: 'interrupted', dispatch: 'unknown' })
    await expect(resume()).resolves.toMatchObject({ ok: true, runId: expect.any(String) })
    expect(reconcile).toHaveBeenCalledExactlyOnceWith({ scope, runId: run.runId })
    expect(f.starts).toBe(1)
  })

  it('does not deliver a late run delta to another selected conversation or file', async () => {
    const f = fixture(),
      a = await boot(f)
    const start = await f.service.invoke(f.windows[0]!, {
      type: 'run.start',
      conversationId: a.selectedConversationId!,
      requestId: 'r1',
      prompt: 'Read current source',
    })
    if (!start.ok || !start.runId) throw new Error('Missing admitted run')
    await f.service.invoke(f.windows[0]!, {
      type: 'conversations.create',
      title: 'Different chat',
      creationKey: 'chat-b',
    })
    const before = f.events.length
    f.emissions.get(start.runId)!('delta', {
      messageId: 'm1',
      chunkSeq: 1,
      text: 'late original output',
    })
    expect(f.events.slice(before).some((item) => item.event.type === 'message.delta')).toBe(false)
    const current = await boot(f)
    expect(current.messages).toEqual([])
    await f.service.invoke(f.windows[0]!, {
      type: 'conversations.select',
      conversationId: a.selectedConversationId!,
    })
    const original = await boot(f)
    expect(original.messages[0]?.text).toBe('Read current source')
  })

  it('keeps deletion pending until the document authority acknowledges its write fence', async () => {
    const f = fixture(),
      a = await boot(f)
    const start = await f.service.invoke(f.windows[0]!, {
      type: 'run.start',
      conversationId: a.selectedConversationId!,
      requestId: 'cancel-race',
      prompt: 'Edit live state',
    })
    expect(start.ok).toBe(true)
    f.fence = 'unknown'
    const result = await f.service.invoke(f.windows[0]!, {
      type: 'conversations.delete',
      conversationId: a.selectedConversationId!,
      confirmed: true,
    })
    expect(result.ok).toBe(false)
    const binding = await f.service.binding(f.windows[0]!, a.selectedConversationId!)
    expect(f.index.getConversation(binding.scope!).deletionState).toBe('pending-fence')
    f.fence = 'revoked'
    await expect(f.service.invoke(f.windows[0]!, {
      type: 'conversations.delete', conversationId: a.selectedConversationId!, confirmed: true,
    })).resolves.toMatchObject({ ok: true })
  })

  it('drops duplicate chunks and never projects a suffix after a missing stream prefix', async () => {
    const f = fixture(),
      a = await boot(f)
    const started = await f.service.invoke(f.windows[0]!, {
      type: 'run.start',
      conversationId: a.selectedConversationId!,
      requestId: 'stream-gap',
      prompt: 'Read source',
    })
    if (!started.ok || !started.runId) throw new Error('Missing admitted run')
    const emit = f.emissions.get(started.runId)!
    emit('delta', { messageId: 'stream-gap-message', chunkSeq: 1, text: 'prefix' })
    emit('delta', { messageId: 'stream-gap-message', chunkSeq: 1, text: 'duplicate' })
    expect(f.events.filter((item) => item.event.type === 'message.delta')).toHaveLength(1)
    emit('delta', { messageId: 'stream-gap-message', chunkSeq: 3, text: 'missing-second' })
    emit('delta', { messageId: 'stream-gap-message', chunkSeq: 4, text: 'suffix' })
    expect(f.events.some((item) => item.event.type === 'reset')).toBe(true)
    expect(f.events.filter((item) => item.event.type === 'message.delta')).toHaveLength(1)
    const reply = await f.service.invoke(f.windows[0]!, {
      type: 'history',
      conversationId: a.selectedConversationId!,
    })
    if (!reply.ok || !reply.snapshot) throw new Error('Missing snapshot')
    expect(
      reply.snapshot.messages.some((message) =>
        /suffix|missing-second|duplicate/.test(message.text),
      ),
    ).toBe(false)
  })

  it('keeps the admitted prompt until the bound DSH session exposes its user message', async () => {
    const f = fixture()
    const a = await boot(f)
    const conversationId = a.selectedConversationId!
    const started = await f.service.invoke(f.windows[0]!, {
      type: 'run.start',
      conversationId,
      requestId: 'delayed-native-prompt',
      prompt: '运行期间保留这条指令',
    })
    if (!started.ok || !started.runId) throw new Error('Missing admitted run')
    const runId = started.runId
    const { scope } = await f.service.binding(f.windows[0]!)
    await expect.poll(() => f.router.getRun(scope!, runId).upstreamMessageId).toBe('user:' + runId)
    const nativeMessages = f.messages.get(conversationId)!
    f.messages.set(conversationId, [{
      messageId: 'assistant-progress',
      role: 'assistant',
      runId,
      text: '正在执行',
      completed: true,
    }])
    const history = async () => {
      const reply = await f.service.invoke(f.windows[0]!, { type: 'history', conversationId })
      if (!reply.ok || !reply.snapshot) throw new Error('Missing history snapshot')
      return reply.snapshot.messages
    }
    const delayed = await history()
    expect(delayed.map((message) => [message.role, message.text])).toEqual([
      ['user', '运行期间保留这条指令'],
      ['assistant', '正在执行'],
    ])
    f.messages.set(conversationId, nativeMessages)
    expect((await history()).filter((message) => message.role === 'user')).toEqual([
      expect.objectContaining({
        messageId: 'user:' + runId,
        runId,
        text: '运行期间保留这条指令',
      }),
    ])
  })

  it('retains the admitted user request when the provider fails before creating a runtime message', async () => {
    const f = fixture({ failProvider: true }),
      a = await boot(f)
    const started = await f.service.invoke(f.windows[0]!, {
      type: 'run.start',
      conversationId: a.selectedConversationId!,
      requestId: 'no-provider-input',
      prompt: '/literal retained request',
    })
    if (!started.ok || !started.runId) throw new Error('Missing admitted run')
    const binding = await f.service.binding(f.windows[0]!)
    await expect.poll(() => f.router.getRun(binding.scope!, started.runId!).status).toBe('failed')
    const reply = await f.service.invoke(f.windows[0]!, {
      type: 'history',
      conversationId: a.selectedConversationId!,
    })
    if (!reply.ok || !reply.snapshot) throw new Error('Missing history snapshot')
    expect(reply.snapshot.messages).toEqual([
      {
        messageId: `admitted-input:${started.runId}`,
        runId: started.runId,
        role: 'user',
        text: '/literal retained request',
        completed: true,
      },
    ])
    expect(f.router.getRun(binding.scope!, started.runId).sessionId).toBeUndefined()
  })

  it('forwards argument fragments only to their bound chat and restores the adapter watermark', async () => {
    let streams: AgentToolArgumentProjection[] = []
    const usageReports = new Map<string, AgentUsageProjection>()
    const f = fixture({
      runtimeOverrides: {
        toolArgumentStreams: () => structuredClone(streams),
        usage: (_scope, runId) => structuredClone(usageReports.get(runId)),
      },
    })
    const a = await boot(f)
    await boot(f, 1)
    const start = await f.service.invoke(f.windows[0]!, {
      type: 'run.start',
      conversationId: a.selectedConversationId!,
      requestId: 'tool-argument-stream',
      prompt: 'Read the current source',
    })
    if (!start.ok || !start.runId) throw new Error('Missing admitted run')
    const identity = {
      runId: start.runId,
      sessionId: 'actual-root-session',
      streamMessageId: 'attempt-stream',
      attemptId: 'attempt-id',
      toolCallId: 'call-inspect',
      blockIndex: 0,
      toolName: 'document.inspect',
      chunkSeq: 2,
    }
    streams = [{ ...identity, argumentsText: '{"scope":', status: 'streaming', truncated: false }]
    const usage: AgentUsageProjection = {
      runId: start.runId,
      budgetGroupId: start.runId,
      source: 'sdk',
      modelRequests: 2,
      reportedRequests: 1,
      unknownRequests: 0,
      pendingRequests: 1,
      reported: { inputTokens: 12, outputTokens: 3, cacheReadTokens: 5 },
      fieldReportedRequests: { inputTokens: 1, outputTokens: 1, cacheReadTokens: 1 },
    }
    usageReports.set(start.runId, usage)
    const binding = await f.service.binding(f.windows[0]!)
    f.emissions.get(start.runId)!('task', {
      taskId: 'real-child-session',
      childSessionId: 'real-child-session',
      title: 'Actual child',
      status: 'running',
      cancellable: true,
    })
    const beforeEvents = f.router.replay(binding.scope!).events.length
    f.emissions.get(start.runId)!('tool-arguments', {
      ...identity,
      kind: 'delta',
      argumentsDelta: '"scope":',
      truncated: false,
    })
    expect(f.events.filter((entry) => entry.event.type === 'tool.arguments')).toEqual([
      {
        wcId: 1,
        event: {
          ...identity,
          type: 'tool.arguments',
          documentId: a.document.documentId,
          conversationId: a.selectedConversationId,
          kind: 'delta',
          argumentsDelta: '"scope":',
          truncated: false,
        },
      },
    ])
    expect(f.router.replay(binding.scope!).events).toHaveLength(beforeEvents)
    const history = await f.service.invoke(f.windows[0]!, {
      type: 'events.replay',
      conversationId: a.selectedConversationId!,
    })
    if (!history.ok || !history.snapshot) throw new Error('Missing catch-up snapshot')
    expect(history.snapshot.toolArgumentStreams).toEqual(streams)
    expect(history.snapshot.usage).toEqual([usage])
    expect(
      history.snapshot.tasks.find((task) => task.taskId === 'real-child-session'),
    ).toMatchObject({
      childSessionId: 'real-child-session',
      status: 'running',
      cancellable: true,
    })
    expect(history.snapshot.messages.some((message) => message.text.includes('"scope":'))).toBe(
      false,
    )
    f.emissions.get(start.runId)!('task', {
      taskId: 'real-child-session',
      childSessionId: 'real-child-session',
      title: 'Actual child',
      status: 'cancelled',
      cancellable: true,
    })
    f.emissions.get(start.runId)!('message', {
      kind: 'stream-settled',
      streamMessageId: identity.streamMessageId,
      committedMessageId: 'final-message',
      outcome: 'assistant/message',
    })
    const settled = await f.service.invoke(f.windows[0]!, {
      type: 'events.replay',
      conversationId: a.selectedConversationId!,
    })
    if (!settled.ok || !settled.snapshot) throw new Error('Missing settled snapshot')
    expect(settled.snapshot.toolArgumentStreams).toEqual([])
    expect(
      settled.snapshot.tasks.find((task) => task.taskId === 'real-child-session'),
    ).toMatchObject({
      childSessionId: 'real-child-session',
      status: 'stopped',
      cancellable: false,
    })
  })

  it('waits for the exact child cancellation acknowledgement and rejects another document scope', async () => {
    let pendingCancellation = false
    let release!: () => void
    const acknowledged = new Promise<void>((resolve) => {
      release = resolve
    })
    const requests: { runId: string; childSessionId: string }[] = []
    const f = fixture({
      runtimeOverrides: {
        async cancelSubtask(input) {
          f.router.getRun(input.scope, input.runId)
          if (pendingCancellation)
            throw new RuntimeError(
              'SUBTASK_CANCELLATION_PENDING',
              'The child admission is closed; its SDK drain is not confirmed.',
              'may-have-occurred',
            )
          requests.push({ runId: input.runId, childSessionId: input.childSessionId })
          await acknowledged
          return { childSessionIds: [input.childSessionId], confirmed: true }
        },
      },
    })
    const a = await boot(f),
      b = await boot(f, 1)
    const start = await f.service.invoke(f.windows[0]!, {
      type: 'run.start',
      conversationId: a.selectedConversationId!,
      requestId: 'child-cancellation',
      prompt: 'Analyze with a child',
    })
    if (!start.ok || !start.runId) throw new Error('Missing admitted run')
    const denied = await f.service.invoke(f.windows[1]!, {
      type: 'subtask.stop',
      conversationId: b.selectedConversationId!,
      runId: start.runId,
      childSessionId: 'real-child-session',
    })
    expect(denied.ok).toBe(false)
    expect(requests).toEqual([])
    let completed = false
    const pending = f.service
      .invoke(f.windows[0]!, {
        type: 'subtask.stop',
        conversationId: a.selectedConversationId!,
        runId: start.runId,
        childSessionId: 'real-child-session',
      })
      .then((reply) => {
        completed = true
        return reply
      })
    await expect.poll(() => requests.length).toBe(1)
    expect(completed).toBe(false)
    release()
    const result = await pending
    expect(result).toMatchObject({
      ok: true,
      stoppedSubtasks: { childSessionIds: ['real-child-session'], confirmed: true },
    })
    const binding = await f.service.binding(f.windows[0]!)
    expect(f.router.getRun(binding.scope!, start.runId).status).toBe('running')
    pendingCancellation = true
    const unconfirmed = await f.service.invoke(f.windows[0]!, {
      type: 'subtask.stop',
      conversationId: a.selectedConversationId!,
      runId: start.runId,
      childSessionId: 'another-child-session',
    })
    expect(unconfirmed).toEqual({
      ok: false,
      error: {
        code: 'SUBTASK_CANCELLATION_PENDING',
        message: 'The child admission is closed; its SDK drain is not confirmed.',
        sideEffect: 'may-have-occurred',
      },
    })
    expect(f.router.getRun(binding.scope!, start.runId).status).toBe('running')
  })

  it('requests directory selection only through the bound host picker and rejects renderer paths', async () => {
    const picks: { wcId: number; documentId: string; selection: string | undefined }[] = []
    const f = fixture({
      async pickResources(wc, scope, selection) {
        picks.push({ wcId: wc.id, documentId: scope.documentId, selection })
        return { attached: 2, notices: ['目录快照包含 2 份材料，未包含未来新增文件。'] }
      },
    })
    const a = await boot(f)
    const selected = await f.service.invoke(f.windows[0]!, {
      type: 'resources.pick',
      conversationId: a.selectedConversationId!,
      selection: 'directory',
    })
    expect(selected).toMatchObject({
      ok: true,
      notice: '目录快照包含 2 份材料，未包含未来新增文件。',
    })
    expect(picks).toEqual([{ wcId: 1, documentId: a.document.documentId, selection: 'directory' }])
    const before = f.describeCalls
    const injected = await f.service.invoke(f.windows[0]!, {
      type: 'resources.pick',
      conversationId: a.selectedConversationId!,
      selection: 'directory',
      path: 'renderer-selected-path',
    })
    expect(injected.ok).toBe(false)
    expect(f.describeCalls).toBe(before)
    expect(picks).toHaveLength(1)
    const files = await f.service.invoke(f.windows[0]!, {
      type: 'resources.pick',
      conversationId: a.selectedConversationId!,
    })
    expect(files.ok).toBe(true)
    expect(picks[1]?.selection).toBeUndefined()
  })

  it('projects live root tool states and subagent role/goal/progressText/error while excluding child-only tools', async () => {
    const f = fixture()
    const a = await boot(f)
    const convId = a.selectedConversationId!
    const started = await f.service.invoke(f.windows[0]!, {
      type: 'run.start',
      conversationId: convId,
      requestId: 'live-tools-and-tasks',
      prompt: '检查文档结构',
    })
    if (!started.ok || !started.runId) throw new Error('Missing admitted run')
    const runId = started.runId

    f.messages.get(convId)!.push({
      messageId: 'assistant-tool-req',
      role: 'assistant',
      runId,
      text: '',
      completed: true,
      toolCalls: [
        { toolCallId: 'root-live-1', toolName: 'office_get_context', arguments: '{}' },
        { toolCallId: 'root-fail-1', toolName: 'office_rename_document', arguments: '{"newName":"新名字"}' },
      ],
    })
    const emit = f.emissions.get(runId)!
    emit('tool', { stage: 'started', toolCallId: 'root-live-1', toolName: 'office_get_context' })
    emit('tool', {
      stage: 'failed',
      toolCallId: 'root-fail-1',
      toolName: 'office_rename_document',
      error: { message: '目标名称已存在' },
    })
    emit('tool', { stage: 'started', toolCallId: 'child-tool-only', toolName: 'subagent_scan' })
    emit('task', {
      taskId: 'subtask-1',
      title: '格式审校专家',
      role: 'Reviewer',
      goal: '逐段检查 Markdown 标题层级',
      progressText: '正在检查第 3 节',
      status: 'running',
      childSessionId: 'child-session-1',
      cancellable: true,
    })
    emit('task', {
      taskId: 'subtask-2',
      title: '文献核验',
      role: 'Verifier',
      goal: '核对引用编号',
      error: '引用解析超时',
      status: 'failed',
      childSessionId: 'child-session-2',
    })

    const snap = await boot(f)
    const toolMsgs = snap.messages.filter((m) => m.role === 'tool')
    expect(toolMsgs).toEqual([
      expect.objectContaining({
        toolCallId: 'root-live-1',
        toolName: 'office_get_context',
        completed: false,
      }),
      expect.objectContaining({
        toolCallId: 'root-fail-1',
        toolName: 'office_rename_document',
        isError: true,
        text: '目标名称已存在',
        completed: true,
      }),
    ])
    expect(toolMsgs.some((m) => m.toolCallId === 'child-tool-only')).toBe(false)
    expect(snap.tasks).toEqual(
      expect.arrayContaining([
        expect.objectContaining({
          taskId: 'subtask-1',
          title: '格式审校专家',
          role: 'Reviewer',
          goal: '逐段检查 Markdown 标题层级',
          progressText: '正在检查第 3 节',
          status: 'running',
          cancellable: true,
        }),
        expect.objectContaining({
          taskId: 'subtask-2',
          title: '文献核验',
          role: 'Verifier',
          goal: '核对引用编号',
          error: '引用解析超时',
          status: 'failed',
        }),
      ]),
    )
  })

  it('auto-generates conversation title once on first completed turn, cleans quotes/length, and handles errors safely', async () => {
    let calls = 0
    const f = fixture({
      async generateConversationTitle() {
        calls++
        if (calls === 1) return '  “季度财报分析同比与利润率深度拆解以及全年展望补充说明超出四十八个字符限制的尾巴”\n第二行附注说明  '
        throw new Error('upstream title generation timeout')
      },
    })
    const a = await boot(f)
    const conv1 = a.selectedConversationId!
    const run1 = await f.service.invoke(f.windows[0]!, {
      type: 'run.start',
      conversationId: conv1,
      requestId: 'auto-title-1',
      prompt: '请帮我分析这份季度财报里的同比变化',
    })
    if (!run1.ok || !run1.runId) throw new Error('Missing run1')
    f.messages.get(conv1)!.push({
      messageId: 'assistant-1',
      role: 'assistant',
      runId: run1.runId,
      text: '本季度营收同比增长 18%。',
      completed: true,
    })
    f.emissions.get(run1.runId)!('status', { status: 'completed' })

    await vi.waitFor(() => {
      const title = f.index.getConversation({
        accountScope: 'local',
        documentId: a.document.documentId,
        conversationId: conv1,
      }).title
      expect(title).not.toBe(a.conversations[0]!.title)
    })
    const generatedTitle = f.index.getConversation({
      accountScope: 'local',
      documentId: a.document.documentId,
      conversationId: conv1,
    }).title
    expect(generatedTitle.length).toBeLessThanOrEqual(48)
    expect(generatedTitle.startsWith('“')).toBe(false)
    expect(generatedTitle).not.toContain('\n')
    expect(calls).toBe(1)

    const run2 = await f.service.invoke(f.windows[0]!, {
      type: 'run.start',
      conversationId: conv1,
      requestId: 'auto-title-1-turn2',
      prompt: '继续补充第二部分',
    })
    if (!run2.ok || !run2.runId) throw new Error('Missing run2')
    f.messages.get(conv1)!.push(
      { messageId: 'user-2', role: 'user', runId: run2.runId, text: '继续补充第二部分', completed: true },
      { messageId: 'assistant-2', role: 'assistant', runId: run2.runId, text: '已补充。', completed: true },
    )
    f.emissions.get(run2.runId)!('status', { status: 'completed' })
    await boot(f)
    expect(calls).toBe(1)

    const created = await f.service.invoke(f.windows[0]!, {
      type: 'conversations.create',
      title: '默认新会话',
      creationKey: 'conv-err',
    })
    if (!created.ok || !created.snapshot?.selectedConversationId) throw new Error('Missing created conv')
    const conv2 = created.snapshot.selectedConversationId
    const runErr = await f.service.invoke(f.windows[0]!, {
      type: 'run.start',
      conversationId: conv2,
      requestId: 'auto-title-err',
      prompt: '你好',
    })
    if (!runErr.ok || !runErr.runId) throw new Error('Missing runErr')
    f.messages.get(conv2)!.push({
      messageId: 'assistant-err',
      role: 'assistant',
      runId: runErr.runId,
      text: '你好，有什么可以帮您？',
      completed: true,
    })
    f.emissions.get(runErr.runId)!('status', { status: 'completed' })
    await vi.waitFor(() => expect(calls).toBe(2))
    const afterErr = await boot(f)
    expect(afterErr.conversations.find((c) => c.conversationId === conv2)?.title).toBe('默认新会话')
  })

  it('preserves manual user rename if renamed while async auto-title generation is in flight', async () => {
    let resolveTitle!: (value: string | undefined) => void
    const pendingTitle = new Promise<string | undefined>((resolve) => {
      resolveTitle = resolve
    })
    let invoked = false
    const f = fixture({
      async generateConversationTitle() {
        invoked = true
        return pendingTitle
      },
    })
    const a = await boot(f)
    const convId = a.selectedConversationId!
    const started = await f.service.invoke(f.windows[0]!, {
      type: 'run.start',
      conversationId: convId,
      requestId: 'auto-title-race',
      prompt: '梳理项目里程碑',
    })
    if (!started.ok || !started.runId) throw new Error('Missing admitted run')
    f.messages.get(convId)!.push({
      messageId: 'assistant-race',
      role: 'assistant',
      runId: started.runId,
      text: '已为您梳理三个核心阶段。',
      completed: true,
    })
    f.emissions.get(started.runId)!('status', { status: 'completed' })

    await vi.waitFor(() => expect(invoked).toBe(true))
    const renamed = await f.service.invoke(f.windows[0]!, {
      type: 'conversations.rename',
      conversationId: convId,
      title: '用户手动固定标题',
    })
    expect(renamed.ok).toBe(true)

    resolveTitle('模型延迟生成的标题')
    await new Promise((r) => setTimeout(r, 20))

    const current = f.index.getConversation({
      accountScope: 'local',
      documentId: a.document.documentId,
      conversationId: convId,
    })
    expect(current.title).toBe('用户手动固定标题')
    expect(current.titleEditedByUser).toBe(true)
  })

  it('冷启动跳过未决历史查询立即推出用户消息，且在 turn/end 报错时输出脱敏的连接故障提示', async () => {
    let historyCalled = false
    let admitting = false
    const f = fixture({
      failProvider: true,
      runtimeOverrides: {
        hasPendingNewSessionAdmission: () => admitting,
        async history() {
          if (admitting) {
            historyCalled = true
            throw new Error('不应在首次冷启动接纳期阻塞调用 history')
          }
          return { messages: [] }
        },
      },
    })
    const a = await boot(f)
    const convId = a.selectedConversationId!
    const started = await f.service.invoke(f.windows[0]!, {
      type: 'run.start',
      conversationId: convId,
      requestId: 'req-cold-bad-port',
      prompt: '写一篇滕王阁序',
    })
    if (!started.ok || !started.runId) throw new Error('Missing admitted run')
    const scope = (await f.service.binding(f.windows[0]!)).scope!
    await vi.waitFor(() => expect(f.router.getRun(scope, started.runId!).status).toBe('failed'))

    f.ledger.update(scope, started.runId, { status: 'queued', dispatch: 'pending', error: '' })
    admitting = true
    const snap = await f.service.invoke(f.windows[0]!, {
      type: 'bootstrap',
    })
    expect(historyCalled).toBe(false)
    expect(snap.ok).toBe(true)
    if (snap.ok) {
      expect(snap.snapshot?.messages).toContainEqual(
        expect.objectContaining({
          messageId: `admitted-input:${started.runId}`,
          role: 'user',
          text: '写一篇滕王阁序',
        }),
      )
      expect(snap.snapshot?.tasks[0]?.detail).toContain('正在启动 AI 运行环境')
    }

    const service = f.service as unknown as {
      failureDetailForRun(run: unknown, evs: RuntimeEvent[]): string | undefined
    }
    const failedRun = { runId: started.runId, status: 'failed' }
    const mappedDetail = service.failureDetailForRun(failedRun, [
      {
        eventId: 'ev-turn-end',
        cursor: '1',
        scope,
        runId: started.runId,
        kind: 'message',
        payload: {
          event: {
            type: 'turn/end',
            data: {
              turn: 1,
              reason: {
                kind: 'error',
                error: { message: 'Connection error.: bad port', code: 'TRANSPORT' },
              },
            },
          },
        },
        createdAt: new Date().toISOString(),
      },
    ])
    expect(mappedDetail).toContain('模型本地连接端口异常')

    const streamClosedDetail = service.failureDetailForRun(failedRun, [
      {
        eventId: 'ev-stream-closed',
        cursor: '2',
        scope,
        runId: started.runId,
        kind: 'error',
        payload: { code: 'STREAM_CLOSED', message: 'stream closed early' },
        createdAt: new Date().toISOString(),
      },
    ])
    expect(streamClosedDetail).toContain('连接模型服务失败')
    expect(streamClosedDetail).not.toContain('stream closed early')
  })

  it('silently prewarms runtime on bootstrap and new conversation when available, and cancels timers on close', async () => {
    const prewarmScopes: ConversationScope[] = []
    let availability: { state: 'ready' | 'starting' | 'unavailable'; detail?: string } = { state: 'ready' }
    const f = fixture({
      runtimeAvailability: () => availability,
      runtimeOverrides: {
        async prewarm(scope: ConversationScope) {
          prewarmScopes.push(scope)
        },
      },
    })
    await boot(f)
    await vi.waitFor(() => expect(prewarmScopes.length).toBeGreaterThanOrEqual(1), { timeout: 2000 })

    const countAfterBoot = prewarmScopes.length
    const created = await f.service.invoke(f.windows[0]!, {
      type: 'conversations.create',
      title: '第二会话',
      creationKey: 'prewarm-conv-2',
    })
    expect(created.ok).toBe(true)
    await vi.waitFor(() => expect(prewarmScopes.length).toBeGreaterThan(countAfterBoot), { timeout: 2000 })
    const latestConv = created.ok ? created.snapshot?.selectedConversationId : undefined
    expect(prewarmScopes.at(-1)?.conversationId).toBe(latestConv)

    availability = { state: 'ready' }
    await f.service.invoke(f.windows[0]!, { type: 'bootstrap' })
    const beforeClose = prewarmScopes.length
    await f.service.close()
    await new Promise((resolve) => setTimeout(resolve, 260))
    expect(prewarmScopes.length).toBe(beforeClose)
  })
})

describe('run.stop during submission', () => {
  it.each(['requestId', 'conversationId'] as const)('stops a blocked selection check by %s without waiting for history', async (selector) => {
    const readSelectionQuote = vi.fn(() => new Promise<never>(() => {}))
    const f = fixture({ readSelectionQuote })
    const snapshot = await boot(f)
    const conversationId = snapshot.selectedConversationId!
    const requestId = 'pending-selection'
    const wc = f.windows[0]!
    const start = f.service.invoke(wc, {
      type: 'run.start', conversationId, requestId, prompt: 'Read the selected content',
      focusToken: 'pending-token', scopeQuote: { label: 'Selected text', excerpt: 'text' },
    })
    await vi.waitFor(() => expect(readSelectionQuote).toHaveBeenCalledOnce())
    await expect(f.service.invoke(wc, { type: 'run.stop', conversationId, requestId: 'different-request' })).resolves.toEqual({ ok: true })
    await expect(f.service.invoke(wc, {
      type: 'run.stop', conversationId, ...(selector === 'requestId' ? { requestId } : {}),
    })).resolves.toEqual({ ok: true })
    await expect(start).resolves.toMatchObject({ ok: false, error: { code: 'CANCELLED' } })
    expect(f.starts).toBe(0)
    expect(f.ledger.listRuns()).toEqual([])
  })
  it('cancels the latest admitted run when only conversationId is provided', async () => {
    const f = fixture()
    const snapshot = await boot(f)
    const wc = f.windows[0]!
    const conversationId = snapshot.selectedConversationId!
    const result = await f.service.invoke(wc, { type: 'run.start', conversationId, requestId: 'active', prompt: 'Hello' })
    expect(result.ok).toBe(true)
    await expect(f.service.invoke(wc, { type: 'run.stop', conversationId })).resolves.toEqual({ ok: true })
    expect(f.ledger.listRuns()).toEqual([expect.objectContaining({requestId:'active',status:'cancelled'})])
  })
})
