import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import type { Editor } from '@tiptap/core'
import { createAgentScriptedProvider } from './agent-v3-scripted-provider'
import { defaultAiSettings, resolveCustomEndpoints } from '@neuprose/ai-provider'
import { randomUUID } from 'node:crypto'
import { mkdir, mkdtemp, writeFile } from 'node:fs/promises'
import { join, relative } from 'node:path'
import { freeMcpPort, type LaunchedApp } from './helpers'
import {
  ROOT,
  PACKAGED_EXECUTABLE,
  fixtures,
  launchIsolated,
  activate,
  editor,
  invoke,
  snapshot,
  callCli,
  agentCliRunner,
  closeAgentIsolated,
  boundedAgentOperation,
  type AgentNormalClose,
} from './agent-v3-helpers'

interface FaultView {
  held: number
  fenceSent: boolean
  fenceAck: boolean
  lateErrorCode?: string
  lateErrorMessage?: string
}

async function installDelayedWrite(app: ElectronApplication): Promise<void> {
  await app.evaluate(({ webContents, ipcMain }) => {
    const wc = webContents.getAllWebContents().find((item) => item.getURL().includes('://docs/'))
    if (!wc) throw new Error('No owned Word WebContents exists')
    const original = wc.send
    const queued: unknown[][] = []
    let heldRequestId: string | undefined
    const fenceIds = new Set<string>()
    const state = {
      held: 0,
      fenceSent: false,
      fenceAck: false,
      lateErrorCode: undefined as string | undefined,
      lateErrorMessage: undefined as string | undefined,
    }
    const listener = (event: { sender: { id: number } }, value: unknown) => {
      if (event.sender.id !== wc.id || !value || typeof value !== 'object') return
      const reply = value as {
        requestId?: string
        ok?: boolean
        result?: { value?: { fenced?: boolean } }
        error?: { code?: string; message?: string }
      }
      if (
        reply.requestId &&
        fenceIds.has(reply.requestId) &&
        reply.ok &&
        reply.result?.value?.fenced
      )
        state.fenceAck = true
      if (reply.requestId === heldRequestId && !reply.ok) {
        state.lateErrorCode = reply.error?.code
        state.lateErrorMessage = reply.error?.message
      }
    }
    ipcMain.on('agent-workspace:response', listener)
    wc.send = ((channel: string, ...args: unknown[]) => {
      const value = args[0] as
        { requestId?: string; method?: string; params?: { tool?: string } } | undefined
      if (
        channel === 'agent-workspace:request' &&
        value?.method === 'apply' &&
        value.params?.tool === 'replace_blocks' &&
        !heldRequestId
      ) {
        heldRequestId = value.requestId
        queued.push([channel, ...args])
        state.held++
        return
      }
      if (channel === 'agent-workspace:request' && value?.method === 'fence' && value.requestId) {
        fenceIds.add(value.requestId)
        state.fenceSent = true
      }
      original.call(wc, channel, ...args)
    }) as typeof wc.send
    const context = globalThis as unknown as {
      __agentV3Fault?: { state: FaultView; release(): void; dispose(): void }
    }
    context.__agentV3Fault = {
      state,
      release() {
        for (const [channel, ...args] of queued.splice(0))
          original.call(wc, channel as string, ...args)
      },
      dispose() {
        wc.send = original
        ipcMain.removeListener('agent-workspace:response', listener)
      },
    }
  })
}

async function faultState(app: ElectronApplication): Promise<FaultView | undefined> {
  return app.evaluate(
    () =>
      (globalThis as unknown as { __agentV3Fault?: { state: FaultView } }).__agentV3Fault?.state,
  )
}

async function authoredDocument(page: Page): Promise<string> {
  return page.evaluate(() => {
    const editor = (window as unknown as { __aidocs: { editor: Editor } }).__aidocs.editor
    return JSON.stringify(editor.state.doc.toJSON())
  })
}

test('V3 real DSH stream isolation and a renderer write arriving after its fence', async ({
  browserName,
}, testInfo) => {
  expect(browserName).toBe('chromium')
  test.setTimeout(240_000)
  const directory = await mkdtemp(join(ROOT, '.task/agent-v3-faults-'))
  const model = createAgentScriptedProvider()
  let launched: LaunchedApp | undefined
  const results: { step: string; status: 'passed' | 'failed' | 'observed'; detail?: unknown }[] = []
  const diagnostics: { type: string; url?: string; message: string }[] = []
  const record = (step: string, detail?: unknown) => {
    results.push({ step, status: 'passed', ...(detail === undefined ? {} : { detail }) })
    console.log(`V3 scripted: ${step}`)
  }
  const report = {
    schemaVersion: 1,
    startedAt: new Date().toISOString(),
    verificationLevel: 'electron-and-real-dsh-with-local-scripted-provider',
    launchMode: PACKAGED_EXECUTABLE ? 'packaged' : 'development',
    executablePath: PACKAGED_EXECUTABLE ? relative(ROOT, PACKAGED_EXECUTABLE) : null,
    externalModelServiceUsed: false,
    status: 'running',
    results,
    diagnostics,
    processAtFailure: undefined as unknown,
    error: undefined as string | undefined,
    normalClose: undefined as AgentNormalClose | undefined,
  }
  try {
    const port = await model.start()
    const settings = defaultAiSettings()
    settings.provider = 'custom'
    settings.providers.custom = {
      apiKey: 'public-local-fixture',
      model: 'scripted-model',
      baseUrl: `http://127.0.0.1:${port}/v1`,
      profile: { api: 'openai-compatible', idleTimeoutMs: 60_000 },
    }
    const runCli = agentCliRunner(directory)
    const files = await fixtures(directory, runCli)
    launched = await launchIsolated(directory, files, await freeMcpPort(), {
      aiSettings: resolveCustomEndpoints(settings),
      onDiagnostic(event) {
        if (diagnostics.length < 100)
          diagnostics.push({
            ...event,
            message: event.message
              .replace(/wss?:\/\/[^\s"'<>]+/g, '[LOCAL DEBUG SOCKET REDACTED]')
              .slice(0, 2000),
          })
      },
    })
    await activate(launched.page, 'docs')
    const docs = await editor(launched.app, 'docs')
    const slides = await editor(launched.app, 'slides')
    await expect
      .poll(async () => snapshot(await invoke(docs, { type: 'bootstrap' })).document.revision, {
        timeout: 30_000,
      })
      .not.toBe('unknown')
    const initial = snapshot(await invoke(docs, { type: 'bootstrap' }))
    const sourceConversation = initial.selectedConversationId!
    await invoke(docs, {
      type: 'conversations.rename',
      conversationId: sourceConversation,
      title: 'Source stream conversation',
    })
    const source = await invoke(docs, {
      type: 'run.start',
      conversationId: sourceConversation,
      requestId: 'scripted-stream-source',
      prompt: 'V3_STREAM_SOURCE Return the scripted source stream.',
    })
    if (!source.ok || !source.runId) throw new Error('Source task was not admitted')
    await expect
      .poll(() => docs.getByTestId('agent-runtime-panel').textContent(), { timeout: 35_000 })
      .toContain('SOURCE_ALPHA')
    record('the first actual incremental text chunk appears before the provider finishes')
    await docs.getByTestId('agent-conversation-new').click()
    await expect
      .poll(async () => snapshot(await invoke(docs, { type: 'bootstrap' })).selectedConversationId)
      .not.toBe(sourceConversation)
    const alternative = snapshot(await invoke(docs, { type: 'bootstrap' }))
    expect(alternative.selectedConversationId).not.toBe(sourceConversation)
    await expect
      .poll(() => docs.getByTestId('agent-runtime-panel').textContent())
      .not.toContain('SOURCE_ALPHA')
    await activate(launched.page, 'slides')
    model.releaseStream()
    await expect
      .poll(
        async () => {
          const value = await callCli(runCli, launched!, [
            'agent',
            'status',
            files.docs,
            '--conversation',
            sourceConversation,
            '--run-id',
            source.runId!,
          ])
          return (value.run as { status: string }).status
        },
        { timeout: 35_000 },
      )
      .toBe('completed')
    expect(await slides.getByTestId('agent-runtime-panel').textContent()).not.toContain(
      'SOURCE_ALPHA',
    )
    await activate(launched.page, 'docs')
    expect(await docs.getByTestId('agent-runtime-panel').textContent()).not.toContain(
      'SOURCE_ALPHA',
    )
    const history = snapshot(
      await invoke(docs, { type: 'history', conversationId: sourceConversation, limit: 100 }),
    )
    expect(JSON.stringify(history.messages)).toContain('SOURCE_ALPHA SOURCE_OMEGA')
    record(
      'the completed stream remains in its source history after switching conversation and file',
    )
    expect(snapshot(await invoke(docs, { type: 'bootstrap' })).selectedConversationId).toBe(
      alternative.selectedConversationId,
    )
    await docs.getByTestId('agent-runtime-panel').locator('.ai-v3-conversation-trigger').click()
    await docs
      .locator('.ai-v3-conv-item-title')
      .filter({ hasText: /^Source stream conversation$/ })
      .click()
    await expect(docs.locator('.ai-v3-conv-menu-popover')).toHaveCount(0)
    await expect
      .poll(async () => snapshot(await invoke(docs, { type: 'bootstrap' })).selectedConversationId)
      .toBe(sourceConversation)
    await expect
      .poll(() => docs.getByTestId('agent-runtime-panel').textContent())
      .toContain('SOURCE_ALPHA SOURCE_OMEGA')
    expect(
      ((await docs.getByTestId('agent-runtime-panel').textContent()) ?? '').match(/SOURCE_ALPHA/g),
    ).toHaveLength(1)
    record('late stream stays in its original file/conversation and committed text appears once')

    await docs.getByTestId('agent-conversation-new').click()
    await expect
      .poll(async () => snapshot(await invoke(docs, { type: 'bootstrap' })).selectedConversationId)
      .not.toBe(sourceConversation)
    const next = snapshot(await invoke(docs, { type: 'bootstrap' }))
    const before = await authoredDocument(docs)
    await installDelayedWrite(launched.app)
    const pending = await invoke(docs, {
      type: 'run.start',
      conversationId: next.selectedConversationId!,
      requestId: 'delayed-native-write',
      prompt:
        'V3_DELAY_NATIVE_WRITE Read the first live block and replace it with the public marker.',
    })
    if (!pending.ok || !pending.runId) throw new Error('Delayed native task was not admitted')
    await expect
      .poll(async () => (await faultState(launched!.app))?.held, { timeout: 35_000 })
      .toBe(1)
    record('the real native write reaches the trusted host envelope before delayed delivery')
    const stopping = invoke(docs, {
      type: 'run.stop',
      conversationId: next.selectedConversationId!,
      runId: pending.runId,
    })
    await expect
      .poll(async () => (await faultState(launched!.app))?.fenceAck, { timeout: 15_000 })
      .toBe(true)
    await launched.app.evaluate(() =>
      (globalThis as unknown as { __agentV3Fault?: { release(): void } }).__agentV3Fault?.release(),
    )
    await expect
      .poll(async () => (await faultState(launched!.app))?.lateErrorCode, { timeout: 15_000 })
      .toBeTruthy()
    expect((await stopping).ok).toBe(true)
    const stopped = snapshot(await invoke(docs, { type: 'bootstrap' }))
    const after = await authoredDocument(docs)
    const observed = await faultState(launched.app)
    results.push({
      step: 'actual late-envelope result before assertions',
      status: 'observed',
      detail: {
        ...observed,
        taskStatus: stopped.tasks.find((task) => task.runId === pending.runId)?.status,
        documentUnchanged: after === before,
        lateMarkerPresent: after?.includes('LATE_NATIVE_WRITE_MUST_NOT_COMMIT'),
      },
    })
    expect(stopped.tasks.find((task) => task.runId === pending.runId)?.status).toBe('stopped')
    expect(after).toBe(before)
    expect(after).not.toContain('LATE_NATIVE_WRITE_MUST_NOT_COMMIT')
    await expect(docs.locator('.editor-scroll .ProseMirror').first()).not.toContainText(
      'LATE_NATIVE_WRITE_MUST_NOT_COMMIT', { timeout: 12_000 },
    )
    expect(observed?.lateErrorCode).toMatch(
      /LEASE_REVOKED|WRITE_EPOCH_REVOKED|CAPABILITY_DENIED|CANCELLED/,
    )
    record(
      'actual renderer acknowledged its fence before rejecting the original delayed write envelope',
      observed,
    )
    await launched.app.evaluate(() =>
      (globalThis as unknown as { __agentV3Fault?: { dispose(): void } }).__agentV3Fault?.dispose(),
    )
    report.status = 'passed'
  } catch (error) {
    report.status = 'failed'
    report.error = error instanceof Error ? error.message : String(error)
    if (launched) {
      const process = launched.app.process()
      report.processAtFailure = {
        launcherPid: process.pid,
        exitCode: process.exitCode,
        signalCode: process.signalCode,
        pageUrls: launched.app.windows().map((page) => page.url()),
      }
    }
    results.push({ step: 'fault-injection failure', status: 'failed', detail: report.error })
    throw error
  } finally {
    let closeError: unknown
    if (launched) {
      await boundedAgentOperation(
        launched.app.evaluate(() => {
          const fault = (
            globalThis as unknown as { __agentV3Fault?: { release(): void; dispose(): void } }
          ).__agentV3Fault
          fault?.release()
          fault?.dispose()
        }),
        'Owned fault interceptor cleanup',
        5_000,
      ).catch(() => {})
      try {
        report.normalClose = await closeAgentIsolated(launched)
      } catch (error) {
        closeError = error
        report.status = 'failed'
        report.error = error instanceof Error ? error.message : String(error)
      }
    }
    await model.close()
    const path = join(
      ROOT,
      'docs/agent-ppt-implementation/evidence',
      `electron-v3-scripted-${randomUUID()}.json`,
    )
    await mkdir(join(ROOT, 'docs/agent-ppt-implementation/evidence'), { recursive: true })
    await writeFile(
      path,
      JSON.stringify(
        { ...report, providerObservations: model.observations, profile: relative(ROOT, directory) },
        null,
        2,
      ) + '\n',
    )
    await testInfo.attach('agent-v3-scripted-provider-evidence', {
      path,
      contentType: 'application/json',
    })
    expect(closeError, 'The owned application must close normally').toBeUndefined()
  }
})
