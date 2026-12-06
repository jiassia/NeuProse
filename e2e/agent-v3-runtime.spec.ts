import { test, expect, type Page } from '@playwright/test'
import { Client } from '@modelcontextprotocol/sdk/client/index.js'
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js'
import { randomUUID, createHash } from 'node:crypto'
import { existsSync, readFileSync } from 'node:fs'
import { mkdir, mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { join, relative } from 'node:path'
import { freeMcpPort, type LaunchedApp } from './helpers'
import type {
  AgentDocumentKind,
  AgentRuntimeSnapshot,
} from '../packages/agent-runtime/src/ui-contracts'
import {
  ROOT,
  KINDS,
  PACKAGED_EXECUTABLE,
  launchIsolated,
  fixtures,
  invoke,
  snapshot,
  editor,
  activate,
  callCli,
  mcpValue,
  agentCliRunner,
  closeAgentIsolated,
  type AgentNormalClose,
} from './agent-v3-helpers'

interface Observation {
  step: string
  status: 'passed' | 'failed' | 'not-run'
  details?: unknown
}

test('V3 five-module runtime projection, persistent conversations and no-provider failure', async ({
  browserName,
}, testInfo) => {
  expect(browserName).toBe('chromium')
  test.setTimeout(300_000)
  const directory = await mkdtemp(join(ROOT, '.task/agent-v3-smoke-'))
  const observations: Observation[] = []
  const screenshots: string[] = []
  const diagnostics: { type: string; url?: string; message: string }[] = []
  const onDiagnostic = (event: { type: string; url?: string; message: string }) => {
    if (diagnostics.length < 100)
      diagnostics.push({
        ...event,
        message: event.message
          .replace(/wss?:\/\/[^\s"'<>]+/g, '[LOCAL DEBUG SOCKET REDACTED]')
          .slice(0, 2000),
      })
  }
  let launched: LaunchedApp | undefined
  let mcp: Client | undefined
  const report = {
    schemaVersion: 1,
    startedAt: new Date().toISOString(),
    verificationLevel: 'electron-integration-no-provider',
    launchMode: PACKAGED_EXECUTABLE ? 'packaged' : 'development',
    executablePath: PACKAGED_EXECUTABLE ? relative(ROOT, PACKAGED_EXECUTABLE) : null,
    checkpointUiRequested: process.env.NEUPROSE_E2E_CHECKPOINTS === '1',
    modelRequestsIssued: false,
    isolationDirectory: relative(ROOT, directory),
    observations,
    screenshots,
    diagnostics,
    status: 'running',
    finishedAt: '',
    error: undefined as string | undefined,
    normalCloses: [] as AgentNormalClose[],
  }
  const record = (step: string, details?: unknown) => {
    observations.push({ step, status: 'passed', details })
    console.log(`V3 smoke: ${step}`)
  }
  try {

    for (const kind of ['shell', ...KINDS]) {
      const entry = join(ROOT, `apps/${kind}/out/${kind === 'shell' ? 'main' : 'preload'}/index.js`)
      if (
        !existsSync(entry) ||
        !readFileSync(entry, 'utf8').includes('neuprose:runtime:invoke')
      ) {
        throw new Error(
          `Build the current ${kind} runtime bridge before running this acceptance smoke`,
        )
      }
    }
    const runCli = agentCliRunner(directory)
    const files = await fixtures(directory, runCli)
    const originalHashes = Object.fromEntries(
      await Promise.all(
        KINDS.map(async (kind) => [
          kind,
          createHash('sha256')
            .update(await readFile(files[kind]))
            .digest('hex'),
        ]),
      ),
    )
    const port = await freeMcpPort()
    launched = await launchIsolated(directory, files, port, { onDiagnostic })
    const isPackaged = await launched.app.evaluate(({ app }) => app.isPackaged)
    expect(isPackaged).toBe(Boolean(PACKAGED_EXECUTABLE))
    record('launched the requested isolated application mode', { isPackaged })
    const initial = new Map<AgentDocumentKind, AgentRuntimeSnapshot>()
    const retained = new Map<
      AgentDocumentKind,
      { documentId: string; conversationIds: string[]; selected: string; runId: string }
    >()
    const pages = new Map<AgentDocumentKind, Page>()
    for (const kind of KINDS) {
      await activate(launched.page, kind)
      const page = await editor(launched.app, kind)
      pages.set(kind, page)
      let lastAuthority: unknown
      await expect
        .poll(
          async () => {
            try {
              const reply = await invoke(page, { type: 'bootstrap' })
              lastAuthority = reply
              return snapshot(reply).document.revision !== 'unknown'
            } catch (error) {
              lastAuthority = error instanceof Error ? error.message : String(error)
              return false
            }
          },
          { timeout: 35_000 },
        )
        .toBe(true)
        .catch(async (error) => {
          const renderer = await page.evaluate(() => {
            const workspace = (window as unknown as { agentWorkspace?: Record<string, unknown> })
              .agentWorkspace
            return {
              url: location.href,
              rootText: document.querySelector('#root')?.textContent?.slice(0, 1500),
              editorText: document.querySelector('.ProseMirror')?.textContent?.slice(0, 1000),
              workspaceMethods: workspace ? Object.keys(workspace) : [],
            }
          })
          observations.push({
            step: `${kind}: authority failure renderer state`,
            status: 'failed',
            details: renderer,
          })
          throw new Error(
            `${kind} live authority did not become ready: ${JSON.stringify(lastAuthority)}`,
            { cause: error },
          )
        })
      const first = snapshot(await invoke(page, { type: 'bootstrap' }))
      expect(first.document.kind).toBe(kind)
      expect(first.runtime.state).toBe('unavailable')
      expect(first.document.documentId).toBeTruthy()
      expect(first.selectedConversationId).toBeTruthy()
      initial.set(kind, first)
      const panel = page.getByTestId('agent-runtime-panel')
      await expect(panel).toHaveAttribute('data-agent-module', kind)
      if (!(await panel.isVisible())) await page.getByRole('button', { name: 'Open AI assistant', exact: true }).click()
      await expect(panel).toBeVisible()
      record(`${kind}: live authority and actual V3 panel mounted`, {
        documentId: first.document.documentId,
        revision: first.document.revision,
      })
      let latest = first
      for (const suffix of ['A', 'B']) {
        const title = `Smoke ${kind} ${suffix}`
        const created = await invoke(page, { type: 'conversations.create', creationKey: `smoke-${kind}-${suffix}`, title })
        expect(created.ok).toBe(true)
        await expect.poll(async () => {
          latest = snapshot(await invoke(page, { type: 'bootstrap' }))
          return latest.conversations.find(item => item.conversationId === latest.selectedConversationId)?.title
        }).toBe(title)
      }
      const ids = latest.conversations.map((item) => item.conversationId)
      expect(new Set(ids).size).toBe(3)
      const selected = latest.selectedConversationId!
      const duplicate = await invoke(page, { type: 'conversations.create', creationKey: `smoke-${kind}-B`, title: `Smoke ${kind} B` })
      expect(duplicate.ok).toBe(true)
      const retryCreate = snapshot(await invoke(page, { type: 'bootstrap' }))
      expect(retryCreate.conversations).toHaveLength(3)
      expect(retryCreate.selectedConversationId).toBe(selected)
      const request = {
        type: 'run.start' as const,
        conversationId: selected,
        requestId: 'no-provider-request',
        prompt: 'Read the current public fixture and report its content.',
      }
      const started = await invoke(page, request)
      if (!started.ok || !started.runId) throw new Error(`Task admission failed for ${kind}`)
      const runId = started.runId
      expect(await invoke(page, request)).toMatchObject({ ok: true, runId })
      await expect
        .poll(
          async () =>
            snapshot(await invoke(page, { type: 'bootstrap' })).tasks.find(
              (task) => task.runId === runId,
            )?.status,
          { timeout: 30_000 },
        )
        .toBe('failed')
      const stopAcknowledgement = await invoke(page, { type: 'run.stop', conversationId: selected, runId })
      expect(stopAcknowledgement.ok).toBe(true)
      const stopped = snapshot(await invoke(page, { type: 'bootstrap' }))
      expect(stopped.tasks.find((task) => task.runId === runId)?.status).toBe('failed')
      expect(stopped.tasks.some((task) => task.status === 'completed')).toBe(false)
      retained.set(kind, {
        documentId: first.document.documentId,
        conversationIds: ids,
        selected,
        runId,
      })
      const screenshot = join(directory, `${kind}-v3.png`)
      await page.screenshot({ path: screenshot })
      screenshots.push(relative(ROOT, screenshot))
      record(
        `${kind}: three isolated conversations, idempotent admission and explicit missing-model failure`,
        { conversationIds: ids, selected, runId },
      )
      if (report.checkpointUiRequested) {
        const checkpoints = await invoke(page, {
          type: 'checkpoints.list',
          conversationId: selected,
        })
        expect(checkpoints.ok).toBe(true)
        await page.getByRole('button', { name: '文档检查点', exact: true }).click()
        const dialog = page.getByRole('dialog', { name: '文档检查点', exact: true })
        await expect(dialog).toBeVisible()
        await expect(dialog.getByText('当前会话暂无检查点', { exact: true })).toBeVisible()
        await expect(
          dialog.getByRole('button', { name: '恢复所选检查点', exact: true }),
        ).toBeDisabled()
        const checkpointScreenshot = join(directory, `${kind}-checkpoints.png`)
        await page.screenshot({ path: checkpointScreenshot })
        screenshots.push(relative(ROOT, checkpointScreenshot))
        await dialog.getByRole('button', { name: '关闭', exact: true }).click()
        await expect(dialog).toHaveCount(0)
        record(`${kind}: actual empty checkpoint dialog and host list response verified`)
      }
    }
    expect(new Set([...initial.values()].map((item) => item.document.documentId)).size).toBe(5)
    const skillSets = [...initial.values()].map((item) =>
      item.skills.map((skill) => `${skill.skillId}:${skill.hash}`).sort(),
    )
    for (const skills of skillSets.slice(1)) expect(skills).toEqual(skillSets[0])
    record('all five modules expose the same enabled Skill catalog', {
      skillCount: skillSets[0].length,
    })
    const docs = pages.get('docs')!
    const doc = retained.get('docs')!
    const other = retained.get('slides')!
    const denied = await invoke(docs, {
      type: 'conversations.select',
      conversationId: other.selected,
    })
    expect(denied.ok).toBe(false)
    expect(snapshot(await invoke(docs, { type: 'bootstrap' })).selectedConversationId).toBe(
      doc.selected,
    )
    const mismatch = await invoke(docs, {
      type: 'run.start',
      conversationId: doc.selected,
      requestId: 'no-provider-request',
      prompt: 'Changed content under the same request key.',
    })
    expect(mismatch).toMatchObject({ ok: false, error: { code: 'IDEMPOTENCY_MISMATCH' } })
    record('cross-document conversation selection and changed-payload retry are rejected')
    const cliStatus = await callCli(runCli, launched, [
      'agent',
      'status',
      files.docs,
      '--conversation',
      doc.selected,
      '--run-id',
      doc.runId,
    ])
    expect(cliStatus).toMatchObject({
      run: {
        runId: doc.runId,
        engine: 'dsh',
        status: 'failed',
        scope: { documentId: doc.documentId, conversationId: doc.selected },
      },
    })
    const cliStart = await callCli(runCli, launched, [
      'agent',
      'start',
      files.docs,
      '--conversation',
      doc.selected,
      '--request-id',
      'no-provider-request',
      '--prompt',
      'Read the current public fixture and report its content.',
    ])
    expect(cliStart.runId).toBe(doc.runId)
    mcp = new Client({ name: 'neuprose-v3-local-smoke', version: '1.0.0' })
    await mcp.connect(new StreamableHTTPClientTransport(new URL(`http://127.0.0.1:${port}/mcp`)))
    const names = (await mcp.listTools()).tools.map((tool) => tool.name)
    for (const name of [
      'agent_start',
      'agent_status',
      'agent_stop',
      'agent_history',
      'agent_conversations',
    ])
      expect(names).toContain(name)
    const mcpStatus = mcpValue(
      await mcp.callTool({
        name: 'agent_status',
        arguments: { document: files.docs, conversation: doc.selected, run_id: doc.runId },
      }),
    )
    expect(mcpStatus).toMatchObject({ run: { runId: doc.runId, engine: 'dsh', status: 'failed' } })
    const mcpStart = mcpValue(
      await mcp.callTool({
        name: 'agent_start',
        arguments: {
          document: files.docs,
          conversation: doc.selected,
          request_id: 'no-provider-request',
          prompt: 'Read the current public fixture and report its content.',
        },
      }),
    )
    expect(mcpStart.runId).toBe(doc.runId)
    await mcp.close()
    mcp = undefined
    record('sidebar, built CLI and app MCP resolve the same durable run')
    report.normalCloses.push(await closeAgentIsolated(launched))
    launched = undefined
    launched = await launchIsolated(directory, files, port, { onDiagnostic })
    for (const kind of KINDS) {
      await activate(launched.page, kind)
      const page = await editor(launched.app, kind)
      const current = snapshot(await invoke(page, { type: 'bootstrap' }))
      const expected = retained.get(kind)!
      expect(current.document.documentId).toBe(expected.documentId)
      expect(current.conversations.map((item) => item.conversationId).sort()).toEqual(
        [...expected.conversationIds].sort(),
      )
      expect(current.selectedConversationId).toBe(expected.selected)
      expect(current.tasks.find((task) => task.runId === expected.runId)?.status).toBe('failed')
      record(`${kind}: document identity, conversation selection and task state survive restart`)
    }
    report.normalCloses.push(await closeAgentIsolated(launched))
    launched = undefined
    for (const kind of KINDS)
      expect(
        createHash('sha256')
          .update(await readFile(files[kind]))
          .digest('hex'),
      ).toBe(originalHashes[kind])
    record('fixture bytes remain intact after no-provider task and isolated process shutdown')
    report.status = 'passed'
  } catch (error) {
    report.status = 'failed'
    report.error = error instanceof Error ? error.message : String(error)
    observations.push({ step: 'smoke failure', status: 'failed', details: report.error })
    throw error
  } finally {
    await mcp?.close().catch(() => {})
    let closeError: unknown
    if (launched) {
      try {
        report.normalCloses.push(await closeAgentIsolated(launched))
      } catch (error) {
        closeError = error
        report.status = 'failed'
        report.error = error instanceof Error ? error.message : String(error)
      }
    }
    report.finishedAt = new Date().toISOString()
    const evidenceDirectory = join(ROOT, 'docs/agent-ppt-implementation/evidence')
    await mkdir(evidenceDirectory, { recursive: true })
    const evidence = join(evidenceDirectory, `electron-v3-smoke-${randomUUID()}.json`)
    await writeFile(evidence, JSON.stringify(report, null, 2) + '\n')
    await testInfo.attach('agent-v3-electron-evidence', {
      path: evidence,
      contentType: 'application/json',
    })
    expect(closeError, 'The owned application must close normally').toBeUndefined()
  }
})
