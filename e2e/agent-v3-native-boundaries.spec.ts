import { test, expect, type Page } from '@playwright/test'
import type { Editor } from '@tiptap/core'
import { defaultAiSettings, resolveCustomEndpoints } from '@neuprose/ai-provider'
import { randomUUID } from 'node:crypto'
import { mkdir, mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { join, relative } from 'node:path'
import { buildDocx } from '../packages/docx-engine/tests/helpers/build-docx'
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
import {
  createAgentScriptedProvider,
  type AgentScriptedNativePlan,
} from './agent-v3-scripted-provider'
import {
  installNativeWriteProbe,
  nativeWriteProbe,
  releaseNativeWriteProbe,
  disposeNativeWriteProbe,
} from './agent-v3-native-probe'

const LEFT = 'HEAD 😀 | '
const SELECTED = '选中English😀片段'
const RIGHT = ' | 选中English😀片段 | TAIL 😀'
const OTHER = 'UNRELATED_PARAGRAPH_USER_CARET'
const REPLACEMENT = 'EDITED✅中🧭'
const USER_EDIT = 'USER_R_PLUS_ONE'
const RANGE = { from: 1 + LEFT.length, to: 1 + LEFT.length + SELECTED.length }

interface NativeDocumentView {
  text: string
  json: unknown
  selection: { from: number; to: number; text: string }
  prefix?: unknown
  suffix?: unknown
  rangeText?: string
}

async function nativeDocument(
  page: Page,
  range?: { from: number; to: number },
): Promise<NativeDocumentView> {
  return page.evaluate((selected) => {
    const ed = (window as unknown as { __aidocs?: { editor?: Editor } }).__aidocs?.editor
    if (!ed) throw new Error('The real Docs editor is unavailable')
    const authored = (value: unknown): unknown => {
      if (Array.isArray(value)) return value.map(authored)
      if (!value || typeof value !== 'object') return value
      const copy = { ...value } as Record<string, unknown>
      if (copy.attrs && typeof copy.attrs === 'object') {
        const attrs = { ...copy.attrs } as Record<string, unknown>
        delete attrs.aiChanged
        copy.attrs = attrs
      }
      return Object.fromEntries(Object.entries(copy).map(([key, item]) => [key, authored(item)]))
    }
    const doc = ed.state.doc
    const { from, to } = ed.state.selection
    return {
      text: doc.textBetween(0, doc.content.size, '\n'),
      json: authored(doc.toJSON()),
      selection: { from, to, text: doc.textBetween(from, to, '\n') },
      ...(selected
        ? {
            prefix: authored(doc.slice(0, selected.from).content.toJSON()),
            suffix: authored(doc.slice(selected.to).content.toJSON()),
            rangeText: doc.textBetween(selected.from, selected.to, '\n'),
          }
        : {}),
    }
  }, range)
}

async function browserSelect(page: Page, text: string, collapse = false): Promise<{ x: number; y: number }> {
  const { point, ...selected } = await page.evaluate(
    ({ value, collapsed }) => {
      const root = document.querySelector<HTMLElement>('.editor-scroll .ProseMirror')
      if (!root) throw new Error('No actual Docs body editor exists')
      root.focus()
      const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
      const runs: { node: Node; from: number; to: number }[] = []
      let bodyText = ''
      let node: Node | null
      while ((node = walker.nextNode())) {
        const text = node.textContent ?? ''
        if (!text.length) continue
        runs.push({ node, from: bodyText.length, to: bodyText.length + text.length })
        bodyText += text
      }
      const offset = bodyText.indexOf(value)
      if (offset < 0)
        throw new Error(`The actual body does not contain ${value}; text=${bodyText.slice(0, 500)}`)
      const end = offset + value.length
      const first = runs.find((run) => run.from <= offset && offset < run.to)
      const last = runs.find((run) => run.from < end && end <= run.to)
      if (!first || !last) throw new Error('The browser text range has no exact node boundaries')
      const range = document.createRange()
      range.setStart(first.node, offset - first.from)
      range.setEnd(last.node, end - last.from)
      if (collapsed) range.collapse(false)
      const selection = window.getSelection()
      if (!selection) throw new Error('No browser selection exists')
      selection.removeAllRanges()
      selection.addRange(range)
      const ed = (window as unknown as { __aidocs?: { editor?: Editor } }).__aidocs?.editor
      if (!ed) throw new Error('No native Docs selection mapper exists')
      const box = range.getBoundingClientRect()
      return {
        text: selection.toString(),
        from: ed.view.posAtDOM(range.startContainer, range.startOffset),
        to: ed.view.posAtDOM(range.endContainer, range.endOffset),
        point: { x: box.left + box.width / 2, y: box.top + box.height / 2 },
      }
    },
    { value: text, collapsed: collapse },
  )
  expect(selected.text).toBe(collapse ? '' : text)
  await expect.poll(async () => (await nativeDocument(page)).selection).toEqual(selected)
  return point
}

async function createNativeDocx(path: string): Promise<void> {
  await writeFile(
    path,
    await buildDocx({
      bodyXml:
        '<w:p><w:r><w:rPr><w:b/><w:color w:val="B00020"/></w:rPr>' +
        `<w:t xml:space="preserve">${LEFT}</w:t></w:r>` +
        '<w:r><w:rPr><w:i/><w:color w:val="1248A0"/></w:rPr>' +
        `<w:t xml:space="preserve">${SELECTED}</w:t></w:r>` +
        '<w:r><w:rPr><w:u w:val="single"/><w:color w:val="147034"/></w:rPr>' +
        `<w:t xml:space="preserve">${RIGHT}</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>${OTHER}</w:t></w:r></w:p>`,
    }),
  )
}

const scenarios = [
  {
    row: 'A02',
    title: 'V3 A02 actual UTF-16 Send range survives caret movement and rejects an outside edit',
    heldTool: 'replace_selection',
    prompt: 'V3_UTF16_SELECTED Only edit the selected text. 只修改所选内容。',
    plan: {
      marker: 'V3_UTF16_SELECTED',
      goal: 'utf16-selected-range',
      tools: [
        { name: 'get_document_context', input: {} },
        { name: 'read_blocks', input: { startBlockIndex: 0, endBlockIndex: 0 } },
        { name: 'replace_selection', input: { html: REPLACEMENT } },
        { name: 'read_blocks', input: { startBlockIndex: 0, endBlockIndex: 0 } },
        {
          name: 'replace_blocks',
          input: {
            startBlockIndex: 0,
            endBlockIndex: 0,
            html: '<p>A02_OUTSIDE_MUST_NOT_COMMIT</p>',
          },
        },
      ],
      completionText: 'A02_NATIVE_SELECTION_FLOW_SETTLED',
    } satisfies AgentScriptedNativePlan,
  },
  {
    row: 'A03',
    title: 'V3 A03 a real same-paragraph user edit rejects the intact old native proposal',
    heldTool: 'replace_blocks',
    prompt: 'V3_R1_CONFLICT Replace the first live paragraph with the scripted replacement.',
    plan: {
      marker: 'V3_R1_CONFLICT',
      goal: 'same-paragraph-revision-conflict',
      tools: [
        { name: 'get_document_context', input: {} },
        { name: 'read_blocks', input: { startBlockIndex: 0, endBlockIndex: 0 } },
        {
          name: 'replace_blocks',
          input: {
            startBlockIndex: 0,
            endBlockIndex: 0,
            html: '<p>A03_OLD_PROPOSAL_MUST_NOT_COMMIT</p>',
          },
        },
        { name: 'read_blocks', input: { startBlockIndex: 0, endBlockIndex: 0 } },
      ],
      completionText: 'A03_REREAD_USER_STATE_PRESERVED_NO_NEW_WRITE',
      completionVerification: { finalToolText: USER_EDIT, earlierToolError: 'REVISION_CONFLICT' },
    } satisfies AgentScriptedNativePlan,
  },
] as const

for (const scenario of scenarios) {
  test(scenario.title, async ({ browserName }, testInfo) => {
    expect(browserName).toBe('chromium')
    test.setTimeout(180_000)
    const directory = await mkdtemp(join(ROOT, `.task/agent-v3-native-${scenario.row}-`))
    const model = createAgentScriptedProvider({ nativePlans: [scenario.plan] })
    let launched: LaunchedApp | undefined
    let docs: Page | undefined
    let expectedUserState: NativeDocumentView | undefined
    const observations: { step: string; detail?: unknown }[] = []
    const diagnostics: { type: string; url?: string; message: string }[] = []
    const report = {
      schemaVersion: 1,
      acceptanceRow: scenario.row,
      startedAt: new Date().toISOString(),
      verificationLevel: 'electron-and-real-dsh-native-tools-with-local-scripted-provider',
      launchMode: PACKAGED_EXECUTABLE ? 'packaged' : 'development',
      externalModelServiceUsed: false,
      status: 'running',
      observations,
      diagnostics,
      normalClose: undefined as AgentNormalClose | undefined,
      error: undefined as string | undefined,
    }
    const record = (step: string, detail?: unknown) => {
      observations.push({ step, ...(detail === undefined ? {} : { detail }) })
      console.log(`V3 ${scenario.row}: ${step}`)
    }
    const screenshot = async (label: string) => {
      const path = join(directory, `${label}.png`)
      await docs!.screenshot({ path, animations: 'disabled' })
      await testInfo.attach(`${scenario.row}-${label}`, { path, contentType: 'image/png' })
      record(`screenshot ${label}`, relative(ROOT, path))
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
      await createNativeDocx(files.docs)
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
      docs = await editor(launched.app, 'docs')
      await expect
        .poll(async () => snapshot(await invoke(docs!, { type: 'bootstrap' })).document.revision, {
          timeout: 35_000,
        })
        .not.toBe('unknown')
      await docs.evaluate(() => document.fonts.ready)
      await expect(docs.locator('.editor-scroll .ProseMirror')).toContainText(OTHER)
      const panel = docs.getByTestId('agent-runtime-panel')
      await expect(panel).toHaveAttribute('data-agent-module', 'docs')
      if (!(await panel.isVisible())) await docs.getByRole('button', { name: 'Open AI assistant', exact: true }).click()
      await expect(panel).toBeVisible()
      const initial = snapshot(await invoke(docs, { type: 'bootstrap' }))
      const sourceConversation = initial.selectedConversationId!
      const before = await nativeDocument(docs, RANGE)
      expect(before.text).toBe(`${LEFT}${SELECTED}${RIGHT}\n${OTHER}`)
      expect(JSON.stringify(before.prefix)).toContain('bold')
      expect(JSON.stringify(before.suffix)).toContain('underline')
      await installNativeWriteProbe(
        launched.app,
        scenario.heldTool,
        scenario.row === 'A03' ? USER_EDIT : undefined,
      )
      const point = await browserSelect(docs, SELECTED, scenario.row === 'A03')
      const quote = panel.locator('.ai-v3-composer-quote')
      await expect(quote).toHaveCount(0)
      if (scenario.row === 'A02') {
        const selection = (await nativeDocument(docs)).selection
        expect(selection).toEqual({ ...RANGE, text: SELECTED })
        expect(selection.to - selection.from).toBe(SELECTED.length)
        expect(SELECTED.length).toBeGreaterThan(Array.from(SELECTED).length)
        await docs.mouse.click(point.x, point.y, { button: 'right' })
        await docs.getByRole('menuitem', { name: /^(Insert into chat|插入到对话|插入到對話)$/ }).click()
        await expect(quote).toContainText(SELECTED)
        await expect(quote).not.toContainText(OTHER)
        record('the user inserted the exact browser and native UTF-16 selection into the conversation', selection)
      }
      await panel.locator('.ai-v3-textarea').fill(scenario.prompt)
      await screenshot('before-send')
      await panel.getByTestId('agent-send').click()
      await expect.poll(() => model.observations).toContainEqual({
        goal: scenario.plan.goal, tool: scenario.heldTool, stage: 'requested',
      })
      await expect
        .poll(async () => (await nativeWriteProbe(launched!.app)).held, { timeout: 35_000 })
        .toBe(1)
      const held = (await nativeWriteProbe(launched.app)).writes.find(
        (item) => item.tool === scenario.heldTool,
      )!
      expect(held.runId).toBeTruthy()
      expect(held.operationId).toBeTruthy()
      expect(held.expectedRevision).toBeTruthy()
      record('the actual trusted native envelope is held intact', held)

      if (scenario.row === 'A02') {
        await browserSelect(docs, OTHER, true)
        const moved = (await nativeDocument(docs)).selection
        expect(moved.from).toBe(moved.to)
        expect(moved.from).toBeGreaterThan(RANGE.to)
        expect((await nativeDocument(docs)).json).toEqual(before.json)
        record('the browser caret moved to another paragraph after Send without editing', moved)
        await screenshot('caret-moved')
        await releaseNativeWriteProbe(launched.app)
        await expect
          .poll(
            async () =>
              (await nativeWriteProbe(launched!.app)).writes.find(
                (item) => item.tool === 'replace_selection',
              )?.ok,
            { timeout: 35_000 },
          )
          .toBe(true)
        await expect
          .poll(
            async () =>
              (await nativeWriteProbe(launched!.app)).writes.find(
                (item) => item.tool === 'replace_blocks',
              )?.errorCode,
            { timeout: 35_000 },
          )
          .toBe('CAPABILITY_DENIED')
        const after = await nativeDocument(docs, {
          from: RANGE.from,
          to: RANGE.from + REPLACEMENT.length,
        })
        expect(after.rangeText).toBe(REPLACEMENT)
        expect(after.text).toBe(`${LEFT}${REPLACEMENT}${RIGHT}\n${OTHER}`)
        expect(after.prefix).toEqual(before.prefix)
        expect(after.suffix).toEqual(before.suffix)
        expect(after.text.match(/选中English😀片段/g)).toHaveLength(1)
        expect(after.text).not.toContain('A02_OUTSIDE_MUST_NOT_COMMIT')
        const rejected = (await nativeWriteProbe(launched.app)).writes.find(
          (item) => item.tool === 'replace_blocks',
        )!
        expect(rejected.sideEffect).toBe('none')
        record(
          'the frozen UTF-16 target changed while every outside native run and format stayed equal',
          {
            selected: after.rangeText,
            prefixUnchanged: true,
            suffixUnchanged: true,
            rejected,
          },
        )
      } else {
        const atR = snapshot(await invoke(docs, { type: 'bootstrap' })).document.revision
        expect(held.expectedRevision).toBe(atR)
        await browserSelect(docs, 'TAIL 😀', true)
        await docs.keyboard.insertText(USER_EDIT)
        await expect.poll(async () => (await nativeDocument(docs!)).text).toContain(USER_EDIT)
        const userState = await nativeDocument(docs)
        expectedUserState = userState
        expect(userState.text).toBe(`${LEFT}${SELECTED}${RIGHT}${USER_EDIT}\n${OTHER}`)
        const atR1 = snapshot(await invoke(docs, { type: 'bootstrap' })).document.revision
        expect(atR1).not.toBe(atR)
        record('real user input changed the same paragraph from R to R+1 before old delivery', {
          proposalRevision: held.expectedRevision,
          userRevision: atR1,
        })
        await screenshot('user-r-plus-one')

        await releaseNativeWriteProbe(launched.app)
        await expect
          .poll(
            async () =>
              (await nativeWriteProbe(launched!.app)).writes.find(
                (item) => item.requestId === held.requestId,
              )?.errorCode,
            { timeout: 35_000 },
          )
          .toBe('REVISION_CONFLICT')
        const rejected = (await nativeWriteProbe(launched.app)).writes.find(
          (item) => item.requestId === held.requestId,
        )!
        expect(rejected.expectedRevision).toBe(atR)
        expect(rejected.sideEffect).toBe('none')
        const after = await nativeDocument(docs)
        expect(after.json).toEqual(userState.json)
        expect(after.text).toBe(userState.text)
        expect(after.text).not.toContain('A03_OLD_PROPOSAL_MUST_NOT_COMMIT')
        record(
          'the original proposal returned REVISION_CONFLICT and preserved all user R+1 content',
          rejected,
        )
        await expect
          .poll(
            async () =>
              (await nativeWriteProbe(launched!.app)).reads.some(
                (read) =>
                  read.tool === 'read_blocks' &&
                  read.runId === held.runId &&
                  read.requestSequence > rejected.responseSequence! &&
                  read.ok === true &&
                  read.responseContainsExpectedText === true,
              ),
            { timeout: 35_000 },
          )
          .toBe(true)
        const reread = (await nativeWriteProbe(launched.app)).reads.find(
          (read) =>
            read.tool === 'read_blocks' &&
            read.runId === held.runId &&
            read.requestSequence > rejected.responseSequence!,
        )!
        expect(reread.responseSequence).toBeGreaterThan(reread.requestSequence)
        record(
          'a new real native read after the exact conflict response confirms the user R+1 text',
          {
            conflictRequestId: rejected.requestId,
            conflictResponseSequence: rejected.responseSequence,
            reread,
          },
        )
        await expect
          .poll(
            () =>
              model.observations.some(
                (event) =>
                  event.goal === scenario.plan.goal &&
                  event.stage === 'post-conflict-read-confirmed-user-state-no-new-write',
              ),
            { timeout: 35_000 },
          )
          .toBe(true)
      }
      await expect
        .poll(
          async () => {
            const result = await callCli(runCli, launched!, [
              'agent',
              'status',
              files.docs,
              '--conversation',
              sourceConversation,
              '--run-id',
              held.runId!,
            ])
            return (result.run as { status: string }).status
          },
          { timeout: 35_000 },
        )
        .toBe('partial')
      record(
        'the intentional rejected write remains visible as a partial task',
        await nativeWriteProbe(launched.app),
      )
      if (scenario.row === 'A03') {
        const finalProbe = await nativeWriteProbe(launched.app)
        expect(finalProbe.writes).toHaveLength(1)
        const finalState = await nativeDocument(docs)
        expect(finalState.json).toEqual(expectedUserState!.json)
        expect(finalState.text).toBe(expectedUserState!.text)
        const history = snapshot(
          await invoke(docs, { type: 'history', conversationId: sourceConversation, limit: 100 }),
        )
        expect(
          history.messages.some(
            (message) =>
              message.role === 'assistant' &&
              message.text.includes('A03_REREAD_USER_STATE_PRESERVED_NO_NEW_WRITE'),
          ),
        ).toBe(true)
        const ledger = JSON.parse(
          await readFile(
            join(launched.userDataDir, 'agent-control/runtime-ledger.v1.json'),
            'utf8',
          ),
        ) as {
          events: {
            eventId: string
            cursor: string
            runId: string
            kind: string
            payload: {
              stage?: string
              toolName?: string
              toolCallId?: string
              error?: { code?: string }
              result?: unknown
            }
          }[]
        }
        const events = ledger.events.filter(
          (event) => event.runId === held.runId && event.kind === 'tool',
        )
        const failedAt = events.findIndex(
          (event) =>
            event.payload.stage === 'failed' &&
            event.payload.toolName === 'replace_blocks' &&
            event.payload.error?.code === 'REVISION_CONFLICT',
        )
        expect(failedAt).toBeGreaterThanOrEqual(0)
        const rereadAt = events.findIndex(
          (event, index) =>
            index > failedAt &&
            event.payload.stage === 'completed' &&
            event.payload.toolName === 'read_blocks' &&
              JSON.stringify(event.payload.result ?? null).includes(USER_EDIT),
        )
        expect(rereadAt).toBeGreaterThan(failedAt)
        expect(`${held.runId}:${events[failedAt]!.payload.toolCallId}`).toBe(held.operationId)
        record(
          'the real provider re-read user R+1, declined any new write, and retained a partial task',
          {
            writeCount: finalProbe.writes.length,
            decision: 'A03_REREAD_USER_STATE_PRESERVED_NO_NEW_WRITE',
            actualEventOrder: [events[failedAt]!, events[rereadAt]!].map((event) => ({
              eventId: event.eventId,
              cursor: event.cursor,
              toolCallId: event.payload.toolCallId,
              tool: event.payload.toolName,
              stage: event.payload.stage,
            })),
          },
        )
      }
      await screenshot('final-native-state')
      report.status = 'passed'
    } catch (error) {
      report.status = 'failed'
      report.error = error instanceof Error ? error.message : String(error)
      throw error
    } finally {
      let closeError: unknown
      if (launched) {
        await boundedAgentOperation(
          disposeNativeWriteProbe(launched.app),
          'Native probe cleanup',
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
      const evidence = join(ROOT, 'docs/agent-ppt-implementation/evidence')
      await mkdir(evidence, { recursive: true })
      const path = join(evidence, `electron-v3-native-${scenario.row}-${randomUUID()}.json`)
      await writeFile(
        path,
        JSON.stringify(
          {
            ...report,
            providerObservations: model.observations,
            profile: relative(ROOT, directory),
            finishedAt: new Date().toISOString(),
          },
          null,
          2,
        ) + '\n',
      )
      await testInfo.attach(`agent-v3-native-${scenario.row}-evidence`, {
        path,
        contentType: 'application/json',
      })
      expect(closeError, 'The owned application must close normally').toBeUndefined()
      if (launched)
        expect(report.normalClose).toMatchObject({
          appClosed: true,
          launcherExitCode: 0,
          launcherSignalCode: null,
          forceTerminationUsed: false,
        })
    }
  })
}
