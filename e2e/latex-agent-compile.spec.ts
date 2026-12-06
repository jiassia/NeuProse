import { defaultAiSettings, resolveCustomEndpoints } from '@neuprose/ai-provider'
import { expect, test, type ElectronApplication, type Page } from '@playwright/test'
import { PDFDocument } from 'pdf-lib'
import { copyFile, cp, mkdir, mkdtemp, readFile, realpath, rm, writeFile } from 'node:fs/promises'
import { createServer } from 'node:http'
import type { AddressInfo } from 'node:net'
import { tmpdir } from 'node:os'
import { basename, dirname, join } from 'node:path'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from './helpers'

const PREFIX = 'neuprose-latex-agent-e2e-'
const PROMPT = '写一个论文封面'
const SELECTION_PROMPT = '只修改选中的段落'
const ORIGINAL = [
  '\\documentclass{article}',
  '\\begin{document}',
  'Original manuscript.',
  '\\end{document}',
  '',
].join('\n')
const COVER = [
  '\\documentclass[fontset=fandol]{ctexart}',
  '\\begin{document}',
  '\\begin{titlepage}',
  '\\centering',
  '{\\LARGE 学位论文封面\\par}',
  '\\vspace{2cm}',
  '{\\Large CAPSTONE2026\\par}',
  '\\end{titlepage}',
  '\\end{document}',
  '',
].join('\n')
const UPDATED_COVER = COVER.replace(
  '\\end{titlepage}',
  '{\\small LATEST2026\\par}\n\\end{titlepage}',
)
const INVALID_COVER = UPDATED_COVER.replace(
  '\\end{document}',
  '\\NeuproseUndefinedCommand\n\\end{document}',
)

interface ModelRequest {
  stream?: boolean
  messages: { role: string; content: unknown; tool_call_id?: string }[]
  tools?: { function?: { name: string } }[]
}

async function fixture() {
  const root = await mkdtemp(join(tmpdir(), PREFIX))
  const profile = join(root, 'profile')
  const project = join(root, 'project')
  await mkdir(profile)
  await mkdir(project)
  return { root, profile, project, auth: join(root, 'auth') }
}

async function model(options: { held?: number[]; replacement?: string; twoEdits?: boolean } = {}) {
  const requests: ModelRequest[] = []
  const toolResults: string[] = []
  const receivedToolIds = new Set<string>()
  const closedRequests = new Set<number>()
  const gates = new Map((options.held ?? []).map((index) => [index, Promise.withResolvers<void>()]))
  const server = createServer(async (request, response) => {
    if (request.method === 'GET' && request.url === '/v1/models') {
      response.writeHead(200, { 'Content-Type': 'application/json' }).end(JSON.stringify({
        data: [{ id: 'latex-fixture-model', object: 'model' }],
      }))
      return
    }
    if (request.method !== 'POST' || request.url !== '/v1/chat/completions') {
      response.writeHead(404).end()
      return
    }
    try {
      const chunks: Buffer[] = []
      let bytes = 0
      for await (const chunk of request) {
        const buffer = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk)
        bytes += buffer.length
        if (bytes > 256 * 1024) {
          response.writeHead(413).end()
          return
        }
        chunks.push(buffer)
      }
      const payload = JSON.parse(Buffer.concat(chunks).toString('utf8')) as ModelRequest
      if (payload.stream !== true) {
        response.writeHead(200, { 'Content-Type': 'application/json' }).end(JSON.stringify({
          id: 'latex-cover-fixture-title', created: 1, model: 'latex-fixture-model', object: 'chat.completion',
          choices: [{ index: 0, message: { role: 'assistant', content: 'LaTeX Task' }, finish_reason: 'stop' }],
        }))
        return
      }
      const latestUser = payload.messages.findLastIndex(isRealUserMessage)
      if (latestUser < 0) throw new Error('The configured model did not receive a user message')
      const results = payload.messages.slice(latestUser + 1).filter((message) => message.role === 'tool')
      if (results.length === 0) {
        requests.push(payload)
        const index = requests.length
        response.once('close', () => closedRequests.add(index))
        await gates.get(index)?.promise
      }
      if (response.destroyed) return
      const id = `latex-cover-fixture-${requests.length}-${results.length}`
      const emit = (delta: unknown, finish_reason: string | null = null) => response.write(`data: ${JSON.stringify({
        id, created: 1, model: 'latex-fixture-model', object: 'chat.completion.chunk', choices: [{ index: 0, delta, finish_reason }],
      })}\n\n`)
      if (results.length > 0) {
        for (const message of results) if (message.tool_call_id) receivedToolIds.add(message.tool_call_id)
        const report = JSON.stringify(results.at(-1)?.content)
        toolResults.push(report)
        response.writeHead(200, { 'Content-Type': 'text/event-stream', 'Cache-Control': 'no-cache' })
        if (options.twoEdits && results.length === 1 && !/CAPABILITY_DENIED|REVISION_CONFLICT|HANDLE_STALE|HOST_EPOCH_STALE|WRITE_EPOCH_REVOKED/.test(report)) {
          if (!payload.tools?.some((tool) => tool.function?.name === 'latex_patch_source')) throw new Error('Missing live patch tool')
          emit({ role: 'assistant' })
          emit({ tool_calls: [{ index: 0, id: 'latex-edit-followup', type: 'function', function: {
            name: 'latex_patch_source', arguments: JSON.stringify({ patches: [{ oldText: 'CAPSTONE2026', newText: 'REVISED2026' }] }),
          } }] })
          emit({}, 'tool_calls')
        } else {
          emit({ role: 'assistant', content: /CAPABILITY_DENIED|REVISION_CONFLICT|HANDLE_STALE|HOST_EPOCH_STALE|WRITE_EPOCH_REVOKED/.test(report) ? `Edit rejected: ${report}` : 'The LaTeX tool finished.' })
          emit({}, 'stop')
        }
      } else {
        const hasSelection = requestInput(payload).includes('Original manuscript.')
        const name = hasSelection ? 'latex_insert_at_cursor' : 'latex_replace_document'
        if (!payload.tools?.some((tool) => tool.function?.name === name)) throw new Error(`Missing live tool: ${name}`)
        const content = options.replacement ?? COVER
        const args = hasSelection ? { text: content, replaceSelection: true } : { content }
        response.writeHead(200, { 'Content-Type': 'text/event-stream', 'Cache-Control': 'no-cache' })
        emit({ role: 'assistant' })
        emit({ tool_calls: [{ index: 0, id: `latex-edit-${requests.length}`, type: 'function', function: { name, arguments: JSON.stringify(args) } }] })
        emit({}, 'tool_calls')
      }
      response.end('data: [DONE]\n\n')
    } catch {
      if (!response.destroyed) response.writeHead(400).end()
    }
  })
  await new Promise<void>((resolve, reject) =>
    server.once('error', reject).listen(0, '127.0.0.1', resolve),
  )
  return {
    requests,
    toolResults,
    receivedToolIds,
    closedRequests,
    port: (server.address() as AddressInfo).port,
    release(index: number) {
      gates.get(index)?.resolve()
    },
    async close() {
      for (const gate of gates.values()) gate.resolve()
      server.closeAllConnections()
      await new Promise<void>((resolve) => server.close(() => resolve()))
    },
  }
}

async function configureModel(profile: string, port: number) {
  const settings = defaultAiSettings()
  settings.provider = 'custom'
  settings.providers.custom = {
    apiKey: 'loopback-fixture-only',
    model: 'latex-fixture-model',
    baseUrl: 'http://127.0.0.1:' + port + '/v1',
    profile: { api: 'openai-compatible', modelProfiles: [{ id: 'latex-fixture-model' }] },
  }
  await writeFile(
    join(profile, 'ai-settings.json'),
    JSON.stringify(resolveCustomEndpoints(settings)),
  )
}

async function launchFixture(
  data: Awaited<ReturnType<typeof fixture>>,
  name: string,
  openFile: string,
) {
  return launchShell({
    onboardingSeen: true,
    userDataDir: data.profile,
    settings: { commandMode: 'full', restoreLastSession: false },
    env: {
      NEUPROSE_AUTH_DIR: data.auth,
      NEUPROSE_AUDIT_LOG: 'off',
      NEUPROSE_LATEX_DISABLE_AUTO_DISCOVERY: '1',
    },
    videoDir: name,
    openFile,
  })
}

async function clean(root: string, launched: LaunchedApp | undefined, name: string) {
  try {
    if (launched) await closeAndSaveVideo(launched, name)
  } finally {
    const target = await realpath(root)
    if (dirname(target) !== (await realpath(tmpdir())) || !basename(target).startsWith(PREFIX)) {
      throw new Error('Refusing to remove a path outside the isolated LaTeX test fixture')
    }
    await rm(target, { recursive: true, force: true, maxRetries: 8, retryDelay: 250 })
  }
}

async function dismissMissingCompiler(page: Page) {
  if (process.platform !== 'win32') return
  const dialog = page.getByRole('dialog', { name: 'Configure TeX Live' })
  await expect(dialog).toBeVisible()
  await dialog.getByRole('button', { name: 'Later' }).click()
  await expect(dialog).toHaveCount(0)
}

async function openAgent(page: Page) {
  const toggle = page.getByTestId('agent-toggle')
  await expect(toggle).toBeVisible()
  if ((await toggle.getAttribute('aria-pressed')) === 'false') await toggle.click()
  const panel = page.getByTestId('agent-runtime-panel')
  await expect(panel.locator('.ai-v3-textarea')).toBeVisible()
  return panel
}

async function sourceText(page: Page) {
  return page
    .locator('.cm-content')
    .evaluate((editor) => {
      // CodeMirror virtualizes its DOM; its live document is the authoritative buffer.
      const tile = (editor as unknown as { cmTile?: { view?: { state: { doc: { toString(): string } } } } }).cmTile
      if (!tile?.view) throw new Error('CodeMirror document is unavailable')
      return tile.view.state.doc.toString()
    })
}

async function sendRequest(page: Page, text = PROMPT) {
  const panel = await openAgent(page)
  await panel.locator('.ai-v3-textarea').fill(text)
  await panel.getByTestId('agent-send').click()
  return panel
}

async function clickRibbonControl(page: Page, id: string, group: string) {
  const control = page.getByTestId(id)
  if (!(await control.isVisible())) {
    const trigger = page.locator('.np-rg-trigger').filter({ hasText: group }).first()
    if (await trigger.isVisible()) await trigger.click()
    else {
      await page.getByTestId('ribbon-overflow-more').click()
      await page.getByRole('menuitem', { name: group, exact: true }).click()
    }
  }
  await control.click()
}

function messageText(content: unknown): string {
  return typeof content === 'string' ? content : JSON.stringify(content) ?? ''
}

function isRealUserMessage(message: ModelRequest['messages'][number]): boolean {
  if (message.role !== 'user') return false
  const text = messageText(message.content)
  return text.includes(PROMPT) || text.includes(SELECTION_PROMPT)
}

function requestInput(request: ModelRequest) {
  const user = request.messages.findLast(isRealUserMessage)
  if (!user) throw new Error('The configured model did not receive a user message')
  return messageText(user.content)
}

async function saveSource(page: Page, source: string, expected: string) {
  try {
    await expect(page.locator('.status-bar')).toContainText('Unsaved')
    const save = page.locator('.ribbon-tabs').getByRole('button', { name: 'Save', exact: true })
    await expect(save).toBeEnabled()
    await save.click()
    await expect.poll(() => readFile(source, 'utf8')).toBe(expected)
    await expect(page.locator('.status-bar')).toContainText('Saved')
  } catch (error) {
    const ui = await page
      .evaluate(() => ({
        activeElement: document.activeElement?.outerHTML,
        status: document.querySelector('.status-bar')?.textContent,
        notice: document.querySelector('.notice')?.textContent,
        conflict: document.querySelector('.conflict')?.textContent,
        build: document.querySelector('[data-testid="latex-build-status"]')?.textContent,
        saveDisabled: document.querySelector<HTMLButtonElement>(
          '.ribbon-tabs button[aria-label="Save"]',
        )?.disabled,
        source: [...document.querySelectorAll('.cm-content .cm-line')]
          .map((line) => line.textContent ?? '')
          .join('\n'),
      }))
      .catch((failure: unknown) => ({ diagnosticError: String(failure) }))
    await test.info().attach('latex-save-ui.json', {
      body: JSON.stringify(
        {
          sourcePath: source,
          diskContent: await readFile(source, 'utf8').catch((failure: unknown) => String(failure)),
          ui,
        },
        null,
        2,
      ),
      contentType: 'application/json',
    })
    await page
      .screenshot({ path: test.info().outputPath('latex-save-failure.png') })
      .catch(() => {})
    throw error
  }
}

async function chooseDirectory(app: ElectronApplication, page: Page, path: string) {
  await app.evaluate(({ dialog }, selected) => {
    dialog.showOpenDialog = (async () => ({
      canceled: false,
      filePaths: [selected],
    })) as typeof dialog.showOpenDialog
  }, path)
  await page.getByRole('button', { name: 'Open folder', exact: true }).click()
}

async function quoteOriginalLine(page: Page) {
  const line = page.locator('.cm-line').filter({ hasText: 'Original manuscript.' })
  await line.click()
  await page.keyboard.press('Home')
  await page.keyboard.press('Shift+End')
  await expect(page.locator('.ai-v3-composer-quote-excerpt')).toHaveCount(0)
  await line.click({ button: 'right', position: { x: 12, y: 8 } })
  await page.getByTestId('latex-insert-selection-chat').click()
}

test('missing TeX Live prompts on open and offers a native folder picker', async () => {
  test.skip(process.platform !== 'win32', 'TeX Live discovery is available on Windows')
  const data = await fixture()
  const source = join(data.project, 'empty.tex')
  let launched: LaunchedApp | undefined
  try {
    await writeFile(source, '')
    launched = await launchFixture(data, 'latex-compiler-missing', source)
    const page = await waitForPageWithUrl(launched.app, '://latex/')
    const dialog = page.getByRole('dialog', { name: 'Configure TeX Live' })
    await expect(dialog).toBeVisible()
    await expect(dialog.getByRole('button', { name: 'Later' })).toBeVisible()
    await launched.app.evaluate(({ dialog: nativeDialog }) => {
      const state = globalThis as unknown as { __latexPickerProperties: string[][] }
      state.__latexPickerProperties = []
      nativeDialog.showOpenDialog = (async (...args: unknown[]) => {
        const options = args[args.length - 1] as Electron.OpenDialogOptions
        state.__latexPickerProperties.push(options.properties ?? [])
        return { canceled: true, filePaths: [] }
      }) as typeof nativeDialog.showOpenDialog
    })
    await dialog.getByRole('button', { name: 'Choose TeX Live' }).click()
    await expect
      .poll(() =>
        launched!.app.evaluate(() => {
          const state = globalThis as unknown as { __latexPickerProperties: string[][] }
          return state.__latexPickerProperties
        }),
      )
      .toEqual([['openDirectory']])
    await expect(dialog).toHaveCount(0)
    await expect(page.locator('.cm-content')).toBeVisible()
    await page.getByTestId('latex-compiler-setup').click()
    await expect
      .poll(() =>
        launched!.app.evaluate(() => {
          const state = globalThis as unknown as { __latexPickerProperties: string[][] }
          return state.__latexPickerProperties.length
        }),
      )
      .toBe(2)
  } finally {
    await clean(data.root, launched, 'latex-compiler-missing')
  }
})

test('LaTeX Agent writes an empty file directly, supports one undo, and saves', async () => {
  test.setTimeout(120_000)
  const data = await fixture()
  const provider = await model()
  const source = join(data.project, 'empty.tex')
  let launched: LaunchedApp | undefined
  try {
    await configureModel(data.profile, provider.port)
    await writeFile(source, '')
    launched = await launchFixture(data, 'latex-agent-direct-empty', source)
    const page = await waitForPageWithUrl(launched.app, '://latex/')
    await dismissMissingCompiler(page)
    await expect.poll(() => sourceText(page)).toBe('')
    const panel = await sendRequest(page)
    try {
      await expect.poll(() => sourceText(page), { timeout: 60_000 }).toBe(COVER)
    } catch (error) {
      // The provider and source in this fixture contain only synthetic test data.
      console.info('[latex-agent-fixture]', JSON.stringify({ requests: provider.requests.length, toolResults: provider.toolResults, panel: await panel.innerText() }))
      await page.screenshot({ path: test.info().outputPath('empty-agent-failure.png') })
      throw error
    }
    await expect(panel.locator('.ai-v3-messages')).toContainText('The LaTeX tool finished.', { timeout: 60_000 })
    expect(provider.toolResults[0]).toContain('mutated')
    expect(requestInput(provider.requests[0]!)).toContain(PROMPT)
    await expect(page.locator('.latex-agent-review')).toHaveCount(0)
    await expect(panel.getByRole('button', { name: /Apply edit|Apply and compile/i })).toHaveCount(
      0,
    )
    expect(await readFile(source, 'utf8')).toBe('')

    await page.locator('.cm-content').focus()
    await page.keyboard.press('ControlOrMeta+z')
    await expect.poll(() => sourceText(page)).toBe('')
    await page.keyboard.press(process.platform === 'darwin' ? 'Meta+Shift+z' : 'Control+y')
    await expect.poll(() => sourceText(page), { timeout: 60_000 }).toBe(COVER)
    await saveSource(page, source, COVER)
  } finally {
    await provider.close()
    await clean(data.root, launched, 'latex-agent-direct-empty')
  }
})

test('LaTeX Agent can make two sequential edits in one run without overwriting unrelated state', async () => {
  test.setTimeout(120_000)
  const data = await fixture()
  const provider = await model({ twoEdits: true })
  const source = join(data.project, 'paper.tex')
  let launched: LaunchedApp | undefined
  try {
    await configureModel(data.profile, provider.port)
    await writeFile(source, ORIGINAL)
    launched = await launchFixture(data, 'latex-agent-two-edits', source)
    const page = await waitForPageWithUrl(launched.app, '://latex/')
    await dismissMissingCompiler(page)
    await expect.poll(() => sourceText(page)).toBe(ORIGINAL)
    const panel = await sendRequest(page)
    await expect(panel.locator('.ai-v3-messages')).toContainText('The LaTeX tool finished.', { timeout: 60_000 })
    await expect.poll(() => sourceText(page)).toBe(COVER.replace('CAPSTONE2026', 'REVISED2026'))
    expect(provider.toolResults).toHaveLength(2)
    expect(provider.toolResults.every((result) => result.includes('mutated'))).toBe(true)
    expect(await readFile(source, 'utf8')).toBe(ORIGINAL)
    await page.locator('.cm-content').focus()
    await page.keyboard.press('ControlOrMeta+z')
    await expect.poll(() => sourceText(page)).toBe(COVER)
    await page.keyboard.press('ControlOrMeta+z')
    await expect.poll(() => sourceText(page)).toBe(ORIGINAL)
  } finally {
    await provider.close()
    await clean(data.root, launched, 'latex-agent-two-edits')
  }
})

test('LaTeX Agent directly replaces a selection and rejects an outdated buffer', async () => {
  test.setTimeout(120_000)
  const data = await fixture()
  const provider = await model({ held: [2], replacement: 'Revised passage.' })
  const source = join(data.project, 'paper.tex')
  let launched: LaunchedApp | undefined
  try {
    await configureModel(data.profile, provider.port)
    await writeFile(source, ORIGINAL)
    launched = await launchFixture(data, 'latex-agent-selection', source)
    const page = await waitForPageWithUrl(launched.app, '://latex/')
    await dismissMissingCompiler(page)
    await expect.poll(() => sourceText(page)).toBe(ORIGINAL)
    await quoteOriginalLine(page)
    await expect(page.locator('.ai-v3-composer-quote-excerpt')).toHaveText('Original manuscript.')
    const panel = await sendRequest(page, SELECTION_PROMPT)
    await expect
      .poll(() => sourceText(page), { timeout: 60_000 })
      .toBe(ORIGINAL.replace('Original manuscript.', 'Revised passage.'))
    expect(requestInput(provider.requests[0]!)).toContain('Original manuscript.')
    expect(requestInput(provider.requests[0]!)).not.toContain('documentclass')
    await expect(page.locator('.latex-agent-review')).toHaveCount(0)
    expect(await readFile(source, 'utf8')).toBe(ORIGINAL)

    const editor = page.locator('.cm-content')
    await editor.focus()
    await page.keyboard.press('ControlOrMeta+z')
    await expect.poll(() => sourceText(page)).toBe(ORIGINAL)
    await page.keyboard.press('ControlOrMeta+End')
    await sendRequest(page)
    await expect.poll(() => provider.requests.length, { timeout: 60_000 }).toBe(2)
    await editor.focus()
    await page.keyboard.insertText('% user edit')
    await expect.poll(() => sourceText(page)).toBe(ORIGINAL + '% user edit')
    provider.release(2)
    await expect.poll(() => provider.toolResults.length, { timeout: 60_000 }).toBeGreaterThan(1)
    // Check the CodeMirror document after the tool returns as well as the tool status.
    await expect.poll(() => sourceText(page)).toBe(ORIGINAL + '% user edit')
    expect(provider.toolResults.at(-1)).toMatch(/REVISION_CONFLICT|HOST_EPOCH_STALE/)
    expect(await readFile(source, 'utf8')).toBe(ORIGINAL)
  } finally {
    await provider.close()
    await clean(data.root, launched, 'latex-agent-selection')
  }
})

test('LaTeX Agent rejects a delayed edit after changing files or stopping the run', async () => {
  test.setTimeout(120_000)
  const data = await fixture()
  const provider = await model({ held: [1, 2], replacement: 'Revised passage.' })
  const alpha = join(data.project, 'alpha.tex')
  const beta = join(data.project, 'beta.tex')
  const betaText = '\\section{Other file}\n'
  let launched: LaunchedApp | undefined
  try {
    await configureModel(data.profile, provider.port)
    await writeFile(alpha, ORIGINAL)
    await writeFile(beta, betaText)
    launched = await launchFixture(data, 'latex-agent-stale-target', alpha)
    const page = await waitForPageWithUrl(launched.app, '://latex/')
    await dismissMissingCompiler(page)
    await chooseDirectory(launched.app, page, data.project)
    await expect(page.locator('.file-tree')).toContainText('beta.tex')
    await page.locator('.file-tree .file-row', { hasText: 'alpha.tex' }).click()
    await expect.poll(() => sourceText(page)).toBe(ORIGINAL)
    await quoteOriginalLine(page)
    const panel = await sendRequest(page)
    await expect.poll(() => provider.requests.length, { timeout: 60_000 }).toBe(1)
    expect(requestInput(provider.requests[0]!)).toContain('Original manuscript.')
    expect(requestInput(provider.requests[0]!)).not.toContain('documentclass')
    await page.locator('.file-tree .file-row', { hasText: 'beta.tex' }).click()
    await expect.poll(() => sourceText(page)).toBe(betaText)
    provider.release(1)
    await expect.poll(() => provider.toolResults.at(-1), { timeout: 60_000 }).toMatch(/HANDLE_STALE|REVISION_CONFLICT|HOST_EPOCH_STALE/)
    await expect.poll(() => sourceText(page)).toBe(betaText)
    await expect(panel.locator('.ai-v3-messages')).toContainText('Edit rejected:', { timeout: 60_000 })
    await expect(panel.getByTestId('agent-stop')).toBeHidden({ timeout: 30_000 })

    await page.locator('.file-tree .file-row', { hasText: 'alpha.tex' }).click()
    await expect.poll(() => sourceText(page)).toBe(ORIGINAL)
    await quoteOriginalLine(page)
    await sendRequest(page)
    await expect.poll(() => provider.requests.length, { timeout: 60_000 }).toBe(2)
    await expect(panel.getByTestId('agent-stop')).toBeVisible()
    await panel.getByTestId('agent-stop').click()
    await expect(panel.getByTestId('agent-stop')).toBeHidden()
    provider.release(2)
    await expect.poll(() => provider.closedRequests.has(2)).toBe(true)
    expect([...provider.receivedToolIds]).toEqual(['latex-edit-1'])
    expect(provider.toolResults.every(result => /HANDLE_STALE|REVISION_CONFLICT|HOST_EPOCH_STALE/.test(result))).toBe(true)
    await expect.poll(() => sourceText(page)).toBe(ORIGINAL)
    expect(await readFile(alpha, 'utf8')).toBe(ORIGINAL)
    expect(await readFile(beta, 'utf8')).toBe(betaText)
  } finally {
    await provider.close()
    await clean(data.root, launched, 'latex-agent-stale-target')
  }
})

async function prepareFixture(profile: string, sandbox: string) {
  const isolated = join(profile, 'latex-sandbox')
  await mkdir(isolated)
  await copyFile(
    join(sandbox, '.neuprose-latex-sandbox'),
    join(isolated, '.neuprose-latex-sandbox'),
  )
  await copyFile(join(sandbox, 'toolchain.json'), join(isolated, 'toolchain.json'))
  await cp(join(sandbox, 'toolchains'), join(isolated, 'toolchains'), { recursive: true })
  await mkdir(join(isolated, 'builds'))
}

test('LaTeX auto-compiles the newest buffer and keeps the last PDF after failure', async () => {
  test.setTimeout(1_800_000)
  const sandbox = process.env.NEUPROSE_LATEX_TOOLCHAIN_FIXTURE
  const preparedProfile = process.env.NEUPROSE_LATEX_TEST_PREPARED_PROFILE
  test.skip(process.platform !== 'win32' || (!sandbox && !preparedProfile), 'Requires a prepared Windows XeLaTeX fixture or profile')
  if (!sandbox && !preparedProfile) return
  const data = await fixture()
  if (preparedProfile) data.profile = preparedProfile
  const provider = await model()
  const source = join(data.project, 'paper.tex')
  const empty = join(data.project, 'zz-empty.tex')
  const firstExport = join(data.root, 'last-good.pdf')
  const afterFailure = join(data.root, 'after-failure.pdf')
  let launched: LaunchedApp | undefined
  let editorPage: Page | undefined
  try {
    await configureModel(data.profile, provider.port)
    await writeFile(source, ORIGINAL)
    await writeFile(empty, '')
    if (!preparedProfile && sandbox) {
      console.log('[latex-e2e] Preparing isolated TeX Live fixture')
      await prepareFixture(data.profile, sandbox)
    }
    launched = await launchFixture(data, 'latex-agent-auto-compile', empty)
    await launched.app.evaluate(
      ({ dialog }, paths) => {
        const state = globalThis as unknown as { __latexExportPaths: string[] }
        state.__latexExportPaths = paths
        dialog.showSaveDialog = (async () => ({
          canceled: false,
          filePath: state.__latexExportPaths.shift(),
        })) as typeof dialog.showSaveDialog
      },
      [firstExport, afterFailure],
    )
    const page = await waitForPageWithUrl(launched.app, '://latex/')
    editorPage = page
    const status = page.getByTestId('latex-build-status')
    const auto = page.getByTestId('latex-auto-compile')
    await expect.poll(() => sourceText(page)).toBe('')
    await expect(page.getByTestId('latex-view-split')).toHaveAttribute('aria-pressed', 'true')
    if (await auto.getAttribute('aria-pressed') === 'true') await clickRibbonControl(page, 'latex-auto-compile', 'Compile')
    await expect(auto).toHaveAttribute('aria-pressed', 'false')
    await clickRibbonControl(page, 'latex-auto-compile', 'Compile')
    await expect(auto).toHaveAttribute('aria-pressed', 'true')
    await expect(page.locator('.latex-preview')).toBeVisible()
    await expect(status).toContainText('XeLaTeX is ready', { timeout: 30_000 })
    await page.waitForTimeout(1500)
    await expect(status).not.toContainText('Compiling')
    await expect(page.locator('[data-latex-preview-page]')).toHaveCount(0)
    console.log('[latex-e2e] Empty file remained idle')
    await chooseDirectory(launched.app, page, data.project)
    await expect(page.locator('.file-tree')).toContainText('paper.tex')
    await expect.poll(() => sourceText(page)).toBe(ORIGINAL)
    await expect(status).toContainText('Compiling', { timeout: 30_000 })
    console.log('[latex-e2e] Nonempty project started compiling automatically')

    await sendRequest(page)
    await expect.poll(() => sourceText(page), { timeout: 60_000 }).toBe(COVER)
    await expect(page.locator('.latex-agent-review')).toHaveCount(0)
    expect(await readFile(source, 'utf8')).toBe(ORIGINAL)
    await page.locator('.cm-line').filter({ hasText: '\\end{titlepage}' }).click()
    await page.keyboard.press('Home')
    await page.keyboard.insertText('{\\small LATEST2026\\par}\n')
    await expect.poll(() => sourceText(page)).toBe(UPDATED_COVER)
    await expect(page.locator('.latex-preview-text-layer')).toContainText('LATEST2026', {
      timeout: 1_200_000,
    })
    await expect(status).toContainText('Compilation succeeded')
    console.log('[latex-e2e] Newest source compiled and appeared in PDF')
    await expect(page.locator('[data-latex-preview-page="1"] canvas')).toBeVisible()
    await expect(page.locator('.latex-preview-text-layer')).toContainText('CAPSTONE2026')

    await page.getByTestId('agent-toggle').click()
    const window = await launched.app.browserWindow(launched.page)
    await window.evaluate((win) => {
      win.restore()
      win.setSize(1360, 860)
    })
    await expect.poll(() => page.evaluate(() => innerWidth)).toBe(1360)
    await page.screenshot({
      path: test.info().outputPath('auto-split-1360.png'),
      animations: 'disabled',
    })
    await page.getByRole('button', { name: 'Export PDF' }).click()
    await expect
      .poll(() =>
        readFile(firstExport)
          .then((bytes) => bytes.length)
          .catch(() => 0),
      )
      .toBeGreaterThan(100)
    const bytes = await readFile(firstExport)
    expect(bytes.subarray(0, 5).toString('ascii')).toBe('%PDF-')
    expect((await PDFDocument.load(bytes)).getPageCount()).toBeGreaterThan(0)

    await window.evaluate((win) => win.setSize(720, 650))
    await expect.poll(() => page.evaluate(() => innerWidth)).toBe(720)
    await clickRibbonControl(page, 'latex-view-source', 'View')
    await page.locator('.cm-line').filter({ hasText: '\\end{document}' }).click()
    await page.keyboard.press('Home')
    await page.keyboard.insertText('\\NeuproseUndefinedCommand\n')
    await expect.poll(() => sourceText(page)).toBe(INVALID_COVER)
    await expect(status).toContainText('Compilation failed', { timeout: 600_000 })
    console.log('[latex-e2e] Invalid source failed; checking last valid PDF')
    await expect(page.getByTestId('latex-view-source')).toHaveAttribute('aria-pressed', 'true')
    await expect(page.locator('.cm-content')).toBeVisible()
    await page.screenshot({
      path: test.info().outputPath('auto-failure-source-720.png'),
      animations: 'disabled',
    })
    await clickRibbonControl(page, 'latex-view-pdf', 'View')
    await expect(page.locator('[data-latex-preview-page="1"] canvas')).toBeVisible()
    await expect(page.locator('.latex-preview-text-layer')).toContainText('LATEST2026')
    await page.screenshot({
      path: test.info().outputPath('auto-last-good-pdf-720.png'),
      animations: 'disabled',
    })
    await page.getByRole('button', { name: 'Export PDF' }).click()
    await expect
      .poll(() =>
        readFile(afterFailure)
          .then((value) => value.length)
          .catch(() => 0),
      )
      .toBeGreaterThan(100)
    expect(await readFile(afterFailure)).toEqual(bytes)

    await clickRibbonControl(page, 'latex-auto-compile', 'Compile')
    await expect(auto).toHaveAttribute('aria-pressed', 'false')
    await clickRibbonControl(page, 'latex-view-source', 'View')
    await page.locator('.cm-content').focus()
    await page.keyboard.press('ControlOrMeta+z')
    await expect.poll(() => sourceText(page)).toBe(UPDATED_COVER)
    expect(await readFile(source, 'utf8')).toBe(ORIGINAL)
    await saveSource(page, source, UPDATED_COVER)
  } catch (error) {
    if (editorPage && !editorPage.isClosed()) {
      const ui = await editorPage
        .evaluate(() => ({
          build: document.querySelector('[data-testid="latex-build-status"]')?.textContent,
          notice: document.querySelector('.notice')?.textContent,
          diagnostics: document.querySelector('.latex-diagnostics')?.textContent,
          preview: document.querySelector('.latex-preview')?.textContent,
          source: [...document.querySelectorAll('.cm-content .cm-line')]
            .map((line) => line.textContent ?? '')
            .join('\n'),
        }))
        .catch((failure: unknown) => ({ diagnosticError: String(failure) }))
      await test.info().attach('latex-auto-diagnostic.json', {
        body: JSON.stringify(ui, null, 2),
        contentType: 'application/json',
      })
      await editorPage
        .screenshot({ path: test.info().outputPath('latex-auto-failure.png') })
        .catch(() => {})
    }
    throw error
  } finally {
    await provider.close()
    await clean(data.root, launched, 'latex-agent-auto-compile')
  }
})
