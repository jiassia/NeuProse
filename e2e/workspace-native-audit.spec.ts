import { expect, test, type Page } from '@playwright/test'
import { execFileSync } from 'node:child_process'
import { chmod, copyFile, cp, mkdir, mkdtemp, readFile, readdir, realpath, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { basename, dirname, join, relative, resolve } from 'node:path'
import JSZip from 'jszip'
import { PDFDocument } from 'pdf-lib'
import type { HomeApi } from '../apps/shell/src/shared/home-api'
import type { DocumentTabKind, TabsApi } from '../apps/shell/src/shared/tabs-api'
import { invoke, snapshot } from './agent-v3-helpers'
import { handleOptionalTexSetup, selectFirstSheetCell, closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from './helpers'

const documentText = 'Workspace native document audit'
const markdownText = 'Workspace native Markdown audit'
const slideNote = 'Workspace native presentation audit'
const latexText = '\\documentclass{article}\n\\begin{document}\nWorkspace native TeX audit\n\\end{document}\n'

const artifacts = [
  { kind: 'docs', file: 'summary.docx' },
  { kind: 'sheets', file: 'measurements.xlsx' },
  { kind: 'slides', file: 'briefing.pptx' },
  { kind: 'markdown', file: 'notes.md' },
  { kind: 'pdf', file: '' },
  { kind: 'latex', file: 'main.tex' },
] as const satisfies ReadonlyArray<{ kind: DocumentTabKind; file: string }>

function tabState(session: LaunchedApp) {
  return session.page.evaluate(async () => {
    const tabs = (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs
    return (await tabs.list()).find(tab => tab.active)
  })
}

async function activateHome(session: LaunchedApp) {
  await session.page.evaluate(async () => (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.activate('home'))
  await expect.poll(async () => (await tabState(session))?.kind).toBe('home')
}

async function setDialogDirectory(session: LaunchedApp, path: string) {
  await session.app.evaluate(({ dialog }, directory) => {
    dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [directory] })
  }, path)
}

async function chooseSaveTarget(session: LaunchedApp, path: string) {
  await session.app.evaluate(({ dialog }, filePath) => {
    dialog.showSaveDialog = async () => ({ canceled: false, filePath })
  }, path)
}

async function notesPane(page: Page) {
  await expect(page.locator('.thumb')).toHaveCount(1)
  const notes = page.locator('.notes-pane textarea')
  if (!(await notes.isVisible())) await page.locator('.status-notes-btn').click()
  await expect(notes).toBeVisible()
  return notes
}

async function editText(page: Page, selector: string, text: string) {
  const editor = page.locator(selector).first()
  await expect(editor).toBeVisible()
  await editor.click()
  await page.keyboard.insertText(text)
  await expect(editor).toContainText(text)
}

async function writeContent(kind: DocumentTabKind, page: Page) {
  if (kind === 'docs') return editText(page, '.tiptap', documentText)
  if (kind === 'markdown') return editText(page, '.tiptap', markdownText)
  if (kind === 'sheets') {
    await expect(page.locator('.app-shell')).toHaveAttribute('aria-busy', 'false')
    await selectFirstSheetCell(page)
    await page.keyboard.type('42', { delay: 50 })
    await page.keyboard.press('Enter')
    await expectFirstSheetCellValue(page)
  }
  if (kind === 'slides') await (await notesPane(page)).fill(slideNote)
  if (kind === 'pdf') {
    const thumbs = page.locator('.pdf-thumb')
    await expect(thumbs).toHaveCount(1)
    await thumbs.first().locator('.pdf-thumb-box').click({ button: 'right' })
    await page.getByRole('menuitem', { name: 'Insert blank page', exact: true }).click()
    await expect(thumbs).toHaveCount(2)
    await expect(page.locator('.tb-save-pending')).toBeVisible()
  }
  if (kind === 'latex') {
    await handleOptionalTexSetup(page)
    const editor = page.locator('.cm-content')
    await editor.click()
    await page.keyboard.insertText(latexText)
    await expect(editor).toContainText('Workspace native TeX audit')
  }
}

async function expectFirstSheetCellValue(page: Page) {
  await selectFirstSheetCell(page)
  await expect.poll(() => page.evaluate(() => {
    const control = (window as unknown as { __neuproseControl?: (request: { cmd: 'selection' }) => unknown }).__neuproseControl
    return control?.({ cmd: 'selection' })
  })).toMatchObject({ status: 'ok', result: { range: 'A1', values: [[42]] } })
}

async function saveContent(kind: DocumentTabKind, page: Page) {
  if (kind === 'slides') {
    await page.getByRole('button', { name: /^Save \(/ }).click()
    return
  }
  if (kind !== 'sheets') {
    await page.keyboard.press('ControlOrMeta+s')
    return
  }
  const save = page.locator('.sheet-quick-actions').getByRole('button', { name: /^Save \(/ })
  if (!(await save.isVisible())) await page.getByTestId('sheet-quick-access-toggle').click()
  await expect(save).toBeEnabled()
  await save.click()
}

async function savedContent(kind: DocumentTabKind, path: string) {
  const bytes = await readFile(path)
  if (kind === 'pdf') return (await PDFDocument.load(bytes)).getPageCount()
  if (kind === 'markdown' || kind === 'latex') return bytes.toString().trim()
  const zip = await JSZip.loadAsync(bytes)
  if (kind === 'docs') return (await zip.file('word/document.xml')!.async('string')).includes(documentText)
  if (kind === 'sheets') return (await zip.file('xl/worksheets/sheet1.xml')!.async('string')).includes('<v>42</v>')
  const notes = zip.file(/^ppt\/notesSlides\/notesSlide\d+\.xml$/)
  return (await Promise.all(notes.map(note => note.async('string')))).some(xml => xml.includes(slideNote))
}

test('six native editors save into one project and reopen with the original project conversation', async ({}, info) => {
  test.setTimeout(240_000)
  const root = info.outputPath('Workspace audit'), deliverables = join(root, 'Deliverables'), texFolder = join(root, 'Manuscript')
  const profile = info.outputPath('profile'), fallback = info.outputPath('unrelated-default')
  for (const path of [deliverables, texFolder, profile, fallback]) await mkdir(path, { recursive: true })
  const launch = (first: boolean) => launchShell({ userDataDir: profile, lang: 'en', videoDir: 'workspace-native-audit',
    ...(first ? { onboardingSeen: true, settings: { defaultSaveDir: fallback, restoreLastSession: false } } : {}),
    env: { NEUPROSE_LATEX_DISABLE_AUTO_DISCOVERY: '1' } })
  let session: LaunchedApp | undefined = await launch(true)
  const written = new Map<DocumentTabKind, string>()
  try {
    await setDialogDirectory(session, root)
    await session.page.getByTestId('open-project-folder').click()
    await expect(session.page.locator('.folder-panel .tree-row.active .tree-name')).toHaveText(basename(root))
    const initial = snapshot(await invoke(session.page, { type: 'bootstrap' }))
    expect(initial.projectWorkspaceId).toBeTruthy()
    expect(initial.selectedConversationId).toBeTruthy()
    const projectId = initial.projectWorkspaceId, conversationId = initial.selectedConversationId
    async function assertScope(page: Page, kind?: DocumentTabKind) {
      const state = snapshot(await invoke(page, { type: 'bootstrap' }))
      expect(state).toMatchObject({ projectWorkspaceId: projectId, selectedConversationId: conversationId, conversationView: 'workspace' })
      expect(state.conversations).toHaveLength(initial.conversations.length)
      expect(state.conversations.find(conversation => conversation.conversationId === conversationId)?.projectWorkspaceId).toBe(projectId)
      if (kind) expect(state.document.kind).toBe(kind)
      const project = state.workspaces?.find(item => item.projectWorkspaceId === projectId)
      expect(project).toBeTruthy()
      expect(relative(root, project!.directory)).toBe('')
    }
    for (const { kind, file } of artifacts) {
      await test.step(`${kind}: create, modify and save`, async () => {
        const current = session!
        await activateHome(current)
        const directory = kind === 'latex' ? texFolder : deliverables
        await current.page.locator('.folder-panel .tree-row').filter({ has: current.page.getByText(basename(directory), { exact: true }) }).click()
        await expect(current.page.locator('.folder-panel .tree-row.active .tree-name')).toHaveText(basename(directory))
        if (file) await chooseSaveTarget(current, join(directory, file))
        await current.page.locator(`.studio-compact-chip[data-module="${kind}"]`).click()
        await expect.poll(async () => (await tabState(current))?.kind).toBe(kind)
        const page = await waitForPageWithUrl(current.app, `://${kind}/`)
        if (kind === 'pdf') {
          const blank = (await tabState(current))?.filePath
          expect(blank).toBeTruthy()
          expect(relative(directory, dirname(blank!))).toBe('')
          expect(await savedContent(kind, blank!)).toBe(1)
        }
        await assertScope(current.page)
        await writeContent(kind, page)
        await saveContent(kind, page)
        const expected = kind === 'pdf' ? 2 : kind === 'latex' ? latexText.trim() : kind === 'markdown' ? markdownText : true
        let savedPath = ''
        await expect.poll(async () => {
          const active = await tabState(current)
          if (active?.kind !== kind || !active.filePath) return { active }
          try {
            savedPath = await realpath(active.filePath)
            return { savedPath, directory: relative(directory, dirname(savedPath)), content: await savedContent(kind, savedPath) }
          } catch (error) {
            return { file: active.filePath, error: String(error) }
          }
        }, { timeout: 30_000 }).toMatchObject({ directory: '', content: expected })
        await assertScope(current.page)
        await assertScope(page, kind)
        written.set(kind, savedPath)

        if (kind === 'latex') {
          await setDialogDirectory(current, root)
          await page.getByRole('button', { name: 'Open folder', exact: true }).click()
          await expect(page.locator('.sidebar-heading small')).toHaveText('Project folder')
          await page.locator('.file-tree .file-row', { hasText: 'main.tex' }).click()
          await page.locator('.latex-project-sidebar').getByRole('button', { name: 'Set as main file' }).click()
          await expect(page.getByTestId('latex-main-file').locator('option:checked')).toHaveText('Manuscript/main.tex')
          await assertScope(current.page)
          await assertScope(page, kind)
        }
      })
    }
    expect(await readdir(fallback)).toEqual([])
    expect((await readdir(deliverables)).sort()).toEqual([...written.values()].filter(path => dirname(path) === deliverables).map(path => basename(path)).sort())
    expect(await readdir(texFolder)).toEqual(['main.tex'])
    await closeAndSaveVideo(session, 'workspace-native-audit-first')
    session = undefined
    session = await launch(false)
    await assertScope(session.page)

    for (const [kind, path] of written) await test.step(`${kind}: reopen after a full restart`, async () => {
      const current = session!
      await activateHome(current)
      await current.page.evaluate(async file => (window as unknown as { aiOffice: HomeApi }).aiOffice.openPath(file), path)
      await expect.poll(async () => (await tabState(current))?.kind).toBe(kind)
      const page = await waitForPageWithUrl(current.app, `://${kind}/`)
      if (kind === 'docs') await expect(page.locator('.tiptap').first()).toContainText(documentText)
      if (kind === 'markdown') await expect(page.locator('.tiptap').first()).toContainText(markdownText)
      if (kind === 'sheets') await expectFirstSheetCellValue(page)
      if (kind === 'slides') await expect(await notesPane(page)).toHaveValue(slideNote)
      if (kind === 'pdf') await expect(page.locator('.pdf-thumb')).toHaveCount(2)
      if (kind === 'latex') await expect(page.locator('.cm-content')).toContainText('Workspace native TeX audit')
      await assertScope(current.page)
      await assertScope(page, kind)
    })
  } finally {
    if (session) await closeAndSaveVideo(session, 'workspace-native-audit-reopened')
  }
})

test('Home presents a read-only project and its native creation shortcuts never fall back to the default folder', async ({}, info) => {
  test.skip(process.getuid?.() === 0, 'The test user must be subject to filesystem permissions')
  test.setTimeout(90_000)
  const root = info.outputPath('Read-only project'), fallback = info.outputPath('unrelated-default'), profile = info.outputPath('profile')
  await mkdir(root, { recursive: true })
  await mkdir(fallback, { recursive: true })
  const source = join(root, 'history.md')
  await writeFile(source, '# Existing readable project history')
  const session = await launchShell({ userDataDir: profile, lang: 'en', videoDir: 'workspace-read-only',
    onboardingSeen: true, settings: { defaultSaveDir: fallback, restoreLastSession: false } })
  let restore: (() => Promise<unknown>) | undefined
  try {
    if (process.platform === 'win32') {
      const user = execFileSync('whoami.exe', ['/user', '/fo', 'csv', '/nh'], { encoding: 'utf8' }).match(/S-1-[\d-]+/)?.[0]
      if (!user) throw new Error('Windows did not identify the current test user')
      execFileSync('icacls.exe', [root, '/deny', `*${user}:(WD)`])
      restore = async () => execFileSync('icacls.exe', [root, '/remove:d', `*${user}`])
    } else {
      await chmod(root, 0o555)
      restore = () => chmod(root, 0o755)
    }
    await expect(writeFile(join(root, 'blocked.txt'), 'must fail')).rejects.toMatchObject({ code: expect.stringMatching(/EACCES|EPERM/) })
    await setDialogDirectory(session, root)
    await session.page.getByTestId('open-project-folder').click()
    const active = session.page.locator('.folder-panel .tree-row.active')
    await expect(active.locator('.tree-name')).toHaveText(basename(root))
    const canonicalRoot = await realpath(root)
    await expect.poll(() => session.page.evaluate(async path => {
      const home = (window as unknown as { aiOffice: HomeApi }).aiOffice
      return (await home.folderRoots()).find(folder => folder.path === path)
    }, canonicalRoot)).toMatchObject({ readable: true, usable: false })
    await expect(active.locator('.tree-hint')).toHaveText('Read-only folder')
    const shortcut = session.page.locator('.studio-compact-chip[data-module]')
    await expect(shortcut).toHaveCount(6)
    for (const button of await shortcut.all()) await expect(button).toBeDisabled()

    await session.app.evaluate(({ dialog }) => {
      const state = globalThis as unknown as { rejectedCreations: number }
      state.rejectedCreations = 0
      dialog.showErrorBox = () => { state.rejectedCreations++ }
      dialog.showMessageBox = async () => { state.rejectedCreations++; return { response: 0, checkboxChecked: false } }
    })
    await session.page.evaluate(async dir => (window as unknown as { aiOffice: HomeApi }).aiOffice.newPdf({ dir }), root)
    await expect.poll(() => session.app.evaluate(() => (globalThis as unknown as { rejectedCreations: number }).rejectedCreations)).toBe(1)
    expect((await tabState(session))?.kind).toBe('home')
    expect(await readdir(fallback)).toEqual([])
    expect(await readdir(root)).toEqual(['history.md'])

    await session.page.evaluate(async path => (window as unknown as { aiOffice: HomeApi }).aiOffice.openPath(path), source)
    const markdown = await waitForPageWithUrl(session.app, '://markdown/')
    await expect(markdown.locator('.tiptap').first()).toContainText('Existing readable project history')
  } finally {
    try { await restore?.() } finally { await closeAndSaveVideo(session, 'workspace-read-only') }
  }
})

test('a real nested XeLaTeX build keeps auxiliary files outside the workspace and exports only on request', async ({}, info) => {
  const prepared = process.env.NEUPROSE_LATEX_TEST_PREPARED_PROFILE
  const engine = process.env.NEUPROSE_LOCAL_XELATEX
  test.skip((!prepared && !engine) || process.platform !== 'win32', 'Requires a local or prepared Windows XeLaTeX installation')
  if (!prepared && !engine) return
  test.setTimeout(480_000)
  const longProfile = process.env.NEUPROSE_LATEX_TEST_LONG_PROFILE === '1'
  const profile = longProfile ? info.outputPath('compiler-profile') : await mkdtemp(join(tmpdir(), 'np-nested-tex-'))
  const root = info.outputPath('Compiled workspace')
  const manuscript = join(root, 'Manuscript'), deliverables = join(root, 'Deliverables'), fallback = info.outputPath('unrelated-default')
  const source = join(manuscript, 'main.tex'), exported = join(deliverables, 'verified-proof.pdf')
  for (const path of [profile, manuscript, deliverables, fallback]) await mkdir(path, { recursive: true })
  const buildDirectory = join(profile, 'latex-sandbox', 'builds')
  if (!engine && prepared) {
    const sourceSandbox = resolve(prepared, 'latex-sandbox'), sandbox = dirname(buildDirectory)
    await mkdir(buildDirectory, { recursive: true })
    for (const name of ['.neuprose-latex-sandbox', 'toolchain.json']) {
      await copyFile(join(sourceSandbox, name), join(sandbox, name))
    }
    await cp(join(sourceSandbox, 'toolchains'), join(sandbox, 'toolchains'), { recursive: true })
  }
  const latex = '\\documentclass{article}\n\\begin{document}\nWorkspaceProof2026\n\\end{document}\n'
  await writeFile(source, latex)
  await writeFile(join(deliverables, 'source-notes.md'), '# Existing notes')
  const session = await launchShell({ userDataDir: profile, lang: 'en', onboardingSeen: true,
    videoDir: 'workspace-real-tex', settings: { defaultSaveDir: fallback, restoreLastSession: false },
    env: { NEUPROSE_LATEX_DISABLE_AUTO_DISCOVERY: '1', NEUPROSE_AUTH_DIR: info.outputPath('auth') } })
  try {
    await setDialogDirectory(session, root)
    await session.page.getByTestId('open-project-folder').click()
    await expect(session.page.locator('.folder-panel .tree-row.active .tree-name')).toHaveText(basename(root))
    const initial = snapshot(await invoke(session.page, { type: 'bootstrap' }))
    expect(initial.projectWorkspaceId).toBeTruthy()
    expect(initial.selectedConversationId).toBeTruthy()
    await session.page.evaluate(async path => (window as unknown as { aiOffice: HomeApi }).aiOffice.openPath(path), source)
    const page = await waitForPageWithUrl(session.app, '://latex/')
    await expect(page.locator('.cm-content')).toContainText('WorkspaceProof2026')
    const compilerStatus = () => page.evaluate(() => window.latexApi.getCompilerStatus())
    if (engine) {
      await setDialogDirectory(session, dirname(dirname(dirname(engine))))
      const promptChoice = page.getByRole('dialog', { name: 'Configure TeX Live' }).getByRole('button', { name: 'Choose TeX Live' })
      const choose = promptChoice.or(page.getByTestId('latex-compiler-setup')).filter({ visible: true }).last()
      await choose.click()
      await expect.poll(async () => (await compilerStatus()).state, { timeout: 180_000 }).toMatch(/^(ready|failed|unsupported)$/)
    }
    expect(await compilerStatus()).toMatchObject({ state: 'ready', available: true })
    const previousBuilds = (await readdir(buildDirectory).catch(error => {
      if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error
      return []
    })).sort()
    const auto = page.getByTestId('latex-auto-compile')
    if (await auto.getAttribute('aria-pressed') === 'true') await auto.click()
    await setDialogDirectory(session, root)
    await page.getByRole('button', { name: 'Open folder', exact: true }).click()
    await expect(page.locator('.sidebar-heading small')).toHaveText('Project folder')
    await page.locator('.file-tree .file-row', { hasText: 'main.tex' }).click()
    await page.locator('.latex-project-sidebar').getByRole('button', { name: 'Set as main file' }).click()
    await expect(page.getByTestId('latex-main-file').locator('option:checked')).toHaveText('Manuscript/main.tex')
    const build = page.getByTestId('latex-compile')
    await expect(build).toBeEnabled({ timeout: 60_000 })
    await build.click()
    const status = page.getByTestId('latex-build-status')
    await expect(status).toContainText(/Compilation (?:succeeded|failed)/, { timeout: 150_000 })
    if ((await status.innerText()).includes('Compilation failed')) {
      const log = page.getByRole('button', { name: 'Build log', exact: true })
      if (await log.isVisible()) await log.click()
      const visible = await page.locator('.latex-bottom').innerText().catch(() => '')
      await info.attach('nested-build-diagnostics', { body: visible, contentType: 'text/plain' })
    }
    await expect(status).toContainText('Compilation succeeded')
    if (longProfile) {
      const sealDirectory = join(profile, 'latex-sandbox', '.neuprose-toolchain-seals')
      const seals = await readdir(sealDirectory)
      expect(seals).toEqual([expect.stringMatching(/^[a-f\d]{64}\.seal$/i)])
      expect(join(sealDirectory, seals[0]).length).toBeGreaterThan(260)
    }
    const preview = page.locator('.latex-preview')
    await expect(preview.locator('[data-latex-preview-page="1"] canvas')).toBeVisible()
    await expect(preview.locator('.latex-preview-text-layer')).toContainText('WorkspaceProof2026')
    expect(await readdir(manuscript)).toEqual(['main.tex'])
    expect(await readdir(deliverables)).toEqual(['source-notes.md'])
    expect(await readdir(fallback)).toEqual([])
    await expect.poll(async () => (await readdir(buildDirectory)).sort()).toEqual(previousBuilds)
    expect(await readFile(source, 'utf8')).toBe(latex)
    expect(snapshot(await invoke(session.page, { type: 'bootstrap' }))).toMatchObject({
      projectWorkspaceId: initial.projectWorkspaceId, selectedConversationId: initial.selectedConversationId,
    })

    await chooseSaveTarget(session, exported)
    await preview.getByRole('button', { name: 'Export PDF', exact: true }).click()
    await expect.poll(() => readFile(exported).then(async bytes => (await PDFDocument.load(bytes)).getPageCount()).catch(() => 0)).toBe(1)
    expect((await readdir(deliverables)).sort()).toEqual(['source-notes.md', 'verified-proof.pdf'])
    expect(await readdir(manuscript)).toEqual(['main.tex'])
  } finally { await closeAndSaveVideo(session, 'workspace-real-tex') }
})
