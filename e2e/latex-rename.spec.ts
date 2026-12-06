import { expect, test, type Locator, type Page } from '@playwright/test'
import { execFile } from 'node:child_process'
import { promisify } from 'node:util'
import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { basename, dirname, join, resolve } from 'node:path'
import { handleOptionalTexSetup, closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from './helpers'

async function contextOnKey(page: Page, line: Locator, key: string, editable = true) {
  await expect(line).toBeVisible()
  const point = await line.evaluate((element, text) => {
    const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT)
    const nodes: Text[] = []
    let node: Node | null
    while ((node = walker.nextNode())) nodes.push(node as Text)
    const joined = nodes.map(item => item.data).join('')
    const at = joined.indexOf(text)
    if (at < 0) throw new Error('Key not found')
    let skipped = 0
    for (const item of nodes) {
      if (skipped + item.length > at) {
        const range = document.createRange()
        range.setStart(item, at - skipped)
        range.setEnd(item, at - skipped + 1)
        const rect = range.getBoundingClientRect()
        return { x: rect.left + rect.width / 2, y: rect.top + rect.height / 2 }
      }
      skipped += item.length
    }
    throw new Error('Key has no text node')
  }, key)
  await page.mouse.click(point.x, point.y, { button: 'right' })
  await page.getByTestId('latex-rename-references').click()
  const dialog = page.getByRole('dialog', { name: 'Rename references' })
  if (editable) await expect(dialog.getByLabel('New name')).toBeVisible()
  return dialog
}

async function compileText(folder: string) {
  const engine = process.env.NEUPROSE_RENAME_XELATEX
  if (!engine) return
  await promisify(execFile)(engine, ['-no-shell-escape', '-interaction=nonstopmode', '-halt-on-error', 'main.tex'], { cwd: folder, windowsHide: true, timeout: 60_000 })
  const { stdout } = await promisify(execFile)(process.execPath, ['--import', 'tsx', '--input-type=module', '-e',
    "import {readFile} from 'node:fs/promises'; import {pdfToTextPages} from './packages/file-parse/src/pdf.ts'; console.log((await pdfToTextPages(await readFile(process.argv[1]))).join('\\n'))",
    join(folder, 'main.pdf')], { cwd: resolve(__dirname, '..'), windowsHide: true })
  return stdout.trim()
}

test('renames an explicitly defined macro in a formula while preserving ordinary text and allowing one undo', async ({}, info) => {
  const folder = info.outputPath('project'), path = join(folder, 'main.tex')
  await mkdir(folder, { recursive: true })
  const raw = ['\\documentclass{article}', '\\newcommand{\\cohort}{259}', '\\begin{document}',
    'cohort in prose; $n=\\cohort$.', 'Data in prose and $a+2$, plus $a+3$.', '% \\cohort stays in the comment.', '\\end{document}', ''].join('\n')
  await writeFile(path, raw)
  const before = await compileText(folder)
  const session = await launchShell({ openFile: path, userDataDir: info.outputPath('profile'), lang: 'en', onboardingSeen: true,
    videoDir: 'macro-rename', env: { NEUPROSE_LATEX_DISABLE_AUTO_DISCOVERY: '1' } })
  try {
    const page = await waitForPageWithUrl(session.app, '://latex/')
    await handleOptionalTexSetup(page)
    await session.app.evaluate(({ dialog }, root) => { dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [root] }) }, folder)
    await page.getByRole('button', { name: 'Open folder', exact: true }).click()
    await expect(page.locator('.file-tree .file-row', { hasText: 'main.tex' })).toBeVisible()
    const dialog = await contextOnKey(page, page.locator('.cm-line').filter({ hasText: 'cohort in prose' }), '\\cohort')
    await dialog.getByLabel('New name').fill('studySample')
    await expect(dialog).toContainText('2 changes in 1 files')
    await dialog.getByRole('button', { name: 'Apply to this file' }).click()
    await dialog.getByRole('button', { name: 'Close', exact: true }).last().click()
    await page.keyboard.press('ControlOrMeta+s')
    await expect.poll(() => readFile(path, 'utf8')).toBe(raw.replace('{\\cohort}', '{\\studySample}').replace('=\\cohort', '=\\studySample'))
    if (before !== undefined) {
      expect(before).toContain('259')
      expect(await compileText(folder)).toBe(before)
    }
    await expect(page.locator('.cm-content')).toBeFocused()
    await page.keyboard.press('ControlOrMeta+z')
    await expect(page.locator('.cm-content')).toContainText('\\newcommand{\\cohort}')
    await page.keyboard.press('ControlOrMeta+s')
    await expect.poll(() => readFile(path, 'utf8')).toBe(raw)
  } finally { await closeAndSaveVideo(session, 'macro-rename') }
})

test('renames only the explicitly checked math variables and undoes the complete edit', async ({}, info) => {
  test.setTimeout(150_000)
  const folder = info.outputPath('math-project'), path = join(folder, 'main.tex'), chapter = join(folder, 'chapter.tex')
  await mkdir(folder, { recursive: true })
  const raw = ['\\documentclass{article}', '\\begin{document}',
    'Data and a in prose.', 'Chosen formula: $a+2=7+a-5$.', 'Different meaning: $a+3=11$.',
    '\\begin{equation}', '\\frac{a}{2}+\\mbox{ordinary a}=13', '\\end{equation}',
    '% $a+8$', '\\verb|$a+10$|', '\\input{chapter}', '\\end{document}', ''].join('\n')
  const chapterText = 'In another scope: $a+42=89$.\n'
  await writeFile(path, raw)
  await writeFile(chapter, chapterText)
  const before = await compileText(folder)
  const session = await launchShell({ openFile: path, userDataDir: info.outputPath('profile'), lang: 'en', onboardingSeen: true,
    videoDir: 'math-rename', env: { NEUPROSE_LATEX_DISABLE_AUTO_DISCOVERY: '1' } })
  try {
    const page = await waitForPageWithUrl(session.app, '://latex/')
    await handleOptionalTexSetup(page)
    await session.app.evaluate(({ dialog }, root) => { dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [root] }) }, folder)
    await page.getByRole('button', { name: 'Open folder', exact: true }).click()
    await expect(page.locator('.sidebar-heading small')).toHaveText('Project folder')
    await page.locator('.file-tree .file-row').filter({ hasText: 'main.tex' }).click()
    await expect(page.locator('.cm-content')).toContainText('Chosen formula:')
    const dialog = await contextOnKey(page, page.locator('.cm-line').filter({ hasText: 'Chosen formula' }), 'a+2')
    const candidates = dialog.getByRole('group', { name: 'Same-letter candidates' })
    await expect(candidates.getByRole('checkbox')).toHaveCount(4)
    await expect(candidates.locator('input:checked')).toHaveCount(0)
    await expect(candidates).toContainText('Different meaning')
    await expect(candidates).not.toContainText('a+8')
    await expect(candidates).not.toContainText('a+10')
    await expect(candidates).not.toContainText('a+42')
    await dialog.getByLabel('New name').fill('b')
    await expect(dialog.getByRole('button', { name: 'Apply to this file' })).toHaveCount(0)
    for (const checkbox of await candidates.getByRole('checkbox', { name: /Chosen formula/ }).all()) await checkbox.check()
    await expect(dialog).toContainText('2 changes in 1 files')
    await expect(dialog.locator('.latex-rename__file')).toContainText('b+2=7+a-5')
    expect(await readFile(path, 'utf8')).toBe(raw)
    await dialog.getByRole('button', { name: 'Apply to this file' }).click()
    await expect(dialog.getByRole('button', { name: 'Applied' })).toBeDisabled()
    await dialog.getByRole('button', { name: 'Close', exact: true }).last().click()
    await page.keyboard.press('ControlOrMeta+s')
    await expect.poll(() => readFile(path, 'utf8')).toBe(raw.replace('a+2=7+a-5', 'b+2=7+b-5'))
    expect(await readFile(chapter, 'utf8')).toBe(chapterText)
    if (before !== undefined) {
      const normalize = (text: string) => text.replace(/\s/g, '').replaceAll('−', '-')
      expect(normalize(before)).toContain('a+2=7+a-5')
      expect(normalize((await compileText(folder))!)).toBe(normalize(before).replace('a+2=7+a-5', 'b+2=7+b-5'))
    }
    await expect(page.locator('.cm-content')).toBeFocused()
    await page.keyboard.press('ControlOrMeta+z')
    await page.keyboard.press('ControlOrMeta+s')
    await expect.poll(() => readFile(path, 'utf8')).toBe(raw)
  } finally { await closeAndSaveVideo(session, 'math-rename') }
})

test('previews and applies each buffer with independent undo and rejects a stale file', async () => {
  test.setTimeout(90_000)
  const scratch = await mkdtemp(join(tmpdir(), 'neuprose-latex-rename-'))
  const project = join(scratch, 'project'), profile = join(scratch, 'profile')
  await mkdir(project)
  await mkdir(profile)
  const main = join(project, 'main.tex'), part = join(project, 'part.tex'), bibliography = join(project, 'refs.bib')
  const mainText = '\\documentclass{article}\n\\input{part}\n\\bibliography{refs}\n\\label{old}\n\\ref{old}\n\\cite{oldpaper}\n'
  const partText = '\\ref{old}\n'
  const bibText = '@article{oldpaper, title={Example}}\n'
  await writeFile(main, mainText)
  await writeFile(part, partText)
  await writeFile(bibliography, bibText)
  let launched: LaunchedApp | undefined
  try {
    launched = await launchShell({ onboardingSeen: true, userDataDir: profile, videoDir: 'latex-rename',
      openFile: main, env: { NEUPROSE_LATEX_DISABLE_AUTO_DISCOVERY: '1' } })
    const page = await waitForPageWithUrl(launched.app, '://latex/')
    await handleOptionalTexSetup(page)
    await launched.app.evaluate(({ dialog }, path) => {
      dialog.showOpenDialog = (async () => ({ canceled: false, filePaths: [path] })) as typeof dialog.showOpenDialog
    }, project)
    await page.getByRole('button', { name: 'Open folder', exact: true }).click()
    await expect(page.locator('.file-tree .file-row')).toHaveCount(3)
    await page.locator('.file-tree .file-row', { hasText: 'part.tex' }).click()
    const editor = page.locator('.cm-content')
    await expect(editor).toContainText('\\ref{old}')
    await editor.click()
    await page.keyboard.press('ControlOrMeta+End')
    await page.keyboard.insertText('% unsaved')
    await expect(page.locator('.status-bar')).toContainText('Unsaved')
    await page.locator('.file-tree .file-row', { hasText: 'main.tex' }).click()
    const line = page.locator('.cm-line').filter({ hasText: '\\label{old}' })
    await expect(line).toBeVisible()
    let dialog = await contextOnKey(page, line, 'old')
    await dialog.getByLabel('New name').fill('new')
    await expect(dialog).toContainText('3 changes in 2 files')
    const mainGroup = dialog.locator('section').filter({ hasText: 'main.tex' })
    const partGroup = dialog.locator('section').filter({ hasText: 'part.tex' })
    await expect(partGroup).toContainText('Unsaved edits')
    await expect(mainGroup).toContainText('\\label{new}')
    await partGroup.getByRole('button', { name: 'Apply to this file' }).click()
    await expect(partGroup.getByRole('button', { name: 'Applied' })).toBeDisabled()
    await mainGroup.getByRole('button', { name: 'Apply to this file' }).click()
    await expect(mainGroup.getByRole('button', { name: 'Applied' })).toBeDisabled()
    await dialog.getByRole('button', { name: 'Close', exact: true }).last().click()
    await expect(editor).toContainText('\\label{new}')
    await page.keyboard.press('ControlOrMeta+z')
    await expect(editor).toContainText('\\label{old}')
    await expect(editor).toContainText('\\ref{old}')
    await page.getByRole('tab', { name: /part\.tex/ }).click()
    await expect(editor).toContainText('\\ref{new}')
    await expect(editor).toContainText('% unsaved')
    await page.keyboard.press('ControlOrMeta+z')
    await expect(editor).toContainText('\\ref{old}')
    await expect(editor).toContainText('% unsaved')
    expect(await readFile(main, 'utf8')).toBe(mainText)
    expect(await readFile(part, 'utf8')).toBe(partText)

    await page.getByRole('tab', { name: /main\.tex/ }).click()
    dialog = await contextOnKey(page, page.locator('.cm-line').filter({ hasText: '\\cite{oldpaper}' }), 'oldpaper')
    await dialog.getByLabel('New name').fill('newpaper')
    await expect(dialog).toContainText('2 changes in 2 files')
    await dialog.locator('section').filter({ hasText: 'refs.bib' }).getByRole('button', { name: 'Apply to this file' }).click()
    await dialog.locator('section').filter({ hasText: 'main.tex' }).getByRole('button', { name: 'Apply to this file' }).click()
    await dialog.getByRole('button', { name: 'Close', exact: true }).last().click()
    await expect(editor).toContainText('\\cite{newpaper}')
    await page.keyboard.press('ControlOrMeta+z')
    await expect(editor).toContainText('\\cite{oldpaper}')
    await page.getByRole('tab', { name: /refs\.bib/ }).click()
    await expect(editor).toContainText('@article{newpaper')
    await page.keyboard.press('ControlOrMeta+z')
    await expect(editor).toContainText('@article{oldpaper')
    expect(await readFile(bibliography, 'utf8')).toBe(bibText)

    await page.getByRole('tab', { name: /main\.tex/ }).click()
    dialog = await contextOnKey(page, page.locator('.cm-line').filter({ hasText: '\\label{old}' }), 'old')
    await dialog.getByLabel('New name').fill('new')
    await expect(dialog).toContainText('3 changes in 2 files')
    await writeFile(part, '\\ref{old}\n% external change\n')
    await dialog.locator('section').filter({ hasText: 'main.tex' }).getByRole('button', { name: 'Apply to this file' }).click()
    await expect(dialog.getByRole('alert')).toContainText('changed')
    await dialog.getByRole('button', { name: 'Close', exact: true }).last().click()
    await expect(editor).toContainText('\\label{old}')
  } finally {
    if (launched) await closeAndSaveVideo(launched, 'latex-rename')
    const target = resolve(scratch)
    if (dirname(target) !== resolve(tmpdir()) || !basename(target).startsWith('neuprose-latex-rename-')) throw new Error('Invalid fixture path')
    await rm(target, { recursive: true, force: true, maxRetries: 8, retryDelay: 250 })
  }
})
