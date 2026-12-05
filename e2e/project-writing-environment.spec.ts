import { test, expect } from '@playwright/test'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

test('a versioned compiler diagnostic previews one closing command, supports undo, and saves only that line', async ({}, info) => {
  test.setTimeout(150_000)
  const profile = info.outputPath('profile'), source = info.outputPath('chapter.tex')
  await mkdir(profile, { recursive: true })
  const original = ['\\documentclass{article}', '\\begin{document}', '\\begin{itemize}',
    '% \\end{itemize} in a comment', '\\item A real item.', '\\end{document}', ''].join('\n')
  const fixed = original.replace('\\end{document}', '\\end{itemize}\n\\end{document}')
  await writeFile(source, original)
  const app = await launchShell({ userDataDir: profile, openFile: source, lang: 'en', onboardingSeen: true,
    videoDir: 'writing-environment-repair', env: { NEUPROSE_LATEX_DISABLE_AUTO_DISCOVERY: '1' } })
  try {
    const page = await waitForPageWithUrl(app.app, '://latex/')
    await expect(page.locator('.cm-content')).toContainText('A real item.')
    if (process.platform === 'win32') {
      const prompt = page.getByRole('dialog', { name: 'Configure TeX Live' })
      await expect(prompt).toBeVisible()
      await prompt.getByRole('button', { name: 'Later' }).click()
    }
    // This checks the editor's result handling with a captured XeLaTeX diagnostic.
    // A system TeX installation is not required for undo, revision checks, or the real save path.
    await app.app.evaluate(({ ipcMain, webContents }) => {
      ipcMain.removeHandler('latex:compile')
      ipcMain.handle('latex:compile', (_event, input: { rootFileId: string }) => ({
        buildId: 'environment-diagnostic', status: 'failed', diagnostics: [{
          severity: 'error', fileId: input.rootFileId, line: 6,
          message: 'LaTeX Error: \\begin{itemize} on input line 3 ended by \\end{document}.',
        }],
      }))
      for (const view of webContents.getAllWebContents()) if (view.getURL().includes('://latex/'))
        view.send('latex:compiler-status-changed', { available: true, state: 'available', generation: 'fixture' })
    })
    const compile = page.getByTestId('latex-compile')
    await expect(compile).toBeEnabled()
    const auto = page.getByTestId('latex-auto-compile')
    if (await auto.getAttribute('aria-pressed') === 'true') await auto.click()
    const repair = page.locator('.latex-problem button').filter({ has: page.locator('code', { hasText: '\\end{itemize}' }) })
    await compile.click()
    await expect(repair).toBeVisible()
    await page.screenshot({ path: info.outputPath('环境修复预览.png') })
    await repair.click()
    await expect(page.locator('.cm-line').filter({ hasText: /^\\end\{itemize\}$/ })).toHaveCount(1)
    await expect(repair).toHaveCount(0)
    await page.locator('.cm-content').focus()
    await page.keyboard.press('ControlOrMeta+z')
    await expect(page.locator('.cm-line').filter({ hasText: /^\\end\{itemize\}$/ })).toHaveCount(0)
    await compile.click()
    await expect(repair).toBeVisible()
    await repair.click()
    await page.locator('.cm-content').focus()
    await page.keyboard.press('ControlOrMeta+s')
    await expect.poll(() => readFile(source, 'utf8')).toBe(fixed)
  } finally { await closeAndSaveVideo(app, 'environment-repair') }
})
