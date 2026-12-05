import { expect, test } from '@playwright/test'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from './helpers'

test('LaTeX dependency report follows the main file, locates a child source and survives saving and reopening', async ({}, info) => {
  test.setTimeout(180_000)
  const folder = info.outputPath('manuscript'), profile = info.outputPath('profile')
  await mkdir(join(folder, 'chapters'), { recursive: true })
  await mkdir(profile, { recursive: true })
  const main = join(folder, 'main.tex'), child = join(folder, 'chapters', 'results.tex')
  const master = String.raw`\documentclass{article}
\begin{document}
\label{fig:valid}
\input{chapters/results}
\bibliography{sources}
\end{document}`
  const chapter = String.raw`% 保留这里和下一行的原文
\verb|\ref{fig:wrong}|
Results.
\ref{fig:wrong}
\cite{sample}
\includegraphics{missing-plot}`
  await writeFile(main, master)
  await writeFile(child, chapter)
  await writeFile(join(folder, 'sources.bib'), '@article{sample,title={Paper}}')
  await writeFile(join(folder, 'separate.tex'), String.raw`\label{fig:wrong}\ref{unrelated}`)
  let app: LaunchedApp | undefined
  const open = async () => {
    app = await launchShell({ userDataDir: profile, openFile: main, lang: 'en', onboardingSeen: true,
      videoDir: 'writing-dependencies', env: { NEUPROSE_LATEX_DISABLE_AUTO_DISCOVERY: '1' } })
    const page = await waitForPageWithUrl(app.app, '://latex/')
    if (process.platform === 'win32') {
      const compiler = page.getByRole('dialog', { name: 'Configure TeX Live' })
      await expect(compiler).toBeVisible()
      await compiler.getByRole('button', { name: 'Later' }).click()
    }
    await app.app.evaluate(({ dialog }, path) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [path] })
    }, folder)
    await page.getByRole('button', { name: 'Open folder', exact: true }).click()
    await expect(page.locator('.sidebar-heading small')).toHaveText('Project folder')
    await page.getByRole('button', { name: 'Dependencies', exact: true }).click()
    return page
  }
  try {
    let page = await open()
    let list = page.getByTestId('latex-dependency-list')
    await expect(list.getByRole('button')).toHaveCount(2)
    await list.getByRole('button', { name: /Label definition not found.*fig:wrong/ }).click()
    await expect(page.locator('.cm-activeLine')).toHaveText('\\ref{fig:wrong}')
    await page.keyboard.press('Home')
    await page.keyboard.press('Shift+End')
    await page.keyboard.insertText('\\ref{fig:valid}')
    await page.keyboard.press('ControlOrMeta+s')
    const expected = chapter.replace('\n\\ref{fig:wrong}\n', '\n\\ref{fig:valid}\n')
    await expect.poll(() => readFile(child, 'utf8')).toBe(expected)
    await expect(list.getByRole('button')).toHaveCount(1)
    await closeAndSaveVideo(app!, 'writing-saved')
    app = undefined
    page = await open()
    list = page.getByTestId('latex-dependency-list')
    await expect(list.getByRole('button')).toHaveCount(1)
    await list.getByRole('button', { name: /missing-plot/ }).click()
    await expect(page.locator('.cm-activeLine')).toHaveText('\\includegraphics{missing-plot}')
    expect(await readFile(main, 'utf8')).toBe(master)
    await page.screenshot({ path: info.outputPath('依赖核对.png') })
  } finally { if (app) await closeAndSaveVideo(app, 'writing-reopened') }
})
