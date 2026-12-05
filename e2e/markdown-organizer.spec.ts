import { expect, test } from '@playwright/test'
import { mkdir, readFile, readdir, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { closeAndSaveVideo, launchShell } from './helpers'

test('preview, merge, split and undo Markdown copies from the Home folder', async ({}, info) => {
  const root = info.outputPath('项目')
  const profile = info.outputPath('配置')
  const target = join(root, 'chapters')
  await mkdir(target, { recursive: true })
  await mkdir(profile, { recursive: true })
  const draft = '## Intro\n\n跳到[方法](#method) [^n]\n\n## Method\n\n说明\n\n[^n]: 甲脚注\n'
  const other = '## Intro\n\n跳到[开头](#intro) [^n]\n\n[^n]: 乙脚注\n'
  await writeFile(join(root, 'alpha.md'), draft)
  await writeFile(join(root, 'beta.md'), other)
  const active = await launchShell({
    userDataDir: profile, lang: 'zh', onboardingSeen: true, videoDir: 'markdown-organizer',
    settings: { defaultSaveDir: root },
    env: { NEUPROSE_AUTH_DIR: join(profile, 'auth'), NEUPROSE_AUDIT_LOG: 'off' },
  })
  const { page, app } = active
  try {
    await app.evaluate(({ dialog }, folder) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [folder] })
    }, root)
    await page.getByTestId('open-project-folder').click()
    await page.getByRole('checkbox', { name: '选择 alpha.md' }).check()
    await page.getByRole('checkbox', { name: '选择 beta.md' }).check()
    await page.getByRole('button', { name: '合并为稿件' }).click()
    const merge = page.getByRole('dialog', { name: '合并为稿件' })
    await merge.getByRole('textbox', { name: /成果子文件夹/ }).fill('chapters')
    await merge.getByRole('textbox', { name: /按顺序每行/ }).fill('alpha.md\nbeta.md')
    const save = merge.getByRole('button', { name: '创建文件' })
    await expect(save).toBeDisabled()
    await merge.getByRole('button', { name: '预览' }).click()
    await expect(merge.getByText('chapters/merged.md · alpha.md, beta.md')).toBeVisible()
    await expect(save).toBeEnabled()
    await expect(readFile(join(target, 'merged.md'))).rejects.toMatchObject({ code: 'ENOENT' })
    await save.click()
    const undo = merge.getByRole('button', { name: '撤回创建' })
    await expect(undo).toBeVisible()
    const merged = await readFile(join(target, 'merged.md'), 'utf8')
    expect(merged).toContain('[开头](#intro-1) [^2-n]')
    expect(merged).toContain('[^1-n]: 甲脚注')
    expect(merged).toContain('[^2-n]: 乙脚注')
    await undo.click()
    await expect(merge.getByRole('status')).toHaveText('已移除本次创建的文件。')
    await merge.getByRole('button', { name: '取消' }).click()
    await expect(readFile(join(target, 'merged.md'))).rejects.toMatchObject({ code: 'ENOENT' })

    await page.getByRole('checkbox', { name: '选择 beta.md' }).uncheck()
    await page.getByRole('button', { name: '拆为章节' }).click()
    const split = page.getByRole('dialog', { name: '拆为章节' })
    await split.getByRole('textbox', { name: /成果子文件夹/ }).fill('chapters')
    await writeFile(join(target, '02-method.md'), 'existing')
    await split.getByRole('button', { name: '预览' }).click()
    await expect(split.getByText(/02-method.md · The destination already exists/)).toBeVisible()
    await expect(split.getByRole('button', { name: '创建文件' })).toBeDisabled()
    expect(await readFile(join(target, '02-method.md'), 'utf8')).toBe('existing')
    await rm(join(target, '02-method.md'))
    await split.getByRole('button', { name: '预览' }).click()
    await split.getByRole('button', { name: '创建文件' }).click()
    await expect(split.getByRole('button', { name: 'chapters/01-intro.md' })).toBeVisible()
    expect(await readdir(target)).toEqual(['01-intro.md', '02-method.md'])
    expect(await readFile(join(target, '01-intro.md'), 'utf8')).toContain('[方法](02-method.md#method) [^n]')
    expect(await readFile(join(target, '01-intro.md'), 'utf8')).toContain('[^n]: 甲脚注')
    expect(await readFile(join(root, 'alpha.md'), 'utf8')).toBe(draft)
    expect(await readFile(join(root, 'beta.md'), 'utf8')).toBe(other)
  } finally {
    await closeAndSaveVideo(active, 'markdown-organizer')
  }
})
