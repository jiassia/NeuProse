import { expect, test, type Page } from '@playwright/test'
import { mkdir, readFile, utimes, writeFile } from 'node:fs/promises'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

async function edit(page: Page, mode: 'visual' | 'source', text: string) {
  if (mode === 'source') {
    if (!(await page.locator('.source-textarea').isVisible())) {
      const visual = page.locator('.tiptap').first()
      await expect(visual).toContainText(/original|base!/)
      await visual.press('ControlOrMeta+e')
    }
    await page.locator('.source-textarea').fill(text)
  } else {
    const editor = page.locator('.tiptap').first()
    await editor.click()
    await editor.press('Control+a')
    await page.keyboard.insertText(text)
  }
}

for (const mode of ['visual','source'] as const) {
  test(mode+' conflict allows cancelling, refusing the original destination, and saving both real files', async ({},info)=>{
    await mkdir(info.outputDir,{recursive:true})
    const source=info.outputPath('draft.md'), copy=info.outputPath('retained.md')
    await writeFile(source,'original')
    const app=await launchShell({openFile:source,userDataDir:info.outputPath('profile'),lang:'en',onboardingSeen:true,videoDir:'markdown-conflict'})
    try {
      const page=await waitForPageWithUrl(app.app,'://markdown/')
      await edit(page,mode,'my unsaved edits')
      await writeFile(source,'outside revision')
      const notice=page.locator('.disk-notice')
      await expect(notice).toBeVisible()
      await page.keyboard.press('Control+s')
      await expect(notice).toBeVisible()
      await app.app.evaluate(({dialog},paths)=>{
        dialog.showSaveDialog=async()=>{
          const path=paths.shift()
          return path?{canceled:false,filePath:path}:{canceled:true,filePath:''}
        }
      },['',source,copy])
      const saveCopy=notice.getByRole('button',{name:/Save As/i})
      await saveCopy.click()
      await expect(notice).toBeVisible()
      await saveCopy.click()
      await expect(notice).toBeVisible()
      expect(await readFile(source,'utf8')).toBe('outside revision')
      await saveCopy.click()
      await expect.poll(async()=>(await readFile(copy,'utf8').catch(()=> '')).trimEnd()).toBe('my unsaved edits')
      await expect(notice).toHaveCount(0)
      expect(await readFile(source,'utf8')).toBe('outside revision')
    } finally {await closeAndSaveVideo(app,'conflict-'+mode)}
  })
}

test('two loaded windows with the same original keep the first save even when its size and timestamp match',async({},info)=>{
  await mkdir(info.outputDir,{recursive:true})
  const path=info.outputPath('shared.md'),time=new Date('2024-02-02T00:00:00Z')
  await writeFile(path,'base!'); await utimes(path,time,time)
  const options={openFile:path,onboardingSeen:true,lang:'en' as const,videoDir:'same-version-conflict'}
  const first=await launchShell({...options,userDataDir:info.outputPath('one')})
  try {
    const second=await launchShell({...options,userDataDir:info.outputPath('two')})
    try {
      const a=await waitForPageWithUrl(first.app,'://markdown/'), b=await waitForPageWithUrl(second.app,'://markdown/')
      await edit(a,'source','first');await edit(b,'source','later')
      await a.keyboard.press('Control+s')
      await expect.poll(()=>readFile(path,'utf8')).toBe('first')
      await utimes(path,time,time)
      await b.keyboard.press('Control+s')
      await expect(b.locator('.disk-notice')).toBeVisible()
      expect(await b.locator('.source-textarea').inputValue()).toBe('later')
      expect(await readFile(path,'utf8')).toBe('first')
    } finally {await closeAndSaveVideo(second,'same-version-two')}
  } finally {await closeAndSaveVideo(first,'same-version-one')}
})
