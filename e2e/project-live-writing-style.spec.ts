import { test, expect } from '@playwright/test'
import { copyFile, mkdir, mkdtemp, readdir, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo } from './helpers'
import { invoke, snapshot } from './agent-v3-helpers'

const endpoint = process.env.NEUPROSE_STYLE_LOCAL_ENDPOINT
const model = process.env.NEUPROSE_STYLE_LOCAL_MODEL
const testSettings = process.env.NEUPROSE_STYLE_TEST_SETTINGS
const original = '参加调查的有120人，18人每天做笔记。调查仅覆盖本市。'
for (const [name, rules] of [
  ['学术', '使用审慎学术语气，保持数值和适用范围。'],
  ['科普', '写给普通读者，用短句和日常用词，保留数值和适用范围。'],
  ['仅查错', '只指出确实存在的错别字，不重写正文，无错请明确说明。'],
]) {
  test('real model applies workspace style ' + name, async () => {
    const info = test.info()
    test.skip(!testSettings && (!endpoint || !model), 'Requires an explicitly configured test model')
    if (!testSettings) expect(new URL(endpoint!).hostname).toBe('127.0.0.1')
    test.setTimeout(720_000)
    const folder = info.outputPath('稿件'), profile = await mkdtemp(join(tmpdir(), 'neu-style-'))
    let session: Awaited<ReturnType<typeof launchShell>> | undefined
    try {
      await mkdir(folder,{recursive:true})
      if (testSettings) await copyFile(testSettings, join(profile,'ai-settings.json'))
      else await writeFile(join(profile,'ai-settings.json'),JSON.stringify({provider:'custom',providers:{custom:{model,apiKey:'',baseUrl:endpoint}}}))
      session = await launchShell({userDataDir:profile,lang:'zh',onboardingSeen:true,videoDir:'live-styles'})
      await session.app.evaluate(({dialog},dir)=>{dialog.showOpenDialog=async()=>({canceled:false,filePaths:[dir]})},folder)
      await session.page.getByTestId('open-project-folder').click()
      const page = session.page
      const current = async () => snapshot(await invoke(page,{type:'bootstrap'}))
      await expect.poll(async ()=>(await current()).projectWorkspaceId).toBeTruthy()
      const state = await current()
      expect((await invoke(session.page,{type:'workspace.style',projectWorkspaceId:state.projectWorkspaceId!,action:'save',name,rules,previous:''})).ok).toBe(true)
      const prompt = '仅在对话中按当前工作区文风处理下列一段，直接给出结果。原稿：' + (name==='仅查错'?original.replace('调查仅覆盖','调察仅覆盖'):original)
      const reply=await invoke(session.page,{type:'run.start',conversationId:state.selectedConversationId!,requestId:'style-real',taskModel:'writing',prompt})
      expect(reply.ok).toBe(true)
      let answer = ''
      let outcome = 'pending'
      await expect.poll(async()=>{
        const s=await current()
        const completed=s.messages.findLast(m=>m.role==='assistant'&&m.completed&&m.text)
        answer=completed?.text??''
        outcome=s.tasks.find(t=>!t.parentTaskId)?.status??'pending'
        return outcome==='failed' || outcome==='waiting_user' || (outcome==='completed' && answer.length>0)
      },{timeout:650000}).toBe(true)
      expect(outcome).toBe('completed')
      await writeFile(info.outputPath('model-response.txt'),answer)
      expect(await readdir(folder)).toEqual([])
      expect(answer).not.toMatch(/Workspace writing brief|Neuprose task options|system-reminder/)
      if(name==='仅查错') {
        expect(answer).toContain('调察')
        expect(answer).toContain('调查')
      } else {
        expect(answer).toContain('120')
        expect(answer).toContain('18')
        expect(answer).toMatch(/本市|该市|这个城市|这座城市/)
      }
    } finally {
      try { if (session) await closeAndSaveVideo(session,'live-style') }
      finally { await rm(profile, {recursive:true, force:true, maxRetries:10, retryDelay:200}) }
    }
  })
}
