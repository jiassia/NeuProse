import { expect, it, vi } from 'vitest'
import { createHash } from 'node:crypto'
import { createServer } from 'node:http'
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { tmpdir } from 'node:os'
import { ControlLedger, DshRuntimeAdapter, RuntimeRouter, type ConversationScope, type RuntimeToolDefinition, type RuntimeSandboxRunner } from '../src/index'

const runtimeDirectory = resolve(import.meta.dirname, '../../../tools/runtime')
// The worker and its Windows ownership driver both cold-start before a tool can request input.
const startupTimeout = 60000
const windows = it.skipIf(process.platform !== 'win32')
const scope: ConversationScope = { accountScope:'local', documentId:'argv', workspaceId:'argv-space', conversationId:'argv-test' }
type Call = [string, Record<string,unknown>]
async function fixture(mode: 'ask'|'full'|'auto', plan: (dir:string)=>Call[], scripts: (dir:string)=>RuntimeToolDefinition[] = ()=>[]) {
  const dir = mkdtempSync(join(tmpdir(),'neuprose-argv-')), calls=plan(dir), replies:string[] = [], names:string[][] = []
  let index=0
  const server=createServer(async(req,res)=>{
    let wire='';for await (const chunk of req) wire+=chunk
    const body=JSON.parse(wire); names.push((body.tools??[]).map((t:any)=>t.function?.name))
    const last=body.messages.at(-1);if(last.role==='tool')replies.push(typeof last.content==='string'?last.content:JSON.stringify(last.content))
    res.writeHead(200,{'Content-Type':'text/event-stream'})
    const send=(delta:unknown,finish_reason:string|null=null)=>res.write('data: '+JSON.stringify({id:'argv-'+index,model:'fixture',object:'chat.completion.chunk',choices:[{index:0,delta,finish_reason}]})+'\n\n')
    send({role:'assistant'});const call=calls[index++]
    if(call){send({tool_calls:[{index:0,id:'literal-call-'+index,type:'function',function:{name:call[0],arguments:JSON.stringify(call[1])}}]});send({},'tool_calls')}
    else {send({content:'Done.'});send({},'stop')} res.end('data: [DONE]\n\n')
  })
  await new Promise<void>(r=>server.listen(0,'127.0.0.1',r))
  const ledger=new ControlLedger(join(dir,'ledger.json'))
  const tools=scripts(dir)
  const adapter=new DshRuntimeAdapter({runtimeDirectory,dataDirectory:join(dir,'dsh'),commandMode:()=>mode,provider:{model:'fixture',baseURL:`http://127.0.0.1:${(server.address() as {port:number}).port}/v1`,apiKey:'fixture-private-key'},tools:()=>tools})
  const router=new RuntimeRouter({ledger,adapter,resolveScope:s=>({...s,documentKind:'docs',segmentId:'argv-fixture'}),bindSession:()=>{},fenceTargets:async()=>({state:'revoked'})})
  const workspace=adapter.workspaceDirectory(scope)
  return {dir,workspace,replies,names,router,start:()=>router.start({scope,requestId:'argv-fixture',prompt:'Exercise the selected literal command fixture.',entryChannel:'sidebar'}),
    async finished(runId:string){await vi.waitFor(()=>{const r=router.getRun(scope,runId);expect(r.status,JSON.stringify({r,replies})).toBe('completed')},{timeout:45000,interval:100})},
    async close(){await router.close();server.closeAllConnections();await new Promise<void>(r=>server.close(()=>r()));rmSync(dir,{recursive:true,force:true})}}
}

windows('真实 SDK 使用内置 Python、逐项 argv 与独立 stdin，并保留 ACL、超时和退出状态',async()=>{
  const args=['中文 空格','a"b',"a'b",'literal & pipe |','back\\slash',''], stdin='独立输入\n第二行'
  const f=await fixture('auto',dir=>[
    ['run_python',{code:'#'+'x'.repeat(34000)+`\nimport sys,os,json,pathlib\npathlib.Path('argv.json').write_text(json.dumps([sys.argv[1:],sys.stdin.read(),os.getenv('NEUPROSE_MODEL_KEY'),os.getenv('HTTPS_PROXY')]),encoding='utf-8')\nprint('workspace-ok')`,args,stdin}],
    ['exec_command',{program:'python',args:['-X','utf8','-c',"import sys,json,pathlib;pathlib.Path('direct.json').write_text(json.dumps(sys.argv[1:]));sys.exit(17)",...args]}],
    ['run_python',{code:`from pathlib import Path\nPath(${JSON.stringify(join(dir,'outside.txt'))}).write_text('no')`}],
    ['exec_command',{program:'pwsh.exe',args:[]}],
    ['run_python',{code:'print(1)',cwd:dir}],
    ['run_python',{code:'import time;time.sleep(15)',timeoutMs:1000}],
  ])
  try{const r=await f.start();await f.finished(r.runId)
    expect(f.names[0]).toEqual(expect.arrayContaining(['run_python','exec_command']))
    for(const tool of ['pwsh','powershell','bash','terminal_open','terminal_send'])expect(f.names[0]).not.toContain(tool)
    expect(f.replies[0]).toContain('workspace-ok'); expect(JSON.parse(readFileSync(join(f.workspace,'argv.json'),'utf8'))).toEqual([args,stdin,null,null]);expect(JSON.parse(readFileSync(join(f.workspace,'direct.json'),'utf8'))).toEqual(args)
    expect(f.replies[1]).toMatch(/"exitCode"\s*:\s*17/);expect(f.replies[2]).toMatch(/PermissionError|Access is denied/i);expect(existsSync(join(f.dir,'outside.txt'))).toBe(false)
    expect(f.replies[3]).toContain('CAPABILITY_DENIED');expect(f.replies[4]).toContain('outside the session workspace');expect(f.replies[5]).toContain('TIMEOUT')
  }finally{await f.close()}
},90000)

windows('相同工具名的不同代码逐次审批且拒绝后无文件副作用',async()=>{
  const f=await fixture('ask',()=>[['run_python',{code:"open('one','w').close()"}],['run_python',{code:"open('two','w').close()"}]])
  try{const r=await f.start();for(const [name,decision] of [['one','allow-task'],['two','deny']] as const){
    await vi.waitFor(()=>expect(f.router.pendingInteractions(scope)[0]?.prompt).toContain(name),{timeout:startupTimeout,interval:50})
    const q=f.router.pendingInteractions(scope)[0]!;expect(q.prompt).toContain(`open('${name}','w').close()`);expect(q.allowTask).not.toBe(true)
    await f.router.answer({scope,runId:r.runId,interactionId:q.interactionId,answer:'',decision})
  }await f.finished(r.runId);expect(existsSync(join(f.workspace,'one'))).toBe(true);expect(existsSync(join(f.workspace,'two'))).toBe(false)
  }finally{await f.close()}
},90000)

windows('本机模式取消真实进程及其子进程',async()=>{
  const f=await fixture('full',()=>[['run_python',{code:`import subprocess,sys,time,pathlib,os,json\np=subprocess.Popen([sys.executable,'-c','import time;time.sleep(30)'])\npathlib.Path('ids').write_text(json.dumps([os.getpid(),p.pid]))\ntime.sleep(30)`}]])
  try{const r=await f.start();const marker=join(f.workspace,'ids');await vi.waitFor(()=>expect(existsSync(marker)).toBe(true),{timeout:startupTimeout,interval:50})
    const ids:number[]=JSON.parse(readFileSync(marker,'utf8'));expect(ids).toHaveLength(2);await f.router.cancel({scope,runId:r.runId})
    await vi.waitFor(()=>{for(const pid of ids)expect(()=>process.kill(pid,0)).toThrow()},{timeout:10000,interval:50})
  }finally{await f.close()}
},90000)

windows('已注册脚本从真实运行绑定执行 Python 和 Node，拒绝更改后的摘要及旧 PowerShell',async()=>{
  const f=await fixture('full',()=>['saved_py','saved_js','saved_changed','saved_legacy'].map(n=>[n,{message:'输入'}]),dir=>{
    const specs:Array<[string,RuntimeSandboxRunner['entryRuntime'],string,string]>=[
      ['saved_py','python','正常.py',`import json,sys,os
print(json.dumps([json.load(sys.stdin)['message'],os.environ['AGENT_TOOL_ID']],ensure_ascii=False))`],
      ['saved_js','node','正常.mjs',`import {readFileSync} from 'node:fs';console.log(JSON.stringify([JSON.parse(readFileSync(0,'utf8')).message,process.env.AGENT_TOOL_ID]))`],
      ['saved_changed','python','已变更.py',`print('unapproved')`],['saved_legacy','powershell','历史.ps1','Write-Output legacy'],
    ]
    return specs.map(([name,entryRuntime,file,code])=>{
      const scriptPath=join(dir,file);writeFileSync(scriptPath,code)
      const sandboxRunner:RuntimeSandboxRunner={kind:'script',toolId:name,entryRuntime,scriptPath,sha256:createHash('sha256').update(name==='saved_changed'?'original':code).digest('hex')}
      return {name,description:name,inputSchema:{type:'object',properties:{message:{type:'string'}}},effect:'read',sandboxRunner,resolveSandboxRunner:async()=>sandboxRunner,execute:async()=>{throw Error('必须通过载体运行')}}
    })
  })
  try{const r=await f.start();await f.finished(r.runId);expect(f.replies[0]).toContain('输入');expect(f.replies[0]).toContain('saved_py');expect(f.replies[1]).toContain('输入');expect(f.replies[1]).toContain('saved_js');expect(f.replies[2]).toContain('digest changed');expect(f.replies[3]).toContain('unsupported or legacy')}
  finally{await f.close()}
},90000)
