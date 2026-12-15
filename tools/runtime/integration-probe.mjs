import { spawn } from 'node:child_process'
import { createServer } from 'node:http'
import { JsonRpcLineTransport } from '@deepseek-ai/dsh-sdk-protocol'
import { dirname,join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { randomUUID } from 'node:crypto'
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
const directory=dirname(fileURLToPath(import.meta.url))
const researchProbe=process.argv.includes('--research-policy')
const longWorkspace=process.argv.includes('--long-workspace')
const probeRoot=researchProbe||longWorkspace?mkdtempSync(join(tmpdir(),'neuprose-sdk-probe-')):join(directory,'integration-home',randomUUID())
const home=longWorkspace?join(probeRoot,...Array(5).fill('自定义用户数据 测试'.repeat(6))):probeRoot
if(longWorkspace) mkdirSync(home,{recursive:true})
const previewPath=join(home,'captured.png'), unissuedPreviewPath=join(home,'unissued.png')
if(researchProbe){
  const image=Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAEUlEQVR4AWP8DwQMQMDEAAUAPfgEADYYS7QAAAAASUVORK5CYII=', 'base64')
  for(const path of [previewPath,unissuedPreviewPath])writeFileSync(path,image)
}
const seen=[],seenHeaders=[],notifications=[],toolCalls=[],questions=[],budgetReservations=[],failures=[]
const reply=(response,content,tool)=>{
  response.writeHead(200,{'Content-Type':'text/event-stream','Cache-Control':'no-cache'})
  const emit=(delta,finish_reason=null)=>response.write(`data: ${JSON.stringify({id:'chatcmpl-probe',object:'chat.completion.chunk',created:1,model:'probe-model',choices:[{index:0,delta,finish_reason}]})}\n\n`)
  emit({role:'assistant'})
  if(tool){emit({tool_calls:[{index:0,id:`call-${randomUUID()}`,type:'function',function:{name:tool.name,arguments:JSON.stringify(tool.args)}}]});emit({},'tool_calls')}
  else{emit({content});emit({},'stop')}
  response.write(`data: ${JSON.stringify({id:'chatcmpl-probe',object:'chat.completion.chunk',choices:[],usage:{prompt_tokens:100,completion_tokens:30,total_tokens:130}})}\n\n`)
  response.end('data: [DONE]\n\n')
}
const server=createServer(async(request,response)=>{
  let text='';for await(const chunk of request)text+=chunk
  try{
    const body=JSON.parse(text),messages=body.messages??[]
    seen.push(body)
    seenHeaders.push(request.headers)
    const user=messages.filter(message=>message.role==='user'&&JSON.stringify(message.content).includes('PROBE_')).at(-1)?.content
    const userText=typeof user==='string'?user:JSON.stringify(user)
    const last=messages.at(-1)
    if(userText?.includes('PROBE_RESEARCH_POLICY')){
      const count=messages.filter(message=>message.role==='tool').length
      const steps=[
        {name:'context_reference_read',args:{}},
        {name:'office_capture_page_images',args:{}},
        {name:'read_image',args:{file_path:previewPath}},
        {name:'read_image',args:{file_path:unissuedPreviewPath}},
      ]
      reply(response,'research policy probe complete',steps[count])
      return
    }
    if(userText?.includes('PROBE_CANCEL')){setTimeout(()=>reply(response,'late result'),2000);return}
    if(userText?.includes('PROBE_FAILURE')){response.writeHead(400,{'Content-Type':'application/json'});response.end(JSON.stringify({error:{message:'Deliberate local probe rejection',type:'invalid_request_error'}}));return}
    if(userText?.includes('PROBE_QUESTION')){
      if(last?.role!=='tool')reply(response,'',{name:'ask_user_question',args:{questions:[{id:'probe-q',question:'Choose the document title'}]}})
      else reply(response,'question answered')
      return
    }
    if(userText?.includes('PROBE_TEAM_CHILD')){reply(response,'child completed');return}
    if(userText?.includes('PROBE_TEAM')){
      const results=messages.filter(message=>message.role==='tool')
      if(!results.length)reply(response,'',{name:'spawn_teammate',args:{name:'probe-child',description:'Read-only analysis probe',prompt:'PROBE_TEAM_CHILD return child completed',context:'fresh'}})
      else if(!results.some(result=>String(result.content).includes('Probe shared task')))reply(response,'',{name:'team_task_create',args:{subject:'Probe shared task',description:'Verify real team task board'}})
      else reply(response,'team complete')
      return
    }
    if(userText?.includes('PROBE_ROUND_2')){reply(response,messages.some(message=>message.role==='tool')?'round two retained tool history':'history missing');return}
    if(last?.role!=='tool')reply(response,'',{name:'office_probe_read',args:{query:'live-state'}})
    else reply(response,'round one complete')
  }catch(error){failures.push(error.message);response.writeHead(500);response.end()}
})
await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve))
const port=server.address().port
const compatibility=process.argv.includes('--compat')
const provider={model:'probe-model',baseURL:`http://127.0.0.1:${port}/v1`,apiKey:compatibility?'':'local-probe-not-a-secret',headers:{'x-probe-tenant':'fixture'},...(compatibility?{bodyExtras:{enable_thinking:false,reasoning_effort:'medium'},omitTemperature:true,useMaxCompletionTokens:true,echoReasoning:true}:{})}
async function launch(readOnly=false){
  const child=spawn(join(directory,process.platform==='win32'?'node.exe':'node'),[join(directory,'host.mjs')],{shell:false,windowsHide:true,stdio:['pipe','pipe','pipe']})
  const exited=new Promise(resolve=>{child.once('exit',resolve);child.once('error',resolve)})
  child.stderr.on('data',data=>process.stderr.write(data))
  const peer=new JsonRpcLineTransport(child.stdout,child.stdin)
  const settled=new Map()
  peer.onRequest(async(method,params)=>{
    if(method==='app/budget.reserve'){budgetReservations.push(params);return{reserved:true,attemptId:params.attemptId}}
    if(method==='app/tool.execute'){
      toolCalls.push(params)
      if(researchProbe && params.name==='office_capture_page_images')return{pages:[{imagePath:previewPath}]}
      return{content:'current unsaved native document',receiptId:'probe-read-only'}
    }
    if(method==='app/interaction'){questions.push(params);return{answers:params.request.questions.map(question=>({id:question.id,selected:[],custom:'Probe answer'}))}}
    throw new Error('Unexpected reverse request')
  })
  peer.onNotification((method,params)=>{notifications.push({method,params});if(method==='host.settled'||method==='host.error'){settled.get(params.runId)?.(params);settled.delete(params.runId)}})
  peer.start()
  const researchTools=['context_reference_read','office_capture_page_images'].map(name=>({
    name,description:'Research probe authority',inputSchema:{type:'object',properties:{},additionalProperties:false},effect:'read',
  }))
  const close=async()=>{
    try{await peer.request('host.close',{},AbortSignal.timeout(5000))}
    catch{child.kill()}
    await exited
    peer.close()
  }
  try {
    await peer.request('host.initialize',{dataDirectory:home,...(readOnly?{readOnly:true}:{provider:researchProbe?{...provider,vision:true}:provider}),
      ...(researchProbe?{researchSourcesOnly:true,commandMode:'full'}:{}),
      tools:readOnly?[]:researchProbe?researchTools:[{name:'office_probe_read',description:'Read the current live document',inputSchema:{type:'object',properties:{query:{type:'string'}},required:['query'],additionalProperties:false},effect:'read'}]})
  } catch(error) {
    await close()
    throw error
  }
  return{peer,child,wait:runId=>new Promise(resolve=>settled.set(runId,resolve)),close}
}
let runtime
const checks={}
try{
  runtime=await launch()
  const sessionId=randomUUID()
  if(researchProbe){
    const done=runtime.wait('research')
    await runtime.peer.request('host.start',{runId:'research',sessionId,digest:'research',prompt:'PROBE_RESEARCH_POLICY'})
    const outcome=await done
    if(outcome.message)throw new Error(outcome.message)
    const menus=seen.map(request=>request.tools?.map(tool=>tool.function?.name)??[])
    checks.contextAndCapture=toolCalls.map(call=>call.name).join(',')==='context_reference_read,office_capture_page_images'
    checks.previewAdvertised=menus.some(menu=>menu.includes('read_image'))
    checks.commandsHidden=menus.length>0&&menus.every(menu=>!menu.some(name=>['bash','run_python','exec_command','read_file','write_file','list_directory','search_files'].includes(name)))
    const sandbox=JSON.parse(readFileSync(join(home,'product.patch.json'),'utf8')).find(item=>item.id==='sandbox-policy')?.config
    checks.fullModeIgnored=sandbox?.mode==='workspace-write'&&!sandbox.additionalWritableRoots?.length
    checks.authorizedImageDelivered=seen.some(request=>request.messages.some(message=>JSON.stringify(message.content).includes('data:image/png;base64,')))
    const history=await runtime.peer.request('host.history',{sessionId,limit:100})
    checks.unissuedImageDenied=JSON.stringify(history.items).includes('use an image path issued by a preview tool')
    checks.completed=outcome.completion?.runtimeStatus==='completed'
    const previewResults = history.items.filter(item=>item.role==='tool'&&item.toolName==='read_image')
      .map(item=>({isError:item.isError,content:item.content?.map(block=>block.type==='text'&&item.isError
        ? String(block.text).slice(0,160):block.type)}))
    console.log(JSON.stringify({kind:'real-dsh-research-policy-probe',checks,requestCount:seen.length,failures,
      ...(!checks.authorizedImageDelivered?{previewResults}:{} )},null,2))
    if(Object.values(checks).some(value=>!value)||failures.length)process.exitCode=1
  }else{
  for(const[runId,prompt]of[['one','/permission PROBE_ROUND_1 文档字面内容'],['two','PROBE_ROUND_2']]){
    const done=runtime.wait(runId)
    await runtime.peer.request('host.start',{runId,sessionId,digest:runId,prompt})
    const outcome=await done;if(outcome.message)throw new Error(outcome.message)
  }
  const history=await runtime.peer.request('host.history',{sessionId,limit:100})
  checks.literalPrompt=seen.some(request=>JSON.stringify(request.messages).includes('/permission PROBE_ROUND_1'))
  checks.toolBridge=toolCalls.length===1&&Boolean(toolCalls[0].toolCallId)
  checks.actualToolHistoryMapping=history.items.some(message=>message.role==='tool'&&message.toolName==='office_probe_read'&&message.toolCallId===toolCalls[0]?.toolCallId&&message.toolArguments==='{"query":"live-state"}'&&history.items.some(assistant=>assistant.role==='assistant'&&assistant.content?.some(block=>block.type==='tool-call'&&block.id===message.toolCallId&&block.name===message.toolName)))
  checks.twoRounds=JSON.stringify(history).includes('round two retained tool history')
  checks.realStream=notifications.some(event=>event.method==='host.event'&&event.params.method==='app/stream')
  const committedIds=new Set(history.items.filter(message=>message.role==='assistant').map(message=>message.id))
  const rootSettlements=notifications.filter(event=>event.method==='host.event'&&event.params.method==='app/stream'&&event.params.params.sessionId===sessionId&&event.params.params.frame.type==='end'&&event.params.params.committedMessageId)
  checks.actualStreamMessageMapping=rootSettlements.length>0&&rootSettlements.every(event=>committedIds.has(event.params.params.committedMessageId)&&event.params.params.committedMessageId!==event.params.params.frame.attemptId)
  const before=seen.length
  const duplicate=await runtime.peer.request('host.start',{runId:'two',sessionId,digest:'two',prompt:'PROBE_ROUND_2'})
  await new Promise(resolve=>setTimeout(resolve,100))
  checks.promptDeduplicated=Boolean(duplicate.messageId)&&seen.length===before
  await runtime.close();runtime=await launch(true)
  const restored=await runtime.peer.request('host.history',{sessionId,resume:true,limit:100})
  checks.historyResume=JSON.stringify(restored).includes('round two retained tool history')
  checks.providerFreeColdHistory=checks.historyResume&&seen.length===before
  if(longWorkspace){
    const workspace=join(home,'workspace')
    const sandbox=JSON.parse(readFileSync(join(home,'product.patch.json'),'utf8')).find(item=>item.id==='sandbox-policy')?.config
    const session=JSON.parse(readFileSync(join(home,'storages','session_projcache','sessions',sessionId+'.json'),'utf8'))
    checks.longWorkspace=workspace.length>258
    checks.originalSandbox=sandbox?.mode==='workspace-write'&&sandbox.workspaceRoot===workspace
    checks.originalSessionCwd=session.record.identity.cwd===workspace
  }
  try{await runtime.peer.request('host.start',{runId:'forbidden-history-run',sessionId,digest:'forbidden',prompt:'must not infer'});checks.historyReadOnlyNoPrompt=false}catch(error){checks.historyReadOnlyNoPrompt=String(error.message).includes('read-only')&&seen.length===before}
  await runtime.close();runtime=await launch()
  const teamSession=randomUUID(),teamDone=runtime.wait('team')
  await runtime.peer.request('host.start',{runId:'team',sessionId:teamSession,digest:'team',prompt:'PROBE_TEAM'})
  const teamOutcome=await teamDone;if(teamOutcome.message)throw new Error(teamOutcome.message)
  const team=await runtime.peer.request('app/team.inspect',{sessionId:teamSession})
  checks.realSubagent=notifications.some(event=>event.params?.method==='subagent.started')&&notifications.some(event=>event.params?.method==='subagent.finished')
  checks.teamTaskBoard=team.tasks.some(task=>JSON.stringify(task).includes('Probe shared task'))
  const questionSession=randomUUID(),questionDone=runtime.wait('question')
  await runtime.peer.request('host.start',{runId:'question',sessionId:questionSession,digest:'question',prompt:'PROBE_QUESTION'})
  await questionDone
  checks.realQuestionHandler=questions.length===1
  const failedSession=randomUUID(),failedDone=runtime.wait('failure')
  await runtime.peer.request('host.start',{runId:'failure',sessionId:failedSession,digest:'failure',prompt:'PROBE_FAILURE'})
  const failedOutcome=await failedDone
  checks.providerFailureNotCompleted=failedOutcome.completion?.runtimeStatus==='failed'
  const cancelSession=randomUUID()
  await runtime.peer.request('host.start',{runId:'cancel',sessionId:cancelSession,digest:'cancel',prompt:'PROBE_CANCEL'})
  for(let attempt=0;attempt<500&&!seen.some(request=>JSON.stringify(request.messages).includes('PROBE_CANCEL'));attempt++)await new Promise(resolve=>setTimeout(resolve,10))
  const cancelled=await runtime.peer.request('app/run.cancel',{runId:'cancel',sessionId:cancelSession})
  checks.realCancel=cancelled.cancelled===true
  await runtime.close();runtime=undefined
  checks.cleanShutdown=true
  checks.configuredHeaders=seenHeaders.every(headers=>headers['x-probe-tenant']==='fixture')
  checks.preRequestBudget=budgetReservations.length>=seen.length
  if(compatibility){checks.compatibilityFields=seen.every(request=>request.enable_thinking===false&&typeof request.max_completion_tokens==='number'&&!('max_tokens'in request)&&!('temperature'in request));checks.mediumReasoningEffort=seen.every(request=>request.reasoning_effort==='medium');checks.anonymousNoPlaceholder=seenHeaders.every(headers=>!headers.authorization&&!headers['x-neuprose-provider-transport'])}
  console.log(JSON.stringify({kind:'real-dsh-local-fake-provider-integration',providerTransport:compatibility?'anonymous-private-compatibility':'configured-direct-endpoint',checks,requestCount:seen.length,modelReservations:budgetReservations.length,toolCalls:toolCalls.length,failures,...(!checks.realSubagent?{diagnostics:seen.map(request=>({messages:request.messages,tools:request.tools?.map(tool=>tool.function?.name)})),team}:{} )},null,2))
  if(Object.values(checks).some(value=>!value)||failures.length)process.exitCode=1
  }
}catch(error){console.error(error);process.exitCode=1}
finally{if(runtime)await runtime.close().catch(()=>{});server.closeAllConnections();await new Promise(resolve=>server.close(resolve));if(researchProbe||longWorkspace)rmSync(probeRoot,{recursive:true,force:true})}
