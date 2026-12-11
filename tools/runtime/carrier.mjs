import { HarnessSdkJsonRpcServer } from '@deepseek-ai/dsh-sdk-jsonrpc-server'
import { JsonRpcLineTransport } from '@deepseek-ai/dsh-sdk-protocol'
import { createUserMessage } from '@deepseek-ai/dsh-llm'
import { readFileSync, existsSync, writeFileSync, renameSync, mkdirSync,openSync,fsyncSync,closeSync } from 'node:fs'
import { createHash } from 'node:crypto'
import { basename, dirname, extname, isAbsolute, join, relative, resolve, sep } from 'node:path'
import { realpathSync, statSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { classifyRunnerFailure, matchesSignature } from '@deepseek-ai/dsh-sandbox'
import { scrubbedParentEnv } from '@deepseek-ai/dsh-subprocess'
import { randomUUID } from 'node:crypto'
import { AsyncLocalStorage } from 'node:async_hooks'
import { PROVIDER_NONCE_HEADER, PROVIDER_USAGE_HEADER } from './provider-compat.mjs'

export const name = 'neuprose-carrier'
export const inject = ['agents', 'sessions', 'sessionQuery', 'workingDirectory', 'tools', 'agentTeams', 'subagents', 'llm', 'attachments']

const providerFailureCodes = new Set([
  'AUTH','ACCOUNT_SIGN_IN_REQUIRED','ACCOUNT_TOKEN_INVALID','ACCOUNT_QUOTA_EXCEEDED','INVALID_CREDENTIAL','QUOTA','QUOTA_EXCEEDED','RATE_LIMIT','INVALID_REQUEST',
  'SERVER','TIMEOUT','TRANSPORT','PI_AI_ERROR','CONTEXT_WINDOW_EXCEEDED',
  'EMPTY_RESPONSE','MALFORMED_RESPONSE','STREAM_CLOSED','TOOL_ACTIVATION_FAILED',
  'UNKNOWN_MODEL','IMAGE_OFFLOAD_REQUIRED','UNKNOWN',
])
const turnEndKinds = new Set(['completed','error','max-tokens','blocked','aborted','interrupted','forked','unknown'])
const providerFailureCode = value => typeof value==='string'&&providerFailureCodes.has(value)?value:undefined

export function createHistoryProjectionCache(capacity = 32) {
  const sessions = new Map()
  return {
    page(sessionId, observation, liveSession, offset, limit) {
      const events = observation.events
      let cached = sessions.get(sessionId)
      const previousLength = cached?.events.length ?? 0
      const liveOwner = observation.source === 'live' && liveSession?.header === observation.header ? liveSession : undefined
      let reuse = Boolean(cached && previousLength <= events.length)
      if (reuse && previousLength > 0) {
        reuse = cached.events[0] === events[0] && cached.events[previousLength - 1] === events[previousLength - 1]
      }

      if (reuse && cached.events !== events && !(liveOwner && cached.liveOwner?.deref() === liveOwner)) {
        reuse = cached.events.every((event, index) => event === events[index])
      }

      if (reuse) {
        for (let index = previousLength; index < events.length; index++) {
          const event = events[index]
          if ((typeof event.type === 'string' && event.type.startsWith('compaction/')) || event.surfaceOp?.op === 'replace') { reuse = false; break }
        }
      }

      const messages = reuse ? cached.messages : []
      const calls = reuse ? cached.calls : new Map()
      const newMessages = [], newCalls = new Map()
      for (let index = reuse ? previousLength : 0; index < events.length; index++) {
        const event = events[index]
        if (event.type === 'tool/call') {
          newCalls.set(event.data.callId, { name: event.data.name, arguments: event.data.arguments })
        } else if (event.type === 'user/message' && event.data.source?.kind === 'user') {
          newMessages.push({ ...event.data, content: event.data.content.slice(0, 1) })
        } else if (event.type === 'assistant/message') {
          newMessages.push(event.data.message)
        } else if (event.type === 'tool/result') {
          const message = event.data.message
          const call = newCalls.has(message.toolCallId) ? newCalls.get(message.toolCallId) : calls.get(message.toolCallId)
          newMessages.push({ ...message, ...(call ? { toolName: call.name, toolArguments: call.arguments } : {}) })
        }
      }

      for (const [id, call] of newCalls) calls.set(id, call)
      for (const message of newMessages) messages.push(message)
      cached = { events, calls, messages, ...(liveOwner ? { liveOwner: new WeakRef(liveOwner) } : {}) }
      sessions.delete(sessionId)
      sessions.set(sessionId, cached)
      while (sessions.size > capacity) sessions.delete(sessions.keys().next().value)
      return { items: messages.slice(offset, offset + limit), nextCursor: offset + limit < messages.length ? String(offset + limit) : null, highWater: messages.length }
    },
  }
}

export function apply(ctx, config) {
  const transport = new JsonRpcLineTransport(process.stdin, process.stdout)
  if (config.deepseekAccount && !config.readOnly) ctx.provide('deepseekAccount', {
    async resolveToken(value) {
      const url = new URL(value)
      if (url.origin !== 'https://api.deepseek.com' || url.username || url.password) return undefined
      return (await transport.request('app/deepseek-account.resolve', {}))?.token
    },
    rejectToken(token) { return transport.request('app/deepseek-account.reject', { token }) },
  })
  const server = new HarnessSdkJsonRpcServer(ctx, transport, { maxTokensAsSuccess: false })
  ctx.provide('sdkSessionActivation', { ready: true })
  const bindings = new Map()
  const children = new Map()
  const blockedSessions = new Map()
  const childDisposals = new Map()
  const terminals=new Map()
  const committedMessages=new Map()
  const historyProjections = createHistoryProjectionCache()

  const extractSummaryText=(content,maxLen=240)=>{
    const raw=typeof content==='string'?content:Array.isArray(content)?content.filter(b=>b?.type==='text'&&typeof b.text==='string').map(b=>b.text).join(' '):''
    const normalized=raw.replace(/\s+/g,' ').trim()
    if(!normalized)return undefined
    return normalized.length>maxLen?`${normalized.slice(0,maxLen-1)}…`:normalized
  }
  const file = join(config.controlHome, 'carrier-runs.json')
  mkdirSync(config.controlHome, { recursive: true })
  const admissions = existsSync(file) ? JSON.parse(readFileSync(file, 'utf8')) : {}
  const persist = () => { const tmp = `${file}.tmp`;const fd=openSync(tmp,'w',0o600);try{writeFileSync(fd,JSON.stringify(admissions));fsyncSync(fd)}finally{closeSync(fd)}renameSync(tmp, file) }
  const rootFor = sessionId => {
    if(bindings.has(sessionId))return sessionId
    const child=children.get(sessionId)
    return child&&bindings.get(child.rootSessionId)?.runId===child.runId?child.rootSessionId:undefined
  }
  const blocked = sessionId => {
    const visited=new Set()
    for(let current=sessionId;current&&!visited.has(current);current=children.get(current)?.parentSessionId){
      visited.add(current)
      if((blockedSessions.has(current)&&blockedSessions.get(current)===(children.get(current)?.runId??bindings.get(current)?.runId))||bindings.get(current)?.cancelled)return true
    }
    return false
  }
  const subtree = childSessionId => {
    const owner=children.get(childSessionId)
    const ids=new Set([childSessionId])
    for(let changed=true;changed;){changed=false;for(const[id,child]of children)if(child.runId===owner?.runId&&child.rootSessionId===owner?.rootSessionId&&ids.has(child.parentSessionId)&&!ids.has(id)){ids.add(id);changed=true}}
    return [...ids]
  }
  const reportCancelled = ids => {
    const byRun=new Map()
    for(const id of ids){const child=children.get(id);if(!child||child.cancelConfirmed)continue;child.cancelConfirmed=true;const key=child.runId+'\0'+child.rootSessionId;const entry=byRun.get(key)??{runId:child.runId,rootSessionId:child.rootSessionId,childSessionIds:[]};entry.childSessionIds.push(id);byRun.set(key,entry)}
    for(const value of byRun.values())transport.notify('app/subtask.cancelled',{...value,confirmed:true})
  }
  const disposeChild = childSessionId => {
    const currentAgent=ctx.agents.get(childSessionId),currentRun=children.get(childSessionId)?.runId
    const previous=childDisposals.get(childSessionId);if(previous&&previous.agent===currentAgent&&previous.runId===currentRun)return previous.task
    const task=(async()=>{
      const child=children.get(childSessionId),parent=child&&ctx.agents.get(child.parentSessionId),agent=ctx.agents.get(childSessionId)
      const ids=subtree(childSessionId)
      if(child&&ids.every(id=>(children.get(id)?.disposed||children.get(id)?.cancelConfirmed)&&ctx.agents.get(id)===undefined)){reportCancelled(ids);return{confirmed:true,childSessionIds:ids}}
      if(!child||!child.published||!parent||!agent||!ctx.agents.isOwnedBy(childSessionId,parent))return{confirmed:false,childSessionIds:subtree(childSessionId)}
      agent.cancel({kind:'user'})
      await ctx.subagents.drainChildren(parent,[childSessionId])
      await agent.whenIdle()
      const settledIds=subtree(childSessionId)
      if(settledIds.some(id=>ctx.agents.get(id)!==undefined))throw new Error('SUBTASK_CANCELLATION_PENDING: native child disposal remains unresolved')
      reportCancelled(settledIds)
      return{confirmed:true,childSessionIds:settledIds}
    })()
    childDisposals.set(childSessionId,{task,agent:currentAgent,runId:currentRun})
    void task.finally(()=>{if(childDisposals.get(childSessionId)?.task===task)childDisposals.delete(childSessionId)}).catch(()=>{})
    return task
  }
  const providerHeaders=process.env.NEUPROSE_PROVIDER_HEADERS?JSON.parse(process.env.NEUPROSE_PROVIDER_HEADERS):{}
  const providerNonce=process.env.NEUPROSE_PROVIDER_NONCE
  const usageScope = new AsyncLocalStorage()

  delete process.env.NEUPROSE_PROVIDER_HEADERS
  delete process.env.NEUPROSE_PROVIDER_NONCE
  ctx.on('llm-pi-ai/request-headers',(_request,headers,next)=>{
    for(const[key,value]of Object.entries(providerHeaders))headers.set(key,value)
    if(providerNonce){
      headers.set(PROVIDER_NONCE_HEADER,providerNonce)
      const requestId = usageScope.getStore()
      if (requestId) headers.set(PROVIDER_USAGE_HEADER, requestId)
    }
    return next()
  })

  const windows = process.platform === 'win32'
  const python = windows ? join(dirname(fileURLToPath(import.meta.url)), '..', 'image2ppt-runtime', 'python', 'python.exe') : 'python3'
  const maxOutput = 256 * 1024
  const captured = reader => {
    const output = reader.readFrom(0), bytes = Buffer.from(output.text)
    if (bytes.length <= maxOutput) return output
    // 无效 UTF-8 的替换字符可能比原始字节更长；在字符边界再限幅。
    let from = bytes.length - maxOutput
    while ((bytes[from] & 0xc0) === 0x80) from++
    return {text:bytes.subarray(from).toString('utf8'),lossy:true}
  }
  const fail = message => { throw new Error(`CAPABILITY_DENIED: ${message}`) }
  const digest = bytes => createHash('sha256').update(bytes).digest('hex')
  const reserved = new Set(['exec_command','run_python','pwsh','powershell','bash','terminal_open','terminal_send'])
  const sandboxRunners = new Map((config.tools ?? []).filter(t => t.sandboxRunner).map(t => [t.name,t.sandboxRunner]))
  const within = (root, path) => { const part = relative(realpathSync(root),path); return part !== '..' && !part.startsWith('..'+sep) && !isAbsolute(part) }
  const activePolicy = exec => {
    const agent = exec.agent, root = agent && rootFor(agent.id), bound = root && bindings.get(root)
    if (config.readOnly || !bound || !agent || ctx.agents.get(agent.id) !== agent || !exec.callId || blocked(agent.id) ||
        admissions[bound.runId]?.sessionId !== root || !['pending','accepted'].includes(admissions[bound.runId]?.state)) fail('no active command execution context')
    exec.signal?.throwIfAborted()
    const policy = ctx.get('sandboxPolicy')?.resolve({session: agent.session})
    if (!policy || !['workspace-write','danger-full-access'].includes(policy.mode) ||
        (policy.mode === 'danger-full-access' && (config.commandMode !== 'full' || root !== agent.id))) fail('session policy does not authorize this command')
    if (!within(config.workspaceRoot,realpathSync(policy.workspaceRoot))) fail('session workspace is outside host authorization')
    if (root !== agent.id && (!children.get(agent.id)?.published || !ctx.agents.isOwnedBy(agent.id,ctx.agents.get(children.get(agent.id).parentSessionId)))) fail('child command is not owned by the active run')
    return policy
  }
  const text = (value, key, limit) => {
    if (typeof value !== 'string' || Buffer.byteLength(value) > limit || (key !== 'stdin' && value.includes('\0'))) throw new Error(`INVALID_ARGUMENT: invalid ${key}`)
    return value
  }
  const validateProgram = value => {
    const leaf = basename(value).toLowerCase()
    if (!leaf || /[. ]$/.test(leaf) || /[\x00-\x1f]/.test(value) || /^(?:pwsh(?:-preview)?|powershell(?:_ise)?|cmd|command|wsl|wslhost|bash|sh|dash|zsh|ksh|fish|ash|busybox|env|cscript|wscript|mshta|conhost|wt)(?:\.|$)/i.test(leaf) || /\.(?:ps1|psm1|cmd|bat|com|sh|vbs|wsf)$/i.test(leaf)) fail('shells, wrappers and shell scripts are not command targets')
  }
  const safeEnv = extra => {
    // SDK 默认合并父环境；对非白名单键显式移除，代理地址也可能含凭据。
    const keep = /^(?:PATH|SystemRoot|WINDIR|TEMP|TMP|PATHEXT|ProgramFiles(?:\(x86\))?|ProgramW6432|SystemDrive|PYTHONUTF8|PYTHONIOENCODING|LANG|LC_ALL)$/i
    return {...Object.fromEntries(Object.keys(scrubbedParentEnv()).filter(k => !keep.test(k)).map(k => [k,undefined])),...extra}
  }
  const normalize = (name, input) => {
    const py = name === 'run_python', keys = ['args','cwd','stdin','timeoutMs',py ? 'code' : 'program']
    if (!input || typeof input !== 'object' || Object.keys(input).some(k => !keys.includes(k))) fail('unknown command parameter')
    const args = input.args ?? [], timeoutMs = input.timeoutMs ?? 60000
    if (!Array.isArray(args) || args.length > 256 || !Number.isSafeInteger(timeoutMs) || timeoutMs < 1 || timeoutMs > 300000) throw new Error('INVALID_ARGUMENT: invalid arguments or timeoutMs')
    args.forEach(a => text(a,'argument',32768))
    return { ...(py ? {code:text(input.code,'code',1024*1024)} : {program:text(input.program,'program',32768)}), args, cwd:text(input.cwd ?? '.','cwd',32768), stdin:text(input.stdin ?? '','stdin',1024*1024), timeoutMs }
  }
  const runArgv = async (request, exec, env = {}, trusted = false) => {
    const binding = bindings.get(rootFor(exec.agent?.id))
    const policy = activePolicy(exec), runtime = ctx.get('subprocess'), sandbox = ctx.get('sandbox')
    if (!runtime || !sandbox) throw new Error('SANDBOX_UNAVAILABLE: native command services missing')
    const base = await ctx.workingDirectory.ensure(exec.agent,exec.signal)
    const cwd = realpathSync(resolve(base,request.cwd)), roots = [policy.workspaceRoot,...(policy.additionalWritableRoots ?? [])]
    if (!statSync(cwd).isDirectory() || !roots.some(root => within(root,cwd))) fail('cwd is outside the session workspace')
    const childEnv = safeEnv(env)
    let program = request.program
    if (!trusted) {
      validateProgram(program)
      if (/^(?:python(?:3)?)(?:\.exe)?$/i.test(program)) program = python
      if (/^node(?:\.exe)?$/i.test(program)) program = process.execPath
    }
    const exe = realpathSync(await runtime.resolveExecutable(program,undefined,exec.signal))
    if (!trusted) {
      validateProgram(exe)
      if (windows && extname(exe).toLowerCase() !== '.exe') fail('a native executable is required')
      if (request.args.some(a => /\.(?:ps1|psm1|bat|cmd)$/i.test(a))) fail('shell script arguments are not supported')
    }
    const timeout = AbortSignal.timeout(request.timeoutMs), signal = AbortSignal.any([exec.signal,timeout])
    const argv = [exe,...request.args]
    const confined = policy.mode === 'workspace-write' ? await sandbox.confine(argv,policy,signal) : null
    const checked = activePolicy(exec)
    if (bindings.get(rootFor(exec.agent.id)) !== binding || JSON.stringify(checked) !== JSON.stringify(policy)) fail('run binding or sandbox policy changed before execution')
    signal.throwIfAborted()
    const h = runtime.spawn({argv:confined ? confined.argv : argv,cwd,env:childEnv,signal,graceMs:250,stdio:{stdin:{data:request.stdin},stdout:{maxBytes:maxOutput},stderr:{maxBytes:maxOutput}}})
    let outcome
    try { outcome = await h.done } finally {
      if (signal.aborted) { h.terminate(); if (!await h.waitForExit(AbortSignal.timeout(10000))) throw new Error('COMMAND_TERMINATION_UNCONFIRMED') }
      if (exec.signal.aborted) throw new Error('TOOL_ABORTED')
      if (timeout.aborted) throw new Error('TOOL_SCRIPT_TIMEOUT')
    }
    const stdout = captured(h.collected.stdout), stderr = captured(h.collected.stderr)
    if (confined && classifyRunnerFailure(outcome.exitCode,stderr.text,confined.runnerFailureRules)) throw new Error('SANDBOX_UNAVAILABLE: native confinement failed')
    return {exitCode:outcome.exitCode,signal:outcome.signal,stdout:stdout.text,stderr:stderr.text,truncated:stdout.lossy||stderr.lossy,stdoutTruncated:stdout.lossy,stderrTruncated:stderr.lossy,sandbox:{mode:policy.mode,denied:!!confined && matchesSignature(outcome.exitCode,stderr.text,confined.denialSignatures)}}
  }
  // 首行传输已验证的源码，其余字节保留给真正的 stdin；不创建宿主临时脚本。
  const pythonRequest = (r, bytes, filename = '<agent>') => ({...r,program:python,args:['-I','-X','utf8','-c',
    'import base64,sys; p=sys.argv.pop(1); sys.argv[0]=p; c=base64.b64decode(sys.stdin.buffer.readline()); exec(compile(c,p,"exec"),{"__name__":"__main__","__file__":p})',filename,...r.args],stdin:bytes.toString('base64')+'\n'+r.stdin})
  const checkRunner = runner => {
    if (!runner || runner.kind !== 'script' || !['python','node'].includes(runner.entryRuntime) || typeof runner.scriptPath !== 'string' || !/^[0-9a-f]{64}$/.test(runner.sha256) || /\.(?:ps1|cmd|bat)$/i.test(runner.scriptPath)) fail('unsupported or legacy script binding')
    const bytes = readFileSync(runner.scriptPath)
    if (digest(bytes) !== runner.sha256) fail('script digest changed; save and approve it again')
    return bytes
  }
  const runSandboxScript = async (bound, input, exec, identity) => {
    activePolicy(exec)
    const runner = await transport.request('app/tool.execute',{...identity,resolveRunner:true},exec.signal)
    if (!runner || ['toolId','sha256','entryRuntime','scriptPath'].some(k => runner[k] !== bound[k])) fail('script binding changed')
    const bytes = checkRunner(runner), json = JSON.stringify(input ?? {})
    const request = {cwd:'.',stdin:json,args:[],timeoutMs:60000}
    // Node 加载钩子只固定入口内容；保留 ESM 文件名和相对导入语义。
    const nodeLoader = 'import{registerHooks}from "node:module";import{pathToFileURL}from "node:url";import{readFileSync}from "node:fs";import{createHash}from "node:crypto";const [p,d]=process.argv.slice(1),b=readFileSync(p),u=pathToFileURL(p).href;if(createHash("sha256").update(b).digest("hex")!==d)throw Error("CAPABILITY_DENIED: script digest changed");registerHooks({load:(v,c,n)=>v===u?{format:"module",source:b,shortCircuit:true}:n(v,c)});process.argv=[process.execPath,p];await import(u)'
    const req = runner.entryRuntime === 'python' ? pythonRequest(request,bytes,runner.scriptPath) : {...request,program:process.execPath,args:['--input-type=module','-e',nodeLoader,runner.scriptPath,runner.sha256]}
    const result = await runArgv(req,exec,{AGENT_TOOL_ID:runner.toolId,...(Buffer.byteLength(json) <= 16384 ? {AGENT_TOOL_INPUT:json} : {}),...(runner.documentKind ? {AGENT_DOCUMENT_KIND:runner.documentKind} : {}),...(runner.documentPath ? {AGENT_DOCUMENT_PATH:runner.documentPath} : {})},true)
    if (result.exitCode !== 0) throw new Error(`TOOL_SCRIPT_FAILED: ${result.stderr.slice(0,4000) || result.exitCode}`)
    let parsed=result.stdout.trim();try {parsed=JSON.parse(parsed)} catch {}
    return {...result,toolId:runner.toolId,kind:'script',result:parsed}
  }
  if (windows && !config.readOnly) for (const name of ['run_python','exec_command']) {
    const py = name === 'run_python', main = py ? 'code' : 'program'
    ctx.tools.register({name,description:py ? 'Run Python source using the bundled interpreter in the current session policy. Args and stdin are separate; no shell.' : 'Run a native executable directly with literal argv in the current session policy. No shell or command string.',parameters:{type:'object',properties:{[main]:{type:'string'},args:{type:'array',items:{type:'string'}},cwd:{type:'string'},stdin:{type:'string'},timeoutMs:{type:'integer',minimum:1,maximum:300000}},required:[main],additionalProperties:false},output:{schema:{},render:(_args,value)=>[{type:'text',text:JSON.stringify(value)}]},execute:(input,exec)=>{const r=normalize(name,input);return runArgv(py ? pythonRequest(r,Buffer.from(r.code)) : r,exec,{},py)}})
  }
  ctx.on('llm/stream',async function*(options,next){
    if(config.readOnly)throw new Error('CAPABILITY_DENIED: history transport cannot request inference')
    const root=rootFor(options.sessionId),binding=root&&bindings.get(root)
    if(!binding||blocked(options.sessionId))throw new Error('CAPABILITY_DENIED: model request has no active document run')
    const requestId=randomUUID()
    const identity={runId:binding.runId,rootSessionId:root,sessionId:options.sessionId,requestId,purpose:options.purpose??'conversation'}
    let reserved=false,usage,revision=0,outcome='unknown'
    try{
      await transport.request('app/budget.reserve',{...identity,attemptId:requestId},options.signal)
      reserved=true
      if(blocked(options.sessionId))throw new Error('CANCELLED: the child model admission is closed')
      const source = usageScope.run(requestId, () => next()[Symbol.asyncIterator]())
      const stream = {
        [Symbol.asyncIterator]() { return this },
        next: () => usageScope.run(requestId, () => source.next()),
        return: value => usageScope.run(requestId, () => source.return?.(value) ?? { done: true, value }),
      }
      for await(const chunk of stream){
        if(chunk.type==='usage'){usage=chunk.usage;transport.notify('app/usage',{...identity,revision:++revision,complete:false,usage})}
        if(chunk.type==='finish')outcome=chunk.reason?.kind??'unknown'
        yield chunk
      }
    }catch(error){outcome=options.signal?.aborted?'aborted':'failed';throw error}
    finally{if(reserved)transport.notify('app/usage',{...identity,revision:++revision,complete:true,outcome,...(usage?{usage}:{})})}
  })

  const commandTools=new Set(['pwsh','bash','terminal_open','terminal_send','job_kill'])
  const scriptTools=new Set((config.tools??[]).filter(tool=>tool?.sandboxRunner).map(tool=>tool.name))
  const allowedCommandPrefixes=new Map()
  const pendingCommandApprovals=new Map()
  const rememberAllowedPrefix=(runId,prefixKey)=>{
    let set=allowedCommandPrefixes.get(runId)
    if(!set){
      set=new Set()
      allowedCommandPrefixes.set(runId,set)
      while(allowedCommandPrefixes.size>32)allowedCommandPrefixes.delete(allowedCommandPrefixes.keys().next().value)
    }
    set.add(prefixKey)
  }
  const normalizeCmdToken=(token,isBash)=>{
    const unwrapped=token.replace(/^['"]|['"]$/g,'')
    const base=unwrapped.split(/[\\/]/).pop()||unwrapped
    const stripped=isBash?base:base.replace(/\.(exe|cmd|bat)$/i,'')
    return stripped.toLowerCase()
  }
  const commandPrefixFor=(toolName,args)=>{
    if(scriptTools.has(toolName))return{key:`script:${toolName}`,label:toolName}
    if(toolName==='terminal_open'||toolName==='job_kill')return{key:toolName,label:toolName}
    const raw=typeof args.command==='string'?args.command:typeof args.input==='string'?args.input:typeof args.text==='string'?args.text:''
    const isBash=toolName==='bash'
    const segments=[]
    let cur='',quote=null
    for(let i=0;i<raw.length;i++){
      const ch=raw[i]
      if(quote){
        if(quote==='"'&&(ch==='\\'||(!isBash&&ch==='`'))&&i+1<raw.length){cur+=ch+raw[++i];continue}
        if(quote==="'"&&!isBash&&ch==="'"&&raw[i+1]==="'"){cur+="''";i++;continue}
        cur+=ch
        if(ch===quote)quote=null
        continue
      }
      if(ch==='"'||ch==="'"){quote=ch;cur+=ch;continue}
      if(ch===';'||ch==='\r'||ch==='\n'||ch==='|'){if(cur.trim())segments.push(cur.trim());cur='';if(ch==='|'&&raw[i+1]==='|')i++;continue}
      if(ch==='&'&&raw[i+1]==='&'){if(cur.trim())segments.push(cur.trim());cur='';i++;continue}
      if(ch==='$'&&raw[i+1]==='('){if(cur.trim())segments.push(cur.trim());cur='';i++;continue}
      if(isBash&&ch==='`'){if(cur.trim())segments.push(cur.trim());cur='';continue}
      cur+=ch
    }
    if(cur.trim())segments.push(cur.trim())
    const prefixes=[]
    for(const seg of segments){
      const tokens=seg.match(/(?:"[^"]*"|'[^']*'|\S)+/g)??[]
      let picked=''
      for(const tok of tokens){
        if(tok==='&'||tok==='.')continue
        if(isBash&&/^[A-Za-z_][A-Za-z0-9_]*=/.test(tok))continue
        picked=normalizeCmdToken(tok,isBash)
        if(picked)break
      }
      if(picked)prefixes.push(picked)
    }
    const sig=prefixes.length?prefixes.join('|'):'(empty)'
    return{key:`${toolName}:${sig}`,label:`${toolName} · ${sig}`}
  }
  ctx.on('tools/result',exec=>{if(exec?.callId)pendingCommandApprovals.delete(exec.callId)})
  const selectedSourcesOnly = config.tools?.length === 1 && config.tools[0].name === 'folder_read_selected'
  if (selectedSourcesOnly) {
    ctx.on('tools/pre-execute', (exec, next) => {
      if (exec.name !== 'folder_read_selected' || !exec.agent?.id || rootFor(exec.agent.id) !== exec.agent.id)
        return {kind:'deny',reason:'This conversation reads only the selected project sources.'}
      return next()
    })
  }
  if (config.tools?.some(tool => tool.name === 'docs_format_view_page')) {
    const formattingTools = new Set(config.tools.map(tool => tool.name))
    ctx.on('tools/pre-execute', (exec, next) => {
      const root = rootFor(exec.agent?.id)
      if (!root || root !== exec.agent?.id || !formattingTools.has(exec.name)) {
        return {kind:'deny',reason:'This Word formatting task only authorizes its native formatting and visual inspection tools'}
      }
      return next()
    })
  }
  if(config.commandMode==='ask')ctx.on('tools/pre-execute',async(exec,next)=>{
    if (['run_python','exec_command'].includes(exec.name) || scriptTools.has(exec.name)) {
      try {
        activePolicy(exec)
        const bound = sandboxRunners.get(exec.name)
        const detail = bound ? {program:bound.entryRuntime,scriptPath:bound.scriptPath,sha256:bound.sha256,code:checkRunner(bound).toString('utf8'),input:exec.arguments} : normalize(exec.name,exec.arguments)
        const display = JSON.stringify(detail,null,2)
        // 每次独立审批，不进入旧的命令前缀缓存，也不接受模型生成的摘要。
        return {kind:'ask',reason:`Approve exact invocation (${exec.name}): ${display}`,displayReason:`批准本次执行（${exec.name}）：\n${display}`}
      } catch (error) { return {kind:'deny',reason:error.message} }
    }
    if(!commandTools.has(exec.name)&&!scriptTools.has(exec.name))return next()
    const args=exec.arguments&&typeof exec.arguments==='object'?exec.arguments:{}
    const root=exec.agent&&rootFor(exec.agent.id)
    const binding=root&&bindings.get(root)
    const runId=binding?.runId
    if(exec.agent&&root&&exec.agent.id!==root&&args.sandbox_permissions!==undefined&&args.sandbox_permissions!=='workspace-write'){
      return {kind:'deny',reason:'subagents cannot request sandbox escalation'}
    }
    const prefix=commandPrefixFor(exec.name,args)
    if(runId&&allowedCommandPrefixes.get(runId)?.has(prefix.key))return {kind:'allow'}
    if(runId&&exec.callId)pendingCommandApprovals.set(exec.callId,{runId,prefixKey:prefix.key,label:prefix.label})
    const detail=typeof args.command==='string'?args.command:typeof args.input==='string'?args.input:typeof args.text==='string'?args.text:JSON.stringify(args)
    const summary=String(detail??'').replace(/\s+/g,' ').trim().slice(0,400)
    return {kind:'ask',reason:`Run command (${exec.name}): ${summary}`,displayReason:`运行命令（${exec.name}）：${summary}`}
  })
  ctx.on('session/created', session => {
    const parentId = session.header.parentSession
    const childId = session.id
    const root = rootFor(parentId)
    if (root && childId && session.header.origin==='subagent'){
      children.set(childId,{rootSessionId:root,parentSessionId:parentId,runId:bindings.get(root).runId,published:false,cancelConfirmed:false,meta:{}})
      if(blocked(parentId))blockedSessions.set(childId,bindings.get(root).runId)
    }
  })
  ctx.on('agent/created',({agent})=>{
    if (selectedSourcesOnly) agent.ctx.tools.restrict({allow: ['folder_read_selected']})
    const child=children.get(agent.id)
    if(child){
      const parent=ctx.agents.get(child.parentSessionId),root=rootFor(child.parentSessionId)
      if(!parent||!root||!ctx.agents.isOwnedBy(agent.id,parent))throw new Error('CAPABILITY_DENIED: child runtime ownership is not registered')
      child.rootSessionId=root;child.runId=bindings.get(root).runId;child.agent=agent;child.disposed=false;child.cancelConfirmed=false;child.published=false
      if(config.commandMode==='ask'){
        agent.session.append('approval/policy',{policy:'ask'})
        agent.ctx?.systemPrompt?.section({
          name:'neuprose:subagent-ask',
          order:agent.ctx.systemPrompt.getSectionOrder('DEPLOYMENT_PERSONA_SUFFIX'),
          text:'Command mode is "ask": running shell commands, terminal commands, or saved scripts asks the user for approval in the panel and still runs inside the workspace sandbox; sandbox escalation outside the workspace remains disabled for subagents.'
        })
      }
    }
    if(blocked(agent.id))throw new Error('CANCELLED: the session subtree is closed before publication')
  })
  ctx.on('agent/disposed',({agent})=>{
    const child=children.get(agent.id)
    if(child?.agent!==agent)return
    child.disposed=true
    if(!child.published&&blocked(agent.id))reportCancelled([agent.id])
  })
  ctx.on('subagent/start',info=>{
    const child=children.get(info.id)
    if(!child)return
    child.published=true
    if(blocked(info.id)){void disposeChild(info.id).catch(()=>{});return}

    let teamName,teamRole
    try{
      const rootAgent=ctx.agents.get(child.rootSessionId)
      const members=rootAgent&&ctx.agentTeams?.listMembers?ctx.agentTeams.listMembers(rootAgent):[]
      const matched=members.find(member=>member.id===info.id)
      if(matched){
        if(typeof matched.name==='string'&&matched.name.trim())teamName=matched.name.trim()
        if(typeof matched.role==='string'&&matched.role.trim())teamRole=matched.role.trim()
      }
    }catch{ }
    const title=child.meta?.title||teamName||(info.provider==='fork'?'分支子代理':undefined)
    const goal=child.meta?.goal
    const role=teamRole||(typeof info.provider==='string'&&info.provider.trim()?info.provider.trim():undefined)
    transport.notify('app/subtask.ready',{
      runId:child.runId,rootSessionId:child.rootSessionId,parentSessionId:child.parentSessionId,childSessionId:info.id,
      ...(title?{title}:{}),...(role?{role}:{}),...(goal?{goal}:{}),
      ...(typeof info.provider==='string'?{provider:info.provider}:{})
    })
  })
  ctx.on('agent/assistant-stream', ({ agent, frame }) => {
    const root = rootFor(agent.id)
    const committedMessageId=frame.type==='end'&&frame.outcome.kind==='committed'?committedMessages.get(`${agent.id}:${frame.outcome.seq}`):undefined
    if (root) transport.notify('app/stream', { rootSessionId: root, sessionId: agent.id, frame,...(committedMessageId?{committedMessageId}:{}) })
    if(frame.type==='end'&&frame.outcome.kind==='committed')committedMessages.delete(`${agent.id}:${frame.outcome.seq}`)
  })
  ctx.on('session/event',(session,event)=>{
    if(event.type==='turn/end'&&bindings.has(session.id))terminals.set(session.id,{runId:bindings.get(session.id).runId,reason:event.data.reason})
    if(event.type==='assistant/message'&&rootFor(session.id))committedMessages.set(`${session.id}:${event.seq}`,event.data.message.id)
    const child=children.get(session.id)
    if(child){
      child.meta??={}
      if(event.type==='subagent/descriptor'&&typeof event.data?.label==='string'&&event.data.label.trim()){
        child.meta.title=event.data.label.trim()
      }
      if(event.type==='user/message'&&!child.meta.goal){
        const goal=extractSummaryText(event.data?.content)
        if(goal)child.meta.goal=goal
      }
    }
  })

  ctx.on('user-questions/request',async(request,next)=>{
    const sessionId=request.agent?.id,root=sessionId&&rootFor(sessionId)
    if(!root||sessionId===root)return next()
    if(blocked(sessionId))throw new Error('CANCELLED: child question admission is closed')
    const requestId=randomUUID()
    const cancel=()=>transport.notify('user-question.cancelled',{requestId,sessionId})
    request.signal?.addEventListener('abort',cancel,{once:true})
    try{
      const answer=await transport.request('user-question/ask',{requestId,sessionId,questions:request.questions},request.signal)
      if(answer?.cancelled||blocked(sessionId))throw new Error('CANCELLED: user dismissed descendant question')
      const ids=new Set(request.questions.map(question=>question.id))
      if(!Array.isArray(answer?.answers)||answer.answers.length!==ids.size||answer.answers.some(item=>!ids.has(item.id)||!Array.isArray(item.selected)||item.selected.some(label=>typeof label!=='string'))||new Set(answer.answers.map(item=>item.id)).size!==ids.size)throw new Error('INVALID_ARGUMENT: descendant question answer does not match request')
      return answer
    }finally{request.signal?.removeEventListener('abort',cancel)}
  })
  for (const tool of config.tools ?? []) {
    if (windows && reserved.has(tool.name.toLowerCase())) fail('reserved native command name')
    ctx.tools.register({
      name: tool.name, description: tool.description, parameters: tool.inputSchema,
      output: { schema: {}, render: (_args, value) => tool.imageOutput === 'page-image'
        ? [{ type: 'text', text: value.label ?? 'Authorized page image.' }, { type: 'image', attachment: value.attachment }]
        : [{ type: 'text', text: JSON.stringify(value) }] },
      execute: async (input, exec) => {
        const root = rootFor(exec.agent?.id)
        const binding = root && bindings.get(root)
        if (!binding || blocked(exec.agent?.id)) throw new Error('CAPABILITY_DENIED: no active document run')

        const identity = { runId: binding.runId, sessionId: exec.agent.id, rootSessionId: root, toolCallId: exec.callId, name: tool.name }
        if (tool.sandboxRunner?.kind === 'script') return runSandboxScript(tool.sandboxRunner, input, exec, identity)
        if (exec.agent.id !== root && tool.effect === 'write' && !(tool.name === 'image2ppt_stage_page_proposal' && tool.childAccess === 'page-proposal')) throw new Error('CAPABILITY_DENIED: subagents cannot publish live document changes')
        const result = await transport.request('app/tool.execute', { ...identity, input }, exec.signal)
        if (tool.imageOutput !== 'page-image') return result
        const stillAdmitted = () => !exec.signal?.aborted && rootFor(exec.agent.id) === root && bindings.get(root) === binding && !blocked(exec.agent.id)
        if (!stillAdmitted()) throw new Error('CANCELLED: the page image request stopped')
        if (!['image2ppt_read_page_image', 'docs_format_view_page'].includes(tool.name) || result?.kind !== 'page-image-transfer' || typeof result.id !== 'string' || !Number.isSafeInteger(result.bytes) || result.bytes < 12 || result.bytes > 32 * 1024 * 1024 || !['image/png','image/jpeg','image/webp','image/gif'].includes(result.mediaType)) throw new Error('CAPABILITY_DENIED: invalid page image transfer')
        const chunks = []
        let data
        try {
          for (let offset = 0; offset < result.bytes;) {
            if (!stillAdmitted()) throw new Error('CANCELLED: the page image request stopped')
            const part = await transport.request('app/tool.execute', { ...identity, imageChunk: { id: result.id, offset } }, exec.signal)
            if (!stillAdmitted()) throw new Error('CANCELLED: the page image request stopped')
            if (typeof part?.data !== 'string' || part.data.length > Math.ceil((512 * 1024) / 3) * 4) throw new Error('CAPABILITY_DENIED: invalid page image chunk')
            const bytes = Buffer.from(part.data, 'base64')
            if (!bytes.length || bytes.length > 512 * 1024 || bytes.toString('base64') !== part.data || offset + bytes.length > result.bytes || Boolean(part.done) !== (offset + bytes.length === result.bytes)) throw new Error('CAPABILITY_DENIED: invalid page image chunk')
            chunks.push(bytes); offset += bytes.length
          }
          data = Buffer.concat(chunks, result.bytes)
          let attachment
          try { attachment = await ctx.attachments.saveImage({ data, mediaType: result.mediaType, name: 'page-image' }) }
          catch { throw new Error('INVALID_ARGUMENT: the page image could not be decoded or admitted') }
          if (!stillAdmitted()) throw new Error('CANCELLED: the page image request stopped')
          const receipt = await transport.request('app/tool.execute', { ...identity, imageDelivered: { id: result.id } }, exec.signal)
          if (!stillAdmitted() || receipt?.delivered !== true) throw new Error('CANCELLED: the page image delivery was not confirmed')
          return { attachment, label: typeof result.label === 'string' ? result.label.slice(0, 500) : undefined }
        } finally {
          for (const chunk of chunks) chunk.fill(0)
          data?.fill(0)
        }
      },
    })
  }
  transport.onRequest(async (method, params) => {
    if(config.readOnly&&!['initialize','shutdown','app/session.bind','app/session.history','app/run.inspect','app/team.inspect'].includes(method))throw new Error('CAPABILITY_DENIED: history transport is read-only')
    if (method === 'initialize') await ctx.get('loader')?.await()
    if (method === 'app/session.bind') {
      if (!params.sessionId || !params.runId) throw new Error('INVALID_ARGUMENT')
      bindings.set(params.sessionId, { runId: params.runId, cancelled: false, revision:0, continuations:new Map() })
      return { bound: true }
    }
    if (method === 'app/run.start') {
      const bound = bindings.get(params.sessionId)
      if (!bound || bound.runId !== params.runId) throw new Error('CAPABILITY_DENIED')
      const previous = admissions[params.runId]
      if (previous) {
        if (previous.digest !== params.digest) throw new Error('IDEMPOTENCY_MISMATCH')
        if (previous.messageId) return previous
        throw new Error('COMMIT_OUTCOME_UNKNOWN: prompt acceptance needs reconciliation')
      }
      admissions[params.runId] = { digest: params.digest, sessionId: params.sessionId, state: 'pending' }
      persist()
      const taskOptions={...(params.options?.presentationMode?{presentationMode:params.options.presentationMode}:{}),...(params.options?.skillIds?{skillIds:params.options.skillIds}:{})}
      const result = await server.prompt({ sessionId: params.sessionId, contentBlocks: [{ type: 'text', text: params.prompt },...(Object.keys(taskOptions).length?[{type:'text',text:`Neuprose task options supplied by the product: ${JSON.stringify(taskOptions)}. Respect the requested presentation mode and load selected Skills through the authorized Skill tools.`}]:[])] })
      admissions[params.runId] = { ...admissions[params.runId], state: 'accepted', messageId: result.messageId }
      persist()
      return admissions[params.runId]
    }
    if (method === 'app/approval.allowTask') {
      const callId = typeof params?.callId === 'string' ? params.callId : ''
      const runId = typeof params?.runId === 'string' ? params.runId : ''
      const entry = callId ? pendingCommandApprovals.get(callId) : undefined
      if (!entry || !runId || entry.runId !== runId) return { remembered: false }
      rememberAllowedPrefix(entry.runId, entry.prefixKey)
      pendingCommandApprovals.delete(callId)
      return { remembered: true, prefixKey: entry.prefixKey, label: entry.label }
    }
    if (method === 'app/run.inspect') return admissions[params.runId] ?? { state: 'not-accepted' }
    if (method === 'app/run.continue') {
      const bound=bindings.get(params.sessionId),admission=admissions[params.runId]
      if(!bound||bound.runId!==params.runId||bound.cancelled||admission?.sessionId!==params.sessionId||admission.state!=='accepted')throw new Error('CAPABILITY_DENIED: continuation has no active run')
      if(!Number.isSafeInteger(params.revision)||params.revision<0||params.revision>=2||typeof params.nonce!=='string'||!/^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(params.nonce)||typeof params.prompt!=='string'||!params.prompt.trim()||params.prompt.length>16384)throw new Error('INVALID_ARGUMENT: invalid continuation')
      const prior=bound.continuations.get(params.revision)
      if(prior){
        if(prior.nonce!==params.nonce||prior.prompt!==params.prompt)throw new Error('CAPABILITY_DENIED: continuation revision already used')
        if(prior.receipt)return prior.receipt
        throw new Error('COMMIT_OUTCOME_UNKNOWN: continuation admission is unresolved')
      }
      const root=ctx.agents.get(params.sessionId),terminal=terminals.get(params.sessionId)

      const transientFailureCode = terminal?.reason?.kind === 'error' ? providerFailureCode(terminal.reason.error?.code) : undefined
      const transientRecoverable = transientFailureCode === 'TRANSPORT' || transientFailureCode === 'TIMEOUT'
      if(bound.revision!==params.revision||bound.settledRevision!==params.revision||!root||root.status!=='idle'||terminal?.runId!==params.runId||(terminal.reason?.kind!=='completed'&&!transientRecoverable)||ctx.agentTeams.listTasks(root).some(task=>!['completed','deleted'].includes(task.status)))throw new Error('CAPABILITY_DENIED: continuation requires the completed idle revision')
      const entry={nonce:params.nonce,prompt:params.prompt}
      bound.continuations.set(params.revision,entry)
      bound.revision++;bound.settledRevision=undefined;terminals.delete(params.sessionId)
      const message=createUserMessage({content:[{type:'text',text:params.prompt}],source:{kind:'neuprose-continuation',form:'notice',summary:'Host verification requested continuation of the current task'}})
      root.followup(message)
      entry.receipt={accepted:true,messageId:message.id,revision:bound.revision}
      return entry.receipt
    }
    if (method === 'app/run.cancel') {
      const bound = bindings.get(params.sessionId)
      if (!bound || bound.runId !== params.runId) throw new Error('CAPABILITY_DENIED')
      bound.cancelled = true
      const agents = ctx.agents.list().filter(agent => rootFor(agent.id) === params.sessionId)
      for (const agent of agents) agent.cancel({ kind: 'user' })
      await Promise.all(agents.map(agent => agent.whenIdle()))
      return { cancelled: true, sessions: agents.map(agent => agent.id) }
    }
    if (method === 'app/run.steer') {
      const bound = bindings.get(params.sessionId)
      if (!bound || bound.runId !== params.runId || bound.cancelled) throw new Error('CAPABILITY_DENIED')
      const agent = ctx.agents.get(params.sessionId)
      if (!agent) throw new Error('RUN_NOT_FOUND')
      const message = createUserMessage({ content: [{ type: 'text', text: params.text }], source: { kind: 'user' } })
      agent.steer(message)
      return { accepted: true, messageId: message.id }
    }
    if(method==='app/subtask.cancel'){
      const binding=bindings.get(params.sessionId),child=children.get(params.childSessionId)
      if(!binding||binding.runId!==params.runId||binding.cancelled||params.childSessionId===params.sessionId||!child||child.rootSessionId!==params.sessionId||child.runId!==params.runId)throw new Error('CAPABILITY_DENIED: the requested child is not owned by this root run')
      const ids=subtree(params.childSessionId)
      for(const id of ids)blockedSessions.set(id,params.runId)
      if(child.cancelConfirmed&&ids.every(id=>ctx.agents.get(id)===undefined))return{confirmed:true,childSessionIds:ids}
      return disposeChild(params.childSessionId)
    }
    if (method === 'app/session.history') {
      if (!bindings.has(params.sessionId)) throw new Error('CAPABILITY_DENIED')
      const offset = params.cursor === undefined ? 0 : Number(params.cursor)
      const limit = params.limit ?? 100
      if (!Number.isSafeInteger(offset) || offset < 0 || !Number.isSafeInteger(limit) || limit < 1 || limit > 500) throw new Error('INVALID_ARGUMENT')
      const observation=await ctx.sessionQuery.observeSession(params.sessionId,{projectionMode:'none'})
      try{
        const liveSession=observation.source==='live'?ctx.sessions.get(params.sessionId):undefined
        return historyProjections.page(params.sessionId,observation,liveSession,offset,limit)
      }finally{observation[Symbol.dispose]()}
    }
    if (method === 'app/team.inspect') {
      if(!bindings.has(params.sessionId))throw new Error('CAPABILITY_DENIED')
      const root=ctx.agents.get(params.sessionId)
      const binding=bindings.get(params.sessionId)
      const members=root&&params.runId===binding.runId&&!binding.cancelled?ctx.agentTeams.listMembers(root).filter(member=>{
        const child=children.get(member.id)

        return member.role==='teammate'&&(member.status==='running'||member.status==='inactive')&&child?.published&&child.runId===binding.runId&&child.rootSessionId===params.sessionId&&!blocked(member.id)&&ctx.agents.isOwnedBy(member.id,root)
      }).map(member=>({name:member.name,sessionId:member.id,status:member.status})):[]
      return { sessions: ctx.agents.list().filter(agent => rootFor(agent.id) === params.sessionId).map(agent => ({ sessionId: agent.id, status: agent.status })),tasks:root&&ctx.get('agentTeams')?ctx.agentTeams.listTasks(root):[],members }
    }
    if(method==='app/run.settle'){
      const binding=bindings.get(params.sessionId)
      if(!binding||binding.runId!==params.runId||binding.cancelled||binding.revision!==params.revision)throw new Error('CAPABILITY_DENIED')
      const root=ctx.agents.get(params.sessionId)
      if(root)await ctx.parallel('session/flush',root.session)
      if(!root||root.status!=='idle'||binding.cancelled||binding.revision!==params.revision)throw new Error('RUNTIME_BUSY: the session did not remain idle')
      const terminal=terminals.get(params.sessionId)
      const tasks=root?ctx.agentTeams.listTasks(root):[]
      const pendingTasks=tasks.filter(task=>!['completed','deleted'].includes(task.status))
      const reason=terminal?.runId===params.runId?terminal.reason:{kind:'unknown'}
      const failureCode=reason?.kind==='error'?providerFailureCode(reason.error?.code):undefined
      const finishReason=turnEndKinds.has(reason?.kind)?reason.kind:'unknown'
      binding.settledRevision=binding.revision
      return{runtimeStatus:reason?.kind==='completed'?(pendingTasks.length?'partial':'completed'):reason?.kind==='error'?'failed':reason?.kind==='max-tokens'||reason?.kind==='blocked'?'partial':'interrupted',finishReason,pendingTeamTasks:pendingTasks.length,...(failureCode?{failureCode}:{})}
    }
    const result = await server.handleRequest(method, params)
    if (method === 'shutdown') setImmediate(async () => { await transport.flush(); await ctx.root.fiber.dispose(); process.exit(0) })
    return result
  })
  ctx.effect(() => { transport.start(); return async () => { await server.shutdown(); transport.close() } }, 'neuprose.carrier')
}
