import { HarnessClient } from '@deepseek-ai/dsh-sdk-client'
import { JsonRpcLineTransport } from '@deepseek-ai/dsh-sdk-protocol'
import { readFileSync, writeFileSync, mkdirSync, existsSync } from 'node:fs'
import { join, dirname, delimiter, isAbsolute } from 'node:path'
import { fileURLToPath } from 'node:url'
import { createHash } from 'node:crypto'
import { createProviderCompatibilityBridge } from './provider-compat.mjs'
const directory = dirname(fileURLToPath(import.meta.url))
const profileBytes = readFileSync(join(directory, 'product-profile.json'))
const productProfile = JSON.parse(profileBytes.toString('utf8'))
const profileSha256 = createHash('sha256').update(profileBytes).digest('hex')
const profileLock = JSON.parse(readFileSync(join(directory, 'manifest.json'), 'utf8')).releaseLock?.profile
if (productProfile.schemaVersion !== 1 || productProfile.id !== 'neuprose-document-sdk' ||
    profileLock?.path !== 'product-profile.json' || profileLock.version !== productProfile.version ||
    profileLock.sha256 !== profileSha256 || profileLock.schemaVersion !== productProfile.schemaVersion)
  throw new Error('PROFILE_INTEGRITY: the document SDK profile differs from the fixed release lock')
const transport = new JsonRpcLineTransport(process.stdin, process.stdout)
let client, subscription, activeSession, compatibilityBridge, readOnly = false
const closeSubscription = () => {
  const current = subscription
  if (!current) return
  current.closed = true
  subscription = undefined
  current.stream.close()
}
const waitForTurn = current => {
  const revision=current.revision
  ;(async()=>{
    try{
      await client.request('session/wait',{sessionId:current.sessionId})
      if(subscription!==current||current.closed||current.cancelled||current.revision!==revision)return
      current.phase='settling'
      const completion=await client.request('app/run.settle',{sessionId:current.sessionId,runId:current.runId,revision})
      if(subscription!==current||current.closed||current.cancelled||current.revision!==revision)return
      current.phase='settled'
      const network = compatibilityBridge?.diagnosticSnapshot().network
      if (network && current.networkStart) {
        current.timings.httpAttempts = network.attempts - current.networkStart.attempts
        current.timings.requestBytes = network.requestBytes - current.networkStart.requestBytes
      }
      transport.notify('host.settled',{runId:current.runId,sessionId:current.sessionId,revision,completion,
        performance: { ...current.timings, network }})
    }catch(error){if(subscription===current&&!current.closed&&!current.cancelled&&current.revision===revision)transport.notify('host.error',{runId:current.runId,sessionId:current.sessionId,revision,message:error.message})}
  })()
}

const runtimeEnv = () => {
  const env = {}
  for (const key of productProfile.environment.allowList) if (process.env[key]) env[key] = process.env[key]
  const pathEntries = [directory]
  const bundledPython = join(directory, '..', 'image2ppt-runtime', 'python')
  if (existsSync(bundledPython)) {
    pathEntries.push(bundledPython)
    const bundledScripts = join(bundledPython, 'Scripts')
    if (existsSync(bundledScripts)) pathEntries.push(bundledScripts)
  }
  if (process.platform === 'win32') {
    const sysRoot = process.env.SystemRoot || process.env.WINDIR || 'C:\\Windows'
    for (const candidate of [
      join(sysRoot, 'System32'),
      sysRoot,
      join(sysRoot, 'System32', 'Wbem'),
    ]) {
      if (existsSync(candidate)) pathEntries.push(candidate)
    }
  }
  for (const entry of (process.env.PATH ?? '').split(delimiter)) {
    const trimmed = entry.trim()
    if (trimmed && !pathEntries.includes(trimmed)) pathEntries.push(trimmed)
  }
  env.PATH = pathEntries.join(delimiter)
  env.PYTHONUTF8 ??= '1'
  env.PYTHONIOENCODING ??= 'utf-8'
  env.DSH_TELEMETRY_DISABLED = productProfile.environment.telemetryDisabledValue
  return env
}
transport.onRequest(async (method, params) => {
  if (method === 'host.initialize') {
    if (client) throw new Error('Already initialized')
    const home = params.dataDirectory
    const workspaceDir = join(home, 'workspace')
    const researchSourcesOnly = params.researchSourcesOnly === true
    mkdirSync(home, { recursive: true })
    mkdirSync(workspaceDir, { recursive: true })
    const allow = new Set(productProfile.allowPlugins)
    if (researchSourcesOnly) for (const id of ['tool-fs', 'tool-fs-search', 'tool-bash', 'tool-jobs', 'tool-working-directory', 'tool-skill', 'ptc-runtime', 'workflow-ptc', 'tool-workflow', 'tool-web'])
      allow.delete(id)
    const ids = new Set()
    for (const name of ['dsh-base','dsh-sdk-app']) {
      const text = readFileSync(join(directory,'node_modules','@deepseek-ai',name,'cordis.patch.yml'),'utf8')
      for (const match of text.matchAll(/^\s+- id: ([\w-]+)\s*$/gm)) ids.add(match[1])
    }
    const patch = [...ids].filter(id => !allow.has(id)).map(id => ({ id, disabled: true }))
    // The editor owns an isolated workspace. Never inherit a parent checkout's instructions.
    if (allow.has('agent-instructions'))
      patch.push({ id: 'agent-instructions', config: { projectRootMarkers: [], maxBytes: 65536 } })
    readOnly = params.readOnly === true
    const provider = readOnly ? {model:'history-read-only',baseURL:'http://127.0.0.1:9/v1',apiKey:'history-placeholder'} : params.provider
    if (!provider?.model || !provider?.baseURL || typeof provider.apiKey!=='string') throw new Error('MODEL_UNAVAILABLE: configure the model and endpoint')
    let endpoint
    try{endpoint=new URL(provider.baseURL);if(!['http:','https:'].includes(endpoint.protocol)||endpoint.username||endpoint.password)throw new Error()}catch{throw new Error('MODEL_CAPABILITY_MISSING: invalid provider endpoint or URL userinfo')}
    const headerEntries=Object.entries(provider.headers??{})
    if(headerEntries.length>32||headerEntries.some(([key,value])=>typeof value!=='string'||value.length>8192||/[\r\n\0]/.test(key+value))||JSON.stringify(provider.headers??{}).length>16384)throw new Error('MODEL_CAPABILITY_MISSING: invalid provider header configuration')
    const account = !readOnly && provider.protocol === 'deepseek-account'
    const explain = params.selectionOnly === 'explain'
    if (explain && params.tools?.length !== 0) throw new Error('CAPABILITY_DENIED: unexpected tools for explanation')
    if (account && (provider.baseURL !== 'https://api.deepseek.com/anthropic' || provider.apiKey || !provider.accountSession || headerEntries.length))
      throw new Error('MODEL_UNAVAILABLE: invalid DeepSeek account configuration')
    if (!readOnly && !account) {
      const needsCompatibility = !provider.apiKey || Object.keys(provider.bodyExtras ?? {}).length > 0 || Boolean(endpoint.search)
      compatibilityBridge = await createProviderCompatibilityBridge(provider, {
        explain,
        observationOnly: !needsCompatibility,
        transportOptions: { maxSafeRetries: 0 }, // the SDK owns the retry budget
        requestHints(id) {
          const turn = subscription
          if (!turn || turn.cancelled) return
          if (turn.children.has(id)) return turn.hints?.project ? { project: true } : undefined
          if (turn.rootRequest !== id) return
          return { ...turn.hints, runId: turn.runId,
            lowEffort: turn.hints?.lowEffort === true && provider.connection !== 'codex' &&
              /^gpt-[56]/i.test(provider.model) && !provider.bodyExtras?.reasoning_effort }
        },
      })
    }
    // One retry budget per request, shared by all editor modules.
    const policy = productProfile.providerRetry
    // A quote-only explanation has no tools or writes. Give transient
    // gateway failures one extra chance without replaying a tool turn.
    const retryPolicy = {
      ...policy, maxRetries: Math.min(explain ? 2 : 1, policy.maxRetries),
      retryableCodes: explain ? policy.retryableCodes : policy.retryableCodes.filter(code => code !== 'STREAM_CLOSED'),
      backoff: { ...policy.backoff, initialDelayMs: Math.min(500, policy.backoff.initialDelayMs) },
    }
    const contextWindow = provider.contextWindow ?? 128000
    const maxTokens = provider.maxTokens ?? 8192
    if (contextWindow < maxTokens + 4096) throw new Error('MODEL_UNAVAILABLE: insufficient context/output budget')
    const protocol=provider.protocol??'openai-completions'
    const compat=protocol==='openai-completions'?{...(provider.useMaxCompletionTokens!==undefined?{maxTokensField:provider.useMaxCompletionTokens?'max_completion_tokens':'max_tokens'}:{}),...(provider.echoReasoning!==undefined?{requiresReasoningContentOnAssistantMessages:provider.echoReasoning}:{})}:protocol==='anthropic-messages'&&provider.omitTemperature?{supportsTemperature:false}:{}
    if (!account) patch.push({ id:'llm-pi-ai', config:{ providers:{ neuprose:{ api:protocol, baseURL:compatibilityBridge?.baseURL??provider.baseURL, apiKeyEnv:'NEUPROSE_MODEL_KEY',...(Object.keys(compat).length?{compat}:{}),...(provider.idleTimeoutMs?{streamIdleTimeoutMs:provider.idleTimeoutMs}:{}), models:[{id:provider.model,contextWindow,maxTokens,input:provider.vision ? ['text','image'] : ['text']}], retryPolicy } } } })
    patch.push({id:'compaction-basic',config:{thresholdRatio:productProfile.compaction.thresholdRatio,headroomTokens:Math.min(productProfile.compaction.maximumHeadroomTokens,Math.floor(contextWindow*productProfile.compaction.headroomContextRatio)),retainRatio:productProfile.compaction.retainRatio}})

    const activeLimit=Number.isSafeInteger(params.maxActiveSubagents)&&params.maxActiveSubagents>=1&&params.maxActiveSubagents<=16?params.maxActiveSubagents:productProfile.subagent.maxActiveSubagents
    patch.push({id:'subagent',config:{...productProfile.subagent,maxActiveSubagents:activeLimit}})

    const writableRoots=(Array.isArray(params.writableRoots)&&!researchSourcesOnly?params.writableRoots:[]).filter(root=>typeof root==='string'&&isAbsolute(root)&&!root.includes('\0')&&existsSync(root)).slice(0,64)

    const profileMode=productProfile.sandbox?.mode??'workspace-write'
    if(profileMode!=='workspace-write')throw new Error('PROFILE_INTEGRITY: the product profile must use workspace-write')

    const commandMode=!researchSourcesOnly&&['ask','auto','full'].includes(params.commandMode)?params.commandMode:'auto'
    const sandboxMode=commandMode==='full'?'danger-full-access':profileMode
    patch.push({id:'sandbox-policy',config:{mode:sandboxMode,workspaceRoot:workspaceDir,...(process.platform==='win32'||sandboxMode!=='workspace-write'?{}:{additionalWritableRoots:[...new Set(writableRoots)]})}})
    patch.push({id:'approval',config:{...productProfile.approval,policy:commandMode==='ask'?'ask':'never'}})
    if (!researchSourcesOnly) patch.push({id:'tool-web',config:{fetch:true,search:false}})
    for(const id of productProfile.disabledSubagentTools)patch.push({id,disabled:true})
    patch.push({id:'system-prompt',config:{includeHarnessIdentity:productProfile.systemPrompt.includeHarnessIdentity,includeRuntimeContext:productProfile.systemPrompt.includeRuntimeContext,personaPrefix:params.systemPrompt ?? productProfile.systemPrompt.defaultPersona}})
    // Allow for inline fallback even on account routes. Leave room for tools and history.
    const codex = provider.connection === 'codex'
    const transportBytes = codex ? 16 * 1024 * 1024 : compatibilityBridge?.maxRequestBytes
    const imageRoute = {
      maxTokens,
      maxBytes: account ? 20 * 1024 * 1024 : Math.min(20 * 1024 * 1024, Math.floor(transportBytes * 0.75)),
      maxImages: codex ? 16 : 50,
      visualTokens: Math.floor((contextWindow - maxTokens) / 2),
    }
    patch.push({insert:[
      ...(account ? [{id:'neuprose-deepseek-account-llm',name:'@deepseek-ai/dsh-llm-deepseek-account',config:{baseURL:provider.baseURL,modelsTimeoutMs:3000,retryPolicy}}] : []),
      ...(process.platform === 'win32' || researchSourcesOnly ? [] : [
        {id:'terminal-registry',name:'@deepseek-ai/dsh-terminal'},
        {id:'terminal-bash',name:'@deepseek-ai/dsh-terminal-bash'},
        {id:'tool-terminal',name:'@deepseek-ai/dsh-tool-terminal'},
      ]),
      {id:'agent-team',name:'@deepseek-ai/dsh-experimental-agent-team',config:productProfile.agentTeam},
      {id:'tool-agent-team',name:'@deepseek-ai/dsh-experimental-tool-agent-team',config:productProfile.toolAgentTeam},
      {id:'neuprose-carrier',name:join(directory,'carrier.mjs'),inject:['sdkAppStartup','loader'],config:{controlHome:home,workspaceRoot:workspaceDir,readOnly,commandMode,selectionOnly:params.selectionOnly===true||explain,explain,researchSourcesOnly,deepseekAccount:account,imageRoute,tools:readOnly?[]:params.tools ?? []}}
    ]})
    const patchPath = join(home,'product.patch.json')
    writeFileSync(patchPath,JSON.stringify(patch),{mode:0o600})
    writeFileSync(join(home,'effective-profile-policy.json'),JSON.stringify({version:'0.2.2-rc.1',profileVersion:productProfile.version,profileSha256,enabledRows:[...allow],disabledRows:[...ids].filter(id=>!allow.has(id)),carrier:'neuprose-carrier',readOnly,arbitraryCode:productProfile.arbitraryCode,telemetry:productProfile.telemetry,providerTransport:compatibilityBridge?.diagnostics??{mode:account?'deepseek-account':'configured-direct-endpoint'}},null,2))
    const env = runtimeEnv(); if (!account) env.NEUPROSE_MODEL_KEY = compatibilityBridge?.keyForSdk??provider.apiKey
    if(compatibilityBridge)env.NEUPROSE_PROVIDER_NONCE=compatibilityBridge.nonce
    else if(headerEntries.length)env.NEUPROSE_PROVIDER_HEADERS=JSON.stringify(provider.headers)
    env.HOME = home; env.USERPROFILE = home
    // Windows CreateProcess needs space for a trailing separator and NUL in
    // MAX_PATH. Only shorten the launch cwd. The SDK session, sandbox policy,
    // history and carrier must keep using the original absolute paths.
    const processCwd = process.platform === 'win32' && workspaceDir.length > 258
      ? (directory.length <= 258 ? directory : process.env.SystemRoot || 'C:\\Windows')
      : workspaceDir
    client = new HarnessClient({dshBin:join(directory,'node_modules','@deepseek-ai','dsh','lib','bin.js'),profile:productProfile.sdkProfile,patches:[patchPath],dshHome:home,processCwd,env,initializeTimeoutMs:60000,onUserQuestion:async (request,{signal}) => transport.request('app/interaction',{kind:'question',request},signal)})
    client.start()
    const explicitDiscovery = params.tools?.find(tool => tool.name === 'office_get_context')
      ?.inputSchema?.properties?.includeTools
    client.onRequest((method,args)=>{
      const turn = subscription
      if (turn && args?.runId === turn.runId && method === 'app/budget.reserve') {
        turn.timings.modelCalls++
        if (args.sessionId !== turn.sessionId) turn.timings.childCalls++
      }
      if (turn && args?.runId === turn.runId && args.sessionId !== turn.sessionId) {
        if (method === 'app/budget.reserve' && turn.hints?.project) turn.children.add(args.requestId)
        if (method === 'app/tool.execute' && args.name === 'office_get_context' && (!explicitDiscovery || args.input?.includeTools)) turn.hints = undefined
      }
      if (turn && args?.runId === turn.runId && args.sessionId === turn.sessionId) {
        if (method === 'app/budget.reserve') turn.rootRequest = args.requestId
        if (turn.hints && method === 'app/tool.execute') {
          // Never re-send a stale snapshot after executing a tool.
          const expand = args.name === 'office_get_context' &&
            (!explicitDiscovery || args.input?.includeTools || !(turn.hints.project || turn.hints.direct))
          turn.hints = expand ? undefined : { ...turn.hints, facts: undefined }
        }
      }
      if (method === 'app/tool.execute' && turn && args.runId === turn.runId) {
        const started = performance.now()
        turn.timings.toolCount++
        return transport.request(method,args).finally(() => {
          turn.timings.toolMs += Math.round(performance.now() - started)
        })
      }
      if (method === 'app/tool.execute'||method==='app/budget.reserve'||method==='app/attachment.read') return transport.request(method,args)
      if (account && ['app/deepseek-account.resolve','app/deepseek-account.reject'].includes(method)) return transport.request(method,args)
      if (method === 'approval/request') return transport.request('app/interaction',{kind:'approval',request:args})
      throw new Error('CAPABILITY_DENIED: unsupported reverse request')
    })
    try{const result = await client.initialize({cwd:workspaceDir,provider:account?'deepseek-account':'neuprose',model:provider.model,maxTokens,approvalRequests:true,capabilities:{userQuestions:true}});return { ...result, nodeVersion:process.version,providerTransport:compatibilityBridge?.diagnostics??{mode:account?'deepseek-account':'configured-direct-endpoint'} }}
    catch(error){await client.close().catch(()=>{});await compatibilityBridge?.close();throw error}
  }
  if (!client) throw new Error('HOST_UNAVAILABLE')
  if (readOnly && !['host.history','host.close','app/session.history','app/run.inspect','app/team.inspect'].includes(method)) throw new Error('CAPABILITY_DENIED: history transport is read-only')
  if (method === 'host.start') {
    closeSubscription()
    activeSession = params.sessionId
    const knownSessions=new Set([activeSession])
    const current = {runId:params.runId,sessionId:params.sessionId,closed:false,cancelled:false,revision:0,phase:'starting',stream:client.subscribe(notification => {
      if (notification.method === 'app/stream') return notification.params.rootSessionId === params.sessionId
      if (['app/usage','app/subtask.ready','app/subtask.cancelled'].includes(notification.method)) return notification.params.rootSessionId === params.sessionId && notification.params.runId === params.runId
      if(notification.method==='subagent.started'){
        if(!knownSessions.has(notification.params.parentSessionId))return false
        knownSessions.add(notification.params.childSessionId);return true
      }
      if(notification.method==='subagent.finished')return knownSessions.has(notification.params.parentSessionId)&&knownSessions.has(notification.params.childSessionId)
      return knownSessions.has(notification.params.sessionId)
    })}
    current.timings = { toolCount: 0, toolMs: 0, modelCalls: 0, childCalls: 0, retries: 0 }
    current.networkStart = compatibilityBridge?.diagnosticSnapshot().network
    current.children = new Set()
    current.hints = params.turnHints && { ...params.turnHints, direct: params.turnHints.lowEffort === true }
    subscription = current
    ;(async()=>{
      try {
        for await (const notification of current.stream) {
          if (subscription !== current || current.closed) continue
          if (notification.method === 'app/usage' && notification.params.complete)
            current.children.delete(notification.params.requestId)
          if (notification.params?.event?.type === 'llm/retry-started') current.timings.retries++
          // The SDK fills missing usage with zeros. Only the configured endpoint can attest its counters.
          if (compatibilityBridge && notification.method === 'app/usage') {
            const { usage: _sdkUsage, ...params } = notification.params
            const usage = compatibilityBridge.usageFor(params.requestId, params.complete)
            transport.notify('host.event', { ...notification, params: { ...params, ...(usage ? { usage } : {}) }, runId: current.runId })
          } else transport.notify('host.event', { ...notification, runId: current.runId })
        }
      }
      catch(error){if(subscription===current&&!current.closed)transport.notify('host.error',{runId:current.runId,message:error.message})}
    })()
    const bindingStarted = performance.now()
    await client.request('app/session.bind',{sessionId:params.sessionId,runId:params.runId})
    if (params.resume) await client.resumeSession(params.sessionId)
    current.timings.sessionBindMs = Math.round(performance.now() - bindingStarted)
    const result = await client.request('app/run.start',params)
    if(!current.cancelled){current.phase='active';waitForTurn(current)}
    return result
  }
  if(method==='host.continue'){
    const current=subscription
    if(!current||current.closed||current.cancelled||current.runId!==params.runId||current.sessionId!==params.sessionId||current.phase!=='settled'||current.revision!==params.revision||params.revision>=2)throw new Error('CAPABILITY_DENIED: continuation does not match the settled run revision')
    current.hints = undefined
    current.phase='continuing'
    try{
      const receipt=await client.request('app/run.continue',params)
      if(current.cancelled||subscription!==current||current.closed)throw new Error('CANCELLED: continuation admission was closed')
      if(receipt?.accepted!==true||receipt.revision!==params.revision+1||typeof receipt.messageId!=='string'||!receipt.messageId)throw new Error('PROTOCOL_MISMATCH: invalid continuation receipt')
      current.revision=receipt.revision;current.phase='active';waitForTurn(current)
      return receipt
    }catch(error){if(!current.cancelled)current.phase='continuation-failed';throw error}
  }
  if (method === 'host.close') { closeSubscription(); await client.close();await compatibilityBridge?.close(); setImmediate(()=>{transport.close();process.exit(0)}); return {closed:true} }
  if(method==='host.history'){
    if(activeSession!==params.sessionId)await client.request('app/session.bind',{sessionId:params.sessionId,runId:'history-read-only'})
    return client.request('app/session.history',params)
  }
  if (!['app/run.cancel','app/subtask.cancel','app/run.steer','app/run.inspect','app/session.history','app/team.inspect','app/approval.allowTask'].includes(method)) throw new Error('CAPABILITY_DENIED')
  if(method==='app/run.cancel'&&subscription?.runId===params.runId&&subscription.sessionId===params.sessionId)subscription.cancelled=true
  if(method==='app/run.steer' && subscription?.runId===params.runId) subscription.hints = undefined
  if(method==='app/run.steer'&&subscription?.runId===params.runId&&subscription.sessionId===params.sessionId&&subscription.phase!=='active')throw new Error('CONVERSATION_BUSY: completion verification is in progress')
  return client.request(method,params)
})
transport.start()
process.stdin.on('end',async()=>{closeSubscription();await client?.close();await compatibilityBridge?.close();process.exit(0)})
