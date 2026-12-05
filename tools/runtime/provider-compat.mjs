import { createServer } from 'node:http'
import { randomBytes } from 'node:crypto'

const nonceHeader='x-neuprose-provider-transport'
const usageHeader='x-neuprose-provider-request-id'
const compatibilityRequestBytes = 16 * 1024 * 1024
const observedRequestBytes = 72 * 1024 * 1024
const maxResponseBytes = 32 * 1024 * 1024
const maxUsageEventChars = 256 * 1024
const usageId = /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i
const tokens = value => Number.isSafeInteger(value) && value >= 0 ? value : undefined

export function providerUsage(protocol, event) {
  const sample = {}
  const put = (name, value) => {
    const count = tokens(value)
    if (count !== undefined) sample[name] = count
  }
  if (protocol === 'anthropic-messages') {
    const raw = event?.message?.usage ?? event?.usage
    put('inputTokens', raw?.input_tokens)
    put('outputTokens', raw?.output_tokens)
    put('cacheReadTokens', raw?.cache_read_input_tokens)
    put('cacheWriteTokens', raw?.cache_creation_input_tokens)
  } else if (protocol === 'google-generative-ai') {
    const raw = event?.usageMetadata
    const cached = tokens(raw?.cachedContentTokenCount)
    const input = tokens(raw?.promptTokenCount), output = tokens(raw?.candidatesTokenCount), reasoning = tokens(raw?.thoughtsTokenCount)
    if (input !== undefined) put('inputTokens', Math.max(0, input - (cached ?? 0)))
    if (output !== undefined) put('outputTokens', output + (reasoning ?? 0))
    put('reasoningTokens', reasoning)
    put('cacheReadTokens', cached)
    put('totalTokens', raw?.totalTokenCount)
  } else {
    const raw = protocol === 'openai-responses' ? (event?.response?.usage ?? event?.usage) : event?.usage
    const cached = tokens(raw?.prompt_tokens_details?.cached_tokens ?? raw?.input_tokens_details?.cached_tokens)
    const input = tokens(raw?.prompt_tokens ?? raw?.input_tokens)
    if (input !== undefined) put('inputTokens', Math.max(0, input - (cached ?? 0)))
    put('outputTokens', raw?.completion_tokens ?? raw?.output_tokens)
    put('totalTokens', raw?.total_tokens)
    put('cacheReadTokens', cached)
    put('reasoningTokens', raw?.completion_tokens_details?.reasoning_tokens ?? raw?.output_tokens_details?.reasoning_tokens)
  }
  return Object.keys(sample).length ? sample : undefined
}

function observeUsage(protocol, contentType, update) {
  const sse = (contentType ?? '').startsWith('text/event-stream')
  const json = (contentType ?? '').includes('application/json')
  if (!sse && !json) return undefined
  const decoder = new TextDecoder()
  let pending = ''
  let skippedLine = false
  let data = ''
  let skippedEvent = false
  const parse = value => {
    if (!value.trim() || value.trim() === '[DONE]') return
    let decoded
    try { decoded = JSON.parse(value) } catch { return }
    for (const event of Array.isArray(decoded) ? decoded : [decoded]) {
      const usage = providerUsage(protocol, event)
      if (usage) update(usage)
    }
  }
  const endEvent = () => {
    if (!skippedEvent) parse(data)
    data = ''
    skippedEvent = false
  }
  const feed = text => {
    if (!sse) {
      if (!skippedEvent) pending += text
      if (pending.length > maxUsageEventChars) { skippedEvent = true; pending = '' }
      return
    }
    const lines = text.split('\n')
    for (const line of lines.slice(0, -1)) {
      if (skippedLine) { skippedLine = false; continue }
      const full = (pending + line).replace(/\r$/, '')
      pending = ''
      if (full === '') endEvent()
      else if (!skippedEvent && full.startsWith('data:')) {
        data += (data ? '\n' : '') + full.slice(5).trimStart()
        if (data.length > maxUsageEventChars) { skippedEvent = true; data = '' }
      }
    }
    if (!skippedLine) pending += lines.at(-1)
    if (pending.length > maxUsageEventChars) { pending = ''; skippedLine = true; skippedEvent = true }
  }
  return { write: chunk => feed(decoder.decode(chunk, { stream: true })), finish() {
    feed(decoder.decode())
    if (!sse) { if (!skippedEvent) parse(pending); return }
    if (pending) feed('\n')
    endEvent()
  } }
}
function fail(message){throw new Error(`MODEL_CAPABILITY_MISSING: ${message}`)}
function configuredUrl(value){try{const url=new URL(value);if(!['http:','https:'].includes(url.protocol)||url.username||url.password)fail('The provider requires an HTTP(S) endpoint without URL userinfo');return url}catch{fail('The configured provider endpoint is invalid')}}
function allowedPath(path,base,protocol,model){
  const prefix=base.pathname.replace(/\/+$/,'')
  if(protocol==='openai-completions')return path===`${prefix}/chat/completions`
  if(protocol==='openai-responses')return path===`${prefix}/responses`
  if(protocol==='anthropic-messages')return path===`${prefix}/v1/messages`||path===`${prefix}/messages`
  if(protocol==='google-generative-ai'){
    const tail=path.startsWith(prefix)?path.slice(prefix.length):''
    const match=/^\/(?:v1beta\/|v1\/)?models\/([^/]+):(streamGenerateContent|generateContent)$/.exec(tail)
    return Boolean(match&&decodeURIComponent(match[1])===model.replace(/^models\//,''))
  }
  return false
}
function publicError(response,status,message){if(response.headersSent){response.destroy();return}response.writeHead(status,{'Content-Type':'application/json'});response.end(JSON.stringify({error:{type:'neuprose_provider_transport',message}}))}

export async function createProviderCompatibilityBridge(config, { observationOnly = false } = {}) {
  // Observing previously direct requests preserves the app's 48 MiB visual budget after base64 and JSON encoding.
  const maxRequestBytes = observationOnly ? observedRequestBytes : compatibilityRequestBytes
  const endpoint=configuredUrl(config.baseURL)
  const protocol=config.protocol??'openai-completions'
  if(!['openai-completions','openai-responses','anthropic-messages','google-generative-ai'].includes(protocol))fail('This provider protocol does not support the compatibility transport')
  const extras=config.bodyExtras??{}
  if(!extras||typeof extras!=='object'||Array.isArray(extras)||Buffer.byteLength(JSON.stringify(extras))>65536)fail('Provider body extras exceed the supported configuration size')
  if(Object.keys(extras).some(key=>['model','messages','input','tools','stream','__proto__','constructor','prototype'].includes(key)))fail('Provider body extras cannot replace the DSH model, conversation, tools or streaming protocol')
  let configuredHeaders
  try{configuredHeaders=new Headers(config.headers??{})}catch{fail('Provider headers are not valid HTTP header values')}
  for(const key of ['host','content-length','connection','transfer-encoding',nonceHeader,usageHeader])if(configuredHeaders.has(key))fail('Provider headers contain a transport-owned field')
  const nonce=randomBytes(32).toString('hex'),placeholder=`neuprose-local-${randomBytes(16).toString('hex')}`
  const active=new Set(),sockets=new Set()
  const reportedUsage = new Map()
  let closed=false
  const server=createServer(async(request,response)=>{
    if(closed||request.socket.remoteAddress!=='127.0.0.1'||request.headers[nonceHeader]!==nonce){publicError(response,403,'Provider transport authentication failed');return}
    let inbound
    try{inbound=new URL(request.url??'','http://127.0.0.1')}catch{publicError(response,400,'Invalid provider API path');return}
    if(request.method!=='POST'||!allowedPath(inbound.pathname,endpoint,protocol,config.model)){publicError(response,403,'Provider API method or path is not allowed');return}
    const requestId = typeof request.headers[usageHeader] === 'string' && usageId.test(request.headers[usageHeader]) ? request.headers[usageHeader] : undefined
    if (requestId) reportedUsage.delete(requestId)
    if(!String(request.headers['content-type']??'').toLowerCase().startsWith('application/json')){publicError(response,415,'Provider requests require JSON');return}
    if(Number(request.headers['content-length']??0)>maxRequestBytes){publicError(response,413,'Provider transport byte limit exceeded');request.resume();return}
    const controller=new AbortController();active.add(controller)
    const abort=()=>controller.abort()
    request.once('aborted',abort)
    response.once('close',()=>{if(!response.writableEnded)abort()})
    try{
      let size=0;const chunks=[]
      for await(const chunk of request){size+=chunk.length;if(size>maxRequestBytes)throw new Error('REQUEST_LIMIT');chunks.push(chunk)}
      let body
      try{body=JSON.parse(Buffer.concat(chunks).toString('utf8'))}catch{throw new Error('INVALID_BODY')}
      if(!body||typeof body!=='object'||Array.isArray(body))throw new Error('INVALID_BODY')
      Object.assign(body,extras)
      if(config.omitTemperature)delete body.temperature
      if(config.useMaxCompletionTokens&&protocol==='openai-completions'&&body.max_tokens!==undefined){body.max_completion_tokens=body.max_tokens;delete body.max_tokens}
      if(config.echoReasoning&&Array.isArray(body.messages))for(const message of body.messages)if(message.role==='assistant'&&Array.isArray(message.tool_calls)&&typeof message.reasoning_content!=='string')message.reasoning_content=''
      const output=JSON.stringify(body)
      if(Buffer.byteLength(output)>maxRequestBytes)throw new Error('REQUEST_LIMIT')
      const headers=new Headers()
      for(const[key,value]of Object.entries(request.headers))if(value!==undefined&&!['host','content-length','connection','transfer-encoding',nonceHeader,usageHeader].includes(key))headers.set(key,Array.isArray(value)?value.join(','):value)
      if(!config.apiKey){headers.delete('authorization');headers.delete('x-api-key');headers.delete('x-goog-api-key')}
      for(const[key,value]of configuredHeaders)headers.set(key,value)
      const target=new URL(endpoint.origin)
      target.pathname=inbound.pathname
      target.search=inbound.search

      if(!config.apiKey&&target.searchParams.get('key')===placeholder)target.searchParams.delete('key')
      for(const[key,value]of endpoint.searchParams)target.searchParams.set(key,value)
      const upstream=await fetch(target,{method:'POST',headers,body:output,signal:controller.signal,redirect:'manual'})
      if(upstream.status>=300&&upstream.status<400){await upstream.body?.cancel();throw new Error('REDIRECT_DENIED')}
      const observation = requestId && upstream.ok ? observeUsage(protocol, upstream.headers.get('content-type'), sample => {
        reportedUsage.set(requestId, { ...reportedUsage.get(requestId), ...sample })
        if (reportedUsage.size > 1024) reportedUsage.delete(reportedUsage.keys().next().value)
      }) : undefined
      const resultHeaders={}
      for(const[key,value]of upstream.headers)if(!['content-length','content-encoding','transfer-encoding','connection','set-cookie'].includes(key))resultHeaders[key]=value
      response.writeHead(upstream.status,resultHeaders)
      let received=0
      if(upstream.body)for await(const chunk of upstream.body){received+=chunk.length;if(received>maxResponseBytes){controller.abort();throw new Error('RESPONSE_LIMIT')}observation?.write(chunk);if(!response.write(chunk))await new Promise((resolve,reject)=>{const drain=()=>{response.off('close',close);resolve()};const close=()=>{response.off('drain',drain);reject(new Error('CLIENT_CLOSED'))};response.once('drain',drain);response.once('close',close)})}
      observation?.finish()
      response.end()
    }catch(error){
      if(controller.signal.aborted){if(!response.writableEnded)response.destroy();return}
      const reason=error?.message
      publicError(response,reason==='REQUEST_LIMIT'?413:reason==='INVALID_BODY'?400:502,reason==='REDIRECT_DENIED'?'Configured provider redirected to an unapproved endpoint':reason==='REQUEST_LIMIT'||reason==='RESPONSE_LIMIT'?'Provider transport byte limit exceeded':'Configured provider request failed')
    }finally{active.delete(controller);request.off('aborted',abort)}
  })
  server.on('connection',socket=>{sockets.add(socket);socket.once('close',()=>sockets.delete(socket))})
  await new Promise((resolve,reject)=>{server.once('error',reject);server.listen(0,'127.0.0.1',resolve)})
  const address=server.address()
  return{
    baseURL:`http://127.0.0.1:${address.port}${endpoint.pathname.replace(/\/+$/,'')}`,
    nonce,keyForSdk:config.apiKey||placeholder,
    usageFor(requestId, complete) {
      const usage = reportedUsage.get(requestId)
      if (complete) reportedUsage.delete(requestId)
      return usage
    },
    diagnostics:{mode:'private-loopback-compatibility',anonymous:!config.apiKey,bodyExtras:Object.keys(extras).length>0,bind:'127.0.0.1'},
    async close(){if(closed)return;closed=true;for(const controller of active)controller.abort();for(const socket of sockets)socket.destroy();await new Promise(resolve=>server.close(resolve))},
  }
}
export { nonceHeader as PROVIDER_NONCE_HEADER, usageHeader as PROVIDER_USAGE_HEADER }
