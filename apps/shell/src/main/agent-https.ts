import { randomBytes } from 'node:crypto'
import { createServer, validateHeaderValue, type IncomingMessage, type ServerResponse } from 'node:http'
import { Agent, request } from 'node:https'
import { pipeline } from 'node:stream/promises'
import type { DshProviderConfiguration } from '../../../../packages/agent-runtime/src/index'

// Worker fetch pools are process-local. Keep only authenticated transport here,
// never sessions, prompts or responses. A ticket can only reach one fixed POST.
type Route = { key: string; url: URL; pool: Agent; ticket: string; idle: number; active: number; retired: boolean }

export function createAgentHttps() {
  const routes = new Map<string, Route>()
  const tickets = new Map<string, Route>()
  const bindings = new Map<string, Route>()
  const leases = new Map<string, Route>()
  let listening: Promise<string> | undefined
  let closed = false
  const server = createServer((req, res) => {
    const route = tickets.get(req.headers.authorization ?? '')
    if (!route || req.socket.remoteAddress !== '127.0.0.1' || req.method !== 'POST' ||
        req.url !== '/v1/chat/completions' || !req.headers['content-type']?.startsWith('application/json')) {
      res.writeHead(403).end()
      return
    }
    const bytes = Number(req.headers['content-length'])
    if (!Number.isSafeInteger(bytes) || bytes <= 0 || bytes > 72 * 1024 * 1024) {
      res.writeHead(413).end()
      return
    }
    route.active++
    res.once('close', () => {
      if (--route.active === 0 && route.retired) route.pool.destroy()
    })
    try {
      forward(route, req, res, bytes)
    } catch {
      res.writeHead(502).end()
    }
  })
  function bind() {
    return new Promise<string>((resolve, reject) => {
      const failed = (error: Error) => { listening = undefined; reject(error) }
      server.once('error', failed)
      server.listen(0, '127.0.0.1', () => {
        server.off('error', failed)
        const addr = server.address()
        if (closed || !addr || typeof addr === 'string') {
          server.close()
          reject(new Error('Agent transport closed'))
        } else resolve('http://127.0.0.1:' + addr.port + '/v1')
      })
      server.unref()
    })
  }
  function retire(route: Route) {
    tickets.delete('Bearer ' + route.ticket)
    route.retired = true
    if (!route.active || closed) route.pool.destroy()
  }
  function releaseUnused(old?: Route) {
    if (!old || [...bindings.values(), ...leases.values()].includes(old)) return
    for (const [key, value] of routes) if (value === old) routes.delete(key)
    retire(old)
  }
  function bindSlot(slot: string, next?: Route) {
    const old = bindings.get(slot)
    if (next) bindings.set(slot, next)
    else bindings.delete(slot)
    releaseUnused(old)
  }
  return {
    async configure(provider: DshProviderConfiguration, slot = 'default', runId?: string): Promise<DshProviderConfiguration> {
      const direct = () => { bindSlot(slot); return provider }
      if (closed) throw new Error('Agent transport closed')
      if (provider.protocol !== 'openai-completions' || !provider.apiKey ||
          provider.connection === 'codex' || Object.keys(provider.headers ?? {}).length ||
          !provider.baseURL.startsWith('https://') || process.env.NODE_USE_ENV_PROXY === '1') return direct()
      validateHeaderValue('authorization', 'Bearer ' + provider.apiKey)
      const url = new URL(provider.baseURL)
      if (url.username || url.password || url.search || url.hash || /[\r\n]/.test(provider.apiKey)) return direct()
      url.pathname = url.pathname.replace(/\/+$/, '') + '/chat/completions'
      const baseURL = await (listening ??= bind())
      if (closed) throw new Error('Agent transport closed')
      const idle = Math.min(Math.max(provider.idleTimeoutMs || 120000, 50), 900000)
      const id = JSON.stringify([provider.connection, url.href, provider.apiKey, idle])
      let route = routes.get(id)
      if (!route) {
        route = { url, active: 0, retired: false, key: provider.apiKey, ticket: randomBytes(32).toString('hex'), idle,
          pool: new Agent({ keepAlive: true, maxSockets: 12, maxFreeSockets: 3, timeout: 30000 }) }
        routes.set(id, route)
        tickets.set('Bearer ' + route.ticket, route)
      }
      if (runId) {
        const previous = leases.get(runId)
        leases.set(runId, route)
        if (previous !== route) releaseUnused(previous)
      }
      bindSlot(slot, route)
      return { ...provider, baseURL, apiKey: route.ticket }
    },
    release(runId: string) {
      const route = leases.get(runId)
      leases.delete(runId)
      releaseUnused(route)
    },
    close() {
      closed = true
      for (const route of routes.values()) retire(route)
      routes.clear()
      bindings.clear()
      leases.clear()
      server.close()
      server.closeAllConnections()
    },
  }
}

function forward(route: Route, req: IncomingMessage, res: ServerResponse, bytes: number) {
  const started = performance.now()
  const elapsed = () => Math.round(performance.now() - started)
  const metrics: Record<string, string | boolean | number> = { bytes }
  const upstream = request(route.url, {
    agent: route.pool, method: 'POST', headers: {
      authorization: 'Bearer ' + route.key, 'content-type': 'application/json',
      'content-length': bytes, accept: req.headers.accept ?? 'text/event-stream',
    },
  })
  const expire = () => upstream.destroy(new Error('Deadline'))
  // Bound DNS/TCP/TLS independently. Only DSH may decide to retry a POST.
  let deadline = setTimeout(expire, 6500)
  function connected() {
    clearTimeout(deadline)
    deadline = setTimeout(expire, Math.max(30000, route.idle))
  }
  upstream.once('socket', socket => {
    metrics.reused = upstream.reusedSocket
    if (upstream.reusedSocket) return connected()
    socket.once('lookup', () => { metrics.dnsMs = elapsed() })
    socket.once('connect', () => { metrics.tcpMs = elapsed() })
    socket.once('secureConnect', () => { metrics.tlsMs = elapsed(); connected() })
  })
  upstream.once('finish', () => {
    clearTimeout(deadline)
    metrics.sentMs = elapsed()
    deadline = setTimeout(expire, route.idle)
  })
  upstream.once('response', response => {
    clearTimeout(deadline)
    metrics.headersMs = elapsed()
    metrics.status = response.statusCode ?? 502
    response.setTimeout(route.idle, expire)
    response.once('data', () => { metrics.firstByteMs = elapsed() })
    res.statusCode = response.statusCode ?? 502
    for (const name of ['content-type', 'retry-after', 'cache-control', 'content-encoding']) {
      const value = response.headers[name]
      if (value) res.setHeader(name, value)
    }
    void pipeline(response, res).catch(() => res.destroy())
  })
  upstream.once('error', (error: NodeJS.ErrnoException) => {
    metrics.failure = error.code ?? 'deadline'
    metrics.phase = metrics.headersMs !== undefined ? 'stream' : metrics.sentMs !== undefined ? 'headers'
      : metrics.tcpMs !== undefined ? 'tls' : metrics.dnsMs !== undefined ? 'tcp' : 'connect'
    if (!res.headersSent) res.writeHead(502).end()
    else res.destroy()
  })
  req.once('aborted', () => upstream.destroy())
  res.once('close', () => {
    clearTimeout(deadline)
    if (!res.writableFinished) upstream.destroy()
    console.info('[agent-runtime] https', { ...metrics, totalMs: elapsed() })
  })
  req.pipe(upstream)
}
