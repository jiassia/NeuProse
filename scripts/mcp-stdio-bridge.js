#!/usr/bin/env node

const http = require('node:http')
const readline = require('node:readline')

const DEFAULT_PORT = 3093
const DEFAULT_HOST = '127.0.0.1'

function parseArgs(argv) {
  let port = Number(process.env.NEUPROSE_MCP_PORT) || DEFAULT_PORT
  let host = process.env.NEUPROSE_MCP_HOST || DEFAULT_HOST
  for (let i = 2; i < argv.length; i++) {
    if (argv[i] === '--port' && argv[i + 1]) port = parseInt(argv[++i], 10)
    else if (argv[i] === '--host' && argv[i + 1]) host = argv[++i]
  }
  return { port, host }
}

const config = parseArgs(process.argv)
const baseUrl = `http://${config.host}:${config.port}`

let sessionId = null
let sseConnection = null
let connectingPromise = null
let reconnectTimer = null
let stopping = false

let handshakeMessages = null
let handshakeSession = null
const suppressedResponseIds = new Set()

function log(message) {
  process.stderr.write(`[neuprose-mcp-bridge] ${message}\n`)
}

function sendResponse(response) {
  process.stdout.write(JSON.stringify(response) + '\n')
}

function httpRequest(method, path, body) {
  return new Promise((resolve, reject) => {
    const url = new URL(path, baseUrl)
    const req = http.request(
      {
        hostname: url.hostname,
        port: url.port,
        path: url.pathname + url.search,
        method,
        headers: { 'Content-Type': 'application/json', Accept: 'application/json' },
      },
      (res) => {
        let data = ''
        res.on('data', (chunk) => (data += chunk))
        res.on('end', () => {
          try {
            resolve({ status: res.statusCode, data: data ? JSON.parse(data) : null })
          } catch {
            resolve({ status: res.statusCode, data })
          }
        })
      },
    )
    req.on('error', reject)
    if (body) req.write(JSON.stringify(body))
    req.end()
  })
}

function connectSSE() {
  if (sessionId && sseConnection && !sseConnection.destroyed) return Promise.resolve(sessionId)
  if (connectingPromise) return connectingPromise

  connectingPromise = new Promise((resolve, reject) => {
    const url = new URL('/sse', baseUrl)
    let settled = false
    let sessionTimeout

    log(`connecting to ${url.href}`)
    const req = http.get(url.href, (res) => {
      if (res.statusCode !== 200) {
        res.resume()
        settled = true
        reject(new Error(`SSE connection failed: ${res.statusCode}`))
        return
      }

      sseConnection = res
      let buffer = ''

      sessionTimeout = setTimeout(() => {
        if (!settled) {
          settled = true
          req.destroy()
          reject(new Error('timed out waiting for the SSE session id'))
        }
      }, 5000)

      res.on('data', (chunk) => {
        buffer += chunk.toString()
        const lines = buffer.split('\n')
        buffer = lines.pop() || ''
        for (const line of lines) {
          if (line.startsWith('data: ')) {
            try {
              const parsed = JSON.parse(line.slice(6))

              if (parsed && parsed.id !== undefined && suppressedResponseIds.has(parsed.id)) {
                suppressedResponseIds.delete(parsed.id)
                continue
              }
              sendResponse(parsed)
            } catch {

            }
          }
          if (line.includes('sessionId=')) {
            const match = line.match(/sessionId=([a-zA-Z0-9-]+)/)
            if (match) {
              sessionId = match[1]
              log(`session ${sessionId}`)
              if (!settled) {
                settled = true
                clearTimeout(sessionTimeout)
                resolve(sessionId)
              }
            }
          }
        }
      })

      res.on('error', (err) => log(`SSE error: ${err.message}`))
      res.on('close', () => {
        clearTimeout(sessionTimeout)
        sseConnection = null
        sessionId = null
        if (!settled) {
          settled = true
          reject(new Error('SSE connection closed before the session initialized'))
        }
        if (!stopping) scheduleReconnect()
      })
    })

    req.on('error', (error) => {
      clearTimeout(sessionTimeout)
      if (!settled) {
        settled = true
        reject(error)
      }
    })
  }).finally(() => {
    connectingPromise = null
  })

  return connectingPromise
}

function scheduleReconnect() {
  if (stopping || reconnectTimer) return
  reconnectTimer = setTimeout(() => {
    reconnectTimer = null
    connectSSE().catch((error) => {
      log(`reconnect failed: ${error.message}`)
      scheduleReconnect()
    })
  }, 5000)
}

function cacheHandshake(message) {
  const method = message && typeof message === 'object' ? message.method : undefined
  if (method !== 'initialize' && method !== 'notifications/initialized') return
  const cached = (handshakeMessages ?? []).filter((m) => m.method !== method)
  cached.push(message)
  handshakeMessages = cached

  if (method === 'notifications/initialized') handshakeSession = sessionId
}

async function replayHandshake() {
  const messages = handshakeMessages
  const target = sessionId
  if (!messages || messages.length === 0) {
    handshakeSession = target
    return
  }
  log('replaying session handshake after reconnect')

  for (const message of messages) {
    const hasId = message.id !== undefined && message.id !== null
    if (hasId) suppressedResponseIds.add(message.id)
    try {
      await postMessage(message)
    } catch (error) {

      if (hasId) suppressedResponseIds.delete(message.id)
      log(`handshake replay failed: ${error.message}`)
      throw error
    }
  }
  handshakeSession = target
}

let replayPromise = null

async function sendToServer(message) {
  if (!sessionId) await connectSSE()

  if (!replayPromise && handshakeSession !== null && handshakeSession !== sessionId) {
    replayPromise = replayHandshake().finally(() => {
      replayPromise = null
    })
  }
  if (replayPromise) await replayPromise
  cacheHandshake(message)
  await postMessage(message)
}

async function postMessage(message) {

  const response = await httpRequest('POST', `/messages?sessionId=${sessionId}`, message)
  if (response.status < 200 || response.status >= 300) {
    const detail = typeof response.data === 'string' ? response.data : JSON.stringify(response.data)
    throw new Error(`server returned HTTP ${response.status}${detail ? `: ${detail}` : ''}`)
  }
}

async function handleRequest(request) {
  try {
    await sendToServer(request)
  } catch (error) {

    if (request.id === undefined || request.id === null) {
      log(`notification ${request.method} failed: ${error.message}`)
      return
    }
    sendResponse({
      jsonrpc: '2.0',
      id: request.id,
      error: { code: -32603, message: error.message },
    })
  }
}

async function main() {
  log(`bridging stdio to ${baseUrl}`)
  try {
    const health = await httpRequest('GET', '/health')
    if (health.status === 200) log('Neuprose MCP server is reachable')
    else log('warning: unexpected /health response; is Neuprose running?')
  } catch {
    log('warning: cannot reach Neuprose. Start the app and enable Settings > MCP Settings.')
  }

  try {
    await connectSSE()
  } catch (error) {
    log(`SSE connection error: ${error.message}`)
  }

  const rl = readline.createInterface({ input: process.stdin, terminal: false })
  rl.on('line', (line) => {
    if (!line.trim()) return
    try {
      void handleRequest(JSON.parse(line))
    } catch (error) {
      log(`invalid JSON: ${error.message}`)
    }
  })

  const shutdown = (reason) => {
    if (stopping) return
    stopping = true
    log(`${reason}, exiting`)
    if (reconnectTimer) clearTimeout(reconnectTimer)
    if (sseConnection) sseConnection.destroy()
    process.exit(0)
  }
  rl.on('close', () => shutdown('stdin closed'))
  process.on('SIGINT', () => shutdown('SIGINT'))
  process.on('SIGTERM', () => shutdown('SIGTERM'))
}

main().catch((error) => {
  log(`fatal: ${error.message}`)
  process.exit(1)
})
