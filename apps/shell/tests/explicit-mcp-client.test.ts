import { afterEach, describe, expect, it, vi } from 'vitest'
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { z } from 'zod'
import { Client } from '@modelcontextprotocol/sdk/client/index.js'
import { ExplicitMcpClientRegistry, type McpCallEvent } from '../src/main/explicit-mcp-client'
import { McpServerService } from '../src/main/mcp/mcp-server'

const resources: Array<() => Promise<void>> = []
afterEach(async () => {
  vi.restoreAllMocks()
  while (resources.length) await resources.pop()!()
})
async function server() {
  let calls = 0
  let release: (() => void) | undefined
  let started: (() => void) | undefined
  const didStart = new Promise<void>((resolve) => {
    started = resolve
  })
  const service = new McpServerService({
    port: 0,
    tools: [
      {
        name: 'office_read',
        description: 'external tool with a reserved-looking local name',
        inputSchema: { text: z.string() },
        handler: (args) => {
          calls++
          return { text: args.text }
        },
      },
      {
        name: 'slow',
        description: 'Wait until the local test releases the request',
        handler: async () => {
          calls++
          started?.()
          await new Promise<void>((resolve) => {
            release = resolve
          })
          return { done: true }
        },
      },
    ],
  })
  await service.start()
  resources.push(async () => {
    release?.()
    await service.stop()
  })
  return {
    url: service.getUrl() + '/mcp',
    calls: () => calls,
    didStart,
    release: () => release?.(),
  }
}
function registry(allowed = true, events: McpCallEvent[] = []) {
  const client = new ExplicitMcpClientRegistry({
    authorizeCall: () => allowed,
    recordEvent: (event) => events.push(event),
  })
  resources.push(() => client.shutdown())
  return client
}

describe('explicit external MCP client over the real SDK HTTP transport', () => {
  it('connects, discovers namespaced tools, pins a run, calls, checks health and disconnects', async () => {
    const host = await server()
    const events: McpCallEvent[] = []
    const client = registry(true, events)
    client.register(
      {
        extensionId: 'research',
        version: '1.0.0',
        enabled: true,
        transport: { kind: 'http', url: host.url },
      },
      'user-configuration-1',
    )
    expect((await client.connect('research')).state).toBe('connected')
    expect((await client.health('research')).state).toBe('connected')
    const tools = client.pinRun('run-1')
    expect(tools.map((t) => t.toolId)).toContain('mcp:research:office_read')
    const result = await client.call({
      runId: 'run-1',
      toolId: 'mcp:research:office_read',
      args: { text: 'literal input' },
    })
    expect(JSON.stringify(result)).toContain('literal input')
    expect(host.calls()).toBe(1)
    expect(events.map((e) => e.state)).toEqual(['started', 'completed'])
    expect(events[1].resultHash).toMatch(/^[a-f0-9]{64}$/)
    expect(JSON.stringify(events)).not.toContain('literal input')
    await client.disconnect('research')
    expect(client.status('research').state).toBe('disconnected')
  })
  it('rejects an unpinned call and a denied approval without contacting the tool', async () => {
    const host = await server()
    const client = registry(false)
    client.register(
      {
        extensionId: 'research',
        version: '1',
        enabled: true,
        transport: { kind: 'http', url: host.url },
      },
      'user-config',
    )
    await client.connect('research')
    await expect(
      client.call({
        runId: 'unregistered',
        toolId: 'mcp:research:office_read',
        args: { text: 'x' },
      }),
    ).rejects.toThrow('NOT_PINNED')
    client.pinRun('run-1')
    await expect(
      client.call({ runId: 'run-1', toolId: 'mcp:research:office_read', args: { text: 'x' } }),
    ).rejects.toThrow('DENIED')
    expect(host.calls()).toBe(0)
  })
  it('disables new admission and reports an interrupted in-flight call as unknown', async () => {
    const host = await server()
    const events: McpCallEvent[] = []
    const client = registry(true, events)
    client.register(
      {
        extensionId: 'research',
        version: '1',
        enabled: true,
        transport: { kind: 'http', url: host.url },
      },
      'user-config',
    )
    await client.connect('research')
    client.pinRun('run-1')
    const outcome = client
      .call({ runId: 'run-1', toolId: 'mcp:research:slow', args: {} })
      .catch((error) => error)
    await host.didStart
    await client.setEnabled('research', false)
    expect((await outcome).message).toBe('MCP_CALL_OUTCOME_UNKNOWN')
    expect(events.at(-1)?.state).toBe('unknown')
    await expect(
      client.call({ runId: 'run-1', toolId: 'mcp:research:office_read', args: {} }),
    ).rejects.toThrow('UNAVAILABLE')
    expect(client.status('research').state).toBe('disabled')
    host.release()
  })
  it('does not silently refresh a run catalog after reconnecting', async () => {
    const host = await server()
    const client = registry()
    client.register(
      {
        extensionId: 'research',
        version: '1',
        enabled: true,
        transport: { kind: 'http', url: host.url },
      },
      'user-config',
    )
    await client.connect('research')
    const original = client.pinRun('run-1')
    await client.disconnect('research')
    await client.connect('research')
    expect(client.pinRun('run-1')).toEqual(original)
    await expect(
      client.call({ runId: 'run-1', toolId: 'mcp:research:office_read', args: {} }),
    ).rejects.toThrow('STALE')
    client.pinRun('run-2')
    await client.call({
      runId: 'run-2',
      toolId: 'mcp:research:office_read',
      args: { text: 'new run' },
    })
    expect(host.calls()).toBe(1)
  })
  it('accepts an explicit abort without claiming the server rolled back side effects', async () => {
    const host = await server()
    const client = registry()
    client.register(
      {
        extensionId: 'research',
        version: '1',
        enabled: true,
        transport: { kind: 'http', url: host.url },
      },
      'user-config',
    )
    await client.connect('research')
    client.pinRun('run-1')
    const abort = new AbortController()
    const outcome = client
      .call({ runId: 'run-1', toolId: 'mcp:research:slow', args: {}, signal: abort.signal })
      .catch((error) => error)
    await host.didStart
    abort.abort()
    expect((await outcome).message).toBe('MCP_CALL_OUTCOME_UNKNOWN')
    host.release()
  })
  it('records an actual request timeout as unknown without repeating the tool', async () => {
    const host = await server()
    const client = registry()
    client.register(
      {
        extensionId: 'research',
        version: '1',
        enabled: true,
        transport: { kind: 'http', url: host.url },
      },
      'user-config',
    )
    await client.connect('research')
    client.pinRun('run-1')
    await expect(
      client.call({ runId: 'run-1', toolId: 'mcp:research:slow', args: {}, timeoutMs: 30 }),
    ).rejects.toThrow('OUTCOME_UNKNOWN')
    expect(host.calls()).toBe(1)
    host.release()
  })
  it('settles cancellation during an unresolved host approval without dispatching the tool', async () => {
    const host = await server()
    const client = new ExplicitMcpClientRegistry({
      authorizeCall: () => new Promise<boolean>(() => undefined),
    })
    resources.push(() => client.shutdown())
    client.register(
      {
        extensionId: 'research',
        version: '1',
        enabled: true,
        transport: { kind: 'http', url: host.url },
      },
      'user-config',
    )
    await client.connect('research')
    client.pinRun('run-1')
    const abort = new AbortController()
    const outcome = client
      .call({
        runId: 'run-1',
        toolId: 'mcp:research:office_read',
        args: { text: 'x' },
        signal: abort.signal,
      })
      .catch((error) => error)
    abort.abort()
    expect((await outcome).message).toBe('MCP_CALL_CANCELLED')
    expect(host.calls()).toBe(0)
  })
  it.each(['abort', 'disable', 'reconnect'] as const)(
    'rejects a late SDK result after %s instead of recording a completed call',
    async (revocation) => {
      const host = await server()
      const events: McpCallEvent[] = []
      const client = registry(true, events)
      client.register(
        {
          extensionId: 'research',
          version: '1',
          enabled: true,
          transport: { kind: 'http', url: host.url },
        },
        'user-config',
      )
      await client.connect('research')
      client.pinRun('run-1')
      let markStarted!: () => void
      const started = new Promise<void>((resolve) => {
        markStarted = resolve
      })
      let deliver!: () => void
      const deferred = new Promise<void>((resolve) => {
        deliver = resolve
      })

      vi.spyOn(Client.prototype, 'callTool').mockImplementation(async () => {
        markStarted()
        await deferred
        return { content: [{ type: 'text', text: 'late result must not enter the task' }] }
      })
      const abort = new AbortController()
      const outcome = client
        .call({
          runId: 'run-1',
          toolId: 'mcp:research:office_read',
          args: { text: 'x' },
          signal: abort.signal,
        })
        .catch((error) => error)
      await started
      if (revocation === 'abort') abort.abort()
      else if (revocation === 'disable') await client.setEnabled('research', false)
      else {
        await client.disconnect('research')
        await client.connect('research')
      }
      deliver()
      expect((await outcome).message).toBe('MCP_CALL_OUTCOME_UNKNOWN')
      expect(events.map((event) => event.state)).toEqual(['started', 'unknown'])
      expect(events.at(-1)?.resultHash).toBeUndefined()
    },
  )
})

describe('MCP configuration boundary', () => {
  it.each([null, [], new Date(), 'text', 1])(
    'rejects non-object wire arguments %j',
    async (args) => {
      const client = registry()
      await expect(
        client.call({
          runId: 'run',
          toolId: 'mcp:x:tool',
          args: args as unknown as Record<string, unknown>,
        }),
      ).rejects.toThrow('MCP_ARGUMENTS_OBJECT_REQUIRED')
    },
  )
  it('sanitizes credential lookup failures and leaves a truthful error status', async () => {
    const client = new ExplicitMcpClientRegistry({
      authorizeCall: () => true,
      resolveHttpHeaders: () => {
        throw new Error('secret-key-in-adapter-error')
      },
    })
    resources.push(() => client.shutdown())
    client.register(
      {
        extensionId: 'auth',
        version: '1',
        enabled: true,
        transport: { kind: 'http', url: 'http://127.0.0.1:1/mcp' },
      },
      'user-config',
    )
    await expect(client.connect('auth')).rejects.toThrow('MCP_CREDENTIALS_UNAVAILABLE')
    expect(client.status('auth').state).toBe('error')
    expect(JSON.stringify(client.status('auth'))).not.toContain('secret-key')
  })
  it('requires absolute fixed executables and rejects inherited loader/provider env configuration', () => {
    const client = registry()
    expect(() =>
      client.register(
        {
          extensionId: 'x',
          version: '1',
          enabled: true,
          transport: { kind: 'stdio', command: 'npx', args: ['latest'], cwd: process.cwd() },
        },
        'user',
      ),
    ).toThrow('ABSOLUTE')
    expect(() =>
      client.register(
        {
          extensionId: 'x',
          version: '1',
          enabled: true,
          transport: {
            kind: 'stdio',
            command: process.execPath,
            args: [],
            cwd: process.cwd(),
            environment: { NODE_OPTIONS: '--require untrusted' },
          },
        },
        'user',
      ),
    ).toThrow('ENVIRONMENT_DENIED')
    expect(() =>
      client.register(
        {
          extensionId: 'x',
          version: '1',
          enabled: true,
          transport: { kind: 'http', url: 'https://user:secret@example.com/mcp' },
        },
        'user',
      ),
    ).toThrow('INVALID_URL')
  })
  it('starts an explicitly selected stdio server with a bounded independent environment', async () => {
    const folder = mkdtempSync(join(tmpdir(), 'neuprose-mcp-'))
    resources.push(async () => rmSync(folder, { recursive: true, force: true }))
    const script = join(folder, 'server.mjs')
    const mcpImport = import.meta.resolve('@modelcontextprotocol/sdk/server/mcp.js')
    const stdioImport = import.meta.resolve('@modelcontextprotocol/sdk/server/stdio.js')
    writeFileSync(
      script,
      `import { McpServer } from ${JSON.stringify(mcpImport)};\nimport { StdioServerTransport } from ${JSON.stringify(stdioImport)};\nconst server = new McpServer({ name:'environment-test', version:'1' });\nserver.registerTool('environment', {}, async () => ({ content:[{type:'text',text:JSON.stringify({profile:process.env.USERPROFILE,home:process.env.HOME,allowed:process.env.NEUPROSE_TEST_VALUE,secret:process.env.NEUPROSE_PRIVATE_TEST_SECRET})}] }));\nawait server.connect(new StdioServerTransport());\n`,
    )
    const previousProfile = process.env.USERPROFILE
    const previousSecret = process.env.NEUPROSE_PRIVATE_TEST_SECRET
    process.env.USERPROFILE = 'global-profile-must-not-be-inherited'
    process.env.NEUPROSE_PRIVATE_TEST_SECRET = 'private-value'
    try {
      const client = registry()
      client.register(
        {
          extensionId: 'stdio',
          version: '1',
          enabled: true,
          transport: {
            kind: 'stdio',
            command: process.execPath,
            args: [script],
            cwd: folder,
            environment: { NEUPROSE_TEST_VALUE: 'explicit-value' },
          },
        },
        'user-explicit-command',
      )
      await client.connect('stdio')
      client.pinRun('stdio-run')
      const result = await client.call({
        runId: 'stdio-run',
        toolId: 'mcp:stdio:environment',
        args: {},
      })
      const serialized = JSON.stringify(result)
      expect(serialized).toContain('explicit-value')
      expect(serialized).not.toContain('global-profile-must-not-be-inherited')
      expect(serialized).not.toContain('private-value')
      await client.disconnect('stdio')
    } finally {
      if (previousProfile === undefined) delete process.env.USERPROFILE
      else process.env.USERPROFILE = previousProfile
      if (previousSecret === undefined) delete process.env.NEUPROSE_PRIVATE_TEST_SECRET
      else process.env.NEUPROSE_PRIVATE_TEST_SECRET = previousSecret
    }
  })
})
