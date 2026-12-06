import type { ElectronApplication } from '@playwright/test'

export interface NativeWriteObservation {
  requestId: string
  method: 'read' | 'apply'
  tool: string
  requestSequence: number
  responseSequence?: number
  responseContainsExpectedText?: boolean
  runId?: string
  expectedRevision?: string
  operationId?: string
  ok?: boolean
  revision?: string
  errorCode?: string
  errorMessage?: string
  sideEffect?: string
}
export interface NativeWriteProbe {
  held: number
  released: boolean
  sequence: number
  writes: NativeWriteObservation[]
  reads: NativeWriteObservation[]
}

export async function installNativeWriteProbe(
  app: ElectronApplication,
  tool: 'replace_selection' | 'replace_blocks',
  expectedReadText?: string,
): Promise<void> {
  await app.evaluate(
    ({ webContents, ipcMain }, { heldTool, readText }) => {
      const wc = webContents.getAllWebContents().find((item) => item.getURL().includes('://docs/'))
      if (!wc) throw new Error('No owned Docs WebContents exists')
      const original = wc.send
      const queued: unknown[][] = []
      const state: NativeWriteProbe = {
        held: 0,
        released: false,
        sequence: 0,
        writes: [],
        reads: [],
      }
      const listener = (
        event: { sender: { id: number }; senderFrame: unknown },
        value: unknown,
      ) => {
        if (
          event.sender.id !== wc.id ||
          event.senderFrame !== wc.mainFrame ||
          !value ||
          typeof value !== 'object'
        )
          return
        const reply = value as {
          requestId?: string
          ok?: boolean
          result?: { revision?: string; value?: unknown }
          error?: { code?: string; message?: string; sideEffect?: string }
        }
        const observed = [...state.writes, ...state.reads].find(
          (write) => write.requestId === reply.requestId,
        )
        if (!observed) return
        observed.responseSequence = ++state.sequence
        observed.ok = reply.ok
        observed.revision = reply.result?.revision
        observed.errorCode = reply.error?.code
        observed.errorMessage = reply.error?.message
        observed.sideEffect = reply.error?.sideEffect
        if (observed.method === 'read' && readText)
          observed.responseContainsExpectedText = JSON.stringify(
            reply.result?.value ?? null,
          ).includes(readText)
      }
      ipcMain.on('agent-workspace:response', listener)
      wc.send = ((channel: string, ...args: unknown[]) => {
        const request = args[0] as
          | {
              requestId?: string
              method?: string
              params?: { tool?: string }
              guard?: { runId?: string; expectedRevision?: string; operationId?: string }
            }
          | undefined
        if (
          channel === 'agent-workspace:request' &&
          (request?.method === 'apply' || request?.method === 'read') &&
          request.requestId &&
          request.params?.tool
        ) {
          const records = request.method === 'apply' ? state.writes : state.reads
          records.push({
            requestId: request.requestId,
            method: request.method,
            tool: request.params.tool,
            requestSequence: ++state.sequence,
            runId: request.guard?.runId,
            expectedRevision: request.guard?.expectedRevision,
            operationId: request.guard?.operationId,
          })
          if (request.method === 'apply' && request.params.tool === heldTool && state.held === 0) {
            queued.push([channel, ...args])
            state.held++
            return
          }
        }
        original.call(wc, channel, ...args)
      }) as typeof wc.send
      ;(
        globalThis as unknown as {
          __agentV3NativeProbe?: { state: NativeWriteProbe; release(): void; dispose(): void }
        }
      ).__agentV3NativeProbe = {
        state,
        release() {
          state.released = true
          for (const [channel, ...args] of queued.splice(0))
            original.call(wc, channel as string, ...args)
        },
        dispose() {
          wc.send = original
          ipcMain.removeListener('agent-workspace:response', listener)
        },
      }
    },
    { heldTool: tool, readText: expectedReadText },
  )
}

export async function nativeWriteProbe(app: ElectronApplication): Promise<NativeWriteProbe> {
  return app.evaluate(() => {
    const probe = (
      globalThis as unknown as {
        __agentV3NativeProbe?: { state: NativeWriteProbe }
      }
    ).__agentV3NativeProbe
    if (!probe) throw new Error('Native write probe is not installed')
    return probe.state
  })
}

export async function releaseNativeWriteProbe(app: ElectronApplication): Promise<void> {
  await app.evaluate(() => {
    const probe = (
      globalThis as unknown as {
        __agentV3NativeProbe?: { release(): void }
      }
    ).__agentV3NativeProbe
    if (!probe) throw new Error('Native write probe is not installed')
    probe.release()
  })
}

export async function disposeNativeWriteProbe(app: ElectronApplication): Promise<void> {
  await app.evaluate(() => {
    const probe = (
      globalThis as unknown as {
        __agentV3NativeProbe?: { release(): void; dispose(): void }
      }
    ).__agentV3NativeProbe
    probe?.release()
    probe?.dispose()
  })
}
