export const LEGACY_AGENT_RETIRED = 'LEGACY_AGENT_RETIRED'
const message = '旧文档 Agent 入口已退役。请通过统一 dsh 运行时提交文档任务。'
export function rejectLegacyChatWrite(): never { throw new Error('LEGACY_HISTORY_READ_ONLY: 旧会话仅供查阅，新消息由统一 dsh 会话保存。') }

interface IpcRegistrar {
  handle(channel: string, listener: (event: any, ...args: any[]) => unknown): void
}

export function registerRetiredAgentIpc(ipc: IpcRegistrar): void {
  ipc.handle('ai:stream', (event, request: unknown) => {
    const requestId = request && typeof request === 'object' && 'requestId' in request && typeof request.requestId === 'string' ? request.requestId : ''
    if (!event.sender.isDestroyed()) event.sender.send('ai:stream-chunk', { requestId, type: 'error', error: `${LEGACY_AGENT_RETIRED}: ${message}`, errorCode: LEGACY_AGENT_RETIRED })
    return { accepted: false, code: LEGACY_AGENT_RETIRED }
  })
  ipc.handle('ai:stream-cancel', () => ({ cancelled: false, code: LEGACY_AGENT_RETIRED }))
  ipc.handle('ai:chat', () => ({ ok: false, error: message, code: LEGACY_AGENT_RETIRED }))
}
