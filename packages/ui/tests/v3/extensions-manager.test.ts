/** @vitest-environment jsdom */
import { formatToolDisplay } from '../../src/v3/tool-summary'
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import {
  AiV3ExtensionsManager,
  type AgentExtensionsUiBridge,
} from '../../src/v3/AiV3ExtensionsManager'
import type {
  AgentExtensionCommand,
  AgentExtensionReply,
} from '../../../agent-runtime/src/extension-contracts'

let host: HTMLDivElement
let root: ReturnType<typeof createRoot>
beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
})
afterEach(() => {
  act(() => root.unmount())
  host.remove()
  vi.restoreAllMocks()
})

const emptyCatalog = { skills: [], mcp: [], diagnostics: [] }
const button = (text: string): HTMLButtonElement => {
  const found = [...document.body.querySelectorAll('button')].find((item) => item.textContent === text || item.getAttribute('aria-label') === text || (text === '停用' && item.getAttribute('role') === 'switch' && item.title === text))
  if (!found) throw new Error(`Missing button: ${text}`)
  return found
}
async function render(bridge: AgentExtensionsUiBridge, onChanged = vi.fn(), onClose = vi.fn()) {
  await act(async () => {
    root.render(createElement(AiV3ExtensionsManager, { bridge, onChanged, onClose }))
    await Promise.resolve()
  })
}
async function click(text: string) {
  await act(async () => {
    button(text).click()
    await Promise.resolve()
  })
}
function pick(label: string, value: string) {
  const trigger = [...document.body.querySelectorAll('label')]
    .find((item) => item.childNodes[0]?.textContent === label)
    ?.querySelector<HTMLButtonElement>('.gs-dd-btn')
  if (!trigger) throw new Error(`Missing dropdown: ${label}`)
  act(() => trigger.click())
  const option = trigger
    .closest('.gs-dd')
    ?.querySelector<HTMLButtonElement>(`[role="option"][data-value="${value}"]`)
  if (!option) throw new Error(`Missing option: ${label} → ${value}`)
  act(() => option.click())
}
function input(label: string, value: string) {
  const element = [...document.body.querySelectorAll('label')]
    .find((item) => item.childNodes[0]?.textContent === label)
    ?.querySelector('input,textarea')
  if (!element) throw new Error(`Missing input: ${label}`)
  const prototype =
    element instanceof HTMLTextAreaElement ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype
  Object.getOwnPropertyDescriptor(prototype, 'value')!.set!.call(element, value)
  element.dispatchEvent(new Event('input', { bubbles: true }))
}
async function submitConfiguration() {
  await act(async () => {
    document.body
      .querySelector<HTMLFormElement>('form[aria-label="新增 MCP 配置"]')!
      .dispatchEvent(new Event('submit', { bubbles: true, cancelable: true }))
    await Promise.resolve()
  })
}

it('loads the shared host catalog without inventing versions, trust or connection health', async () => {
  const invoke = vi.fn(async (): Promise<AgentExtensionReply> => ({
    ok: true,
    value: {
      skills: [{ skillId: 'imported:any', name: '跨模块 Skill', enabled: true }],
      mcp: [{ extensionId: 'research', enabled: true, state: 'disconnected' }],
      diagnostics: [],
    },
  }))
  await render({ invoke })
  expect(invoke).toHaveBeenCalledWith({ type: 'list', scope: 'skills', offset: 0, limit: 201 })
  expect(document.body.textContent).toContain('跨模块 Skill')
  expect(document.body.textContent).toContain('版本：未提供')
  expect(document.body.textContent).toContain('权限模式：未提供')
  expect(document.body.textContent).not.toContain('沙箱')
  expect(document.body.textContent).not.toContain('1.0.0')
  await click('MCP 连接')
  expect(document.body.textContent).toContain('未连接')
  expect(
    invoke.mock.calls.every(
      ([command]) => (command as AgentExtensionCommand | undefined)?.type === 'list',
    ),
  ).toBe(true)
})

it('imports through the host picker and preserves cancellation without claiming an import', async () => {
  const changed = vi.fn()
  const invoke = vi.fn(async (command: AgentExtensionCommand): Promise<AgentExtensionReply> =>
    command.type === 'skill-import'
      ? { ok: true, value: { cancelled: true } }
      : { ok: true, value: emptyCatalog },
  )
  await render({ invoke }, changed)
  await click('导入 Markdown')
  expect(invoke).toHaveBeenCalledWith({ type: 'skill-import', sourceKind: 'markdown' })
  expect(document.body.textContent).toContain('已取消导入')
  expect(document.body.textContent).not.toContain('Skill 已导入')
  expect(changed).not.toHaveBeenCalled()
})

it('registers an HTTP configuration without connecting it and connects only on explicit click', async () => {
  let registered = false
  const invoke = vi.fn(async (command: AgentExtensionCommand): Promise<AgentExtensionReply> => {
    if (command.type === 'mcp-register') {
      registered = true
      return { ok: true, value: {} }
    }
    if (command.type === 'mcp-connect') return { ok: true, value: { state: 'connected' } }
    return {
      ok: true,
      value: {
        ...emptyCatalog,
        mcp: registered
          ? [
              {
                extensionId: 'paper_tools',
                version: '2026.11',
                enabled: true,
                state: 'disconnected',
                toolCount: 0,
                pendingCalls: 0,
              },
            ]
          : [],
      },
    }
  })
  await render({ invoke })
  await click('MCP 连接')
  await click('新增 MCP 配置')
  act(() => {
    input('连接标识', 'paper_tools')
    input('版本', '2026.11')
    input('服务地址', 'https://example.org/mcp')
  })
  await submitConfiguration()
  expect(invoke).toHaveBeenCalledWith({
    type: 'mcp-register',
    config: {
      extensionId: 'paper_tools',
      version: '2026.11',
      enabled: true,
      transport: { kind: 'http', url: 'https://example.org/mcp' },
    },
  })
  expect(invoke.mock.calls.some(([command]) => command.type === 'mcp-connect')).toBe(false)
  expect(document.body.textContent).toContain('尚未连接')
  await click('连接')
  expect(invoke).toHaveBeenCalledWith({ type: 'mcp-connect', extensionId: 'paper_tools' })
})

it('keeps authoritative enablement after a rejected change and displays the real error code', async () => {
  const invoke = vi.fn(async (command: AgentExtensionCommand): Promise<AgentExtensionReply> =>
    command.type === 'skill-enable'
      ? { ok: false, error: { code: 'SKILL_NOT_FOUND', message: 'SKILL_NOT_FOUND' } }
      : {
          ok: true,
          value: {
            ...emptyCatalog,
            skills: [
              {
                skillId: 'builtin:one',
                name: '文稿',
                enabled: true,
                source: 'builtin',
                trust: 'content-only',
                version: '2.4',
              },
            ],
          },
        },
  )
  await render({ invoke })
  await click('停用')
  expect(invoke).toHaveBeenCalledWith({
    type: 'skill-enable',
    skillId: 'builtin:one',
    enabled: false,
  })
  expect(document.body.querySelector('[role="alert"]')?.textContent).toContain('SKILL_NOT_FOUND')
  expect(document.body.textContent).toContain('已启用')
  expect(button('停用').disabled).toBe(false)
})

it('preserves explicit stdio arguments and environment in the configuration without launching it', async () => {
  const invoke = vi.fn(async (command: AgentExtensionCommand): Promise<AgentExtensionReply> =>
    command.type === 'list' ? { ok: true, value: emptyCatalog } : { ok: true, value: {} },
  )
  await render({ invoke })
  await click('MCP 连接')
  await click('新增 MCP 配置')
  act(() => {
    input('连接标识', 'local_tools')
    input('版本', 'local-build-7')
  })
  pick('连接方式', 'stdio')
  act(() => {
    input('程序路径', 'C:\\Program Files\\Tools\\server.exe')
    input('工作目录', 'C:\\Workspace')
    input('启动参数', '--port\n3000\na value with spaces')
    input('环境变量', '{"MODE":"local"}')
  })
  await submitConfiguration()
  expect(invoke).toHaveBeenCalledWith({
    type: 'mcp-register',
    config: {
      extensionId: 'local_tools',
      version: 'local-build-7',
      enabled: true,
      transport: {
        kind: 'stdio',
        command: 'C:\\Program Files\\Tools\\server.exe',
        cwd: 'C:\\Workspace',
        args: ['--port', '3000', 'a value with spaces'],
        environment: { MODE: 'local' },
      },
    },
  })
  expect(invoke.mock.calls.some(([command]) => command.type === 'mcp-connect')).toBe(false)
})

it('restores focus on close and handles Escape within the dialog', async () => {
  const trigger = document.createElement('button')
  document.body.append(trigger)
  trigger.focus()
  const close = vi.fn()
  await render({ invoke: async () => ({ ok: true, value: emptyCatalog }) }, vi.fn(), close)
  expect(document.activeElement?.getAttribute('aria-label')).toBe('关闭扩展管理')
  act(() =>
    document.body
      .querySelector('[role="dialog"]')!
      .dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true })),
  )
  expect(close).toHaveBeenCalledOnce()
  act(() => root.unmount())
  expect(document.activeElement).toBe(trigger)
  trigger.remove()
  root = createRoot(host)
})

it('submits HTTP authentication once, clears the password input and reports only host configuration state', async () => {
  let configured = false
  const persist = vi.spyOn(Storage.prototype, 'setItem')
  const invoke = vi.fn(async (command: AgentExtensionCommand): Promise<AgentExtensionReply> => {
    if (command.type === 'mcp-credential-set' || command.type === 'mcp-credential-clear') {
      configured = command.type === 'mcp-credential-set'
      return {
        ok: true,
        value: {
          extensionId: 'http-tools',
          httpCredentialConfigured: configured,
          reconnectRequired: true,
        },
      }
    }
    return {
      ok: true,
      value: {
        ...emptyCatalog,
        mcp: [
          {
            extensionId: 'http-tools',
            enabled: true,
            state: 'disconnected',
            httpCredentialConfigured: configured,
            bearerToken: 'host-value-must-never-be-rendered',
          },
          { extensionId: 'stdio-tools', enabled: true, state: 'disconnected' },
        ],
      },
    }
  })
  await render({ invoke })
  await click('MCP 连接')
  expect(document.body.querySelectorAll('input[type="password"]')).toHaveLength(1)
  expect(document.body.querySelector<HTMLInputElement>('input[type="password"]')!.value).toBe('')
  expect(document.body.textContent).toContain('未配置认证')
  expect(document.body.textContent).not.toContain('host-value-must-never-be-rendered')
  act(() => input('认证令牌', '  public-test-token  '))
  await click('保存认证')
  expect(invoke.mock.calls.filter(([command]) => command.type === 'mcp-credential-set')).toEqual([
    [{ type: 'mcp-credential-set', extensionId: 'http-tools', bearerToken: 'public-test-token' }],
  ])
  expect(document.body.querySelector<HTMLInputElement>('input[type="password"]')!.value).toBe('')
  expect(document.body.textContent).toContain('已配置认证')
  expect(document.body.textContent).toContain('请点击“连接”重新连接')
  expect(document.body.innerHTML).not.toContain('public-test-token')
  await click('清除认证')
  expect(invoke).toHaveBeenCalledWith({ type: 'mcp-credential-clear', extensionId: 'http-tools' })
  expect(document.body.textContent).toContain('未配置认证')
  expect(
    invoke.mock.calls.some(
      ([command]) => command.type === 'mcp-connect' || command.type === 'mcp-register',
    ),
  ).toBe(false)
  expect(persist).not.toHaveBeenCalled()
})

it('clears a submitted password even when the host rejects authentication storage', async () => {
  const invoke = vi.fn(async (command: AgentExtensionCommand): Promise<AgentExtensionReply> =>
    command.type === 'mcp-credential-set'
      ? {
          ok: false,
          error: {
            code: 'MCP_CREDENTIAL_STORAGE_UNAVAILABLE',
            message: 'MCP_CREDENTIAL_STORAGE_UNAVAILABLE',
          },
        }
      : {
          ok: true,
          value: {
            ...emptyCatalog,
            mcp: [
              { extensionId: 'http-tools', httpCredentialConfigured: false, state: 'disconnected' },
            ],
          },
        },
  )
  await render({ invoke })
  await click('MCP 连接')
  act(() => input('认证令牌', 'public-rejected-token'))
  await click('保存认证')
  expect(document.body.querySelector<HTMLInputElement>('input[type="password"]')!.value).toBe('')
  expect(document.body.textContent).toContain('未配置认证')
  expect(document.body.querySelector('[role="alert"]')?.textContent).toContain(
    'MCP_CREDENTIAL_STORAGE_UNAVAILABLE',
  )
  expect(document.body.innerHTML).not.toContain('public-rejected-token')
  expect(
    invoke.mock.calls.filter(([command]) => command.type === 'mcp-credential-set'),
  ).toHaveLength(1)
})

it('图片摘要优先使用 Windows SDK 的 file_path，保留旧参数回读',()=>{
  const show=(args:object)=>formatToolDisplay({name:'read_image',arguments:JSON.stringify(args)}).detail
  expect(show({file_path:'C:\\任务\\第一页.png',path:'other.jpg'})).toBe('第一页.png')
  expect(show({path:'old/第二页.png'})).toBe('第二页.png')
})
