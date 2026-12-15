/** @vitest-environment jsdom */
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { useAgentRuntime } from '../../src/v3/useAgentRuntime'
import { AiV3Panel } from '../../src/v3/AiV3Panel'
import { Markdown } from '../../src/Markdown'
import type {
  AgentRuntimeBridge,
  AgentRuntimeSnapshot,
  AgentUiEvent,
  AgentUiReply,
} from '../../../../packages/agent-runtime/src/ui-contracts'

vi.mock('../../src/markdown-diagrams', () => ({
  renderDiagram: async (language: string, source: string) =>
    source.includes('invalid')
      ? { error: 'invalid diagram' }
      : { svg: `<svg xmlns="http://www.w3.org/2000/svg"><text>${language}</text></svg>` },
}))

let host: HTMLDivElement
let root: ReturnType<typeof createRoot>
let mockBridge: AgentRuntimeBridge
let subscribeListener: ((event: AgentUiEvent) => void) | null = null
let invokeLog: unknown[] = []

const mockSnapshot: AgentRuntimeSnapshot = {
  protocolVersion: 2,
  document: {
    documentId: 'doc-real-123',
    workspaceId: 'ws-456',
    kind: 'docs',
    title: '正式论文.docx',
    revision: 'rev-1',
  },
  conversations: [
    {
      conversationId: 'conv-real-1',
      title: '主编辑会话',
      status: 'active',
      createdAt: '2026-11-11T00:00:00Z',
      updatedAt: '2026-11-11T00:00:00Z',
    },
  ],
  selectedConversationId: 'conv-real-1',
  messages: [
    {
      messageId: 'msg-1',
      role: 'user',
      text: '请检查格式',
      completed: true,
    },
    {
      messageId: 'msg-2',
      role: 'assistant',
      text: '正在检查格式',
      completed: false,
      runId: 'run-1',
      streamChunkSeq: 0,
    },
  ],
  tasks: [
    {
      taskId: 'task-1',
      runId: 'run-1',
      title: '排版检查',
      status: 'running',
      detail: '正在核对段落缩进',
      receiptIds: ['rec-1'],
    },
  ],
  skills: [
    {
      skillId: 'docs-format',
      name: 'Word 论文排版',
      description: '统一段落间距与首行缩进',
      enabled: true,
      preflight: 'ready',
    },
    {
      skillId: 'slides-theme',
      name: 'PPT 主题设计',
      description: '统一页面版式',
      enabled: true,
      preflight: 'ready',
    },
  ],
  interactions: [],
  runtime: { state: 'ready' },
}

let latestResult: ReturnType<typeof useAgentRuntime> | null = null

it('renders formulas while preserving code, currency and incomplete streamed text', () => {
  const text = [
    String.raw`公式 \(1+\tan^2 x=\sec^2 x\)，$x^2$，价格 $5 and $10。`,
    '',
    String.raw`\[`,
    String.raw`\frac{a+b}{c}`,
    String.raw`\]`,
    '',
    '`' + String.raw`\(x^2\)` + '`',
  ].join('\n')
  act(() => root.render(createElement(Markdown, { text })))
  expect(host.querySelectorAll('.katex')).toHaveLength(3)
  expect(host.querySelector('.katex-display')).not.toBeNull()
  expect(host.textContent).toContain('$5 and $10')
  expect(host.querySelector('code')?.textContent).toBe(String.raw`\(x^2\)`)
  act(() => root.render(createElement(Markdown, { text: '正在计算：\\(x^2\n\n```mermaid\nflowchart LR\nA-->B' })))
  expect(host.querySelector('.katex')).toBeNull()
  expect(host.querySelector('pre')?.textContent).toContain('flowchart LR')
  expect(host.querySelector('img')).toBeNull()
})

it.each(['mermaid', 'wavedrom'])('renders %s diagrams and retains invalid source', async (language) => {
  await act(async () => {
    root.render(createElement(Markdown, { text: '```' + language + '\nflowchart LR\nA-->B\n```' }))
    await new Promise((resolve) => setTimeout(resolve, 0))
  })
  expect(host.querySelector('img')?.getAttribute('src')).toMatch(/^data:image\/svg\+xml/)
  await act(async () => {
    root.render(createElement(Markdown, { text: '```' + language + '\ninvalid\n```' }))
    await new Promise((resolve) => setTimeout(resolve, 0))
  })
  expect(host.textContent).toContain('invalid')
  expect(host.textContent).toContain('图表暂时无法渲染')
})

function TestHarness() {
  const runtime = useAgentRuntime()
  latestResult = runtime
  return createElement('div', { 'data-testid': 'harness' }, runtime.panelProps.document.title)
}

beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  latestResult = null
  subscribeListener = null
  invokeLog = []

  mockBridge = {
    subscribe: vi.fn((listener) => {
      subscribeListener = listener
      return () => {
        subscribeListener = null
      }
    }),
    invoke: vi.fn(async (cmd) => {
      invokeLog.push(cmd)
      if (cmd.type === 'bootstrap') {
        return { ok: true, snapshot: mockSnapshot } as AgentUiReply
      }
      if (cmd.type === 'conversations.create') {
        return {
          ok: true,
          snapshot: {
            ...mockSnapshot,
            selectedConversationId: 'conv-new-2',
            conversations: [
              ...mockSnapshot.conversations,
              {
                conversationId: 'conv-new-2',
                title: cmd.title,
                status: 'active',
                createdAt: new Date().toISOString(),
                updatedAt: new Date().toISOString(),
              },
            ],
          },
        } as AgentUiReply
      }
      return { ok: true, snapshot: mockSnapshot } as AgentUiReply
    }),
  }

  ;(window as unknown as { agentRuntime: AgentRuntimeBridge }).agentRuntime = mockBridge
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
})

afterEach(() => {
  act(() => root.unmount())
  host.remove()
  delete (window as unknown as { agentRuntime?: AgentRuntimeBridge }).agentRuntime
  vi.restoreAllMocks()
})

it('refreshes configuration without admitting a model request after settings become usable', async () => {
  let changed: (() => void) | undefined
  mockBridge.onConfigurationChanged = (listener) => {
    changed = listener
    return () => {
      changed = undefined
    }
  }
  let usable = false
  mockBridge.invoke = vi.fn(async (command) => {
    invokeLog.push(command)
    return {
      ok: true,
      snapshot: {
        ...mockSnapshot,
        runtime: usable ? { state: 'ready' } : { state: 'unavailable', detail: '缺少模型配置' },
      },
    }
  })
  await act(async () => root.render(createElement(TestHarness)))
  expect(latestResult?.panelProps.canSend).toBe(false)
  expect(latestResult?.panelProps.bridgeNotice).toBe('缺少模型配置')
  usable = true
  await act(async () => {
    changed?.()
    await Promise.resolve()
  })
  expect(latestResult?.panelProps.canSend).toBe(true)
  expect(latestResult?.panelProps.bridgeNotice).toBeUndefined()
  expect(mockBridge.invoke).not.toHaveBeenCalledWith(expect.objectContaining({ type: 'run.start' }))
})

it('retains the current configuration notice after switching conversations', async () => {
  mockBridge.invoke = vi.fn(async (command) => ({
    ok: true as const,
    snapshot: {
      ...mockSnapshot,
      selectedConversationId: command.type === 'conversations.select' ? command.conversationId : 'conv-real-1',
      runtime: { state: 'unavailable' as const, detail: '缺少模型配置' },
    },
  }))
  await act(async () => root.render(createElement(TestHarness)))
  await act(async () => { await latestResult!.panelProps.onSelectConversation('conv-real-2') })
  expect(latestResult?.panelProps.activeConversationId).toBe('conv-real-2')
  expect(latestResult?.panelProps.bridgeNotice).toBe('缺少模型配置')
  expect(latestResult?.panelProps.canSend).toBe(false)
})

it('subscribes before bootstrap and maps snapshot data accurately without guessing metadata', async () => {
  act(() => {
    root.render(createElement(TestHarness))
  })

  expect(mockBridge.subscribe).toHaveBeenCalledTimes(1)
  expect(mockBridge.invoke).toHaveBeenCalledWith({ type: 'bootstrap' })

  await act(async () => {
    await Promise.resolve()
  })

  expect(latestResult?.panelProps.document.documentId).toBe('doc-real-123')
  expect(latestResult?.panelProps.document.title).toBe('正式论文.docx')
  expect(latestResult?.panelProps.document.kind).toBe('docs')
  expect(latestResult?.panelProps.activeConversationId).toBe('conv-real-1')
  expect(latestResult?.panelProps.conversations.length).toBe(1)

  expect(latestResult?.panelProps.task?.status).toBe('running')
  expect(latestResult?.panelProps.task?.goal).toBe('排版检查')

  expect(latestResult?.panelProps.skillsCatalog.length).toBe(2)
  expect(latestResult?.panelProps.skillsCatalog[0].skillId).toBe('docs-format')
})

it('deduplicates message.delta chunks and isolates conversations', async () => {
  act(() => {
    root.render(createElement(TestHarness))
  })
  await act(async () => {
    await Promise.resolve()
  })

  act(() => {
    subscribeListener?.({
      type: 'message.delta',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      runId: 'run-1',
      messageId: 'msg-2',
      chunkSeq: 1,
      text: '，共 3 处需要调整。',
    })
  })

  act(() => {
    subscribeListener?.({
      type: 'message.delta',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      runId: 'run-1',
      messageId: 'msg-2',
      chunkSeq: 1,
      text: '，共 3 处需要调整。',
    })
  })

  const assistantMsg = latestResult?.panelProps.messages.find((m) => m.id === 'msg-2')
  expect(assistantMsg?.text).toBe('正在检查格式，共 3 处需要调整。')

  act(() => {
    subscribeListener?.({
      type: 'message.delta',
      documentId: 'doc-real-123',
      conversationId: 'other-conv',
      runId: 'run-1',
      messageId: 'msg-2',
      chunkSeq: 2,
      text: '来自其他会话',
    })
  })

  expect(assistantMsg?.text).toBe('正在检查格式，共 3 处需要调整。')
})

it('switches conversation and issues actual commands without local authority guessing', async () => {
  act(() => {
    root.render(createElement(TestHarness))
  })
  await act(async () => {
    await Promise.resolve()
  })

  await act(async () => {
    await latestResult?.panelProps.onCreateConversation()
  })

  expect(mockBridge.invoke).toHaveBeenCalledWith(
    expect.objectContaining({
      type: 'conversations.create',
      title: '新会话',
    }),
  )
})

it('completed task without artifactState does not assert ready or fake QA, but reflects real artifactState and quality when provided', async () => {
  act(() => {
    root.render(createElement(TestHarness))
  })
  await act(async () => {
    await Promise.resolve()
  })

  act(() => {
    subscribeListener?.({
      type: 'snapshot',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      snapshot: {
        ...mockSnapshot,
        tasks: [
          {
            taskId: 'task-1',
            runId: 'run-1',
            title: '排版检查',
            status: 'completed',
            receiptIds: ['rec-1'],
          },
        ],
      },
    })
  })

  expect(latestResult?.panelProps.task?.status).toBe('completed')
  expect(latestResult?.panelProps.task?.qaSucceeded).toBeUndefined()
  expect(latestResult?.panelProps.task?.visualReviewed).toBeUndefined()

  act(() => {
    subscribeListener?.({
      type: 'snapshot',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      snapshot: {
        ...mockSnapshot,
        tasks: [
          {
            taskId: 'task-1',
            runId: 'run-1',
            title: '排版检查',
            status: 'completed',
            artifactState: 'ready',
            quality: { checked: ['typo', 'indent'], notRun: ['vision-audit'] },
            receiptIds: ['rec-1'],
          },
        ],
      },
    })
  })

  expect(latestResult?.panelProps.task?.status).toBe('ready')
  expect(latestResult?.panelProps.task?.artifactState).toBe('ready')
  expect(latestResult?.panelProps.task?.quality?.checked).toEqual(['typo', 'indent'])
  expect(latestResult?.panelProps.task?.quality?.notRun).toEqual(['vision-audit'])

  act(() => {
    subscribeListener?.({
      type: 'snapshot',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      snapshot: {
        ...mockSnapshot,
        tasks: [
          {
            taskId: 'task-1',
            runId: 'run-1',
            title: '排版检查',
            status: 'completed',
            artifactState: 'saved',
            savedRevision: 'rev-3',
            stillDirty: true,
            receiptIds: ['rec-1'],
          },
        ],
      },
    })
  })

  expect(latestResult?.panelProps.task?.status).toBe('saved')
  expect(latestResult?.panelProps.task?.savedRevision).toBe('rev-3')
  expect(latestResult?.panelProps.task?.stillDirty).toBe(true)
})

it('projects actual failed-run and unavailable visual-review notices without internal check IDs', async () => {
  await act(async () => root.render(createElement(TestHarness)))
  act(() => subscribeListener?.({
    type: 'snapshot', documentId: 'doc-real-123', conversationId: 'conv-real-1',
    snapshot: {
      ...mockSnapshot,
      document: { ...mockSnapshot.document, kind: 'slides' },
      tasks: [{
        taskId: 'task-1', runId: 'run-1', title: '制作 PPT', status: 'failed',
        detail: '保存失败，请重试。', quality: { checked: [], notRun: ['visual-review'] }, receiptIds: [],
      }],
    },
  }))
  expect(latestResult?.panelProps.task?.missingDataNotice).toBe('保存失败，请重试。')
  expect(latestResult?.panelProps.task?.visualReviewed).toBe(false)
  expect(latestResult?.panelProps.task?.visualReviewNotice).toBe('视觉检查未完成，请核对最终页面。')

  act(() => subscribeListener?.({
    type: 'snapshot', documentId: 'doc-real-123', conversationId: 'conv-real-1',
    snapshot: {
      ...mockSnapshot,
      tasks: [{
        taskId: 'task-1', runId: 'run-1', title: '处理文档', status: 'failed',
        detail: '原有状态说明。', quality: { checked: [], notRun: ['visual-review'] }, receiptIds: [],
      }],
    },
  }))
  expect(latestResult?.panelProps.task?.missingDataNotice).toBeUndefined()
  expect(latestResult?.panelProps.task?.visualReviewed).toBeUndefined()
  expect(latestResult?.panelProps.task?.visualReviewNotice).toBeUndefined()
})

it('distinguishes failed, unavailable and passed visual review for slides', async () => {
  await act(async () => root.render(createElement(TestHarness)))
  const update = (quality: NonNullable<AgentRuntimeSnapshot['tasks'][number]['quality']>, slides = true) => {
    act(() => subscribeListener?.({
      type: 'snapshot', documentId: 'doc-real-123', conversationId: 'conv-real-1',
      snapshot: {
        ...mockSnapshot,
        document: slides ? { ...mockSnapshot.document, kind: 'slides' } : mockSnapshot.document,
        tasks: [{ taskId: 'task-1', runId: 'run-1', title: '制作 PPT', status: 'completed', quality, receiptIds: [] }],
      },
    }))
  }

  update({ checked: ['visual-review'], notRun: ['visual-review'], failed: ['visual-review'] })
  expect(latestResult?.panelProps.task).toMatchObject({
    visualReviewed: true,
    visualReviewFailed: true,
    visualReviewNotice: '部分页面未通过视觉检查，请修复并复核。',
  })

  update({ checked: ['visual-review'], notRun: ['visual-review'] })
  expect(latestResult?.panelProps.task?.visualReviewed).toBe(false)
  expect(latestResult?.panelProps.task?.visualReviewFailed).toBeUndefined()
  expect(latestResult?.panelProps.task?.visualReviewNotice).toBe('视觉检查未完成，请核对最终页面。')

  update({ checked: ['visual-review'], notRun: [], failed: [] })
  expect(latestResult?.panelProps.task?.visualReviewed).toBe(true)
  expect(latestResult?.panelProps.task?.visualReviewFailed).toBeUndefined()
  expect(latestResult?.panelProps.task?.visualReviewNotice).toBeUndefined()

  update({ checked: [], notRun: [], failed: ['visual-review'] }, false)
  expect(latestResult?.panelProps.task?.visualReviewed).toBeUndefined()
  expect(latestResult?.panelProps.task?.visualReviewFailed).toBeUndefined()
  expect(latestResult?.panelProps.task?.visualReviewNotice).toBeUndefined()
})

it('uses the slides snapshot kind for an untitled presentation and its previously selected conversation', async () => {
  const presentation: AgentRuntimeSnapshot = {
    ...mockSnapshot,
    document: { ...mockSnapshot.document, kind: 'slides', title: '未命名演示文稿' },
    selectedConversationId: 'conv-current',
    messages: [{ messageId: 'current-answer', role: 'assistant', text: '当前稿已完成。', completed: true, runId: 'run-1' }],
    tasks: [{
      taskId: 'task-1', runId: 'run-1', title: '制作 PPT', status: 'completed', receiptIds: [],
      quality: { checked: ['native-readback', 'serialized-reopen'], notRun: ['visual-review', 'reference-coverage'] },
    }],
  }
  const historical: AgentRuntimeSnapshot = {
    ...presentation,
    selectedConversationId: 'conv-real-1',
    messages: [{ messageId: 'old-answer', role: 'assistant', text: '历史稿已完成。', completed: true, runId: 'run-1' }],
  }
  mockBridge.invoke = vi.fn(async (command) => ({
    ok: true,
    snapshot: command.type === 'conversations.select' ? historical : presentation,
  }))
  function PanelHarness() {
    const runtime = useAgentRuntime()
    latestResult = runtime
    return createElement(AiV3Panel, runtime.panelProps)
  }
  const expectNoInternalIds = (visibleText: string) => {
    expect(latestResult?.panelProps.document.kind).toBe('slides')
    expect(host.textContent).toContain(visibleText)
    expect(host.textContent).toContain('视觉检查未完成')
    expect(host.textContent).not.toContain('native-readback')
    expect(host.textContent).not.toContain('serialized-reopen')
    expect(host.textContent).not.toContain('visual-review')
    expect(host.textContent).not.toContain('reference-coverage')
    expect(host.querySelector('.ai-turn-impact-box')).toBeNull()
  }
  await act(async () => root.render(createElement(PanelHarness)))
  expectNoInternalIds('当前稿已完成。')
  await act(async () => { await latestResult?.panelProps.onSelectConversation?.('conv-real-1') })
  expect(mockBridge.invoke).toHaveBeenCalledWith({ type: 'conversations.select', conversationId: 'conv-real-1' })
  expectNoInternalIds('历史稿已完成。')
})

it('cross-document isolation: delta from different documentId is dropped even with same conversationId', async () => {
  act(() => {
    root.render(createElement(TestHarness))
  })
  await act(async () => {
    await Promise.resolve()
  })

  act(() => {
    subscribeListener?.({
      type: 'message.delta',
      documentId: 'doc-foreign-999',
      conversationId: 'conv-real-1',
      runId: 'run-1',
      messageId: 'msg-2',
      chunkSeq: 1,
      text: '不应出现的串扰内容',
    })
  })

  const msg = latestResult?.panelProps.messages.find((m) => m.id === 'msg-2')
  expect(msg?.text).toBe('正在检查格式')
})

it('late select reply does not overwrite newly switched conversation', async () => {
  let resolveSlowSelect: ((reply: AgentUiReply) => void) | null = null

  mockBridge.invoke = vi.fn(async (cmd) => {
    invokeLog.push(cmd)
    if (cmd.type === 'bootstrap') {
      return { ok: true, snapshot: mockSnapshot } as AgentUiReply
    }
    if (cmd.type === 'conversations.select' && cmd.conversationId === 'conv-slow') {
      return new Promise<AgentUiReply>((resolve) => {
        resolveSlowSelect = resolve
      })
    }
    if (cmd.type === 'conversations.select' && cmd.conversationId === 'conv-fast') {
      return {
        ok: true,
        snapshot: {
          ...mockSnapshot,
          selectedConversationId: 'conv-fast',
          conversations: [
            ...mockSnapshot.conversations,
            {
              conversationId: 'conv-fast',
              title: '快速切换会话',
              status: 'active',
              createdAt: '2026-11-11T00:00:00Z',
              updatedAt: '2026-11-11T00:00:00Z',
            },
          ],
        },
      } as AgentUiReply
    }
    return { ok: true, snapshot: mockSnapshot } as AgentUiReply
  })

  act(() => {
    root.render(createElement(TestHarness))
  })
  await act(async () => {
    await Promise.resolve()
  })

  let slowPromise: Promise<void> | undefined
  act(() => {
    slowPromise = latestResult?.panelProps.onSelectConversation('conv-slow')
  })

  await act(async () => {
    await latestResult?.panelProps.onSelectConversation('conv-fast')
  })

  expect(latestResult?.panelProps.activeConversationId).toBe('conv-fast')

  await act(async () => {
    resolveSlowSelect?.({
      ok: true,
      snapshot: {
        ...mockSnapshot,
        selectedConversationId: 'conv-slow',
        conversations: [
          ...mockSnapshot.conversations,
          {
            conversationId: 'conv-slow',
            title: '迟到的旧会话',
            status: 'active',
            createdAt: '2026-11-11T00:00:00Z',
            updatedAt: '2026-11-11T00:00:00Z',
          },
        ],
      },
    })
    await slowPromise
  })

  expect(latestResult?.panelProps.activeConversationId).toBe('conv-fast')
})

it('snapshot text covering deltas does not duplicate text', async () => {
  act(() => {
    root.render(createElement(TestHarness))
  })
  await act(async () => {
    await Promise.resolve()
  })

  act(() => {
    subscribeListener?.({
      type: 'message.delta',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      runId: 'run-1',
      messageId: 'msg-2',
      chunkSeq: 1,
      text: '，共 3 处需要调整。',
    })
  })

  let msg = latestResult?.panelProps.messages.find((m) => m.id === 'msg-2')
  expect(msg?.text).toBe('正在检查格式，共 3 处需要调整。')

  act(() => {
    subscribeListener?.({
      type: 'snapshot',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      snapshot: {
        ...mockSnapshot,
        messages: [
          mockSnapshot.messages[0],
          {
            messageId: 'msg-2',
            role: 'assistant',
            text: '正在检查格式，共 3 处需要调整。',
            completed: true,
            runId: 'run-1',
          },
        ],
      },
    })
  })

  msg = latestResult?.panelProps.messages.find((m) => m.id === 'msg-2')
  expect(msg?.text).toBe('正在检查格式，共 3 处需要调整。')
})

it('recovers from out-of-order chunk gap with bounded replay trigger', async () => {
  act(() => {
    root.render(createElement(TestHarness))
  })
  await act(async () => {
    await Promise.resolve()
  })

  act(() => {
    subscribeListener?.({
      type: 'message.delta',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      runId: 'run-1',
      messageId: 'msg-2',
      chunkSeq: 3,
      text: '尾部片段',
    })
  })

  expect(mockBridge.invoke).toHaveBeenCalledWith({
    type: 'events.replay',
    conversationId: 'conv-real-1',
  })
})

it('selects root task and does not disguise other root tasks as subagents', async () => {
  act(() => {
    root.render(createElement(TestHarness))
  })
  await act(async () => {
    await Promise.resolve()
  })

  act(() => {
    subscribeListener?.({
      type: 'snapshot',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      snapshot: {
        ...mockSnapshot,
        tasks: [
          {
            taskId: 'root-1',
            runId: 'run-1',
            title: '主生成任务',
            status: 'running',
            receiptIds: ['rec-1'],
          },
          {
            taskId: 'root-2',
            runId: 'run-2',
            title: '另一个独立根任务',
            status: 'stopped',
            receiptIds: ['rec-2'],
          },
          {
            taskId: 'sub-1',
            runId: 'run-1',
            parentTaskId: 'root-1',
            title: '数据检索子任务',
            status: 'running',
            receiptIds: [],
          },
        ],
      },
    })
  })

  expect(latestResult?.panelProps.task?.goal).toBe('主生成任务')

  expect(latestResult?.panelProps.task?.subagents.length).toBe(1)
  expect(latestResult?.panelProps.task?.subagents[0].id).toBe('sub-1')
  expect(latestResult?.panelProps.task?.subagents[0].name).toBe('数据检索子任务')
})

it('answers interaction with real interaction.runId and does not consume expired interactions', async () => {
  act(() => {
    root.render(createElement(TestHarness))
  })
  await act(async () => {
    await Promise.resolve()
  })

  act(() => {
    subscribeListener?.({
      type: 'snapshot',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      snapshot: {
        ...mockSnapshot,
        interactions: [
          {
            interactionId: 'int-approve-1',
            runId: 'run-specific-88',
            kind: 'approval',
            prompt: '是否允许覆盖第 2 节内容？',
            expiresAt: new Date(Date.now() + 60000).toISOString(),
          },
          {
            interactionId: 'int-expired-1',
            runId: 'run-specific-88',
            kind: 'question',
            prompt: '已过期的提问',
            expiresAt: '2020-01-01T00:00:00Z',
          },
        ],
      },
    })
  })

  await act(async () => {
    await latestResult?.answerInteraction('int-approve-1', 'allow', 'allow')
  })

  expect(mockBridge.invoke).toHaveBeenCalledWith({
    type: 'interaction.answer',
    conversationId: 'conv-real-1',
    runId: 'run-specific-88',
    interactionId: 'int-approve-1',
    answer: 'allow',
    decision: 'allow',
  })

  const invokeCountBefore = (mockBridge.invoke as unknown as { mock: { calls: unknown[] } }).mock
    .calls.length
  await act(async () => {
    await latestResult?.answerInteraction('int-approve-1', 'allow', 'allow')
  })
  expect((mockBridge.invoke as unknown as { mock: { calls: unknown[] } }).mock.calls.length).toBe(
    invokeCountBefore,
  )

  await act(async () => {
    await latestResult?.answerInteraction('int-expired-1', 'test answer')
  })
  expect((mockBridge.invoke as unknown as { mock: { calls: unknown[] } }).mock.calls.length).toBe(
    invokeCountBefore,
  )
})

it('preserves and restores composer prompt draft when command fails', async () => {
  mockBridge.invoke = vi.fn(async (cmd) => {
    invokeLog.push(cmd)
    if (cmd.type === 'bootstrap') {
      return { ok: true, snapshot: mockSnapshot } as AgentUiReply
    }
    if (cmd.type === 'run.start' || cmd.type === 'run.steer') {
      return {
        ok: false,
        error: { code: 'RATE_LIMIT', message: '当前请求频次过高', sideEffect: 'none' },
      } as AgentUiReply
    }
    return { ok: true, snapshot: mockSnapshot } as AgentUiReply
  })

  act(() => {
    root.render(createElement(TestHarness))
  })
  await act(async () => {
    await Promise.resolve()
  })

  act(() => {
    latestResult?.panelProps.onComposerPromptChange('保留的重要草稿指令')
  })
  expect(latestResult?.panelProps.composerPrompt).toBe('保留的重要草稿指令')

  await act(async () => {
    await latestResult?.panelProps.onSend('保留的重要草稿指令')
  })

  expect(latestResult?.panelProps.composerPrompt).toBe('保留的重要草稿指令')
  expect(latestResult?.panelProps.bridgeNotice).toBe('当前请求频次过高')
})

it('changes document only for a scoped host rebind and ignores late events from the old file', async () => {
  await act(async () => root.render(createElement(TestHarness)))
  const snapshot: AgentRuntimeSnapshot = {
    ...mockSnapshot,
    document: {
      ...mockSnapshot.document,
      documentId: 'destination-document',
      workspaceId: 'destination-workspace',
      title: '另存目标.docx',
    },
    selectedConversationId: 'destination-conversation',
    conversations: [{ ...mockSnapshot.conversations[0]!, conversationId: 'destination-conversation' }],
    messages: [],
    tasks: [],
  }
  const event = {
    type: 'snapshot' as const,
    documentId: snapshot.document.documentId,
    conversationId: snapshot.selectedConversationId!,
    snapshot,
  }
  act(() => subscribeListener?.(event))
  expect(latestResult?.panelProps.document.title).toBe(mockSnapshot.document.title)

  act(() => subscribeListener?.({ ...event, replacesDocumentId: mockSnapshot.document.documentId }))
  expect(latestResult?.panelProps.document.title).toBe('另存目标.docx')
  expect(latestResult?.panelProps.messages).toEqual([])
  act(() => subscribeListener?.({
    type: 'snapshot',
    documentId: mockSnapshot.document.documentId,
    conversationId: mockSnapshot.selectedConversationId!,
    snapshot: mockSnapshot,
  }))
  expect(latestResult?.panelProps.document.title).toBe('另存目标.docx')
})

it('keeps the same workspace conversation draft and loaded history when the editor rebinds', async () => {
  const source: AgentRuntimeSnapshot = {
    ...mockSnapshot,
    workspaces: [{ projectWorkspaceId: 'project-a', title: '论文', directory: 'C:/论文' }],
    projectWorkspaceId: 'project-a',
    conversationView: 'workspace',
    editTarget: { documentId: mockSnapshot.document.documentId, title: mockSnapshot.document.title },
    nextHistoryCursor: 'previous-page',
    tasks: [],
  }
  let current = source
  mockBridge.invoke = vi.fn(async (command) => ({
    ok: true,
    snapshot: command.type === 'history' ? {
      ...source,
      messages: [{ messageId: 'older-message', role: 'user', text: '更早的消息', completed: true }],
      nextHistoryCursor: 'another-page',
    } : current,
  }))
  await act(async () => root.render(createElement(TestHarness)))
  await act(async () => latestResult?.loadMoreHistory())
  act(() => latestResult?.panelProps.onComposerPromptChange('下一轮的草稿'))
  current = {
    ...source,
    document: { ...source.document, documentId: 'document-b', title: '正文.docx' },
    editTarget: { documentId: 'document-b', title: '正文.docx' },
  }
  act(() => subscribeListener?.({
    type: 'snapshot',
    documentId: current.document.documentId,
    replacesDocumentId: source.document.documentId,
    conversationId: current.selectedConversationId!,
    snapshot: current,
  }))
  expect(latestResult?.panelProps.composerPrompt).toBe('下一轮的草稿')
  expect(latestResult?.panelProps.messages.map((message) => message.text)).toContain('更早的消息')
  expect(latestResult?.nextHistoryCursor).toBe('another-page')
  expect(latestResult?.panelProps.editTarget).toEqual(current.editTarget)

  await act(async () => latestResult?.panelProps.onSend('下一轮的草稿'))
  expect(mockBridge.invoke).toHaveBeenCalledWith(expect.objectContaining({
    type: 'run.start',
    conversationId: source.selectedConversationId,
    editTargetDocumentId: 'document-b',
  }))
})

it('browses workspace conversations and associates a standalone conversation only on explicit action', async () => {
  const projectWorkspaceId = 'project-a'
  const standalone = mockSnapshot.conversations[0]!
  const shared = { ...standalone, projectWorkspaceId, conversationId: 'shared', title: '另一文档的会话' }
  const workspaces = [
    { projectWorkspaceId, title: '论文甲', directory: 'C:/论文甲' },
    { projectWorkspaceId: 'project-b', title: '论文乙', directory: 'C:/论文乙' },
  ]
  let current: AgentRuntimeSnapshot = {
    ...mockSnapshot,
    workspaces,
    conversationView: 'document',
    tasks: [],
    messages: [],
  }
  mockBridge.invoke = vi.fn(async (command) => {
    if (command.type === 'workspace.select') {
      current = {
        ...current,
        ...(command.projectWorkspaceId ? { projectWorkspaceId: command.projectWorkspaceId } : {}),
        conversationView: command.view,
        conversations: command.view === 'workspace' ? [...current.conversations, shared] : [standalone],
      }
    }
    if (command.type === 'workspace.attachConversation') {
      current = {
        ...current,
        conversations: [{ ...standalone, projectWorkspaceId: command.projectWorkspaceId }],
      }
    }
    if (command.type === 'conversations.select') {
      current = {
        ...current,
        selectedConversationId: command.conversationId,
        editTarget: { documentId: current.document.documentId, title: current.document.title },
      }
    }
    return { ok: true, snapshot: current }
  })
  function PanelHarness() {
    return createElement(AiV3Panel, useAgentRuntime().panelProps)
  }
  const button = (label: string) => Array.from(host.querySelectorAll('button')).find(
    (item) => item.getAttribute('aria-label') === label || item.textContent?.trim() === label,
  )
  await act(async () => root.render(createElement(PanelHarness)))
  expect(host.textContent).toContain('未选定编辑目标')
  act(() => host.querySelector<HTMLButtonElement>('.ai-v3-conversation-trigger')!.click())
  await act(async () => button('打开文件夹')!.click())
  expect(mockBridge.invoke).toHaveBeenCalledWith({ type: 'workspace.create' })
  const selector = host.querySelector<HTMLButtonElement>('.gs-dd-btn[aria-label="选择工作区"]')!
  act(() => selector.click())
  const workspaceOptions = Array.from(
    selector.closest('.gs-dd')!.querySelectorAll<HTMLButtonElement>('[role="option"]'),
  )
  expect(workspaceOptions.map((option) => option.textContent)).toEqual(['选择工作区', '论文甲', '论文乙'])
  expect(workspaceOptions[0]!.disabled).toBe(true)
  await act(async () => {
    workspaceOptions.find((option) => option.dataset.value === projectWorkspaceId)!.click()
  })
  expect(mockBridge.invoke).toHaveBeenCalledWith({ type: 'workspace.select', view: 'workspace', projectWorkspaceId })
  expect(mockBridge.invoke).not.toHaveBeenCalledWith(expect.objectContaining({ type: 'workspace.attachConversation' }))
  await act(async () => button('重新关联目录')!.click())
  expect(mockBridge.invoke).toHaveBeenCalledWith({ type: 'workspace.relink', projectWorkspaceId })
  await act(async () => button('当前文档')!.click())
  await act(async () => button('关联当前会话')!.click())
  expect(mockBridge.invoke).toHaveBeenCalledWith({
    type: 'workspace.attachConversation', conversationId: standalone.conversationId, projectWorkspaceId,
  })
  expect(button('关联当前会话')).toBeUndefined()
  await act(async () => button('整个工作区')!.click())
  expect(button('整个工作区')?.getAttribute('aria-pressed')).toBe('true')
  await act(async () => {
    Array.from(host.querySelectorAll<HTMLButtonElement>('.ai-v3-conv-item'))
      .find((item) => item.textContent?.includes(shared.title))!.click()
  })
  expect(mockBridge.invoke).toHaveBeenCalledWith({ type: 'conversations.select', conversationId: 'shared' })
  expect(host.querySelector('.ai-v3-conversation-trigger')?.textContent).toContain(shared.title)
  expect(host.querySelector('.ai-v3-composer-target')?.textContent).toBe(`本轮编辑：${current.document.title}`)
})

it('branches through a saved message using the separate new conversation command', async () => {
  await act(async () => root.render(createElement(TestHarness)))
  await act(async () => latestResult?.panelProps.onBranchFromMessage?.('msg-1', '请检查格式'))
  expect(mockBridge.invoke).toHaveBeenCalledWith(expect.objectContaining({
    type: 'conversations.branch',
    throughMessageId: 'msg-1',
    conversationId: mockSnapshot.selectedConversationId,
    creationKey: expect.any(String),
  }))
})

it('ignores an old conversation subscription snapshot after switching', async () => {
  mockBridge.invoke = vi.fn(async (command) => ({
    ok: true,
    snapshot:
      command.type === 'conversations.select'
        ? { ...mockSnapshot, selectedConversationId: command.conversationId }
        : mockSnapshot,
  }))
  await act(async () => {
    root.render(createElement(TestHarness))
  })
  await act(async () => {
    await latestResult?.panelProps.onSelectConversation('conv-new')
  })
  act(() =>
    subscribeListener?.({
      type: 'snapshot',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      snapshot: mockSnapshot,
    }),
  )
  expect(latestResult?.panelProps.activeConversationId).toBe('conv-new')
  act(() =>
    subscribeListener?.({
      type: 'snapshot',
      documentId: 'doc-real-123',
      conversationId: 'conv-new',
      snapshot: mockSnapshot,
    }),
  )
  expect(latestResult?.panelProps.activeConversationId).toBe('conv-new')
})

it('rejects older projection revisions for the same conversation', async () => {
  await act(async () => {
    root.render(createElement(TestHarness))
  })
  const event = (projectionRevision: number, text: string): AgentUiEvent => ({
    type: 'snapshot',
    documentId: 'doc-real-123',
    conversationId: 'conv-real-1',
    snapshot: {
      ...mockSnapshot,
      projectionRevision,
      messages: [{ messageId: 'latest', role: 'assistant', text, completed: true }],
    },
  })
  act(() => subscribeListener?.(event(10, 'new snapshot')))
  act(() => subscribeListener?.(event(9, 'stale snapshot')))
  expect(latestResult?.panelProps.messages[0]?.text).toBe('new snapshot')
})

it('displays received stream text before final history and reconciles a different final ID', async () => {
  await act(async () => {
    root.render(createElement(TestHarness))
  })
  act(() =>
    subscribeListener?.({
      type: 'message.delta',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      runId: 'run-1',
      messageId: 'actual-attempt',
      chunkSeq: 1,
      text: 'received token',
    }),
  )
  expect(
    latestResult?.panelProps.messages.find((message) => message.id === 'actual-attempt')?.text,
  ).toBe('received token')
  act(() =>
    subscribeListener?.({
      type: 'snapshot',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      snapshot: {
        ...mockSnapshot,
        messages: [
          {
            messageId: 'sdk-final',
            streamingMessageId: 'actual-attempt',
            role: 'assistant',
            text: 'received token',
            completed: true,
          },
        ],
        settledStreams: [
          {
            streamMessageId: 'actual-attempt',
            committedMessageId: 'sdk-final',
            outcome: 'committed',
          },
        ],
      },
    }),
  )
  expect(latestResult?.panelProps.messages.map((message) => message.id)).toEqual(['sdk-final'])
})

it('never captures a native selection during ordinary sends or retries', async () => {
  const captureFocus = vi.fn(() => 'opaque-focus')
  const commands: unknown[] = []
  mockBridge.invoke = vi.fn(async (command) => {
    commands.push(command)
    return command.type === 'bootstrap'
      ? { ok: true, snapshot: { ...mockSnapshot, tasks: [] } }
      : {
          ok: false,
          error: {
            code: 'TRANSPORT_UNKNOWN',
            message: 'acknowledgment lost',
            sideEffect: 'may-have-occurred',
          },
        }
  })
  function FocusHarness() {
    latestResult = useAgentRuntime({ captureFocus })
    return null
  }
  await act(async () => {
    root.render(createElement(FocusHarness))
  })
  await act(async () => {
    await latestResult?.panelProps.onSend('same request')
  })
  await act(async () => {
    await latestResult?.panelProps.onSend('same request')
  })
  const starts = commands.filter((command: any) => command.type === 'run.start') as any[]
  expect(captureFocus).not.toHaveBeenCalled()
  expect(starts).toHaveLength(2)
  expect(starts[0].focusToken).toBeUndefined()
  expect(starts[0].scopeQuote).toBeUndefined()
  expect(starts[1].requestId).toBe(starts[0].requestId)
  expect(starts[1].focusToken).toBe(starts[0].focusToken)
})

it('matches the task model from the prompt and only sends planning for long-form planning work', async () => {
  const commands: any[] = []
  mockBridge.invoke = vi.fn(async (command) => {
    commands.push(command)
    return command.type === 'bootstrap'
      ? { ok: true, snapshot: { ...mockSnapshot, tasks: [] } }
      : { ok: true, runId: `run-${commands.length}` }
  })
  function TaskModelHarness() {
    latestResult = useAgentRuntime({})
    return null
  }
  await act(async () => {
    root.render(createElement(TaskModelHarness))
  })
  await act(async () => {
    await latestResult?.panelProps.onSend('把第二段改得更正式')
  })
  await act(async () => {
    await latestResult?.panelProps.onSend('帮我写一份毕业论文的提纲')
  })
  const starts = commands.filter((command) => command.type === 'run.start')
  expect(starts).toHaveLength(2)
  expect(starts[0]).not.toHaveProperty('taskModel')
  expect(starts[1].taskModel).toBe('planning')
})

it('captures an opted-in document version before asynchronous submission and preserves it for retry', async () => {
  let currentFocus = 'document-version-1'
  const captureFocus = vi.fn(() => currentFocus)
  const commands: any[] = []
  let release!: () => void
  const gate = new Promise<void>(resolve => { release = resolve })
  let first = true
  mockBridge.invoke = vi.fn(async command => {
    commands.push(command)
    return command.type === 'bootstrap' ? { ok: true, snapshot: { ...mockSnapshot, tasks: [] } } :
      { ok: false, error: { code: 'TRANSPORT_UNKNOWN', message: 'retry', sideEffect: 'may-have-occurred' } }
  })
  function FocusHarness() {
    latestResult = useAgentRuntime({ captureFocus, captureUnquotedFocus: true, beforeRun: async () => { if (first) { first = false; await gate } } })
    return null
  }
  await act(async () => root.render(createElement(FocusHarness)))
  let pending: Promise<unknown> | undefined
  act(() => { pending = latestResult!.panelProps.onSend('edit the document') })
  expect(captureFocus).toHaveBeenCalledOnce()
  currentFocus = 'document-version-2'
  await act(async () => { release(); await pending })
  await act(async () => { await latestResult!.panelProps.onSend('edit the document') })
  const starts = commands.filter(command => command.type === 'run.start')
  expect(starts).toHaveLength(2)
  expect(starts[0].focusToken).toBe('document-version-1')
  expect(starts[0].scopeQuote).toBeUndefined()
  expect(starts[1].requestId).toBe(starts[0].requestId)
  expect(starts[1].focusToken).toBe('document-version-1')
  expect(captureFocus).toHaveBeenCalledOnce()
})

it('does not submit an opted-in document edit without a version token', async () => {
  mockBridge.invoke = vi.fn(async command => command.type === 'bootstrap'
    ? { ok: true, snapshot: { ...mockSnapshot, tasks: [] } }
    : { ok: true })
  function FocusHarness() {
    latestResult = useAgentRuntime({ captureFocus: () => undefined, captureUnquotedFocus: true })
    return null
  }
  await act(async () => root.render(createElement(FocusHarness)))
  await act(async () => { await latestResult!.panelProps.onSend('edit the document') })
  expect(mockBridge.invoke).not.toHaveBeenCalledWith(expect.objectContaining({ type: 'run.start' }))
  expect(latestResult!.panelProps.bridgeNotice).toBeDefined()
})

it('recaptures an opted-in document after a confirmed stale-token rejection', async () => {
  let currentFocus = 'version-before-edit'
  const starts: any[] = []
  mockBridge.invoke = vi.fn(async command => {
    if (command.type === 'bootstrap') return { ok: true, snapshot: { ...mockSnapshot, tasks: [] } }
    if (command.type === 'run.start') starts.push(command)
    return { ok: false, error: { code: 'REVISION_CONFLICT', message: 'Source changed', sideEffect: 'none' } }
  })
  function FocusHarness() {
    latestResult = useAgentRuntime({ captureFocus: () => currentFocus, captureUnquotedFocus: true })
    return null
  }
  await act(async () => root.render(createElement(FocusHarness)))
  await act(async () => { await latestResult!.panelProps.onSend('edit the document') })
  currentFocus = 'version-after-edit'
  await act(async () => { await latestResult!.panelProps.onSend('edit the document') })
  expect(starts).toHaveLength(2)
  expect(starts[0].focusToken).toBe('version-before-edit')
  expect(starts[1].focusToken).toBe('version-after-edit')
  expect(starts[1].requestId).not.toBe(starts[0].requestId)
})

it('uses the explicitly attached snapshot after editor focus changes, including retries', async () => {
  const captureFocus = vi.fn(() => 'opaque-focus')
  const commands: unknown[] = []
  mockBridge.invoke = vi.fn(async (command) => {
    commands.push(command)
    return command.type === 'bootstrap'
      ? { ok: true, snapshot: { ...mockSnapshot, tasks: [] } }
      : {
          ok: false,
          error: {
            code: 'TRANSPORT_UNKNOWN',
            message: 'acknowledgment lost',
            sideEffect: 'may-have-occurred',
          },
        }
  })
  function FocusHarness() {
    latestResult = useAgentRuntime({ captureFocus, scopeQuote: { label: 'Selection', excerpt: 'Selected', focusToken: 'inserted-focus' } })
    return null
  }
  await act(async () => {
    root.render(createElement(FocusHarness))
  })
  await act(async () => {
    await latestResult?.panelProps.onSend('same request')
  })
  await act(async () => {
    await latestResult?.panelProps.onSend('same request')
  })
  const starts = commands.filter((command: any) => command.type === 'run.start') as any[]
  expect(captureFocus).not.toHaveBeenCalled()
  expect(starts).toHaveLength(2)
  expect(starts[0].focusToken).toBe('inserted-focus')
  expect(starts[1].requestId).toBe(starts[0].requestId)
  expect(starts[1].focusToken).toBe(starts[0].focusToken)
})

it('freezes a visible quote at send, reuses retries, and isolates changes and conversations', async () => {
  let quote: { label:string; excerpt:string } | undefined = {label:'选区 A',excerpt:'选中文本 A'}
  let release!: () => void
  let first = true
  const gate = new Promise<void>(resolve => { release = resolve })
  const captureFocus = vi.fn(() => quote ? `focus-${quote.label}` : undefined)
  const commands: any[] = []
  mockBridge.invoke = vi.fn(async (command) => {
    commands.push(command)
    if (command.type === 'bootstrap') return {ok:true,snapshot:{...mockSnapshot,tasks:[]}}
    if (command.type === 'conversations.select') return {ok:true,snapshot:{...mockSnapshot,tasks:[],selectedConversationId:command.conversationId}}
    return {ok:false,error:{code:'TRANSPORT_UNKNOWN',message:'retry',sideEffect:'may-have-occurred'}}
  })
  function QuoteHarness() {
    latestResult = useAgentRuntime({scopeQuote:quote,captureFocus,beforeRun:async()=>{if(first){first=false;await gate}}})
    return null
  }
  await act(async()=>root.render(createElement(QuoteHarness)))
  let pending: Promise<unknown> | undefined
  await act(async()=>{pending = latestResult!.panelProps.onSend('同一指令') as unknown as Promise<unknown>;await Promise.resolve()})
  quote={label:'选区 B',excerpt:'选中文本 B'}
  await act(async()=>root.render(createElement(QuoteHarness)))
  await act(async()=>{release();await pending})
  await act(async()=>{await latestResult!.panelProps.onSend('同一指令')})
  await act(async()=>{await latestResult!.panelProps.onSend('同一指令')})
  let starts=commands.filter(command=>command.type==='run.start')
  expect(starts.map(command=>command.scopeQuote?.excerpt)).toEqual(['选中文本 A','选中文本 B','选中文本 B'])
  expect(starts[0].requestId).not.toBe(starts[1].requestId)
  expect(starts[1].requestId).toBe(starts[2].requestId)
  expect(starts[1].focusToken).toBe(starts[2].focusToken)
  quote=undefined
  await act(async()=>root.render(createElement(QuoteHarness)))
  await act(async()=>{await latestResult!.panelProps.onSend('同一指令')})
  starts=commands.filter(command=>command.type==='run.start')
  expect(starts[3].scopeQuote).toBeUndefined()
  expect(starts[3].focusToken).toBeUndefined()
  expect(starts[3].requestId).not.toBe(starts[2].requestId)
  await act(async()=>{await latestResult!.panelProps.onSelectConversation('conv-new')})
  await act(async()=>{await latestResult!.panelProps.onSend('同一指令')})
  starts=commands.filter(command=>command.type==='run.start')
  expect(starts[4].conversationId).toBe('conv-new')
  expect(starts[4].requestId).not.toBe(starts[3].requestId)
})

it('sends the same bounded visible reference during steering and clears it on dismissal', async () => {
  let quote: {label:string;excerpt:string;focusToken:string;preview:ReturnType<typeof createElement>}|undefined={label:'选区',excerpt:'字'.repeat(15_999)+'🧭'+'尾',focusToken:'inserted-steer',preview:createElement('span',null,'仅预览')}
  const captureFocus=vi.fn(()=>'steering-token')
  const commands:any[]=[]
  mockBridge.invoke=vi.fn(async command=>{
    commands.push(command)
    return command.type==='bootstrap'?{ok:true,snapshot:mockSnapshot}:{ok:true}
  })
  function QuoteHarness(){latestResult=useAgentRuntime({scopeQuote:quote,captureFocus});return null}
  await act(async()=>root.render(createElement(QuoteHarness)))
  const displayed=latestResult!.panelProps.scopeQuote!.excerpt!
  expect(latestResult!.panelProps.scopeQuote!.preview).toBe(quote.preview)
  expect(displayed).toContain('仅包含前 16,000 个字符')
  expect(displayed).toContain('🧭')
  expect(displayed).not.toContain('尾')
  await act(async()=>{await latestResult!.panelProps.onSend('继续分析')})
  const steer=commands.find(command=>command.type==='run.steer')
  expect(steer.scopeQuote).toEqual({label:'选区',excerpt:displayed})
  expect(steer.focusToken).toBe('inserted-steer')
  quote=undefined
  await act(async()=>root.render(createElement(QuoteHarness)))
  await act(async()=>{await latestResult!.panelProps.onSend('继续')})
  const last=commands.filter(command=>command.type==='run.steer').at(-1)
  expect(last.scopeQuote).toBeUndefined()
  expect(last.focusToken).toBeUndefined()
  expect(captureFocus).not.toHaveBeenCalled()
})

it('does not reuse a retry when the same text comes from a different native range', async () => {
  let quote={label:'选区',excerpt:'相同文字',selectionKey:'document:range-1',preview:createElement('span',null,'仅预览')}
  let captures=0
  const starts:any[]=[]
  mockBridge.invoke=vi.fn(async command=>{
    if(command.type==='bootstrap')return {ok:true,snapshot:{...mockSnapshot,tasks:[]}}
    if(command.type==='run.start')starts.push(command)
    return {ok:false,error:{code:'TRANSPORT_UNKNOWN',message:'retry',sideEffect:'may-have-occurred'}}
  })
  function Harness(){latestResult=useAgentRuntime({scopeQuote:quote,captureFocus:()=>`focus-${++captures}`});return null}
  await act(async()=>root.render(createElement(Harness)))
  expect(latestResult!.panelProps.scopeQuote!.preview).toBe(quote.preview)
  await act(async()=>{await latestResult!.panelProps.onSend('分析')})
  quote={...quote,selectionKey:'document:range-2'}
  await act(async()=>root.render(createElement(Harness)))
  await act(async()=>{await latestResult!.panelProps.onSend('分析')})
  expect(starts).toHaveLength(2)
  expect(starts[0].requestId).not.toBe(starts[1].requestId)
  expect(starts[0].focusToken).toBe('focus-1')
  expect(starts[1].focusToken).toBe('focus-2')
  expect(starts[0].scopeQuote).toEqual({label:'选区',excerpt:'相同文字'})
})

it('recaptures a quote after the native focus becomes available', async () => {
  let available=false
  const starts:any[]=[]
  mockBridge.invoke=vi.fn(async command=>{
    if(command.type==='bootstrap')return {ok:true,snapshot:{...mockSnapshot,tasks:[]}}
    if(command.type==='run.start')starts.push(command)
    return {ok:true}
  })
  function Harness(){latestResult=useAgentRuntime({scopeQuote:{label:'选区',excerpt:'内容'},captureFocus:()=>available?'recovered-focus':undefined});return null}
  await act(async()=>root.render(createElement(Harness)))
  await act(async()=>{await latestResult!.panelProps.onSend('分析')})
  expect(starts).toHaveLength(0)
  available=true
  await act(async()=>{await latestResult!.panelProps.onSend('分析')})
  expect(starts[0].focusToken).toBe('recovered-focus')
})

it('clears the composer scopeQuote immediately after sending and restores visibility when a new selection arrives', async () => {
  const onDismiss = vi.fn()
  let quote: { label: string; excerpt: string; selectionKey: string; onDismiss?: () => void } | undefined = {
    label: '已选文本',
    excerpt: '豫章故郡，洪都新府',
    selectionKey: 'range:v1:0:9',
    onDismiss,
  }
  const commands: any[] = []
  mockBridge.invoke = vi.fn(async (command) => {
    commands.push(command)
    return command.type === 'bootstrap'
      ? { ok: true, snapshot: { ...mockSnapshot, tasks: [] } }
      : { ok: true }
  })
  function QuoteConsumeHarness() {
    latestResult = useAgentRuntime({ scopeQuote: quote, captureFocus: () => 'focus-1' })
    return null
  }
  await act(async () => root.render(createElement(QuoteConsumeHarness)))
  expect(latestResult!.panelProps.scopeQuote?.excerpt).toBe('豫章故郡，洪都新府')

  await act(async () => {
    await latestResult!.panelProps.onSend('优化选中段落格式')
  })
  expect(latestResult!.panelProps.scopeQuote).toBeUndefined()
  expect(onDismiss).toHaveBeenCalledTimes(1)

  quote = {
    label: '已选文本',
    excerpt: '豫章故郡，洪都新府',
    selectionKey: 'range:v2:0:9',
    onDismiss,
  }
  await act(async () => root.render(createElement(QuoteConsumeHarness)))
  expect(latestResult!.panelProps.scopeQuote).toBeUndefined()

  await act(async () => {
    await latestResult!.panelProps.onSend('再检查错别字')
  })
  const starts = commands.filter((c) => c.type === 'run.start')
  expect(starts[0].scopeQuote).toEqual({ label: '已选文本', excerpt: '豫章故郡，洪都新府' })
  expect(starts[1].scopeQuote).toBeUndefined()

  quote = { label: '已选文本', excerpt: '落霞与孤鹜齐飞', selectionKey: 'range:v2:10:17', onDismiss }
  await act(async () => root.render(createElement(QuoteConsumeHarness)))
  expect(latestResult!.panelProps.scopeQuote?.excerpt).toBe('落霞与孤鹜齐飞')
})

it('routes file picking and reference revocation through the host conversation', async () => {
  await act(async () => {
    root.render(createElement(TestHarness))
  })
  await act(async () => {
    latestResult?.panelProps.onPickAttachments?.()
    await Promise.resolve()
  })
  expect(mockBridge.invoke).toHaveBeenCalledWith({
    type: 'resources.pick',
    conversationId: 'conv-real-1',
  })
  await act(async () => {
    latestResult?.panelProps.onRemoveReference?.('authorized-reference')
    await Promise.resolve()
  })
  expect(mockBridge.invoke).toHaveBeenCalledWith({
    type: 'references.revoke',
    conversationId: 'conv-real-1',
    referenceId: 'authorized-reference',
  })
})

it('picks a directory through the typed host selector and displays only the returned import scope', async () => {
  const notice = '已附加所选目录中的 2 个支持文件，未监视后续新增文件。'
  const originalInvoke = mockBridge.invoke
  mockBridge.invoke = vi.fn(async (command) =>
    command.type === 'resources.pick' && command.selection === 'directory'
      ? {
          ok: true,
          notice,
          snapshot: {
            ...mockSnapshot,
            references: [
              {
                referenceId: 'directory-import-file',
                title: '已导入文件.docx',
                kind: 'file',
                status: 'active',
              },
            ],
          },
        }
      : originalInvoke(command),
  )
  await act(async () => root.render(createElement(TestHarness)))
  await act(async () => {
    latestResult?.panelProps.onPickDirectory?.()
    await Promise.resolve()
  })
  expect(mockBridge.invoke).toHaveBeenCalledWith({
    type: 'resources.pick',
    conversationId: 'conv-real-1',
    selection: 'directory',
  })
  expect(latestResult?.panelProps.bridgeNotice).toBe(notice)
  expect(latestResult?.panelProps.references?.map((reference) => reference.referenceId)).toEqual([
    'directory-import-file',
  ])
  expect(mockBridge.invoke).not.toHaveBeenCalledWith(expect.objectContaining({ type: 'run.start' }))
})

it('connects accessible directory and existing file buttons to their distinct real host commands', async () => {
  function PanelHarness() {
    const runtime = useAgentRuntime()
    return createElement(AiV3Panel, runtime.panelProps)
  }
  await act(async () => root.render(createElement(PanelHarness)))
  const openAddMenu = () => host.querySelector<HTMLButtonElement>('[data-testid="agent-add-menu"]')!.click()
  await act(async () => openAddMenu())
  const directory = document.querySelector<HTMLButtonElement>('[data-testid="agent-add-folder"]')!
  expect(directory).not.toBeNull()
  expect(directory.type).toBe('button')
  await act(async () => {
    directory.click()
    await Promise.resolve()
  })
  expect(mockBridge.invoke).toHaveBeenCalledWith({
    type: 'resources.pick',
    conversationId: 'conv-real-1',
    selection: 'directory',
  })
  await act(async () => openAddMenu())
  const files = document.querySelector<HTMLButtonElement>('[data-testid="agent-add-attachment"]')!
  await act(async () => {
    files.click()
    await Promise.resolve()
  })
  expect(mockBridge.invoke).toHaveBeenCalledWith({
    type: 'resources.pick',
    conversationId: 'conv-real-1',
  })
})

it('reads legacy pages without injecting them into current messages or replaying tools', async () => {
  const originalInvoke = mockBridge.invoke
  mockBridge.invoke = vi.fn(async (command) =>
    command.type === 'legacy.read'
      ? {
          ok: true,
          legacyPage: {
            resourceId: 'old',
            sourceHash: 'hash',
            readOnly: true,
            records: [{ role: 'assistant', text: 'old history' }],
            diagnostics: [],
            complete: true,
            missingFieldsNotice: 'Legacy tools were not recorded',
          },
        }
      : originalInvoke(command),
  )
  await act(async () => {
    root.render(createElement(TestHarness))
  })
  await act(async () => {
    await latestResult?.readLegacy('old')
  })
  expect(latestResult?.legacyPage?.readOnly).toBe(true)
  expect(latestResult?.panelProps.messages.some((message) => message.text === 'old history')).toBe(
    false,
  )
  expect(mockBridge.invoke).not.toHaveBeenCalledWith(expect.objectContaining({ type: 'run.start' }))
})

it('queries archived conversations and global skills without replacing chat history', async () => {
  const originalInvoke = mockBridge.invoke
  mockBridge.invoke = vi.fn(async (command) =>
    command.type === 'conversations.list' || command.type === 'skills.list'
      ? {
          ok: true,
          snapshot: {
            ...mockSnapshot,
            messages: [],
            conversations: [
              {
                ...mockSnapshot.conversations[0]!,
                conversationId: 'old-chat',
                title: 'Archived',
                status: 'archived',
              },
            ],
            skills: [
              {
                skillId: 'global',
                name: 'Global skill',
                description: 'Cross-module',
                enabled: true,
                preflight: 'unknown',
              },
            ],
          },
        }
      : originalInvoke(command),
  )
  await act(async () => {
    root.render(createElement(TestHarness))
  })
  await act(async () => {
    latestResult?.panelProps.onSearchConversations?.('Archived', true)
    await Promise.resolve()
  })
  expect(mockBridge.invoke).toHaveBeenCalledWith({
    type: 'conversations.list',
    query: 'Archived',
    includeArchived: true,
  })
  expect(
    latestResult?.panelProps.conversations.some((item) => item.conversationId === 'old-chat'),
  ).toBe(true)
  expect(latestResult?.panelProps.messages).toHaveLength(2)
  await act(async () => {
    latestResult?.panelProps.onSearchSkills?.('Global')
    await Promise.resolve()
  })
  expect(mockBridge.invoke).toHaveBeenCalledWith({ type: 'skills.list', query: 'Global' })
  expect(latestResult?.panelProps.skillsCatalog[0]?.version).toBeUndefined()
  expect(latestResult?.panelProps.skillsCatalog[0]?.trustMode).toBeUndefined()
  expect(latestResult?.panelProps.messages).toHaveLength(2)
})

it('previews only the selected authorized reference and sends no image data to run.start', async () => {
  const originalInvoke = mockBridge.invoke
  mockBridge.invoke = vi.fn(async (command) =>
    command.type === 'resources.preview'
      ? {
          ok: true,
          resourcePreview: {
            referenceId: command.referenceId,
            mime: 'image/png',
            dataUrl: 'data:image/png;base64,AA==',
            title: 'Original image',
          },
        }
      : originalInvoke(command),
  )
  await act(async () => {
    root.render(createElement(TestHarness))
  })
  await act(async () => {
    latestResult?.panelProps.onViewReference?.('image-ref')
    await Promise.resolve()
  })
  expect(mockBridge.invoke).toHaveBeenCalledWith({
    type: 'resources.preview',
    conversationId: 'conv-real-1',
    referenceId: 'image-ref',
  })
  expect(latestResult?.resourcePreview?.referenceId).toBe('image-ref')
  expect(mockBridge.invoke).not.toHaveBeenCalledWith(expect.objectContaining({ type: 'run.start' }))
})

it('notifies document autosave only for a run observed active in this mount', async () => {
  const onRunDone = vi.fn()
  const completed = {
    ...mockSnapshot,
    tasks: mockSnapshot.tasks.map((task) => ({ ...task, status: 'completed' as const })),
  }
  mockBridge.invoke = vi.fn(async () => ({ ok: true, snapshot: completed }))
  function CompletionHarness() {
    latestResult = useAgentRuntime({ onRunDone })
    return null
  }
  await act(async () => {
    root.render(createElement(CompletionHarness))
  })
  expect(onRunDone).not.toHaveBeenCalled()
  act(() =>
    subscribeListener?.({
      type: 'snapshot',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      snapshot: mockSnapshot,
    }),
  )
  act(() =>
    subscribeListener?.({
      type: 'snapshot',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      snapshot: completed,
    }),
  )
  act(() =>
    subscribeListener?.({
      type: 'snapshot',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      snapshot: completed,
    }),
  )
  expect(onRunDone).toHaveBeenCalledTimes(1)
})

const childSnapshot = (cancellable = true): AgentRuntimeSnapshot => ({
  ...mockSnapshot,
  tasks: [
    ...mockSnapshot.tasks,
    {
      taskId: 'child-task',
      runId: 'run-1',
      parentTaskId: 'task-1',
      childSessionId: 'actual-child-session',
      cancellable,
      title: '文档检查',
      status: 'running',
      receiptIds: [],
    },
  ],
})

it('projects subagent status with DSH subtask stop and transcript controls', async () => {
  const current = childSnapshot()
  mockBridge.invoke = vi.fn(async () => ({ ok: true, snapshot: current }))
  await act(async () => root.render(createElement(TestHarness)))
  expect(latestResult?.panelProps.task?.subagents).toEqual([
    expect.objectContaining({
      id: 'child-task',
      name: '文档检查',
      status: 'running',
    }),
  ])
  expect(typeof latestResult?.panelProps.onStopSubtask).toBe('function')
  expect(typeof latestResult?.panelProps.onLoadSubtaskTranscript).toBe('function')

  act(() =>
    subscribeListener?.({
      type: 'snapshot',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      snapshot: {
        ...current,
        tasks: current.tasks.map((task) =>
          task.taskId === 'child-task' ? { ...task, status: 'stopped', cancellable: false } : task,
        ),
      },
    }),
  )
  expect(latestResult?.panelProps.task?.subagents[0]).toMatchObject({
    id: 'child-task',
    status: 'stopped',
  })
})

it('projects real parameter events as proposals and replaces them once final history arrives', async () => {
  await act(async () => root.render(createElement(TestHarness)))
  act(() =>
    subscribeListener?.({
      type: 'tool.arguments',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      runId: 'run-1',
      sessionId: 'actual-child-session',
      streamMessageId: 'argument-stream',
      attemptId: 'actual-attempt',
      toolCallId: 'actual-call',
      blockIndex: 0,
      toolName: 'document.inspect',
      chunkSeq: 1,
      kind: 'delta',
      argumentsDelta: '{"scope":',
      truncated: false,
    }),
  )
  expect(latestResult?.panelProps.messages.at(-1)).toMatchObject({
    text: '',
    tools: [{ id: 'actual-call', summary: '参数生成中', arguments: '{"scope":' }],
  })
  const final: AgentRuntimeSnapshot = {
    ...mockSnapshot,
    messages: [
      ...mockSnapshot.messages,
      {
        messageId: 'actual-final',
        role: 'assistant',
        runId: 'run-1',
        text: '',
        completed: true,
        toolCalls: [
          { toolCallId: 'actual-call', toolName: 'document.inspect', arguments: '{"scope":"all"}' },
        ],
      },
    ],
  }
  act(() =>
    subscribeListener?.({
      type: 'snapshot',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      snapshot: final,
    }),
  )
  const tools = latestResult?.panelProps.messages.flatMap((message) => message.tools ?? [])
  expect(tools).toHaveLength(1)
  expect(tools?.[0]).toMatchObject({
    id: 'actual-call',
    summary: '已请求',
    arguments: '{"scope":"all"}',
  })
})

it('syncs updated conversation title from snapshot pushes and preserves subagent metadata fields', async () => {
  await act(async () => root.render(createElement(TestHarness)))
  const updatedSnapshot: AgentRuntimeSnapshot = {
    ...mockSnapshot,
    conversations: [
      {
        ...mockSnapshot.conversations[0]!,
        title: '自动生成的论文格式审查',
      },
    ],
    tasks: [
      ...mockSnapshot.tasks,
      {
        taskId: 'child-meta-1',
        runId: 'run-1',
        parentTaskId: 'task-1',
        childSessionId: 'child-session-meta',
        title: '格式审校员',
        role: 'Reviewer',
        goal: '校验页眉与标题样式',
        progressText: '正在检查第 1 节',
        error: '段落样式缺失',
        status: 'failed',
        receiptIds: [],
      },
    ],
  }
  act(() =>
    subscribeListener?.({
      type: 'snapshot',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      snapshot: updatedSnapshot,
    }),
  )
  expect(latestResult?.panelProps.conversations[0]?.title).toBe('自动生成的论文格式审查')
  expect(latestResult?.panelProps.task?.subagents).toEqual([
    expect.objectContaining({
      id: 'child-meta-1',
      name: '格式审校员',
      role: 'Reviewer',
      goal: '校验页眉与标题样式',
      progressText: '正在检查第 1 节',
      error: '段落样式缺失',
      status: 'failed',
    }),
  ])
})

it.each(['docs', 'sheets', 'slides', 'pdf', 'markdown'] as const)(
  '%s displays the message before starting synchronous preparation',
  async (kind) => {
    const previousVisibility = Object.getOwnPropertyDescriptor(document, 'visibilityState')
    Object.defineProperty(document, 'visibilityState', { configurable: true, value: 'visible' })
    let frame: FrameRequestCallback | undefined
    vi.stubGlobal('requestAnimationFrame', (callback: FrameRequestCallback) => { frame = callback; return 1 })
    const beforeRun = vi.fn()
    const idleSnapshot = { ...mockSnapshot, document: { ...mockSnapshot.document, kind }, messages: [], tasks: [] }
    mockBridge.invoke = vi.fn(async (command): Promise<AgentUiReply> =>
      command.type === 'bootstrap' ? { ok: true, snapshot: idleSnapshot } : { ok: true },
    )
    function Harness() {
      latestResult = useAgentRuntime({ beforeRun })
      return createElement(AiV3Panel, latestResult.panelProps)
    }
    try {
      await act(async () => root.render(createElement(Harness)))
      act(() => { void latestResult!.panelProps.onSend('先显示这条消息') })
      expect(host.textContent).toContain('先显示这条消息')
      expect(beforeRun).not.toHaveBeenCalled()
      expect(mockBridge.invoke).not.toHaveBeenCalledWith(expect.objectContaining({ type: 'run.start' }))
      await act(async () => {
        frame?.(0)
        await new Promise((resolve) => setTimeout(resolve, 10))
      })
      expect(beforeRun).toHaveBeenCalledOnce()
      expect(mockBridge.invoke).toHaveBeenCalledWith(expect.objectContaining({ type: 'run.start' }))
    } finally {
      if (previousVisibility) Object.defineProperty(document, 'visibilityState', previousVisibility)
      else delete (document as unknown as { visibilityState?: string }).visibilityState
      vi.unstubAllGlobals()
    }
  },
)

it('restores the draft when a conversation is switched before a pending send starts', async () => {
  const previousVisibility = Object.getOwnPropertyDescriptor(document, 'visibilityState')
  Object.defineProperty(document, 'visibilityState', { configurable: true, value: 'visible' })
  let frame: FrameRequestCallback | undefined
  vi.stubGlobal('requestAnimationFrame', (callback: FrameRequestCallback) => { frame = callback; return 1 })
  const idle = { ...mockSnapshot, messages: [], tasks: [] }
  mockBridge.invoke = vi.fn(async (command): Promise<AgentUiReply> => {
    if (command.type === 'bootstrap') return { ok: true, snapshot: idle }
    if (command.type === 'conversations.select')
      return { ok: true, snapshot: { ...idle, selectedConversationId: command.conversationId } }
    return { ok: true }
  })
  try {
    await act(async () => root.render(createElement(TestHarness)))
    act(() => { void latestResult!.panelProps.onSend('切换前的草稿') })
    await act(async () => { await latestResult!.panelProps.onSelectConversation('conv-other') })
    await act(async () => {
      frame?.(0)
      await new Promise((resolve) => setTimeout(resolve, 10))
    })
    await act(async () => { await latestResult!.panelProps.onSelectConversation('conv-real-1') })
    expect(latestResult!.panelProps.composerPrompt).toBe('切换前的草稿')
    expect(latestResult!.panelProps.messages).toHaveLength(0)
    expect(mockBridge.invoke).not.toHaveBeenCalledWith(expect.objectContaining({ type: 'run.start' }))
  } finally {
    if (previousVisibility) Object.defineProperty(document, 'visibilityState', previousVisibility)
    else delete (document as unknown as { visibilityState?: string }).visibilityState
    vi.unstubAllGlobals()
  }
})

it('按回车后 0ms 立即乐观渲染用户消息与启动中状态，并在快照抵达后无缝去重', async () => {
  let resolveRunStart!: (reply: AgentUiReply) => void
  const idleSnapshot: AgentRuntimeSnapshot = {
    ...mockSnapshot,
    messages: [],
    tasks: [],
  }
  mockBridge.invoke = vi.fn(async (command): Promise<AgentUiReply> => {
    if (command.type === 'run.start') {
      return await new Promise<AgentUiReply>((resolve) => {
        resolveRunStart = resolve
      })
    }
    if (command.type === 'bootstrap' || command.type === 'snapshot')
      return { ok: true, snapshot: idleSnapshot }
    return { ok: true }
  })

  await act(async () => {
    root.render(createElement(TestHarness))
  })
  expect(latestResult?.panelProps.messages).toHaveLength(0)

  act(() => {
    void latestResult?.panelProps.onSend('写一篇滕王阁序')
  })

  expect(latestResult?.panelProps.messages).toHaveLength(1)
  expect(latestResult?.panelProps.messages[0]).toMatchObject({
    role: 'user',
    text: '写一篇滕王阁序',
  })
  expect(latestResult?.panelProps.busy).toBe(true)
  expect(latestResult?.panelProps.task?.status).toBe('running')

  await vi.waitFor(() => expect(resolveRunStart).toBeTypeOf('function'))
  await act(async () => {
    resolveRunStart({ ok: true, runId: 'run-twgx-1' })
  })
  act(() => {
    subscribeListener?.({
      type: 'snapshot',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      snapshot: {
        ...idleSnapshot,
        projectionRevision: 99,
        tasks: [
          {
            taskId: 'run-twgx-1',
            runId: 'run-twgx-1',
            title: '文档任务',
            status: 'queued',
            detail: '正在启动 AI 运行环境与连接模型（首次启动约需 15–25 秒）…',
            receiptIds: [],
          },
        ],
        messages: [
          {
            messageId: 'admitted-input:run-twgx-1',
            runId: 'run-twgx-1',
            role: 'user',
            text: '写一篇滕王阁序',
            completed: true,
          },
        ],
      },
    })
  })

  expect(latestResult?.panelProps.messages).toHaveLength(1)
  expect(latestResult?.panelProps.messages[0]).toMatchObject({
    id: 'admitted-input:run-twgx-1',
    role: 'user',
    text: '写一篇滕王阁序',
  })
})

it('在乐观提交与启动等待阶段点击停止按钮时立即发出 run.stop 并清理忙碌态', async () => {
  let resolveRunStart!: (reply: AgentUiReply) => void
  const idleSnapshot: AgentRuntimeSnapshot = {
    ...mockSnapshot,
    messages: [],
    tasks: [],
  }
  const stopPayloads: unknown[] = []
  mockBridge.invoke = vi.fn(async (command): Promise<AgentUiReply> => {
    if (command.type === 'run.start') {
      return await new Promise<AgentUiReply>((resolve) => {
        resolveRunStart = resolve
      })
    }
    if (command.type === 'run.stop') {
      stopPayloads.push(command)
      return { ok: true, snapshot: idleSnapshot }
    }
    if (command.type === 'bootstrap' || command.type === 'snapshot')
      return { ok: true, snapshot: idleSnapshot }
    return { ok: true }
  })

  await act(async () => {
    root.render(createElement(TestHarness))
  })
  act(() => {
    void latestResult?.panelProps.onSend('你好')
  })
  await act(async () => {
    await Promise.resolve()
  })
  expect(latestResult?.panelProps.busy).toBe(true)
  await vi.waitFor(() => expect(resolveRunStart).toBeTypeOf('function'))

  await act(async () => {
    await latestResult?.panelProps.onStopTask?.()
  })

  expect(stopPayloads).toHaveLength(1)
  expect(stopPayloads[0]).toEqual(
    expect.objectContaining({
      type: 'run.stop',
      conversationId: 'conv-real-1',
      requestId: expect.any(String),
    }),
  )
  expect(latestResult?.panelProps.busy).toBe(false)
  expect(latestResult?.panelProps.canSend).toBe(true)

  await act(async () => {
    resolveRunStart({ ok: true, runId: 'run-late-cancel-1' })
    await Promise.resolve()
  })
  expect(stopPayloads).toEqual(
    expect.arrayContaining([
      expect.objectContaining({
        type: 'run.stop',
        conversationId: 'conv-real-1',
        runId: 'run-late-cancel-1',
      }),
    ]),
  )
  expect(latestResult?.panelProps.busy).toBe(false)
})

it('新 root 任务启动或最新 root 任务完成时自动清理陈旧 bridgeNotice 横幅', async () => {
  const withNotice = (
    tasks: AgentRuntimeSnapshot['tasks'],
    runtime: AgentRuntimeSnapshot['runtime'] = { state: 'ready' },
  ): AgentRuntimeSnapshot => ({
    ...mockSnapshot,
    tasks,
    runtime,
  })

  mockBridge.invoke = vi.fn(async (command): Promise<AgentUiReply> => {
    if (command.type === 'bootstrap' || command.type === 'snapshot') {
      return { ok: true, snapshot: withNotice([], { state: 'ready' }) }
    }
    if (command.type === 'run.start') {
      return {
        ok: false,
        error: { code: 'TIMEOUT', message: '请求超时，请重试', sideEffect: 'none' },
      } as AgentUiReply
    }
    return { ok: true }
  })

  await act(async () => {
    root.render(createElement(TestHarness))
  })
  await act(async () => {
    await latestResult?.panelProps.onSend('生成演示文稿')
  })
  expect(latestResult?.panelProps.bridgeNotice).toBe('请求超时，请重试')

  act(() => {
    subscribeListener?.({
      type: 'snapshot',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      snapshot: withNotice([
        {
          taskId: 'root-new-1',
          runId: 'run-new-1',
          kind: 'root',
          title: '整套演示生成',
          status: 'running',
          receiptIds: [],
        },
      ]),
    })
  })
  expect(latestResult?.panelProps.bridgeNotice).toBeUndefined()

  mockBridge.invoke = vi.fn(async (command): Promise<AgentUiReply> => {
    if (command.type === 'run.start' || command.type === 'run.steer') {
      return {
        ok: false,
        error: { code: 'RATE_LIMIT', message: '临时网关波动', sideEffect: 'none' },
      } as AgentUiReply
    }
    return { ok: true }
  })
  await act(async () => {
    await latestResult?.panelProps.onSend('继续润色')
  })
  expect(latestResult?.panelProps.bridgeNotice).toBe('临时网关波动')

  act(() => {
    subscribeListener?.({
      type: 'snapshot',
      documentId: 'doc-real-123',
      conversationId: 'conv-real-1',
      snapshot: withNotice([
        {
          taskId: 'root-new-1',
          runId: 'run-new-1',
          kind: 'root',
          title: '整套演示生成',
          status: 'completed',
          receiptIds: [],
        },
      ]),
    })
  })
  expect(latestResult?.panelProps.bridgeNotice).toBeUndefined()
})
