// @vitest-environment jsdom
import React from 'react'
import { act } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, describe, expect, it, vi } from 'vitest'
import {
  extractAllStreamingJsonStrings,
  extractStreamingJsonInt,
  extractStreamingJsonString,
} from '../../src/v3/streaming-json'
import { AiV3ClarifyCard } from '../../src/v3/AiV3ClarifyCard'
import { AiV3MessageList } from '../../src/v3/AiV3MessageList'
import type { AgentInteractionProjection } from '../../../agent-runtime/src/ui-contracts'
import type { AiV3Message } from '../../src/v3/types'

let host: HTMLDivElement | null = null
let root: Root | null = null

function mount(element: React.ReactElement): HTMLDivElement {
  host = document.createElement('div')
  document.body.appendChild(host)
  root = createRoot(host)
  act(() => {
    root!.render(element)
  })
  return host
}

afterEach(() => {
  vi.useRealTimers()
  if (root) {
    act(() => root!.unmount())
    root = null
  }
  host?.remove()
  host = null
})

describe('模块 1：streaming-json 增量词法扫描', () => {
  it('能正确解码未闭合字符串中的转义与 Unicode 且不被正文中的伪键误导', () => {
    const partial =
      '{"position": "end", "html": "<h1>第一段</h1><p>正文包含\\"html\\": \\"假值\\"\\n第二行\\u4e2d'
    const res = extractStreamingJsonString(partial, ['html'])
    expect(res).toBeDefined()
    expect(res?.closed).toBe(false)
    expect(res?.value).toBe('<h1>第一段</h1><p>正文包含"html": "假值"\n第二行中')
    expect(extractStreamingJsonString(partial, ['position'])?.value).toBe('end')
  })

  it('extractStreamingJsonInt 仅返回已闭合整数并支持提取 ops 数组中多个增量片段', () => {
    const partialOps =
      '{"ops": [{"op":"insert_after","afterBlock":12,"markdown":"# 章节一"},{"op":"append","markdown":"正在输出'
    expect(extractStreamingJsonInt(partialOps, ['afterBlock'])).toBe(12)
    expect(extractStreamingJsonInt('{"afterBlock":1', ['afterBlock'])).toBeUndefined()

    const list = extractAllStreamingJsonStrings(partialOps, ['markdown'])
    expect(list).toHaveLength(2)
    expect(list[0]).toEqual({ key: 'markdown', value: '# 章节一', closed: true })
    expect(list[1]).toEqual({ key: 'markdown', value: '正在输出', closed: false })
  })
})

describe('模块 1：AiV3ClarifyCard 多题向导交互与动效方向', () => {
  const futureIso = '2099-01-01T00:00:00.000Z'

  it('支持多题向导：单选自动步进(next/prev动画)、多选、自定义输入并组装 __clarifyAnswers', () => {
    vi.useFakeTimers()
    const onAnswer = vi.fn()
    const interaction: AgentInteractionProjection = {
      interactionId: 'clarify-multi-1',
      runId: 'run-ppt-1',
      sessionId: 'sess-1',
      kind: 'question',
      prompt: '请确认 PPT 设计偏好',
      expiresAt: futureIso,
      questions: [
        {
          id: 'style',
          header: '视觉风格',
          label: '希望采用哪种配色风格？',
          multi: false,
          options: [
            { label: '深蓝商务', description: '适合正式汇报与投融资' },
            { label: '暖白极简', description: '适合产品发布与设计分享' },
          ],
        },
        {
          id: 'sections',
          header: '章节结构',
          label: '需要包含哪些核心模块？（可多选）',
          multi: true,
          options: [{ label: '市场洞察' }, { label: '核心架构' }, { label: '路线图' }],
        },
      ],
    }

    const el = mount(React.createElement(AiV3ClarifyCard, { interaction, onAnswer }))
    expect(el.textContent).toContain('1 / 2')
    expect(el.textContent).toContain('适合正式汇报与投融资')

    const styleBtn = Array.from(el.querySelectorAll('button')).find((b) =>
      b.textContent?.includes('深蓝商务'),
    )
    expect(styleBtn).toBeDefined()
    act(() => {
      styleBtn!.click()
      vi.advanceTimersByTime(260)
    })

    expect(el.textContent).toContain('2 / 2')
    expect(el.querySelector('.ai-clarify-q')?.className).toContain('slide-next')

    const m1 = Array.from(el.querySelectorAll('button')).find((b) => b.textContent === '市场洞察')!
    const m2 = Array.from(el.querySelectorAll('button')).find((b) => b.textContent === '核心架构')!
    act(() => {
      m1.click()
      m2.click()
    })
    expect(el.textContent).toContain('已选 2 项')

    const prevBtn = el.querySelector('button[aria-label="上一题"]') as HTMLButtonElement
    act(() => prevBtn.click())
    expect(el.textContent).toContain('1 / 2')
    expect(el.querySelector('.ai-clarify-q')?.className).toContain('slide-prev')

    const nextBtn = el.querySelector('button[aria-label="下一题"]') as HTMLButtonElement
    act(() => nextBtn.click())
    expect(el.textContent).toContain('2 / 2')

    const otherInput = el.querySelector('.ai-clarify-other') as HTMLInputElement
    act(() => {
      const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!
      setter.call(otherInput, '加上竞品对比')
      otherInput.dispatchEvent(new Event('input', { bubbles: true }))
    })

    const submitBtn = el.querySelector('.ai-clarify-submit') as HTMLButtonElement
    act(() => submitBtn.click())

    expect(onAnswer).toHaveBeenCalledTimes(1)
    const payload = JSON.parse(onAnswer.mock.calls[0]![1] as string)
    expect(payload.__clarifyAnswers).toEqual([
      { id: 'style', selected: ['深蓝商务'] },
      { id: 'sections', selected: ['市场洞察', '核心架构'], custom: '加上竞品对比' },
    ])
  })

  it('结构化单题点击“由你决定”时应立即封装 __clarifyAnswers 提交', () => {
    const onAnswer = vi.fn()
    const interaction: AgentInteractionProjection = {
      interactionId: 'clarify-single-struct',
      runId: 'run-doc-1',
      sessionId: 'sess-1',
      kind: 'question',
      prompt: '选择语气',
      expiresAt: futureIso,
      questions: [
        {
          id: 'tone',
          header: '写作语气',
          label: '希望采用哪种表达语气？',
          multi: false,
          options: [{ label: '严谨专业' }],
        },
      ],
    }
    const el = mount(React.createElement(AiV3ClarifyCard, { interaction, onAnswer }))
    const decideBtn = Array.from(el.querySelectorAll('button')).find((b) =>
      b.textContent?.includes('由你决定'),
    )!
    act(() => decideBtn.click())
    expect(onAnswer).toHaveBeenCalledTimes(1)
    expect(JSON.parse(onAnswer.mock.calls[0]![1] as string).__clarifyAnswers).toEqual([
      { id: 'tone', selected: [], custom: '由 AI 自行决定最优方案' },
    ])
  })
})

describe('模块 1：WorkGroupTimeline 运行展开与完成自动折叠', () => {
  it('运行中折叠为一行实时标题，完成后显示「已完成 N 个步骤」，用户展开后保持展开', () => {
    const baseMsg: AiV3Message = {
      id: 'm1',
      conversationId: 'c1',
      role: 'assistant',
      text: '',
      createdAt: '',
      streaming: true,
      tools: [
        {
          id: 't1',
          name: 'insert_content',
          summary: '正在生成',
          running: true,
          arguments: '{"position":"end","html":"<p>正在生成...</p>"}',
        },
      ],
    }

    const el = mount(React.createElement(AiV3MessageList, { messages: [baseMsg] }))
    const summaryBtn = el.querySelector('.ai-work-group-summary') as HTMLButtonElement
    expect(summaryBtn.getAttribute('aria-expanded')).toBe('false')
    expect(summaryBtn.className).toContain('running')
    expect(summaryBtn.textContent).toContain('正在写入文档内容')
    expect(el.querySelector('.ai-work-group-body')).toBeNull()

    const doneMsg: AiV3Message = {
      ...baseMsg,
      streaming: false,
      tools: [
        {
          id: 't1',
          name: 'insert_content',
          summary: '已完成',
          running: false,
          output: 'ok',
        },
        {
          id: 't2',
          name: 'office_save',
          summary: '已完成',
          running: false,
          output: 'saved',
        },
      ],
    }
    act(() => {
      root!.render(React.createElement(AiV3MessageList, { messages: [doneMsg] }))
    })

    const summaryAfter = el.querySelector('.ai-work-group-summary') as HTMLButtonElement
    expect(summaryAfter.getAttribute('aria-expanded')).toBe('false')
    expect(summaryAfter.textContent).toContain('已完成 2 个步骤')

    act(() => summaryAfter.click())
    expect(summaryAfter.getAttribute('aria-expanded')).toBe('true')
    expect(el.querySelectorAll('.ai-work-group-body .ai-v3-tool-row')).toHaveLength(2)
    act(() => {
      root!.render(React.createElement(AiV3MessageList, { messages: [{ ...doneMsg, text: '完成' }] }))
    })
    expect(el.querySelector('.ai-work-group-summary')?.getAttribute('aria-expanded')).toBe('true')
  })

  it('将同轮多个中间工具调用消息聚合成单条连续助手轮次，消除重复助手头与空留白', async () => {
    const { formatToolDisplay } = await import('../../src/v3/tool-summary')
    const { AiV3Panel } = await import('../../src/v3/AiV3Panel')

    expect(formatToolDisplay({ name: 'patch_cells', running: true, arguments: '{"sheet":"Sheet1","range":"A1:D10"}' })).toMatchObject({
      label: '正在流式写入单元格（Sheet1!A1:D10）',
      category: 'write',
    })
    expect(formatToolDisplay({ name: 'read_pdf', running: false, arguments: '{"page":3}' })).toMatchObject({
      label: '已读取 PDF 文档（第 3 页）',
      category: 'read',
    })
    expect(formatToolDisplay({ name: 'mcp_12345', running: true })).toMatchObject({
      label: '正在调用外部扩展工具',
      category: 'system',
    })

    const msgs: AiV3Message[] = [
      { id: 'u1', conversationId: 'c1', role: 'user', text: '写一篇滕王阁序', createdAt: '' },
      {
        id: 'a1',
        conversationId: 'c1',
        role: 'assistant',
        text: '',
        createdAt: '',
        tools: [{ id: 'tc1', name: 'office_get_context', summary: '已完成', output: 'ok' }],
      },
      {
        id: 'a2',
        conversationId: 'c1',
        role: 'assistant',
        text: '',
        createdAt: '',
        tools: [{ id: 'tc2', name: 'apply_ops', summary: '已完成', output: 'ok', arguments: '{"ops":[{"op":"insert"}]}' }],
      },
      {
        id: 'a3',
        conversationId: 'c1',
        role: 'assistant',
        text: '已在文档中写入《滕王阁序》全文。',
        createdAt: '',
      },
    ]

    const el = mount(
      React.createElement(AiV3Panel, {
        document: { documentId: 'd1', kind: 'markdown', title: '滕王阁序.md' },
        conversations: [
          {
            conversationId: 'c1',
            documentId: 'd1',
            title: '滕王阁序古文排版',
            status: 'active',
            createdAt: '',
            updatedAt: '',
          },
        ],
        activeConversationId: 'c1',
        onSelectConversation: () => {},
        onCreateConversation: () => {},
        messages: msgs,
        task: {
          goal: '文档任务',
          status: 'completed',
          subagents: [{ id: 'sub-1', name: '排版助手', goal: '校对古文分段', status: 'completed' }],
          usage: [
            {
              runId: 'r1',
              budgetGroupId: 'bg-1',
              modelRequests: 3,
              reportedRequests: 3,
              unknownRequests: 0,
              pendingRequests: 0,
              reported: { totalTokens: 32137 },
              fieldReportedRequests: { totalTokens: 3 },
            },
          ],
        },
        skillsCatalog: [],
        attachedSkillIds: [],
        onToggleSkill: () => {},
        composerPrompt: '',
        onComposerPromptChange: () => {},
        onSend: () => {},
        busy: false,
      }),
    )

    expect(el.querySelector('.ai-v3-context-bar')).toBeNull()
    expect(el.querySelector('.ai-v3-task-card')).toBeNull()
    // Editor drafts must not have a mount point above the shared composer.
    expect(el.querySelector('.asp-review-slot')).toBeNull()
    expect(el.textContent).not.toContain('可读取当前文档')
    expect(el.textContent).not.toContain('文档任务')

    expect(el.querySelectorAll('.ai-v3-message.user')).toHaveLength(1)
    expect(el.querySelectorAll('.ai-v3-message.assistant')).toHaveLength(1)
    expect(el.querySelectorAll('.ai-work-group')).toHaveLength(1)
    expect(el.querySelector('.ai-work-group-summary')?.textContent).toContain('已完成 2 个步骤')

    const group = el.querySelector('[data-testid^="subagent-group-"]') as HTMLElement
    expect(group).not.toBeNull()
    expect(el.querySelector('[data-testid="turn-inline-subagents"]')).toBeNull()
    expect(group.textContent).toContain('排版助手 · 已完成')
    act(() => (group.querySelector('button[aria-expanded]') as HTMLButtonElement).click())
    expect(el.querySelector('[data-testid="turn-inline-subagents"]')).not.toBeNull()
    expect(el.querySelector('[data-testid="subagent-card-sub-1"]')).not.toBeNull()

    expect(el.textContent).not.toContain('未缓存输入')
    expect(el.querySelector('.ai-usage-popover')).toBeNull()
    const usageBtn = el.querySelector('button[aria-label="查看本次用量明细"]') as HTMLButtonElement
    expect(usageBtn).not.toBeNull()
    act(() => {
      usageBtn.click()
    })
    const popover = document.body.querySelector('.ai-usage-popover')
    expect(popover).not.toBeNull()
    expect(popover?.textContent).toContain('3 次请求')
    expect(popover?.textContent).toContain('32,137')
  })

  it('执行中的任务只在底部输入坞显示停止按钮，不在对话流卡片内重复展示“停止执行”', async () => {
    const { AiV3Panel } = await import('../../src/v3/AiV3Panel')
    const el = mount(
      React.createElement(AiV3Panel, {
        document: { documentId: 'doc-run', kind: 'docs', title: '滕王阁序.docx' },
        conversations: [
          {
            conversationId: 'conv-run',
            documentId: 'doc-run',
            title: '撰写正文',
            status: 'active',
            createdAt: '',
            updatedAt: '',
          },
        ],
        activeConversationId: 'conv-run',
        onSelectConversation: () => {},
        onCreateConversation: () => {},
        messages: [
          { id: 'u1', conversationId: 'conv-run', role: 'user', text: '写一篇滕王阁序', createdAt: '' },
          { id: 'a1', conversationId: 'conv-run', role: 'assistant', text: '', createdAt: '' },
        ],
        task: {
          goal: '文档任务',
          status: 'running',
        },
        onStopTask: () => {},
        skillsCatalog: [],
        attachedSkillIds: [],
        onToggleSkill: () => {},
        composerPrompt: '',
        onComposerPromptChange: () => {},
        onSend: () => {},
        busy: true,
      }),
    )

    expect(el.textContent).not.toContain('停止执行')
    expect(el.textContent).not.toContain('停止整个任务')
    expect(el.querySelector('button[data-testid="agent-stop"]')).not.toBeNull()

    const waiting = el.querySelector('.ai-turn-thinking-line')
    expect(waiting).not.toBeNull()
    expect(waiting?.textContent).toContain('正在连接模型并分析需求')
  })

  it('保留已暂存的引用和拷贝操作，不显示分支和消息引用按钮', async () => {
    const { AiV3Panel } = await import('../../src/v3/AiV3Panel')
    const quotedCalls: Array<{ id: string; role: string; label: string; excerpt: string }> = []
    const branchCalls: Array<{ id: string; excerpt: string }> = []

    const el = mount(
      React.createElement(AiV3Panel, {
        document: { documentId: 'doc-quote', kind: 'docs', title: '滕王阁序.docx' },
        conversations: [
          {
            conversationId: 'conv-q',
            documentId: 'doc-quote',
            title: '引用测试',
            status: 'active',
            createdAt: '',
            updatedAt: '',
          },
        ],
        activeConversationId: 'conv-q',
        onSelectConversation: () => {},
        onCreateConversation: () => {},
        messages: [
          { id: 'u-q1', conversationId: 'conv-q', role: 'user', text: '第一段怎么写', createdAt: '' },
          {
            id: 'a-q1',
            conversationId: 'conv-q',
            role: 'assistant',
            text: '建议先写洪州地势与阁楼气象。',
            createdAt: '',
          },
        ],
        quotedMessage: {
          id: 'a-q1',
          role: 'assistant',
          label: '助手回复',
          excerpt: '建议先写洪州地势与阁楼气象。',
        },
        onQuoteMessage: (item) => quotedCalls.push(item),
        onDismissQuotedMessage: () => {},
        onBranchFromMessage: (id, excerpt) => branchCalls.push({ id, excerpt }),
        task: { goal: '拟写首段', status: 'completed', subagents: [] },
        skillsCatalog: [],
        attachedSkillIds: [],
        onToggleSkill: () => {},
        composerPrompt: '',
        onComposerPromptChange: () => {},
        onSend: () => {},
        busy: false,
      }),
    )

    expect(el.querySelector('.ai-v3-composer-quote')?.textContent).toContain(
      '引用 · 助手回复',
    )
    expect(el.querySelector('.ai-v3-composer-quote')?.textContent).toContain(
      '建议先写洪州地势与阁楼气象',
    )

    const buttons = Array.from(el.querySelectorAll('button.ai-v3-msg-action-btn'))
    const quoteBtn = buttons.find((b) => b.getAttribute('aria-label') === '引用') as HTMLButtonElement | undefined
    const branchBtn = buttons.find((b) => b.getAttribute('aria-label') === '从此分支新会话') as
      | HTMLButtonElement
      | undefined
    expect(quoteBtn).toBeUndefined()
    expect(branchBtn).toBeUndefined()
    expect(buttons.some((b) => b.getAttribute('aria-label') === '拷贝')).toBe(true)
    expect(quotedCalls).toHaveLength(0)
    expect(branchCalls).toHaveLength(0)
  })
})
