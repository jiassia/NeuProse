import type { AiToolActivity, AiV3Message } from './types'

export type AssistantTurnBlock =
  | {
      readonly kind: 'work-group'
      readonly key: string
      readonly tools: readonly AiToolActivity[]
    }
  | {
      readonly kind: 'text'
      readonly key: string
      readonly text: string
      readonly streaming: boolean
      readonly followedByWork?: boolean | undefined
    }

export interface ConversationTurnView {
  readonly key: string
  readonly role: 'user' | 'assistant'
  readonly createdAt: string
  readonly runId?: string | undefined

  readonly userMessage?: AiV3Message | undefined

  readonly blocks: readonly AssistantTurnBlock[]
  readonly plainText: string
  readonly streaming: boolean
  readonly undelivered?: boolean | undefined
  readonly autoApplied?: AiV3Message['autoApplied'] | undefined
  readonly isSystem?: boolean | undefined
  readonly isLatestAssistant: boolean

  readonly lastMessageId?: string | undefined
}

export function groupConversationTurns(messages: readonly AiV3Message[]): ConversationTurnView[] {
  const turns: ConversationTurnView[] = []
  let pendingAssistant: AiV3Message[] = []
  const messageCounts = new Map<string, number>()
  for (const message of messages)
    messageCounts.set(message.id, (messageCounts.get(message.id) ?? 0) + 1)

  const flushAssistant = () => {
    if (pendingAssistant.length === 0) return
    const blocks: AssistantTurnBlock[] = []
    let workGroupAcc: AiToolActivity[] = []
    let workGroupStartKey = ''
    const textParts: string[] = []
    let streaming = false
    let autoApplied: AiV3Message['autoApplied']
    let undelivered: boolean | undefined
    let isSystem = true
    let turnRunId: string | undefined

    const flushWorkGroup = () => {
      if (workGroupAcc.length === 0) return
      blocks.push({
        kind: 'work-group',
        key: workGroupStartKey,
        tools: workGroupAcc,
      })
      workGroupAcc = []
      workGroupStartKey = ''
    }

    const completedWorkRuns = new Set<string>()
    const previousPhase = new Set<number>()
    for (let i = pendingAssistant.length - 1; i >= 0; i--) {
      const message = pendingAssistant[i]!
      if (message.role !== 'assistant' || !message.runId || messageCounts.get(message.id) !== 1)
        continue
      if (!message.streaming && message.text.trim() && completedWorkRuns.has(message.runId))
        previousPhase.add(i)
      if (message.tools?.some((tool) =>
        tool.resultRunId === message.runId && typeof tool.output === 'string' &&
        (tool.phase === 'done' || tool.phase === 'failed')))
        completedWorkRuns.add(message.runId)
    }

    for (const [index, msg] of pendingAssistant.entries()) {
      if (msg.role !== 'system') isSystem = false
      if (msg.runId) turnRunId = msg.runId
      if (msg.streaming) streaming = true
      if (msg.autoApplied) autoApplied = msg.autoApplied
      if (msg.undelivered) undelivered = true

      if (msg.tools && msg.tools.length > 0) {
        if (!workGroupStartKey) workGroupStartKey = `${msg.id}:work`
        workGroupAcc.push(...msg.tools)
      }

      // A successful tool step may echo the final answer. Preserve distinct
      // explanations, and never collapse separate chat replies or failed steps.
      const answer = index === pendingAssistant.length - 2 ? pendingAssistant[index + 1] : undefined
      const answeredStep =
        answer?.role === 'assistant' && !answer.streaming && !answer.tools?.length &&
        !answer.isError && !answer.undelivered && answer.text.trim() === msg.text.trim() &&
        msg.role === 'assistant' && !msg.streaming && msg.runId && answer.runId === msg.runId &&
        messageCounts.get(msg.id) === 1 && messageCounts.get(answer.id) === 1 &&
        msg.tools?.length && msg.tools.every((tool) =>
          tool.resultRunId === msg.runId && tool.phase === 'done')
      if (msg.text.trim() && !answeredStep) {
        flushWorkGroup()
        textParts.push(msg.text)
        blocks.push({
          kind: 'text',
          key: `${msg.id}:text`,
          text: msg.text,
          streaming: Boolean(msg.streaming),
          ...(previousPhase.has(index) ? { followedByWork: true } : {}),
        })
      }
    }
    flushWorkGroup()

    if (blocks.length === 0 && streaming) {
      blocks.push({
        kind: 'text',
        key: `${pendingAssistant[0]!.id}:pending`,
        text: '',
        streaming: true,
      })
    }

    turns.push({
      key: pendingAssistant[0]!.id,
      role: 'assistant',
      createdAt: pendingAssistant.at(-1)?.createdAt ?? '',
      ...(turnRunId ? { runId: turnRunId } : {}),
      blocks,
      plainText: textParts.join('\n\n'),
      streaming,
      undelivered,
      autoApplied,
      isSystem,
      isLatestAssistant: false,
      lastMessageId: pendingAssistant[pendingAssistant.length - 1]?.id,
    })
    pendingAssistant = []
  }

  for (const msg of messages) {
    if (msg.role === 'user') {
      flushAssistant()
      turns.push({
        key: msg.id,
        role: 'user',
        createdAt: msg.createdAt,
        userMessage: msg,
        blocks: [],
        plainText: msg.text,
        streaming: false,
        undelivered: msg.undelivered,
        isLatestAssistant: false,
      })
    } else {
      pendingAssistant.push(msg)
    }
  }
  flushAssistant()

  for (let i = turns.length - 1; i >= 0; i--) {
    if (turns[i]!.role === 'assistant') {
      turns[i] = { ...turns[i]!, isLatestAssistant: true }
      break
    }
  }
  return turns
}

export function formatSavedRevision(revision: string): string {
  const trimmed = revision.trim()
  const scoped = /^(?:docs|sheets|slides|pdf|markdown|workspace):[^:]+:(\d+):(\d+)$/i.exec(trimmed)
  if (scoped) return `v${scoped[1]}.${scoped[2]}`
  const trailing = /:(\d+)$/.exec(trimmed)
  if (trailing) return `v${trailing[1]}`
  return trimmed
}
