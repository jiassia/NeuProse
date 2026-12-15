import type {
  AgentMessageProjection,
  AgentRuntimeSnapshot,
  AgentUiEvent,
  AgentToolArgumentProjection,
} from '../../../../packages/agent-runtime/src/ui-contracts'

type Delta = Extract<AgentUiEvent, { type: 'message.delta' }>
type ToolUpdate = Extract<AgentUiEvent, { type: 'tool.arguments' }>
type Message = AgentMessageProjection & { streamChunkSeq?: number }
interface ToolStream {
  projection: AgentToolArgumentProjection
  chunks: Map<number, Extract<ToolUpdate, { kind: 'delta' }>>
}
const toolKey = (streamMessageId: string, toolCallId: string) =>
  JSON.stringify([streamMessageId, toolCallId])
interface Stream {
  id: string
  runId: string
  prefix: string
  sequence: number
  chunks: Map<number, string>
  received: boolean

  closed?: boolean
}

const activeStatuses = new Set(['queued', 'running', 'waiting', 'fencing'])

function terminalRuns(snapshot: AgentRuntimeSnapshot): Set<string> {
  const seen = new Map<string, boolean>()
  for (const task of snapshot.tasks ?? [])
    seen.set(task.runId, (seen.get(task.runId) ?? false) || activeStatuses.has(task.status))
  return new Set([...seen].filter(([, anyActive]) => !anyActive).map(([runId]) => runId))
}

function plainReply(message: AgentMessageProjection | undefined): message is AgentMessageProjection {
  return message?.role === 'assistant' && !message.isError && !message.streamingMessageId &&
    !message.toolCallId && !message.toolCalls?.length
}

// A history page and a live snapshot may both contain the same assistant
// message. Prefer the committed record, including its tool calls, regardless
// of which page arrived first. An unrelated message in the same run is valid.
function historyWithLiveMessages(snapshot: AgentRuntimeSnapshot): AgentMessageProjection[] {
  const committed = new Map<string, number>()
  const aliases = new Map<string, string>()
  for (const [index, message] of snapshot.messages.entries()) {
    if (message.role !== 'assistant' || !message.completed) continue
    committed.set(message.messageId, index)
    if (message.streamingMessageId) aliases.set(message.streamingMessageId, message.messageId)
  }
  for (const entry of snapshot.settledStreams ?? []) {
    if (entry.committedMessageId) aliases.set(entry.streamMessageId, entry.committedMessageId)
  }
  const messages = snapshot.messages.filter((message, index) => {
    if (message.role !== 'assistant') return true
    const id = message.streamingMessageId ?? message.messageId
    const winner = committed.get(aliases.get(id) ?? message.messageId)
    if (winner === undefined || winner === index) return true
    const runId = snapshot.messages[winner]!.runId
    return Boolean(runId && message.runId && runId !== message.runId)
  })

  // On stop, DSH can persist the partial answer without a run ID before
  // the host retires its sequenced tail. No stream-settled alias is sent.
  const live = messages.at(-1)
  const saved = messages.at(-2)
  if (
    plainReply(live) && live.runId && Number.isSafeInteger(live.streamChunkSeq) &&
    plainReply(saved) && saved.completed && !saved.runId && saved.streamChunkSeq === undefined &&
    live.text && saved.text === live.text &&
    !snapshot.settledStreams?.some((entry) => entry.streamMessageId === live.messageId) &&
    snapshot.tasks.some((t) => !t.parentTaskId && t.runId === live.runId &&
      (t.status === 'fencing' || t.status === 'stopped')) &&
    messages.findLast((message) => message.role === 'user')?.runId === live.runId
  ) {
    messages.splice(-2, 2, { ...saved, runId: live.runId, streamingMessageId: live.messageId })
  }
  return messages
}

export class RuntimeStreamProjection {
  static readonly maxStreams = 64
  static readonly maxTextUnits = 512 * 1024
  private streams = new Map<string, Stream>()
  private settled = new Set<string>()
  private toolStreams = new Map<string, ToolStream>()
  private settledTools = new Set<string>()

  clear(): void {
    this.streams.clear()
    this.settled.clear()
    this.toolStreams.clear()
    this.settledTools.clear()
  }

  private bounded(): boolean {
    let size = 0
    for (const stream of this.streams.values()) {
      size += stream.prefix.length
      for (const text of stream.chunks.values()) size += text.length
    }
    for (const stream of this.toolStreams.values()) {
      size += stream.projection.argumentsText.length
      for (const chunk of stream.chunks.values()) size += chunk.argumentsDelta.length
    }
    return (
      this.streams.size + this.toolStreams.size <= RuntimeStreamProjection.maxStreams &&
      size <= RuntimeStreamProjection.maxTextUnits
    )
  }

  reconcile(snapshot: AgentRuntimeSnapshot): void {
    const messages = historyWithLiveMessages(snapshot)
    const present = new Set(messages.map((message) => message.streamingMessageId ?? message.messageId))
    for (const [id, stream] of this.streams)
      if (!present.has(id) && !stream.received) this.streams.delete(id)
    for (const entry of snapshot.settledStreams ?? []) {
      this.streams.delete(entry.streamMessageId)
      this.settled.add(entry.streamMessageId)
    }
    for (const message of messages) {
      const id = message.streamingMessageId ?? message.messageId
      if (message.completed) {
        this.streams.delete(id)
        this.settled.add(id)
        if (id !== message.messageId) {
          this.streams.delete(message.messageId)
          this.settled.add(message.messageId)
        }
        continue
      }
      if (!Number.isSafeInteger(message.streamChunkSeq) || message.streamChunkSeq! < 0) continue
      const previous = this.streams.get(id)
      if (previous && previous.sequence > message.streamChunkSeq!) continue
      const chunks = previous?.chunks ?? new Map<number, string>()
      for (const sequence of chunks.keys())
        if (sequence <= message.streamChunkSeq!) chunks.delete(sequence)
      this.streams.set(id, {
        id,
        runId: message.runId ?? previous?.runId ?? '',
        prefix: message.text,
        sequence: message.streamChunkSeq!,
        chunks,
        received: previous?.received ?? false,
      })
    }

    while (this.settled.size > 256) this.settled.delete(this.settled.values().next().value!)
    for (const projection of snapshot.toolArgumentStreams ?? []) {
      const key = toolKey(projection.streamMessageId, projection.toolCallId)
      if (this.settledTools.has(key)) continue
      const previous = this.toolStreams.get(key)
      if (previous && previous.projection.chunkSeq > projection.chunkSeq) continue
      const chunks = previous?.chunks ?? new Map()
      for (const sequence of chunks.keys())
        if (sequence <= projection.chunkSeq) chunks.delete(sequence)
      const stream = { projection: { ...projection }, chunks }
      this.drainTool(stream)
      this.toolStreams.set(key, stream)
    }
    for (const [key, stream] of this.toolStreams) {
      const tool = stream.projection
      const inHistory = snapshot.messages.some(
        (message) =>
          (!message.runId || message.runId === tool.runId) &&
          (message.toolCallId === tool.toolCallId ||
            message.toolCalls?.some((call) => call.toolCallId === tool.toolCallId)),
      )
      if (inHistory || this.settled.has(tool.streamMessageId)) {
        this.toolStreams.delete(key)
        this.settledTools.add(key)
      }
    }

    const ended = terminalRuns(snapshot)
    if (ended.size) {
      for (const [key, stream] of this.toolStreams)
        if (ended.has(stream.projection.runId)) {
          this.toolStreams.delete(key)
          this.settledTools.add(key)
        }
      for (const [id, stream] of this.streams) {
        if (!ended.has(stream.runId)) continue
        const represented = snapshot.messages.some(
          (message) => (message.streamingMessageId ?? message.messageId) === id,
        )
        const committed = snapshot.messages.some(
          (message) =>
            message.role === 'assistant' && message.completed && message.runId === stream.runId,
        )
        if (!represented && committed) {
          this.streams.delete(id)
          this.settled.add(id)
        } else stream.closed = true
      }
    }
    while (this.settledTools.size > 256)
      this.settledTools.delete(this.settledTools.values().next().value!)
    if (!this.bounded()) {
      this.streams.clear()
      this.toolStreams.clear()
    }
  }

  private drainTool(stream: ToolStream): void {
    const projection = stream.projection
    if (projection.status === 'complete') {
      stream.chunks.clear()
      return
    }
    while (stream.chunks.has(projection.chunkSeq + 1)) {
      const chunk = stream.chunks.get(++projection.chunkSeq)!
      projection.argumentsText += chunk.argumentsDelta
      projection.truncated ||= chunk.truncated
      if (chunk.toolName) projection.toolName = chunk.toolName
      stream.chunks.delete(projection.chunkSeq)
    }
  }

  private acceptTool(
    event: ToolUpdate,
    snapshot: AgentRuntimeSnapshot,
  ): 'accepted' | 'ignored' | 'replay' | 'overflow' {
    if (!Number.isSafeInteger(event.chunkSeq) || event.chunkSeq < 1) return 'ignored'
    const key = toolKey(event.streamMessageId, event.toolCallId)
    if (event.kind === 'settled') {
      if (event.outcome === 'committed') {

        const stream = this.toolStreams.get(key)
        if (stream) {
          stream.projection.status = 'complete'
          stream.chunks.clear()
        }
      } else {
        this.toolStreams.delete(key)
      }
      this.settledTools.add(key)
      while (this.settledTools.size > 256)
        this.settledTools.delete(this.settledTools.values().next().value!)
      return 'accepted'
    }
    if (
      this.settledTools.has(key) ||
      this.settled.has(event.streamMessageId) ||
      terminalRuns(snapshot).has(event.runId) ||
      snapshot.messages.some(
        (message) =>
          (!message.runId || message.runId === event.runId) &&
          (message.toolCallId === event.toolCallId ||
            message.toolCalls?.some((call) => call.toolCallId === event.toolCallId)),
      )
    )
      return 'ignored'
    let stream = this.toolStreams.get(key)
    if (!stream) {
      stream = {
        projection: {
          runId: event.runId,
          sessionId: event.sessionId,
          streamMessageId: event.streamMessageId,
          attemptId: event.attemptId,
          toolCallId: event.toolCallId,
          blockIndex: event.blockIndex,
          ...(event.toolName ? { toolName: event.toolName } : {}),
          chunkSeq: 0,
          argumentsText: '',
          status: 'streaming',
          truncated: false,
        },
        chunks: new Map(),
      }
      this.toolStreams.set(key, stream)
    }
    const projection = stream.projection
    if (projection.runId !== event.runId || projection.sessionId !== event.sessionId)
      return 'ignored'
    if (projection.status === 'complete' && event.kind === 'delta') return 'ignored'
    if (event.chunkSeq <= projection.chunkSeq || stream.chunks.has(event.chunkSeq)) return 'ignored'
    if (event.kind === 'complete') {
      projection.argumentsText = event.argumentsText
      projection.chunkSeq = event.chunkSeq
      projection.status = 'complete'
      projection.truncated = event.truncated
      if (event.toolName) projection.toolName = event.toolName
      stream.chunks.clear()
    } else {
      stream.chunks.set(event.chunkSeq, event)
      this.drainTool(stream)
    }
    if (stream.chunks.size > 64 || !this.bounded()) {
      this.toolStreams.clear()
      return 'overflow'
    }
    return stream.chunks.size ? 'replay' : 'accepted'
  }

  arguments(): AgentToolArgumentProjection[] {
    return [...this.toolStreams.values()].map((stream) => ({ ...stream.projection }))
  }

  accept(
    delta: Delta | ToolUpdate,
    snapshot: AgentRuntimeSnapshot,
  ): 'accepted' | 'ignored' | 'replay' | 'overflow' {
    if (delta.type === 'tool.arguments') return this.acceptTool(delta, snapshot)
    if (
      !Number.isSafeInteger(delta.chunkSeq) ||
      delta.chunkSeq < 0 ||
      this.settled.has(delta.messageId) ||
      this.streams.get(delta.messageId)?.closed ||
      terminalRuns(snapshot).has(delta.runId)
    )
      return 'ignored'
    let stream = this.streams.get(delta.messageId)
    if (!stream) {
      const message = (snapshot.messages as Message[]).find(
        (m) => m.messageId === delta.messageId || m.streamingMessageId === delta.messageId,
      )
      if (message?.completed) return 'ignored'

      if (message?.text && message.streamChunkSeq === undefined) return 'replay'
      const sequence = message?.streamChunkSeq ?? (delta.chunkSeq === 0 ? -1 : 0)
      stream = {
        id: delta.messageId,
        runId: delta.runId,
        prefix: message?.text ?? '',
        sequence,
        chunks: new Map(),
        received: false,
      }
      this.streams.set(delta.messageId, stream)
    }
    if (stream.runId && stream.runId !== delta.runId) return 'ignored'
    if (delta.chunkSeq <= stream.sequence || stream.chunks.has(delta.chunkSeq)) return 'ignored'
    stream.chunks.set(delta.chunkSeq, delta.text)
    stream.received = true
    while (stream.chunks.has(stream.sequence + 1)) {
      const next = stream.sequence + 1
      stream.prefix += stream.chunks.get(next)!
      stream.chunks.delete(next)
      stream.sequence = next
    }
    if (stream.chunks.size > 64 || !this.bounded()) {
      this.streams.clear()
      return 'overflow'
    }
    return stream.chunks.size ? 'replay' : 'accepted'
  }

  private text(stream: Stream): string {
    let text = stream.prefix
    let sequence = stream.sequence + 1
    while (stream.chunks.has(sequence)) text += stream.chunks.get(sequence++)!
    return text
  }

  messages(snapshot: AgentRuntimeSnapshot): AgentMessageProjection[] {
    const represented = new Set<string>()
    const ended = terminalRuns(snapshot)
    const messages = historyWithLiveMessages(snapshot).map((message) => {
      const id = message.streamingMessageId ?? message.messageId
      represented.add(id)
      represented.add(message.messageId)
      const stream = this.streams.get(id)
      if (message.completed) return message
      const text = stream ? this.text(stream) : message.text

      if (stream?.closed || (message.runId && ended.has(message.runId)))
        return { ...message, text, completed: true }
      return stream ? { ...message, text } : message
    })
    for (const [id, stream] of this.streams) {
      if (represented.has(id) || this.settled.has(id)) continue
      const text = this.text(stream)
      if (text)
        messages.push({
          messageId: id,
          role: 'assistant',
          text,
          completed: Boolean(stream.closed || ended.has(stream.runId)),
          runId: stream.runId,
        })
    }
    return messages
  }
}
