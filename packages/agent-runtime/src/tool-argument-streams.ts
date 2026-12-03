import { Buffer } from 'node:buffer'
import type { RuntimeToolArgumentEvent } from './types'
import type { AgentToolArgumentProjection } from './ui-contracts'

interface Identity {
  runId: string
  sessionId: string
  streamMessageId: string
  attemptId: string
}
interface CallState {
  identity: Identity
  blockIndex: number
  toolCallId?: string
  toolName?: string
  chunkSeq: number
  argumentsText: string
  bytes: number
  status: 'streaming' | 'complete'
  truncated: boolean
  overflowed: boolean
}

const present = (value: string) => typeof value === 'string' && value.trim().length > 0
const bytePrefix = (value: string, maximum: number): { text: string; bytes: number; truncated: boolean } => {
  let text = '', bytes = 0
  for (const character of value) {
    const size = Buffer.byteLength(character, 'utf8')
    if (bytes + size > maximum) return { text, bytes, truncated: true }
    text += character
    bytes += size
  }
  return { text, bytes, truncated: false }
}

export class RuntimeToolArgumentStreams {
  private readonly calls = new Map<string, CallState>()
  private totalBytes = 0
  private readonly maxCalls: number
  private readonly maxCallBytes: number
  private readonly maxTotalBytes: number

  constructor(options: { maxCalls?: number; maxCallBytes?: number; maxTotalBytes?: number } = {}) {
    this.maxCalls = options.maxCalls ?? 64
    this.maxCallBytes = options.maxCallBytes ?? 256 * 1024
    this.maxTotalBytes = options.maxTotalBytes ?? 2 * 1024 * 1024
    for (const limit of [this.maxCalls, this.maxCallBytes, this.maxTotalBytes])
      if (!Number.isSafeInteger(limit) || limit < 0) throw new RangeError('Tool argument limits must be nonnegative integers')
  }

  private call(identity: Identity, index: number, id: string, name?: string): CallState | undefined {
    if (!Number.isSafeInteger(index) || index < 0 || [identity.runId, identity.sessionId, identity.streamMessageId, identity.attemptId].some(value => !present(value)||value.length>2048) || (typeof id==='string'&&id.length>512)) return
    const key = JSON.stringify([identity.runId, identity.sessionId, identity.streamMessageId, identity.attemptId, index])
    let call = this.calls.get(key)
    if (!call) {
      if (this.calls.size >= this.maxCalls) return
      call = { identity: { runId: identity.runId, sessionId: identity.sessionId, streamMessageId: identity.streamMessageId, attemptId: identity.attemptId }, blockIndex: index, chunkSeq: 0, argumentsText: '', bytes: 0, status: 'streaming', truncated: false, overflowed: false }
      this.calls.set(key, call)
    }
    if (present(id)) {
      if (call.toolCallId && call.toolCallId !== id) return
      call.toolCallId = id
    }
    if (name && present(name) && name.length<=256) call.toolName = name
    return call
  }

  private eventIdentity(call: CallState) {
    return { ...call.identity, toolCallId: call.toolCallId!, blockIndex: call.blockIndex,
      ...(call.toolName ? { toolName: call.toolName } : {}), chunkSeq: ++call.chunkSeq }
  }

  delta(identity: Identity, chunk: { index: number; id: string; name?: string; argumentsDelta: string }): RuntimeToolArgumentEvent | undefined {
    const call = this.call(identity, chunk.index, chunk.id, chunk.name)
    if (!call) return
    if (!call.toolCallId) { call.truncated = true; return }
    if (call.status === 'complete') return
    const available = Math.max(0, Math.min(this.maxCallBytes - call.bytes, this.maxTotalBytes - this.totalBytes))
    const prefix = bytePrefix(chunk.argumentsDelta, call.overflowed ? 0 : available)
    call.argumentsText += prefix.text
    call.bytes += prefix.bytes
    this.totalBytes += prefix.bytes
    call.truncated ||= prefix.truncated
    call.overflowed ||= prefix.truncated
    return { ...this.eventIdentity(call), kind: 'delta', argumentsDelta: prefix.text, truncated: call.truncated }
  }

  complete(identity: Identity, chunk: { index: number; block: { type: 'tool-call'; id: string; name: string; arguments: string } }): RuntimeToolArgumentEvent | undefined {
    const call = this.call(identity, chunk.index, chunk.block.id, chunk.block.name)
    if (!call) return
    if (!call.toolCallId) { call.truncated = true; return }
    const available = Math.max(0, Math.min(this.maxCallBytes, this.maxTotalBytes - (this.totalBytes - call.bytes)))
    const prefix = bytePrefix(chunk.block.arguments, available)
    this.totalBytes += prefix.bytes - call.bytes
    call.argumentsText = prefix.text
    call.bytes = prefix.bytes
    call.status = 'complete'
    call.truncated = prefix.truncated
    call.overflowed = prefix.truncated
    return { ...this.eventIdentity(call), kind: 'complete', argumentsText: prefix.text, truncated: prefix.truncated }
  }

  settle(streamMessageId: string, outcome: 'committed' | 'abandoned', committedMessageId?: string): RuntimeToolArgumentEvent[] {
    const events: RuntimeToolArgumentEvent[] = []
    for (const [key, call] of this.calls) {
      if (call.identity.streamMessageId !== streamMessageId) continue
      if (call.toolCallId) events.push({ ...this.eventIdentity(call), kind: 'settled', outcome,
        ...(present(committedMessageId ?? '') ? { committedMessageId } : {}) })
      this.totalBytes -= call.bytes
      this.calls.delete(key)
    }
    return events
  }

  snapshot(): AgentToolArgumentProjection[] {
    return [...this.calls.values()].filter(call => call.toolCallId).map(call => ({ ...call.identity,
      toolCallId: call.toolCallId!, blockIndex: call.blockIndex, ...(call.toolName ? { toolName: call.toolName } : {}),
      chunkSeq: call.chunkSeq, argumentsText: call.argumentsText, status: call.status, truncated: call.truncated }))
  }

  clearSessions(ids: ReadonlySet<string>): void {
    for (const [key, call] of this.calls) if (ids.has(call.identity.sessionId)) {
      this.totalBytes -= call.bytes
      this.calls.delete(key)
    }
  }

  clear(): void { this.calls.clear(); this.totalBytes = 0 }
}
