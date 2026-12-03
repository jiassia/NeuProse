import { createHash, randomUUID } from 'node:crypto'
import {
  closeSync,
  existsSync,
  fsyncSync,
  mkdirSync,
  openSync,
  readFileSync,
  renameSync,
  writeFileSync,
} from 'node:fs'
import { join } from 'node:path'
import type {
  AgentWorkspaceBinding,
  AgentWorkspaceGuard,
  AgentWorkspaceResult,
} from './agent-workspace-wire'
import type { AgentCheckpointScope } from './agent-workspace-checkpoint'

export interface AgentWorkspaceOperationRecord {
  operationId: string
  canonical: string
  binding: AgentWorkspaceBinding
  guard: AgentWorkspaceGuard
  state: 'intent' | 'committed' | 'unknown' | 'rejected'

  scope?: AgentCheckpointScope
  result?: AgentWorkspaceResult
  error?: string
}
export interface AgentWorkspaceJournal {
  get(operationId: string): AgentWorkspaceOperationRecord | undefined

  put(record: AgentWorkspaceOperationRecord): void
}

export class AgentWorkspaceFileJournal implements AgentWorkspaceJournal {
  constructor(private readonly directory: string) {
    mkdirSync(directory, { recursive: true })
  }
  private path(operationId: string): string {
    return join(this.directory, `${createHash('sha256').update(operationId).digest('hex')}.json`)
  }
  get(operationId: string): AgentWorkspaceOperationRecord | undefined {
    const path = this.path(operationId)
    if (!existsSync(path)) return undefined
    const record = JSON.parse(readFileSync(path, 'utf8')) as AgentWorkspaceOperationRecord
    if (
      record.operationId !== operationId ||
      !['intent', 'committed', 'unknown', 'rejected'].includes(record.state)
    )
      throw new Error('RECEIPT_UNAVAILABLE: invalid operation journal')
    return record
  }
  put(record: AgentWorkspaceOperationRecord): void {
    const bytes = JSON.stringify(record)
    if (Buffer.byteLength(bytes) > 16 * 1024 * 1024)
      throw new Error('PAYLOAD_LIMIT: operation record exceeds 16 MiB')
    const path = this.path(record.operationId)
    const temp = `${path}.${randomUUID()}.tmp`
    const fd = openSync(temp, 'wx', 0o600)
    try {
      writeFileSync(fd, bytes)
      fsyncSync(fd)
    } finally {
      closeSync(fd)
    }
    renameSync(temp, path)
  }
}

export function canonicalWorkspaceInput(input: unknown): string {
  let count = 0
  const canonical = (value: unknown, depth: number): string => {
    if (++count > 100_000 || depth > 48)
      throw new Error('PAYLOAD_LIMIT: operation JSON is too large or deep')
    if (value === null || typeof value === 'string' || typeof value === 'boolean')
      return JSON.stringify(value)
    if (typeof value === 'number' && Number.isFinite(value)) return JSON.stringify(value)
    if (Array.isArray(value))
      return `[${value.map((item) => canonical(item, depth + 1)).join(',')}]`
    if (
      value &&
      typeof value === 'object' &&
      (Object.getPrototypeOf(value) === Object.prototype || Object.getPrototypeOf(value) === null)
    )
      return `{${Object.keys(value)
        .sort()
        .map(
          (key) =>
            `${JSON.stringify(key)}:${canonical((value as Record<string, unknown>)[key], depth + 1)}`,
        )
        .join(',')}}`
    throw new Error('INVALID_ARGUMENT: operation accepts only finite JSON values')
  }
  const result = canonical(input, 0)
  if (Buffer.byteLength(result) > 8 * 1024 * 1024)
    throw new Error('PAYLOAD_LIMIT: operation JSON exceeds 8 MiB')
  return result
}
