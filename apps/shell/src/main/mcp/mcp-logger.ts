import {
  closeSync,
  existsSync,
  openSync,
  readFileSync,
  readSync,
  statSync,
  appendFileSync,
  truncateSync,
  writeFileSync,
} from 'node:fs'

const MAX_BUFFER_LINES = 500

export const MCP_LOG_TAIL = 200

export function localTimestamp(date = new Date()): string {
  const pad = (value: number, width = 2): string => String(value).padStart(width, '0')
  return (
    `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())} ` +
    `${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}.` +
    `${pad(date.getMilliseconds(), 3)}`
  )
}

export class McpLogger {
  private readonly buffer: string[] = []

  constructor(readonly filePath: string) {

    try {
      writeFileSync(this.filePath, '', 'utf8')
    } catch {

    }
  }

  append(message: string): void {
    const line = `[${localTimestamp()}] ${message}`
    this.buffer.push(line)
    if (this.buffer.length > MAX_BUFFER_LINES) this.buffer.shift()
    try {
      appendFileSync(this.filePath, line + '\n', 'utf8')
    } catch {

    }
  }

  recent(limit = MCP_LOG_TAIL): string[] {
    try {
      if (existsSync(this.filePath)) {
        const raw = readTail(this.filePath, limit)
        if (raw.length > 0) return raw
      }
    } catch {
      // fall through to the ring buffer
    }
    return this.buffer.slice(-limit)
  }

  clear(): void {
    this.buffer.length = 0
    try {
      if (existsSync(this.filePath)) truncateSync(this.filePath, 0)
    } catch {

    }
  }

  ensureFile(): void {
    try {
      if (!existsSync(this.filePath)) writeFileSync(this.filePath, '', 'utf8')
    } catch {

    }
  }
}

function readTail(filePath: string, limit: number): string[] {
  const MAX_BYTES = 256 * 1024
  const { size } = statSync(filePath)
  if (size <= MAX_BYTES) return tailLines(readFileSync(filePath, 'utf8'), limit)

  const start = size - MAX_BYTES
  const fh = openSync(filePath, 'r')
  try {
    const buffer = Buffer.allocUnsafe(MAX_BYTES)
    const read = readSync(fh, buffer, 0, MAX_BYTES, start)
    let lines = buffer.subarray(0, read).toString('utf8').split('\n')

    lines = lines.slice(1)
    return lines.filter((l) => l.length > 0).slice(-limit)
  } finally {
    closeSync(fh)
  }
}

function tailLines(raw: string, limit: number): string[] {
  return raw
    .split('\n')
    .filter((l) => l.length > 0)
    .slice(-limit)
}
