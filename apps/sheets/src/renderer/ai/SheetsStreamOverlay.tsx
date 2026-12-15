import { extractStreamingJsonString, type AgentToolArgumentProjection } from '@neuprose/ui'
import type { CellFormatPatch } from '@neuprose/xlsx-gateway/domain/workbook-dsl'

export type SheetsStreamOp =
  | {
      readonly kind: 'cell'
      readonly key: string
      readonly mode: 'literal' | 'formula' | 'clear-content'
      readonly row: number
      readonly column: number
      readonly value: unknown
      readonly formula?: string
    }
  | {
      readonly kind: 'format'
      readonly key: string
      readonly sheetId?: string
      readonly rowStart: number
      readonly rowEnd: number
      readonly columnStart: number
      readonly columnEnd: number
      readonly format: CellFormatPatch
    }

export interface SheetsStreamOpsState {
  readonly callId: string
  readonly toolName: string
  readonly summary?: string
  readonly ops: readonly SheetsStreamOp[]
}

let currentStreamOps: SheetsStreamOpsState | null = null
const streamListeners = new Set<(state: SheetsStreamOpsState | null) => void>()

const SHEETS_STREAM_TOOLS = new Set(['patch_cells', 'format_cells', 'propose_operations'])

function normalizeToolName(raw: string | undefined): string {
  const lower = (raw ?? '').toLowerCase()
  const idx = lower.lastIndexOf(':')
  return idx >= 0 ? lower.slice(idx + 1) : lower
}

function scanClosedJsonObjects(raw: string): Record<string, unknown>[] {
  const objects: Record<string, unknown>[] = []
  let inString = false
  let escaped = false
  let braceDepth = 0
  let objStart = -1

  for (let i = 0; i < raw.length; i += 1) {
    const ch = raw[i]!
    if (inString) {
      if (escaped) {
        escaped = false
      } else if (ch === '\\') {
        escaped = true
      } else if (ch === '"') {
        inString = false
      }
      continue
    }
    if (ch === '"') {
      inString = true
      continue
    }
    if (ch === '{') {
      if (braceDepth === 1 && objStart === -1) {
        objStart = i
      }
      braceDepth += 1
    } else if (ch === '}') {
      braceDepth = Math.max(0, braceDepth - 1)
      if (objStart >= 0 && braceDepth === 1) {
        const slice = raw.slice(objStart, i + 1)
        try {
          const parsed = JSON.parse(slice)
          if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
            objects.push(parsed as Record<string, unknown>)
          }
        } catch {

        }
        objStart = -1
      }
    }
  }
  return objects
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return Boolean(value) && typeof value === 'object' && !Array.isArray(value)
}

function asBounds(obj: Record<string, unknown>): {
  rowStart: number
  rowEnd: number
  columnStart: number
  columnEnd: number
} | null {
  const { rowStart, rowEnd, columnStart, columnEnd } = obj
  if (
    typeof rowStart === 'number' &&
    typeof rowEnd === 'number' &&
    typeof columnStart === 'number' &&
    typeof columnEnd === 'number' &&
    rowEnd > rowStart &&
    columnEnd > columnStart
  ) {
    return { rowStart, rowEnd, columnStart, columnEnd }
  }
  return null
}

function latestSheetsStream(streams: readonly AgentToolArgumentProjection[]) {
  for (let i = streams.length - 1; i >= 0; i -= 1) {
    const candidate = streams[i]!
    if (candidate.status !== 'streaming') continue
    if (SHEETS_STREAM_TOOLS.has(normalizeToolName(candidate.toolName))) return candidate
  }
  return null
}

export function extractSheetsStreamOps(
  streams: readonly AgentToolArgumentProjection[],
): SheetsStreamOpsState | null {
  const activeStream = latestSheetsStream(streams)
  return activeStream ? parseSheetsStream(activeStream) : null
}

function parseSheetsStream(activeStream: AgentToolArgumentProjection): SheetsStreamOpsState {
  const toolName = normalizeToolName(activeStream.toolName)
  const raw = activeStream.argumentsText
  const summary = extractStreamingJsonString(raw, ['summary'])?.value
  const sheetId = extractStreamingJsonString(raw, ['sheetId'])?.value
  const ops: SheetsStreamOp[] = []
  const objects = scanClosedJsonObjects(raw)

  if (toolName === 'format_cells') {
    for (let i = 0; i < objects.length; i += 1) {
      const obj = objects[i]!

      const bounds = asBounds(obj)
      if (bounds && isRecord(obj.format)) {
        ops.push({
          kind: 'format',
          key: `fmt:${i}:${bounds.rowStart}:${bounds.columnStart}:${bounds.rowEnd}:${bounds.columnEnd}`,
          ...(typeof obj.sheetId === 'string' ? { sheetId: obj.sheetId } : sheetId ? { sheetId } : {}),
          ...bounds,
          format: obj.format as CellFormatPatch,
        })
      }
    }

    if (ops.length === 0) {
      try {
        const whole = JSON.parse(raw) as Record<string, unknown>
        if (isRecord(whole.range) && isRecord(whole.format)) {
          const bounds = asBounds(whole.range)
          if (bounds) {
            ops.push({
              kind: 'format',
              key: `fmt:single:${bounds.rowStart}:${bounds.columnStart}`,
              ...(typeof whole.range.sheetId === 'string' ? { sheetId: whole.range.sheetId } : {}),
              ...bounds,
              format: whole.format as CellFormatPatch,
            })
          }
        }
      } catch {

      }
    }
  } else {
    for (let i = 0; i < objects.length; i += 1) {
      const obj = objects[i]!
      if (typeof obj.row === 'number' && typeof obj.column === 'number') {
        if (typeof obj.formula === 'string') {
          ops.push({
            kind: 'cell',
            key: `cell:${i}:${obj.row}:${obj.column}`,
            mode: 'formula',
            row: obj.row,
            column: obj.column,
            value: null,
            formula: obj.formula,
          })
        } else if (obj.mode === 'clear-content') {
          ops.push({
            kind: 'cell',
            key: `cell:${i}:${obj.row}:${obj.column}`,
            mode: 'clear-content',
            row: obj.row,
            column: obj.column,
            value: null,
          })
        } else if ('value' in obj) {
          ops.push({
            kind: 'cell',
            key: `cell:${i}:${obj.row}:${obj.column}`,
            mode: 'literal',
            row: obj.row,
            column: obj.column,
            value: obj.value ?? null,
          })
        }
      }
    }
  }

  return {
    callId: activeStream.toolCallId,
    toolName,
    ...(summary ? { summary } : {}),
    ops,
  }
}

let lastArguments = ''

export function publishSheetsStreams(streams: readonly AgentToolArgumentProjection[]): void {
  const active = latestSheetsStream(streams)
  const raw = active?.argumentsText ?? ''
  // Only closed objects contribute to the pending count. A partial value cannot add one.
  if (
    active && currentStreamOps &&
    active.toolCallId === currentStreamOps.callId &&
    normalizeToolName(active.toolName) === currentStreamOps.toolName &&
    raw.startsWith(lastArguments) && !raw.includes('}', lastArguments.length)
  ) {
    lastArguments = raw
    return
  }
  lastArguments = raw
  const next = active ? parseSheetsStream(active) : null
  if (
    next?.callId === currentStreamOps?.callId &&
    next?.toolName === currentStreamOps?.toolName &&
    next?.ops.length === currentStreamOps?.ops.length
  ) {
    return
  }
  currentStreamOps = next
  for (const listener of streamListeners) listener(next)
}

export function subscribeSheetsStreamOps(
  listener: (state: SheetsStreamOpsState | null) => void,
): () => void {
  streamListeners.add(listener)
  listener(currentStreamOps)
  return () => {
    streamListeners.delete(listener)
  }
}

// Tool arguments are provisional. Preview progress without mutating the workbook.
export function pendingSheetsChangeCount() {
  return currentStreamOps?.ops.length ?? 0
}

export function SheetsStreamOverlay(): null {
  return null
}
