import { createHash } from 'node:crypto'
import type { RuntimeToolDefinition } from './types'

export function toolCatalogDigest(tools: readonly RuntimeToolDefinition[]): string {
  const entries = tools.map(({name, description, inputSchema, effect, catalogVersion, childAccess, imageOutput, sandboxRunner, steps, entryRuntime, scriptSha256}) => ({
    name, description, inputSchema, effect, catalogVersion, childAccess, imageOutput,
    sandboxRunner, steps, entryRuntime, scriptSha256,
  })).sort((a, b) => a.name.localeCompare(b.name))
  return createHash('sha256').update(JSON.stringify(entries)).digest('hex')
}

export function reverseRpcErrorMessage(error: unknown, redact: (message: string) => string): string {
  const rawCode = error && typeof error === 'object' && 'code' in error ? error.code : undefined
  const message = error instanceof Error && error.message.trim() ? error.message : 'Host operation failed'
  const prefix = /^([A-Z][A-Z0-9_]+):\s*([\s\S]*)$/.exec(message)
  const code = typeof rawCode === 'string' && /^[A-Z][A-Z0-9_]+$/.test(rawCode) ? rawCode : prefix?.[1]
  const detail = prefix && prefix[1] === code ? prefix[2] ?? '' : message
  const revision = code === 'REVISION_CONFLICT' && error && typeof error === 'object' && 'currentRevision' in error
    && typeof error.currentRevision === 'string' && error.currentRevision.length <= 512 ? error.currentRevision : undefined
  const safeDetail = redact(revision ? `${detail}; currentRevision=${revision}` : detail)
  return code ? `${code}: ${safeDetail}` : safeDetail
}
