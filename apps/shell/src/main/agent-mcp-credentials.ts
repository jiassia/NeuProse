import { createHash, randomUUID } from 'node:crypto'
import {
  closeSync,
  existsSync,
  fsyncSync,
  mkdirSync,
  openSync,
  readFileSync,
  renameSync,
  unlinkSync,
  writeFileSync,
} from 'node:fs'
import { join } from 'node:path'

export interface McpSecureStorage {
  isEncryptionAvailable(): boolean
  encryptString(value: string): Buffer
  decryptString(value: Buffer): string
  getSelectedStorageBackend?(): string
}
interface CredentialRecord {
  version: 1
  extensionId: string
  origin: string
  headers: Record<string, string>
}
const id = /^[A-Za-z0-9][A-Za-z0-9_.-]{0,127}$/
function originOf(endpoint: string): string {
  const url = new URL(endpoint)
  if (!['https:', 'http:'].includes(url.protocol) || url.username || url.password)
    throw new Error('MCP_CREDENTIALS_ENDPOINT_INVALID')
  return url.origin
}
function validateHeaders(input: unknown): asserts input is Record<string, string> {
  if (!input || typeof input !== 'object' || Array.isArray(input) || Object.keys(input).length > 32)
    throw new Error('MCP_CREDENTIALS_INVALID')
  for (const [name, value] of Object.entries(input))
    if (
      !/^[!#$%&'*+.^_`|~0-9A-Za-z-]+$/.test(name) ||
      /^(?:host|content-length|connection|transfer-encoding|proxy-.*)$/i.test(name) ||
      typeof value !== 'string' ||
      value.length > 32768 ||
      /[\r\n\0]/.test(value)
    )
      throw new Error('MCP_CREDENTIALS_INVALID')
  if (Buffer.byteLength(JSON.stringify(input)) > 64 * 1024)
    throw new Error('MCP_CREDENTIALS_INVALID')
}

export function createAgentMcpCredentials(userData: string, secureStorage: McpSecureStorage) {
  const root = join(userData, 'agent-mcp-credentials')
  function path(extensionId: string) {
    if (!id.test(extensionId)) throw new Error('MCP_CREDENTIALS_INVALID')
    return join(root, `${createHash('sha256').update(extensionId).digest('hex')}.bin`)
  }
  function available() {
    if (
      !secureStorage.isEncryptionAvailable() ||
      (process.platform === 'linux' && secureStorage.getSelectedStorageBackend?.() === 'basic_text')
    )
      throw new Error('MCP_CREDENTIALS_UNAVAILABLE')
  }
  function resolveHttpHeaders(extensionId: string, endpoint: string): Record<string, string> {
    const file = path(extensionId)
    if (!existsSync(file)) return {}
    available()
    const bytes = readFileSync(file)
    if (!bytes.length || bytes.length > 128 * 1024) throw new Error('MCP_CREDENTIALS_UNAVAILABLE')
    let record: CredentialRecord
    try {
      record = JSON.parse(secureStorage.decryptString(bytes)) as CredentialRecord
    } catch {
      throw new Error('MCP_CREDENTIALS_UNAVAILABLE')
    }
    if (
      record.version !== 1 ||
      record.extensionId !== extensionId ||
      record.origin !== originOf(endpoint)
    )
      throw new Error('MCP_CREDENTIALS_ENDPOINT_MISMATCH')
    validateHeaders(record.headers)
    return { ...record.headers }
  }

  function storeHttpHeaders(
    extensionId: string,
    endpoint: string,
    headers: Record<string, string>,
  ): void {
    const file = path(extensionId),
      origin = originOf(endpoint)
    validateHeaders(headers)
    available()
    const bytes = secureStorage.encryptString(
      JSON.stringify({ version: 1, extensionId, origin, headers } satisfies CredentialRecord),
    )
    mkdirSync(root, { recursive: true, mode: 0o700 })
    const temporary = `${file}.${randomUUID()}.tmp`,
      fd = openSync(temporary, 'wx', 0o600)
    try {
      writeFileSync(fd, bytes)
      fsyncSync(fd)
    } finally {
      closeSync(fd)
    }
    renameSync(temporary, file)
  }
  function setBearerToken(extensionId: string, endpoint: string, token: string) {
    if (typeof token !== 'string' || !token || token.length > 16384 || /\s|\0/.test(token))
      throw new Error('MCP_CREDENTIALS_INVALID')
    storeHttpHeaders(extensionId, endpoint, { Authorization: `Bearer ${token}` })
  }
  function clear(extensionId: string) {
    const file = path(extensionId)
    if (existsSync(file)) unlinkSync(file)
  }
  const has = (extensionId: string) => existsSync(path(extensionId))
  return { resolveHttpHeaders, setBearerToken, clear, has }
}
