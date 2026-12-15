import { createHash } from 'node:crypto'
import { serialize, deserialize } from 'node:v8'
import { mkdir, open, readFile, link, stat, unlink, readdir } from 'node:fs/promises'
import { join } from 'node:path'
import {
  canonicalNativeFingerprint,
  type AgentNativeCheckpointEnvelope,
  type AgentNativeCheckpointReceipt,
} from './agent-workspace-checkpoint-wire'
import type {
  AgentWorkspaceBinding,
  AgentWorkspaceGuard,
  AgentWorkspaceResult,
} from './agent-workspace-wire'

export interface AgentCheckpointScope {
  accountScope: string
  documentId: string
  workspaceId: string
  conversationId: string
}
export interface AgentCheckpointPersistence {
  scope: AgentCheckpointScope
  binding: AgentWorkspaceBinding
  guard: AgentWorkspaceGuard
  canonical: string
  result: AgentWorkspaceResult
  nativeCheckpoint: AgentNativeCheckpointEnvelope
}
interface StoredPayload extends AgentCheckpointPersistence {
  schemaVersion: 1
}
interface Manifest {
  schemaVersion: 1
  codec: 'node-v8'
  serializerVersion: string
  architecture: string
  scope: AgentCheckpointScope
  binding: AgentWorkspaceBinding
  canonicalHash: string
  receipt: AgentNativeCheckpointReceipt
  byteLength: number
  blobHash: string
  createdAt: string
}
export type AgentCheckpointFault =
  'before-blob-write' | 'after-blob-write' | 'before-manifest-write' | 'after-manifest-write'
export interface AgentCheckpointOptions {
  maxBytes?: number
  fault?: (stage: AgentCheckpointFault) => void | Promise<void>
}
export interface AgentCheckpointLoaded {
  receipt: AgentNativeCheckpointReceipt
  capture: AgentNativeCheckpointEnvelope
  result: AgentWorkspaceResult
  scope: AgentCheckpointScope
  binding: AgentWorkspaceBinding
  canonical: string
}
export interface AgentCheckpointSummary {
  checkpointId: string
  operationId: string
  runId: string
  revision: string
  previousRevision: string
  adapterVersion: string
  createdAt: string
  components: string[]
}
const sha = (data: string | Uint8Array) => createHash('sha256').update(data).digest('hex')
const copy = <T>(value: T): T => structuredClone(value)
const scopeKey = (scope: AgentCheckpointScope) =>
  JSON.stringify([scope.accountScope, scope.documentId, scope.workspaceId, scope.conversationId])
function boundedText(value: unknown, label: string, max = 512): asserts value is string {
  if (typeof value !== 'string' || !value || value.length > max || value.includes('\0'))
    throw new Error(`CHECKPOINT_INVALID: invalid ${label}`)
}
function validateScope(scope: AgentCheckpointScope) {
  for (const field of ['accountScope', 'documentId', 'workspaceId', 'conversationId'] as const)
    boundedText(scope?.[field], field)
}
export const nativeFingerprintHash = (value: unknown) => sha(canonicalNativeFingerprint(value))

export class AgentWorkspaceCheckpointStore {
  private readonly pending = new Map<
    string,
    { digest: string; promise: Promise<AgentNativeCheckpointReceipt> }
  >()
  private readonly maxBytes: number
  constructor(
    readonly directory: string,
    private readonly options: AgentCheckpointOptions = {},
  ) {
    this.maxBytes = options.maxBytes ?? 512 * 1024 * 1024
    if (!Number.isSafeInteger(this.maxBytes) || this.maxBytes < 1024)
      throw new Error('CHECKPOINT_INVALID: invalid checkpoint byte budget')
  }
  private operationId(scope: AgentCheckpointScope, operationId: string) {
    validateScope(scope)
    boundedText(operationId, 'operationId', 1024)
    return `native-checkpoint:${sha(JSON.stringify([scopeKey(scope), operationId]))}`
  }
  private suffix(checkpointId: string) {
    if (!/^native-checkpoint:[a-f0-9]{64}$/.test(checkpointId))
      throw new Error('CHECKPOINT_UNKNOWN: invalid native checkpoint identity')
    return checkpointId.slice('native-checkpoint:'.length)
  }
  private manifestPath(checkpointId: string) {
    return join(this.directory, `${this.suffix(checkpointId)}.checkpoint.json`)
  }
  private blobPath(hash: string) {
    if (!/^[a-f0-9]{64}$/.test(hash)) throw new Error('CHECKPOINT_CORRUPT: invalid blob hash')
    return join(this.directory, `${hash}.native`)
  }
  private async manifest(
    scope: AgentCheckpointScope,
    checkpointId: string,
  ): Promise<Manifest | undefined> {
    validateScope(scope)
    let bytes: Buffer
    try {
      const path = this.manifestPath(checkpointId)
      if ((await stat(path)).size > 128 * 1024)
        throw new Error('CHECKPOINT_CORRUPT: manifest exceeds size budget')
      bytes = await readFile(path)
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === 'ENOENT') return undefined
      throw error
    }
    const manifest = JSON.parse(bytes.toString('utf8')) as Manifest
    if (
      manifest.schemaVersion !== 1 ||
      manifest.codec !== 'node-v8' ||
      manifest.receipt?.checkpointId !== checkpointId ||
      !Number.isSafeInteger(manifest.byteLength) ||
      manifest.byteLength < 1 ||
      manifest.byteLength > this.maxBytes ||
      manifest.receipt.durability !== 'native-checkpoint'
    )
      throw new Error('CHECKPOINT_CORRUPT: invalid native checkpoint manifest')
    if (scopeKey(manifest.scope) !== scopeKey(scope))
      throw new Error(
        'CAPABILITY_DENIED: native checkpoint belongs to another document or conversation',
      )
    return manifest
  }
  persist(input: AgentCheckpointPersistence): Promise<AgentNativeCheckpointReceipt> {
    validateScope(input.scope)
    const capture = input.nativeCheckpoint
    if (
      !capture ||
      capture.schemaVersion !== 1 ||
      capture.complete !== true ||
      capture.kind !== input.binding.kind ||
      input.scope.documentId !== input.binding.documentId ||
      input.scope.workspaceId !== input.binding.workspaceId ||
      capture.revision !== input.result.revision ||
      capture.previousRevision !== input.guard.expectedRevision
    )
      throw new Error(
        'CHECKPOINT_INVALID: native capture does not match the admitted authority revision',
      )
    boundedText(capture.adapterVersion, 'adapterVersion', 128)
    boundedText(capture.revision, 'revision')
    boundedText(capture.previousRevision, 'previousRevision')
    boundedText(input.guard.runId, 'runId')
    boundedText(input.guard.operationId, 'operationId', 1024)
    if (
      !Array.isArray(capture.components) ||
      !capture.components.length ||
      capture.components.length > 128 ||
      new Set(capture.components).size !== capture.components.length ||
      capture.components.some(
        (component) => typeof component !== 'string' || !component || component.length > 128,
      )
    )
      throw new Error('CHECKPOINT_INVALID: native component manifest is incomplete')
    const payload: StoredPayload = copy({
      ...input,
      result: { revision: input.result.revision, value: input.result.value },
      schemaVersion: 1,
    })
    const bytes = serialize(payload)
    if (bytes.length > this.maxBytes)
      throw new Error('CHECKPOINT_LIMIT: complete native checkpoint exceeds byte budget')
    const checkpointId = this.operationId(input.scope, input.guard.operationId),
      blobHash = sha(bytes)
    const beforeFingerprint = nativeFingerprintHash(capture.beforeFingerprint),
      afterFingerprint = nativeFingerprintHash(capture.afterFingerprint)
    const digest = sha(
      JSON.stringify([blobHash, sha(input.canonical), beforeFingerprint, afterFingerprint]),
    )
    const pending = this.pending.get(checkpointId)
    if (pending) {
      if (pending.digest !== digest)
        throw new Error('IDEMPOTENCY_MISMATCH: native checkpoint operation changed')
      return pending.promise.then(copy)
    }
    const receipt: AgentNativeCheckpointReceipt = {
      checkpointId,
      operationId: input.guard.operationId,
      runId: input.guard.runId,
      revision: capture.revision,
      previousRevision: capture.previousRevision,
      adapterVersion: capture.adapterVersion,
      nativeStateHash: blobHash,
      beforeFingerprint,
      afterFingerprint,
      components: [...capture.components],
      durability: 'native-checkpoint',
    }
    const commit = async () => {
      await mkdir(this.directory, { recursive: true })
      const existing = await this.manifest(input.scope, checkpointId)
      if (existing) {
        if (
          existing.blobHash !== blobHash ||
          existing.canonicalHash !== sha(input.canonical) ||
          existing.receipt.beforeFingerprint !== beforeFingerprint ||
          existing.receipt.afterFingerprint !== afterFingerprint
        )
          throw new Error('IDEMPOTENCY_MISMATCH: native checkpoint operation changed')
        await this.get(input.scope, checkpointId)
        return existing.receipt
      }
      await this.options.fault?.('before-blob-write')
      await this.writeImmutable(this.blobPath(blobHash), bytes)
      await this.options.fault?.('after-blob-write')
      const manifest: Manifest = {
        schemaVersion: 1,
        codec: 'node-v8',
        serializerVersion: process.versions.v8,
        architecture: process.arch,
        scope: copy(input.scope),
        binding: copy(input.binding),
        canonicalHash: sha(input.canonical),
        receipt,
        byteLength: bytes.length,
        blobHash,
        createdAt: new Date().toISOString(),
      }
      await this.options.fault?.('before-manifest-write')
      await this.writeImmutable(
        this.manifestPath(checkpointId),
        Buffer.from(JSON.stringify(manifest)),
      )
      await this.options.fault?.('after-manifest-write')
      return receipt
    }
    const promise = commit().then(copy)
    this.pending.set(checkpointId, { digest, promise })
    void promise
      .finally(() => {
        if (this.pending.get(checkpointId)?.promise === promise) this.pending.delete(checkpointId)
      })
      .catch(() => undefined)
    return promise
  }
  private async writeImmutable(path: string, bytes: Uint8Array) {
    const temporary = `${path}.${process.pid}.${Date.now()}.${Math.random().toString(16).slice(2)}.tmp`
    const handle = await open(temporary, 'wx', 0o600)
    try {
      await handle.writeFile(bytes)
      await handle.sync()
    } finally {
      await handle.close()
    }
    try {

      try {
        await link(temporary, path)
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== 'EEXIST') throw error
        const current = await readFile(path)
        if (sha(current) !== sha(bytes))
          throw new Error('IDEMPOTENCY_MISMATCH: immutable checkpoint bytes conflict', { cause: error })
      }
      await unlink(temporary)
    } catch (error) {
      await unlink(temporary).catch(() => undefined)
      throw error
    }
  }
  async get(scope: AgentCheckpointScope, checkpointId: string): Promise<AgentCheckpointLoaded> {
    const manifest = await this.manifest(scope, checkpointId)
    if (!manifest) throw new Error('CHECKPOINT_UNKNOWN: no durable native checkpoint exists')
    if (
      manifest.serializerVersion !== process.versions.v8 ||
      manifest.architecture !== process.arch
    )
      throw new Error(
        'CHECKPOINT_VERSION_UNSUPPORTED: checkpoint serializer needs an explicit tested migration',
      )
    const path = this.blobPath(manifest.blobHash)
    if ((await stat(path)).size !== manifest.byteLength)
      throw new Error('CHECKPOINT_CORRUPT: native blob length changed')
    const bytes = await readFile(path)
    if (sha(bytes) !== manifest.blobHash)
      throw new Error('CHECKPOINT_CORRUPT: native blob hash changed')
    const payload = deserialize(bytes) as StoredPayload
    if (
      payload.schemaVersion !== 1 ||
      scopeKey(payload.scope) !== scopeKey(scope) ||
      payload.guard.operationId !== manifest.receipt.operationId ||
      payload.nativeCheckpoint.revision !== manifest.receipt.revision ||
      payload.binding.documentId !== manifest.binding.documentId ||
      payload.binding.workspaceId !== manifest.binding.workspaceId ||
      sha(payload.canonical) !== manifest.canonicalHash ||
      nativeFingerprintHash(payload.nativeCheckpoint.beforeFingerprint) !==
        manifest.receipt.beforeFingerprint ||
      nativeFingerprintHash(payload.nativeCheckpoint.afterFingerprint) !==
        manifest.receipt.afterFingerprint
    )
      throw new Error('CHECKPOINT_CORRUPT: native checkpoint linkage changed')
    return copy({
      receipt: manifest.receipt,
      capture: payload.nativeCheckpoint,
      result: payload.result,
      scope: payload.scope,
      binding: payload.binding,
      canonical: payload.canonical,
    })
  }
  async findOperation(
    scope: AgentCheckpointScope,
    operationId: string,
  ): Promise<AgentCheckpointLoaded | undefined> {
    const id = this.operationId(scope, operationId)
    if (!(await this.manifest(scope, id))) return undefined
    return this.get(scope, id)
  }

  async list(scope: AgentCheckpointScope): Promise<AgentCheckpointSummary[]> {
    validateScope(scope)
    let files: string[]
    try { files = await readdir(this.directory) }
    catch (error) {
      if ((error as NodeJS.ErrnoException).code === 'ENOENT') return []
      throw error
    }
    const results: AgentCheckpointSummary[] = []
    for (const file of files) {
      const match = /^([a-f0-9]{64})\.checkpoint\.json$/.exec(file)
      if (!match) continue
      try {
        const manifest = await this.manifest(scope, `native-checkpoint:${match[1]}`)
        if (!manifest) continue
        const receipt = manifest.receipt
        results.push({ checkpointId: receipt.checkpointId, operationId: receipt.operationId,
          runId: receipt.runId, revision: receipt.revision, previousRevision: receipt.previousRevision,
          adapterVersion: receipt.adapterVersion, createdAt: manifest.createdAt,
          components: [...receipt.components] })
      } catch (error) {
        if (!(error instanceof Error) || !error.message.startsWith('CAPABILITY_DENIED')) throw error
      }
    }
    return results.sort((a, b) => b.createdAt.localeCompare(a.createdAt) || a.checkpointId.localeCompare(b.checkpointId))
  }
  async inspect(
    scope: AgentCheckpointScope,
    checkpointId: string,
    current: { adapterVersion: string; fingerprint: unknown; revision: string },
  ): Promise<{
    status: 'already-applied' | 'base-matches' | 'conflict' | 'unsupported' | 'unknown'
    receipt?: AgentNativeCheckpointReceipt
    currentRevision: string
    currentFingerprint?: string
    reason?: string
  }> {
    let checkpoint: AgentCheckpointLoaded
    try {
      checkpoint = await this.get(scope, checkpointId)
    } catch (error) {
      if (error instanceof Error && error.message.startsWith('CAPABILITY_DENIED')) throw error
      return {
        status:
          error instanceof Error && error.message.startsWith('CHECKPOINT_VERSION_UNSUPPORTED')
            ? 'unsupported'
            : 'unknown',
        currentRevision: current.revision,
        reason: error instanceof Error ? (error.message.split(':')[0] ?? 'CHECKPOINT_UNKNOWN') : 'CHECKPOINT_UNKNOWN',
      }
    }
    if (current.adapterVersion !== checkpoint.capture.adapterVersion)
      return {
        status: 'unsupported',
        receipt: checkpoint.receipt,
        currentRevision: current.revision,
        reason: 'CHECKPOINT_ADAPTER_VERSION_CHANGED',
      }
    const fingerprint = nativeFingerprintHash(current.fingerprint)
    return {
      status:
        fingerprint === checkpoint.receipt.afterFingerprint
          ? 'already-applied'
          : fingerprint === checkpoint.receipt.beforeFingerprint
            ? 'base-matches'
            : 'conflict',
      receipt: checkpoint.receipt,
      currentRevision: current.revision,
      currentFingerprint: fingerprint,
    }
  }
}
