import { createHash, randomUUID } from 'node:crypto'
import { readFile } from 'node:fs/promises'
import { extname, isAbsolute, resolve } from 'node:path'
import { commitSaved, openPptx, savePptx, type OpenedPptx } from '@neuprose/pptx-engine'
import {
  reserveNativeDocumentSave,
  type AgentNativeSaveValidation,
  type PrepareAgentNativeSave,
  type PreparedAgentNativeSave,
} from '../../../../packages/electron-utils/src/agent-native-save-main'
import type {
  AgentNativeSaveAdapter,
  AgentNativeSaveCapture,
} from '../../../../packages/electron-utils/src/agent-workspace-save-wire'
import type {
  AgentWorkspaceBinding,
  AgentWorkspaceRequest,
} from '../../../../packages/electron-utils/src/agent-workspace-wire'
import { captureSlidesSaveSnapshot } from './agent-save-snapshot'
import type { Session } from './session-state'

export interface SlidesNativeDiskBaseline {
  readonly path: string
  readonly sha256: string
}

export interface SlidesAgentNativeSaveOptions {
  sessionCurrent(): Session | undefined
  bindingCurrent(): AgentWorkspaceBinding | undefined
  slidesAuthorityRevision(session: Session): string
  assertSlidesNativeIdentityCurrent(session: Session): void
  getBaseline(session: Session): SlidesNativeDiskBaseline | undefined
  setBaseline(session: Session, baseline: SlidesNativeDiskBaseline): void

  firstSavePath?(): string

  onFirstSave?(session: Session, path: string): void

  serialize?(opened: OpenedPptx): Promise<Uint8Array>
  readStagedBytes?(path: string): Promise<Uint8Array>
}
export interface SlidesAgentNativeSaveAdapter extends AgentNativeSaveAdapter {
  prepare: PrepareAgentNativeSave
}
interface CaptureRecord {
  captureId: string
  runId: string
  revision: string
  session: Session
  binding: AgentWorkspaceBinding
  path: string
  baselineHash: string | null
  firstSave: boolean
  snapshot: ReturnType<typeof captureSlidesSaveSnapshot>
  release(): void
  pending: number
  discarded: boolean
  revoked: boolean
  preparing: boolean
  signal?: AbortSignal
  onAbort?: () => void
  serializedHash?: string
  expectedParts?: Map<string, Uint8Array>
  validation?: AgentNativeSaveValidation
  nativeReceipt?: {
    captureId: string
    token: string
    savedRevision: string
    serializedSha256: string
  }
}
const sha = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex')
const normalizedPath = (path: string) =>
  process.platform === 'win32' ? resolve(path).toLowerCase() : resolve(path)
const sameBinding = (a: AgentWorkspaceBinding | undefined, b: AgentWorkspaceBinding) =>
  !!a &&
  a.kind === 'slides' &&
  a.kind === b.kind &&
  a.documentId === b.documentId &&
  a.workspaceId === b.workspaceId &&
  a.hostEpoch === b.hostEpoch
function fail(code: string, message: string): never {
  throw new Error(`${code}: ${message}`)
}
function equalParts(
  a: ReadonlyMap<string, Uint8Array>,
  b: ReadonlyMap<string, Uint8Array>,
): boolean {
  if (a.size !== b.size) return false
  for (const [key, bytes] of a) {
    const other = b.get(key)
    if (
      !other ||
      bytes.byteLength !== other.byteLength ||
      !Buffer.from(bytes).equals(Buffer.from(other))
    )
      return false
  }
  return true
}

export function createSlidesAgentNativeSave(
  options: SlidesAgentNativeSaveOptions,
): SlidesAgentNativeSaveAdapter {
  const captures = new Map<string, CaptureRecord>()
  const revokedRuns = new Set<string>()
  let disposed = false
  const releaseIfSettled = (record: CaptureRecord) => {
    if ((!record.discarded && !record.revoked) || record.pending) return
    if (captures.get(record.captureId) === record) captures.delete(record.captureId)
    if (record.signal && record.onAbort) record.signal.removeEventListener('abort', record.onAbort)
    record.release()
  }
  const discardRecord = (record: CaptureRecord) => {
    record.discarded = true
    releaseIfSettled(record)
  }
  const assertCurrent = (record: CaptureRecord) => {
    if (
      disposed ||
      record.discarded ||
      record.revoked ||
      record.signal?.aborted ||
      revokedRuns.has(record.runId) ||
      captures.get(record.captureId) !== record
    )
      fail('WRITE_EPOCH_REVOKED', 'The native presentation save capture is no longer authorized')
    if (
      options.sessionCurrent() !== record.session ||
      !sameBinding(options.bindingCurrent(), record.binding)
    )
      fail('DOCUMENT_CLOSED', 'The native presentation Session or document binding changed')
    options.assertSlidesNativeIdentityCurrent(record.session)
    if (record.firstSave && !record.nativeReceipt) {
      if (record.session.path || options.getBaseline(record.session))
        fail('SAVE_CONFLICT', 'The untitled presentation acquired a path during saving')
      return
    }
    if (!record.session.path || normalizedPath(record.session.path) !== normalizedPath(record.path))
      fail('SAVE_CONFLICT', 'The native presentation path changed')
    const baseline = options.getBaseline(record.session)
    const expected = record.nativeReceipt?.serializedSha256 ?? record.baselineHash
    if (
      !baseline ||
      normalizedPath(baseline.path) !== normalizedPath(record.path) ||
      baseline.sha256.toLowerCase() !== expected
    )
      fail('SAVE_CONFLICT', 'The native presentation disk baseline changed')
  }
  const recordFor = (captureId: string) => {
    const record = captures.get(captureId)
    if (!record) fail('SAVE_CAPTURE_EXPIRED', 'The native presentation save capture is unavailable')
    return record
  }
  const matchesSavedSnapshot = (record: CaptureRecord) =>
    !!record.expectedParts &&
    equalParts(record.session.opened.archive.entries, record.expectedParts) &&
    JSON.stringify(record.session.opened.deck) === JSON.stringify(record.snapshot.opened.deck)
  const adapter: SlidesAgentNativeSaveAdapter = {
    capture(request: AgentWorkspaceRequest) {
      if (disposed) fail('DOCUMENT_CLOSED', 'The native presentation save adapter is disposed')
      const runId = request.params.save?.runId
      if (typeof runId !== 'string' || !runId || runId.length > 512)
        fail('INVALID_ARGUMENT', 'Native presentation capture requires its host run identity')
      if (revokedRuns.has(runId))
        fail('WRITE_EPOCH_REVOKED', 'The native presentation save run is revoked')
      const session = options.sessionCurrent(),
        binding = options.bindingCurrent()
      if (!session || !binding || !sameBinding(binding, request.binding))
        fail('DOCUMENT_CLOSED', 'Native presentation save requires its current bound Session')
      options.assertSlidesNativeIdentityCurrent(session)
      const firstSave = !session.path
      const path = firstSave ? options.firstSavePath?.() : session.path
      if (!path)
        return {
          status: 'needs-path',
          reason: 'The presentation needs a native save location before Agent saving',
        }
      if (!isAbsolute(path) || (firstSave && extname(path).toLowerCase() !== '.pptx'))
        fail('SAVE_TARGET_UNAVAILABLE', 'The native presentation save path is invalid')
      const baseline = options.getBaseline(session)
      if (
        firstSave
          ? !!baseline
          : !baseline ||
            normalizedPath(baseline.path) !== normalizedPath(path) ||
            !/^[a-f0-9]{64}$/i.test(baseline.sha256)
      )
        fail(
          'SAVE_BASELINE_UNAVAILABLE',
          'The opened presentation has no verified native disk baseline',
        )
      const captureId = randomUUID()
      const release = reserveNativeDocumentSave(path, `slides-agent:${captureId}`)
      try {

        const snapshot = captureSlidesSaveSnapshot(session)
        const revision = options.slidesAuthorityRevision(session)
        const record: CaptureRecord = {
          captureId,
          runId,
          revision,
          session,
          binding: { ...binding },
          path,
          baselineHash: baseline?.sha256.toLowerCase() ?? null,
          firstSave,
          snapshot,
          release,
          pending: 0,
          discarded: false,
          revoked: false,
          preparing: false,
        }
        captures.set(captureId, record)
        return {
          status: 'captured',
          captureId,
          revision,
          nativePayload: { format: 'pptx', captureId, runId },
        }
      } catch (error) {
        release()
        throw error
      }
    },
    state(captureId) {
      const record = captures.get(captureId),
        current = options.sessionCurrent()
      let available = false
      if (record) {
        try {
          assertCurrent(record)
          available = true
        } catch {

        }
      }
      return {
        captureId,
        currentRevision: current
          ? options.slidesAuthorityRevision(current)
          : (record?.revision ?? 'unavailable'),
        captureAvailable: available,
        dirty:
          !record?.nativeReceipt ||
          !available ||
          !matchesSavedSnapshot(record) ||
          !!current?.metaDirty,
      }
    },
    async prepare(capture, signal) {
      const record = recordFor(capture.captureId)
      const payload = capture.nativePayload as
        { format?: unknown; captureId?: unknown; runId?: unknown } | undefined
      if (
        capture.status !== 'captured' ||
        capture.revision !== record.revision ||
        !payload ||
        payload.format !== 'pptx' ||
        payload.captureId !== record.captureId ||
        payload.runId !== record.runId
      )
        fail(
          'INVALID_SAVE_CAPTURE',
          'Native presentation capture identity or run does not match its private snapshot',
        )
      if (record.preparing)
        fail('SAVE_BUSY', 'This native presentation snapshot is already preparing')
      record.preparing = true
      record.signal = signal
      record.onAbort = () => {
        record.revoked = true
        releaseIfSettled(record)
      }
      signal.addEventListener('abort', record.onAbort, { once: true })
      record.pending++
      try {
        assertCurrent(record)
        const output = await (options.serialize ?? savePptx)(record.snapshot.opened)
        assertCurrent(record)
        if (
          !(output instanceof Uint8Array) ||
          !output.byteLength ||
          output.byteLength > 512 * 1024 * 1024
        )
          fail(
            'PAYLOAD_LIMIT',
            'Native presentation serialization exceeds its supported byte budget',
          )
        const bytes = new Uint8Array(output)
        record.serializedHash = sha(bytes)

        commitSaved(record.snapshot.opened)
        record.expectedParts = new Map(
          [...record.snapshot.opened.archive.entries].map(([part, value]) => [
            part,
            new Uint8Array(value),
          ]),
        )
        const prepared: PreparedAgentNativeSave = {
          targetPath: record.path,
          bytes: new Uint8Array(bytes),
          expectedFileSha256: record.baselineHash,
          assertCurrent() {
            assertCurrent(record)
          },
          async reopenStaged(path) {
            assertCurrent(record)
            record.pending++
            try {
              const staged = new Uint8Array(await (options.readStagedBytes ?? readFile)(path))
              if (sha(staged) !== record.serializedHash)
                fail(
                  'SAVE_REOPEN_FAILED',
                  'Staged presentation differs from its captured native serialization',
                )
              const reopened = await openPptx(staged)
              assertCurrent(record)
              if (
                reopened.deck.slides.length !== record.snapshot.opened.deck.slides.length ||
                !equalParts(reopened.archive.entries, record.expectedParts!)
              )
                fail(
                  'SAVE_REOPEN_FAILED',
                  'Staged presentation page count or complete OPC parts differ from the fixed native snapshot',
                )
              const validation: AgentNativeSaveValidation = {
                opened: true,
                format: 'pptx',
                detail: {
                  nativeReader: 'openPptx',
                  slideCount: reopened.deck.slides.length,
                  opcPartCount: reopened.archive.entries.size,
                  serializedSha256: record.serializedHash,
                },
              }
              record.validation = validation
              return structuredClone(validation)
            } finally {
              record.pending--
              releaseIfSettled(record)
            }
          },
          commitNative(input) {
            assertCurrent(record)
            if (
              !record.validation ||
              input.serializedSha256 !== record.serializedHash ||
              JSON.stringify(input.validation) !== JSON.stringify(record.validation)
            )
              fail(
                'INVALID_SAVE_RECEIPT',
                'Native presentation save requires its actual staged reopen proof',
              )
            if (record.nativeReceipt) return { ...record.nativeReceipt }
            if (record.firstSave) record.session.path = record.path
            options.setBaseline(record.session, {
              path: record.path,
              sha256: record.serializedHash!,
            })
            const finished = record.snapshot.finish()
            if (finished.stillDirty || !matchesSavedSnapshot(record))
              record.session.metaDirty = true
            record.nativeReceipt = {
              captureId: record.captureId,
              token: randomUUID(),
              savedRevision: record.revision,
              serializedSha256: record.serializedHash!,
            }
            return { ...record.nativeReceipt }
          },
          afterAcknowledgement() {
            if (!record.firstSave) return undefined
            assertCurrent(record)
            options.onFirstSave?.(record.session, record.path)
            if (!record.session.path || !isAbsolute(record.session.path))
              fail('SAVE_CONFLICT', 'The saved presentation location is unavailable')
            if (normalizedPath(record.session.path) !== normalizedPath(record.path)) {
              record.path = record.session.path
              options.setBaseline(record.session, {
                path: record.path,
                sha256: record.serializedHash!,
              })
            }
            return record.path
          },
          discard() {
            discardRecord(record)
          },
        }
        return prepared
      } catch (error) {
        discardRecord(record)
        throw error
      } finally {
        record.pending--
        releaseIfSettled(record)
      }
    },
    acknowledge(input) {
      const record = recordFor(input.captureId)
      assertCurrent(record)
      const receipt = input.nativeReceipt as CaptureRecord['nativeReceipt']
      if (
        !record.nativeReceipt ||
        !receipt ||
        receipt.token !== record.nativeReceipt.token ||
        receipt.captureId !== record.captureId ||
        receipt.savedRevision !== record.revision ||
        receipt.serializedSha256 !== record.serializedHash ||
        input.savedRevision !== record.revision ||
        input.serializedSha256 !== record.serializedHash
      )
        fail(
          'INVALID_SAVE_RECEIPT',
          'Native presentation acknowledgement does not match its main-process commit proof',
        )
      const snapshotMatchesLive = matchesSavedSnapshot(record)
      const stillDirty = !snapshotMatchesLive || !!record.session.metaDirty
      if (stillDirty) record.session.metaDirty = true
      return {
        captureId: record.captureId,
        savedRevision: record.revision,
        currentRevision: options.slidesAuthorityRevision(record.session),
        stillDirty,
        snapshotMatchesLive,
      }
    },
    discard(captureId) {
      const record = captures.get(captureId)
      if (record) discardRecord(record)
    },
    revoke(runId) {
      if (runId !== undefined) revokedRuns.add(runId)
      for (const record of captures.values())
        if (runId === undefined || record.runId === runId) {
          record.revoked = true
          releaseIfSettled(record)
        }
    },
    dispose() {
      disposed = true
      for (const record of captures.values()) {
        record.revoked = true
        releaseIfSettled(record)
      }
    },
  }
  return adapter
}

export function prepareSlidesNativeSave(
  adapter: SlidesAgentNativeSaveAdapter,
  capture: AgentNativeSaveCapture,
  signal: AbortSignal,
): ReturnType<PrepareAgentNativeSave> {
  return adapter.prepare(capture, signal)
}
