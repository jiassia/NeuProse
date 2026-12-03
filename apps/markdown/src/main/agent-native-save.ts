import { createHash } from 'node:crypto'
import { readFile } from 'node:fs/promises'
import { resolve } from 'node:path'
import type { AgentNativeSaveCapture } from '../../../../packages/electron-utils/src/agent-workspace-save-wire'
import {
  reserveNativeDocumentSave,
  type PreparedAgentNativeSave,
} from '../../../../packages/electron-utils/src/agent-native-save-main'
import { parseDocText } from '../renderer/markdown/docText'
import { readSourceText } from '../shared/source-text'
import { textModeForPath } from '../shared/text-mode'
import { extractMarkdownImageSources, reconcileOwnedAssets } from './asset-lifecycle'

export interface MarkdownNativeSaveHost {
  path(): string | undefined
  allowed(path: string): boolean
  baseline(): { path: string; sha256: string } | undefined
  closed(): boolean
  diskCurrent(): Promise<boolean>
  beginOwnWrite(): void
  endOwnWrite(path: string): Promise<void>
  commitDiskHash(path: string, sha256: string): void
}

export async function prepareMarkdownNativeSave(
  host: MarkdownNativeSaveHost,
  capture: AgentNativeSaveCapture,
  signal: AbortSignal,
): Promise<PreparedAgentNativeSave> {
  const target = host.path(),
    baseline = host.baseline()
  if (!target || !baseline || resolve(baseline.path) !== resolve(target))
    throw new Error('SAVE_BASELINE_UNAVAILABLE: native Markdown disk baseline is unavailable')
  if (host.closed() || !host.allowed(target) || signal.aborted)
    throw new Error('WRITE_EPOCH_REVOKED: Markdown save target is closed')
  const payload = capture.nativePayload as {
    text?: unknown
    imageSources?: unknown
    path?: unknown
    sha256?: unknown
  }
  if (
    !payload ||
    typeof payload.text !== 'string' ||
    payload.text.length > 8_000_000 ||
    !Array.isArray(payload.imageSources) ||
    payload.imageSources.some((item) => typeof item !== 'string') ||
    payload.path !== target
  )
    throw new Error('INVALID_ARGUMENT: invalid native Markdown save snapshot')
  const bytes = Buffer.from(payload.text, 'utf8'),
    sha256 = createHash('sha256').update(bytes).digest('hex')
  const imageSources = payload.imageSources
  const savedImageSources = [
    ...new Set([...imageSources, ...extractMarkdownImageSources(payload.text)]),
  ]
  if (payload.sha256 !== sha256)
    throw new Error(
      'INVALID_SAVE_CAPTURE: Markdown serializer bytes differ from its captured native snapshot',
    )
  const releaseReservation = reserveNativeDocumentSave(
    target,
    `agent-markdown:${capture.captureId}`,
  )
  try {
    if (!(await host.diskCurrent()))
      throw new Error('FILE_CHANGED_ON_DISK: Markdown source changed outside its native editor')
    let watcherMuted = false
    const assertCurrent = () => {
      if (
        signal.aborted ||
        host.closed() ||
        host.path() !== target ||
        !host.allowed(target) ||
        host.baseline() !== baseline
      )
        throw new Error('WRITE_EPOCH_REVOKED: Markdown save target or baseline changed')
    }
    assertCurrent()
    return {
      targetPath: target,
      bytes,
      expectedFileSha256: baseline.sha256,
      assertCurrent() {
        assertCurrent()
        if (!watcherMuted) {
          host.beginOwnWrite()
          watcherMuted = true
        }
      },
      async reopenStaged(path) {
        const staged = await readFile(path)
        if (!staged.equals(bytes))
          throw new Error('SAVE_REOPEN_FAILED: staged Markdown differs from captured native source')
        const source = staged.toString('utf8'),
          mode = textModeForPath(target)
        const parsed = mode === 'markdown' ? parseDocText(source) : readSourceText(source)
        return {
          opened: true,
          format: 'markdown',
          detail: {
            nativeReader: mode === 'markdown' ? 'parseDocText' : 'readSourceText',
            sourceMode: mode,
            utf8Bytes: staged.byteLength,
            bom:
              mode === 'markdown'
                ? (parsed as ReturnType<typeof parseDocText>).bom
                : (parsed as ReturnType<typeof readSourceText>).format.bom,
          },
        }
      },
      commitNative(input) {
        if (
          input.serializedSha256 !== sha256 ||
          input.validation.format !== 'markdown' ||
          input.validation.opened !== true
        )
          throw new Error(
            'COMMIT_OUTCOME_UNKNOWN: native Markdown save proof differs from the captured source',
          )
        host.commitDiskHash(target, sha256)
        return {
          path: target,
          savedRevision: capture.revision,
          serializedSha256: sha256,
          nativeReader: input.validation.detail.nativeReader,
          originalImageReferences: imageSources.length,
        }
      },
      async afterCommit() {
        if (watcherMuted) {
          await host.endOwnWrite(target)
          watcherMuted = false
        }
        const reconciled = await reconcileOwnedAssets(target, savedImageSources, {
          pendingNames: [],
          preserveUnreferenced: true,
        })
        if (reconciled.errors.length)
          throw new Error(
            'SAVE_ASSET_STATE_INCOMPLETE: original Markdown image references could not be committed',
          )
      },
      async discard() {
        try {
          if (watcherMuted) {
            await host.endOwnWrite(target)
            watcherMuted = false
          }
        } finally {
          releaseReservation()
        }
      },
    }
  } catch (error) {
    releaseReservation()
    throw error
  }
}
