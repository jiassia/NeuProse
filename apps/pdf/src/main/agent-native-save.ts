import { createHash } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { readFile } from 'node:fs/promises'
import { extname, isAbsolute } from 'node:path'
import { PDFDocument } from 'pdf-lib'
import {
  reserveNativeDocumentSave,
  type PreparedAgentNativeSave,
} from '../../../../packages/electron-utils/src/agent-native-save-main'
import type { AgentNativeSaveCapture } from '../../../../packages/electron-utils/src/agent-workspace-save-wire'
import type { SavePdfRequest } from '../shared/ipc'
import { decryptDocument } from './pdf-crypt'
import { readStaticFormFills, savedOutputPassword, serializePdfSave } from './save-pdf'

const sha256 = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex')
const MAX_PDF_BYTES = 512 * 1024 * 1024

export interface PdfNativeSaveDependencies {
  owner: string
  path(): string | undefined
  allowed(path: string): boolean
  baseline(): { path: string; sha256: string } | undefined
  closed(): boolean
  commitBaseline(path: string, sha256: string): void
  source(path: string, sha256?: string): Uint8Array
  rememberSerialized(path: string, bytes: Uint8Array): void
  stage(input: {
    captureId: string
    serializedSha256: string
    nativeReceipt: {
      path: string
      bytes: Uint8Array
      password?: string
      staticFormFills: Awaited<ReturnType<typeof readStaticFormFills>>
    }
  }): Promise<unknown>
}

export async function preparePdfNativeSave(
  deps: PdfNativeSaveDependencies,
  capture: AgentNativeSaveCapture,
  signal: AbortSignal,
): Promise<PreparedAgentNativeSave> {

  const targetPath = deps.path(),
    baseline = deps.baseline()
  if (
    !targetPath ||
    !isAbsolute(targetPath) ||
    extname(targetPath).toLowerCase() !== '.pdf' ||
    !deps.allowed(targetPath)
  )
    throw new Error(
      'SAVE_TARGET_UNAVAILABLE: PDF save requires its currently opened authorized path',
    )
  if (!baseline || baseline.path !== targetPath || !/^[a-f0-9]{64}$/i.test(baseline.sha256))
    throw new Error('SAVE_BASELINE_UNAVAILABLE: The opened PDF disk baseline has not been verified')
  const expectedFileSha256 = baseline.sha256
  const payload = capture.nativePayload as Partial<SavePdfRequest> | undefined
  if (
    !payload ||
    payload.path !== targetPath ||
    payload.targetPath !== undefined ||
    payload.redactions !== undefined ||
    ![payload.markups, payload.drawings, payload.formValues, payload.stamps].every(Array.isArray)
  )
    throw new Error(
      'INVALID_SAVE_CAPTURE: The PDF save request is not an immutable current-document payload',
    )
  const request = structuredClone(payload) as SavePdfRequest
  if (
    request.protectionDirty &&
    request.encryption &&
    request.encryption.userPassword === '' &&
    request.encryption.ownerPassword === ''
  )
    throw new Error('CAPABILITY_DENIED: PDF protection changes require an owner password')
  let committed = false,
    discarded = false
  const assertCurrent = () => {
    const current = deps.baseline()
    if (
      discarded ||
      signal.aborted ||
      deps.closed() ||
      deps.path() !== targetPath ||
      !deps.allowed(targetPath)
    )
      throw new Error('WRITE_EPOCH_REVOKED: PDF native save authority is no longer current')
    if (
      !committed &&
      (!current || current.path !== targetPath || current.sha256 !== expectedFileSha256)
    )
      throw new Error('SAVE_CONFLICT: The opened PDF disk baseline changed during save preparation')
  }
  assertCurrent()
  const releaseNativeSave = reserveNativeDocumentSave(
    targetPath,
    `${deps.owner}:${capture.captureId}`,
  )
  try {
    const diskBytes = new Uint8Array(readFileSync(targetPath))
    if (sha256(diskBytes) !== expectedFileSha256)
      throw new Error('EXTERNAL_MODIFICATION: The opened PDF changed on disk')
    const sourceBytes = deps.source(
      targetPath,
      (request as SavePdfRequest & { sourceSha256?: string }).sourceSha256,
    )
    if (sourceBytes.byteLength > MAX_PDF_BYTES)
      throw new Error('PAYLOAD_LIMIT: PDF save source exceeds the native byte limit')
    const result = await serializePdfSave(sourceBytes, request)
    assertCurrent()
    if (
      result.skippedTextEdits.length ||
      result.skippedTextInserts.length ||
      result.skippedImageEdits.length
    )
      throw new Error(
        'SAVE_PREPARATION_FAILED: The native PDF serializer could not apply every captured edit',
      )
    if (!result.bytes.byteLength || result.bytes.byteLength > MAX_PDF_BYTES)
      throw new Error('PAYLOAD_LIMIT: Serialized PDF exceeds the native byte limit')
    const serializedSha256 = sha256(result.bytes),
      password = savedOutputPassword(request)
    deps.rememberSerialized(targetPath, result.bytes)
    let stagedToken: string | undefined,
      pageCount = 0
    return {
      targetPath,
      expectedFileSha256,
      bytes: result.bytes,
      assertCurrent,
      async reopenStaged(path) {
        assertCurrent()
        const staged = new Uint8Array(await readFile(path))
        if (sha256(staged) !== serializedSha256)
          throw new Error(
            'SAVE_REOPEN_FAILED: Staged PDF bytes differ from their native serialization',
          )
        const plain =
          password !== undefined ? (await decryptDocument(staged, password)).bytes : staged
        const reopened = await PDFDocument.load(plain, { updateMetadata: false })
        pageCount = reopened.getPageCount()
        if (pageCount < 1)
          throw new Error('SAVE_REOPEN_FAILED: The staged PDF contains no readable pages')
        for (const page of reopened.getPages()) {
          const size = page.getSize()
          if (!(size.width > 0) || !(size.height > 0))
            throw new Error('SAVE_REOPEN_FAILED: A staged PDF page has invalid geometry')
        }
        assertCurrent()
        const renderer = (await deps.stage({
          captureId: capture.captureId,
          serializedSha256,
          nativeReceipt: {
            path: targetPath,
            bytes: staged,
            staticFormFills: await readStaticFormFills(plain),
            ...(password !== undefined ? { password } : {}),
          },
        })) as {
          stagedToken?: unknown
          captureId?: unknown
          pageCount?: unknown
          serializedSha256?: unknown
        }
        assertCurrent()
        if (
          !renderer ||
          typeof renderer.stagedToken !== 'string' ||
          !renderer.stagedToken ||
          renderer.captureId !== capture.captureId ||
          renderer.pageCount !== pageCount ||
          renderer.serializedSha256 !== serializedSha256
        )
          throw new Error(
            'SAVE_REOPEN_FAILED: The PDF renderer did not reopen the exact staged native snapshot',
          )
        stagedToken = renderer.stagedToken
        return {
          opened: true,
          format: 'pdf',
          detail: {
            nativeReader: 'pdf-lib',
            rendererReader: 'pdfjs-dist',
            pageCount,
            byteLength: staged.byteLength,
            serializedSha256,
          },
        }
      },
      commitNative(input) {
        assertCurrent()
        if (
          !stagedToken ||
          input.serializedSha256 !== serializedSha256 ||
          input.validation.opened !== true ||
          input.validation.format !== 'pdf'
        )
          throw new Error(
            'INVALID_SAVE_RECEIPT: The PDF save did not reopen the staged native document',
          )
        deps.commitBaseline(targetPath, serializedSha256)
        committed = true
        return {
          path: targetPath,
          captureId: capture.captureId,
          stagedToken,
          serializedSha256,
          pageCount,
          reopened: true,
        }
      },
      discard() {
        discarded = true
        releaseNativeSave()
      },
    }
  } catch (error) {
    discarded = true
    releaseNativeSave()
    throw error
  }
}
