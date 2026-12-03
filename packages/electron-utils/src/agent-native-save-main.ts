import type { AgentNativeSaveCapture } from './agent-workspace-save-wire'
import type { WebContents } from 'electron'
import { isAbsolute, resolve } from 'node:path'

type NativeSaveIdentityPreparer = (
  wc: WebContents,
  path: string,
) => (() => void) | Promise<() => void>
let nativeSaveIdentityPreparer: NativeSaveIdentityPreparer | undefined

export function registerNativeSaveIdentity(preparer: NativeSaveIdentityPreparer): () => void {
  if (nativeSaveIdentityPreparer)
    throw new Error('AGENT_HOST_ALREADY_INSTALLED: native save identity has an owner')
  nativeSaveIdentityPreparer = preparer
  return () => {
    if (nativeSaveIdentityPreparer === preparer) nativeSaveIdentityPreparer = undefined
  }
}

export async function prepareNativeSaveIdentity(
  wc: WebContents,
  path: string,
): Promise<() => void> {
  if (!isAbsolute(path)) throw new Error('INVALID_ARGUMENT: native save requires an absolute path')
  const preparer = nativeSaveIdentityPreparer
  if (!preparer) return () => {}
  const commit = await preparer(wc, path)
  if (typeof commit !== 'function')
    throw new Error('INVALID_SAVE_ADAPTER: native identity preparation returned no commit')
  let committed = false
  return () => {
    if (committed) return
    committed = true
    const result: unknown = commit()
    if (result && typeof (result as { then?: unknown }).then === 'function')
      throw new Error('INVALID_SAVE_ADAPTER: native identity commit must be synchronous')
  }
}

const nativeSaveReservations = new Map<string, { owner: string }>()

export function reserveNativeDocumentSave(path: string, owner: string): () => void {
  if (!isAbsolute(path) || !owner)
    throw new Error(
      'INVALID_ARGUMENT: native save reservation requires an absolute opened path and owner',
    )
  const resolved = resolve(path),
    key = process.platform === 'win32' ? resolved.toLowerCase() : resolved
  if (nativeSaveReservations.has(key))
    throw new Error('SAVE_BUSY: another native save owns this document')
  const reservation = { owner }
  nativeSaveReservations.set(key, reservation)
  return () => {
    if (nativeSaveReservations.get(key) === reservation) nativeSaveReservations.delete(key)
  }
}

export interface AgentNativeSaveValidation {
  opened: true
  format: 'docx' | 'xlsx' | 'markdown' | 'pdf' | 'pptx'
  detail: Record<string, unknown>
}

export interface PreparedAgentNativeSave {

  targetPath: string
  bytes: Uint8Array

  expectedFileSha256: string | null

  assertCurrent(): void

  reopenStaged(path: string): AgentNativeSaveValidation | Promise<AgentNativeSaveValidation>

  commitNative(input: { serializedSha256: string; validation: AgentNativeSaveValidation }): unknown

  afterCommit?(): void | Promise<void>

  afterAcknowledgement?(): string | undefined | Promise<string | undefined>
  discard?(): void | Promise<void>
}
export type PrepareAgentNativeSave = (
  capture: AgentNativeSaveCapture,
  signal: AbortSignal,
) => PreparedAgentNativeSave | Promise<PreparedAgentNativeSave>
