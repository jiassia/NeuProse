import {
  OLE2_HEADER_BYTES,
  OLE2_MAGIC,
  hasOle2Signature,
  openOle2Container as openSharedOle2Container,
  type Ole2FailureCode,
  type Ole2OpenResult,
} from '@neuprose/compound-file'

import { LegacyDocError } from './errors'

export { OLE2_HEADER_BYTES, OLE2_MAGIC, hasOle2Signature }
export type { Ole2FailureCode, Ole2OpenResult }

export const LEGACY_DOC_LIMITS = {

  maxBytes: 256 * 1024 * 1024,

  maxStreamBytes: 128 * 1024 * 1024,
} as const

export interface CompoundFileLimits {
  maxBytes: number
  maxStreamBytes: number
}

export type Ole2Limits = CompoundFileLimits

export interface CompoundFile {

  stream(name: string): Uint8Array | undefined

  streams(): string[]
}

export type Ole2Streams = CompoundFile

export const WORD_DOCUMENT_STREAM = 'WordDocument'

export function openOle2Container(
  bytes: Uint8Array,
  limits: Ole2Limits = LEGACY_DOC_LIMITS,
): Ole2OpenResult {
  return openSharedOle2Container(bytes, limits)
}

export function openCompoundFile(
  bytes: Uint8Array,
  limits: CompoundFileLimits = LEGACY_DOC_LIMITS,
): CompoundFile {
  const opened = openOle2Container(bytes, limits)
  if (!opened.ok) throw new LegacyDocError(opened.code, opened.detail)
  if (!opened.container.stream(WORD_DOCUMENT_STREAM)) {
    throw new LegacyDocError(
      'missing_stream',
      `the OLE2 container has no ${WORD_DOCUMENT_STREAM} stream`,
    )
  }
  return opened.container
}
