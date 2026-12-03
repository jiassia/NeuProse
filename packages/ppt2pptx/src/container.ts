import { openOle2Container, type Ole2Limits } from '@neuprose/compound-file'

import { LegacyPptError } from './errors'
import { ENCRYPTED_CURRENT_USER_TOKEN, currentUserInfo } from './ppt'

const PPT_LIMITS: Ole2Limits = {
  maxBytes: 256 * 1024 * 1024,
  maxStreamBytes: 128 * 1024 * 1024,
}

export function openPptContainer(bytes: Uint8Array): {
  document: Uint8Array
  currentUser: Uint8Array | null
} {
  const opened = openOle2Container(bytes, PPT_LIMITS)
  if (!opened.ok) throw new LegacyPptError(opened.code, opened.detail)
  const container = opened.container
  const document = container.stream('PowerPoint Document')
  if (!document) {
    throw new LegacyPptError(
      'missing_stream',
      'the OLE2 container has no PowerPoint Document stream',
    )
  }
  const currentUser = container.stream('Current User') ?? null
  if (currentUser) {
    const info = currentUserInfo(currentUser)

    if (info?.headerToken === ENCRYPTED_CURRENT_USER_TOKEN) {
      throw new LegacyPptError('encrypted')
    }
  }
  return { document, currentUser }
}
