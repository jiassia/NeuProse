import { createHash } from 'node:crypto'
import { resolve } from 'node:path'
import type { Session } from './session-state'

export function recordSlidesNativeDiskBaseline(
  session: Session,
  path: string,
  bytes: Uint8Array,
): void {
  session.nativeDiskBaseline = {
    path: resolve(path),
    sha256: createHash('sha256').update(bytes).digest('hex'),
  }
}
