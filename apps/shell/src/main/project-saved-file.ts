import { lstat, open } from 'node:fs/promises'
import { RuntimeError } from '../../../../packages/agent-runtime/src/types'

export async function readSavedProjectFile(path: string, validate: () => void) {
  validate()
  const stat = await lstat(path, { bigint: true })
  if (!stat.isFile() || stat.size > 50n * 1024n * 1024n)
    throw new RuntimeError('PAYLOAD_LIMIT', 'Select a regular source file up to 50 MB.')
  const fd = await open(path, 'r')
  try {
    const held = await fd.stat({ bigint: true })
    if (held.ino !== stat.ino || held.dev !== stat.dev || held.size !== stat.size)
      throw new RuntimeError('CONFLICT', 'Source changed before reading.')
    const bytes = await fd.readFile()
    const current = await lstat(path, { bigint: true })
    if (current.dev !== held.dev || current.ino !== held.ino || current.ctimeNs !== held.ctimeNs || bytes.length !== Number(held.size))
      throw new RuntimeError('CONFLICT', 'Source changed while reading.')
    validate()
    return bytes
  } finally { await fd.close() }
}
