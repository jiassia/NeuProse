import { open, rename, rm } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { randomUUID } from 'node:crypto'

export async function publishPdf(target: string, pdf: Uint8Array, current: () => boolean): Promise<boolean> {
  const temp = join(dirname(target), `.neuprose-${randomUUID()}.tmp`)
  const handle = await open(temp, 'wx', 0o600)
  try {
    try {
      await handle.writeFile(pdf)
      await handle.sync()
    } finally {
      await handle.close()
    }
    if (!current()) return false
    // 同目录改名失败时保留旧 PDF，不退回就地覆盖。
    await rename(temp, target)
    return true
  } finally {
    await rm(temp, { force: true })
  }
}
