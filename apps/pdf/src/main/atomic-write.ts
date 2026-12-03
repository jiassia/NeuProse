import { atomicWriteFile } from '@neuprose/electron-utils/atomic-write'

export async function writePdfAtomically(targetPath: string, bytes: Uint8Array): Promise<void> {
  await atomicWriteFile(targetPath, Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength))
}
