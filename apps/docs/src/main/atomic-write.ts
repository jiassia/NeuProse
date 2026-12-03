export { atomicWriteFile } from '@neuprose/electron-utils/atomic-write'

export function looksLikeZip(bytes: Buffer): boolean {
  return bytes.length >= 4 && bytes.readUInt32LE(0) === 0x04034b50
}
