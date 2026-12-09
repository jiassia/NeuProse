import { atomicWriteFile } from './atomic-write'

/** A target can be opened while a PDF renders or while a file is staged. */
export async function writeGeneratedOutput(
  path: string, produce: () => Promise<Buffer> | Buffer, assertClosed: (path: string) => void,
): Promise<void> {
  assertClosed(path)
  await atomicWriteFile(path, await produce(), () => assertClosed(path))
}
