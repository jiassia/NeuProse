import { PDF_READ_CHUNK_BYTES } from '../shared/ipc'

export interface PdfFileChunkApi {
  readFileChunk(
    path: string,
    start: number,
    end: number,
    nativeOpen?: boolean,
  ): Promise<{ data: Uint8Array; fileSize: number }>
}

export async function readFileBytes(
  api: PdfFileChunkApi,
  path: string,
  chunkBytes = PDF_READ_CHUNK_BYTES,
  nativeOpen = false,
): Promise<Uint8Array> {
  let offset = 0
  let fileSize = Infinity
  let out: Uint8Array | null = null
  do {
    const end = Math.min(offset + chunkBytes, fileSize)
    const { data, fileSize: size } = await api.readFileChunk(path, offset, end, nativeOpen)
    if (data.length === 0) break
    if (out === null) {

      if (!Number.isFinite(size) || size < 0) return data.slice()
      out = new Uint8Array(size)
    } else if (out.length !== size) {

      const grown: Uint8Array = new Uint8Array(size)
      grown.set(out.subarray(0, offset), 0)
      out = grown
    }
    out!.set(data, offset)
    offset += data.length
    fileSize = size
  } while (offset < fileSize)
  return out ? out.subarray(0, offset) : new Uint8Array(0)
}
