export function streamBytes(bytes: Uint8Array): ReadableStream<Uint8Array> {
  const SLICE = 64 * 1024
  let offset = 0
  return new ReadableStream<Uint8Array>({
    pull(controller) {
      if (offset >= bytes.length) {
        controller.close()
        return
      }
      const end = Math.min(offset + SLICE, bytes.length)

      controller.enqueue(bytes.slice(offset, end))
      offset = end
    },
  })
}

export function decompressionStream(
  format: 'deflate' | 'deflate-raw' | 'gzip',
): TransformStream<Uint8Array, Uint8Array> {
  return new DecompressionStream(format) as unknown as TransformStream<Uint8Array, Uint8Array>
}
