import { parseDocx } from '@neuprose/docx-engine'
import type { ParseWorkerRequest, ParseWorkerResponse } from './parse-off-thread'

const post = (msg: ParseWorkerResponse, transfer: Transferable[] = []) =>
  (self as unknown as Worker).postMessage(msg, transfer)

self.onmessage = async (e: MessageEvent<ParseWorkerRequest>) => {
  const { id, bytes } = e.data
  try {
    const parsed = await parseDocx(new Uint8Array(bytes))

    if (parsed.extras.altChunksNeedConverter) {
      post({ id, ok: false, error: 'altChunk needs the UI thread', bytes }, [bytes])
      return
    }

    const buffers = new Set<ArrayBuffer>([parsed.internal.originalBytes.buffer as ArrayBuffer])
    for (const f of parsed.embeddedFonts ?? []) buffers.add(f.data.buffer as ArrayBuffer)
    post({ id, ok: true, parsed }, [...buffers])
  } catch (err) {

    post({ id, ok: false, error: String(err), bytes }, [bytes])
  }
}
