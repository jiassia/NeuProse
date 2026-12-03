import { parseDocx } from '@neuprose/docx-engine'

type Parsed = Awaited<ReturnType<typeof parseDocx>>

export interface ParseWorkerRequest {
  id: number
  bytes: ArrayBuffer
}

export type ParseWorkerResponse =
  | { id: number; ok: true; parsed: Parsed }
  | { id: number; ok: false; error: string; bytes: ArrayBuffer }

let worker: Worker | null = null
let nextId = 0
const pending = new Map<number, (r: ParseWorkerResponse) => void>()

function getWorker(): Worker | null {
  if (worker) return worker
  if (typeof Worker === 'undefined') return null
  try {
    worker = new Worker(new URL('./parse-worker.ts', import.meta.url), { type: 'module' })
  } catch {
    return null
  }
  worker.onmessage = (e: MessageEvent<ParseWorkerResponse>) => {
    const resolve = pending.get(e.data.id)
    if (!resolve) return
    pending.delete(e.data.id)
    resolve(e.data)
  }

  worker.onerror = () => {
    const waiting = [...pending.entries()]
    pending.clear()
    worker?.terminate()
    worker = null
    for (const [id, resolve] of waiting) {
      resolve({ id, ok: false, error: 'parse worker failed', bytes: new ArrayBuffer(0) })
    }
  }
  return worker
}

export const parseStats = { worker: 0, inline: 0 }

export interface ParseOffThreadOptions {

  owned?: boolean
}

export async function parseDocxOffThread(
  bytes: Uint8Array,
  options: ParseOffThreadOptions = {},
): Promise<Parsed> {
  const w = getWorker()
  if (!w) {
    parseStats.inline++
    return parseDocx(bytes)
  }
  const whole = bytes.byteOffset === 0 && bytes.byteLength === bytes.buffer.byteLength
  const owned =
    options.owned && whole ? (bytes.buffer as ArrayBuffer) : (bytes.slice().buffer as ArrayBuffer)
  const id = ++nextId
  const response = await new Promise<ParseWorkerResponse>((resolve) => {
    pending.set(id, resolve)
    w.postMessage({ id, bytes: owned } satisfies ParseWorkerRequest, [owned])
  })
  if (response.ok) {
    parseStats.worker++
    return response.parsed
  }

  if (response.bytes.byteLength === 0) throw new Error(response.error)
  parseStats.inline++
  return parseDocx(new Uint8Array(response.bytes))
}
if (typeof window !== 'undefined') {
  ;(window as unknown as Record<string, unknown>).__docsParseStats = parseStats
}
