import * as CFB from 'cfb'

export const OLE2_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1] as const

export const OLE2_HEADER_BYTES = 512

export interface Ole2Limits {

  maxBytes: number

  maxStreamBytes: number
}

export interface Ole2Streams {

  stream(name: string): Uint8Array | undefined

  streams(): string[]
}

export type Ole2FailureCode = 'not_cfb' | 'truncated' | 'limits_exceeded' | 'corrupt'

export type Ole2OpenResult =
  | { readonly ok: true; readonly container: Ole2Streams }
  | { readonly ok: false; readonly code: Ole2FailureCode; readonly detail: string }

function failure(code: Ole2FailureCode, detail: string): Ole2OpenResult {
  return { ok: false, code, detail }
}

export function hasOle2Signature(bytes: Uint8Array): boolean {
  if (bytes.length < OLE2_MAGIC.length) return false
  return OLE2_MAGIC.every((value, index) => bytes[index] === value)
}

function toOwnedBytes(content: unknown): Uint8Array {
  if (content instanceof Uint8Array) return new Uint8Array(content)
  if (Array.isArray(content)) return Uint8Array.from(content as number[])

  return new Uint8Array(0)
}

function streamNameOf(path: string, fallback: string): string {
  const relative = path.startsWith('Root Entry/')
    ? path.slice('Root Entry/'.length)
    : path.replace(/^\/+/, '')
  return relative || fallback
}

function errorText(error: unknown): string {
  return error instanceof Error ? error.message : String(error)
}

const cfbProducerStream = (name: string): boolean => name.startsWith('\u0001')

export function openOle2Container(bytes: Uint8Array, limits: Ole2Limits): Ole2OpenResult {
  if (bytes.length === 0) return failure('not_cfb', 'the file is empty')
  if (bytes.length > limits.maxBytes) {
    return failure(
      'limits_exceeded',
      `the file is ${bytes.length} bytes, over the ${limits.maxBytes}-byte limit`,
    )
  }
  if (!hasOle2Signature(bytes)) {
    return failure('not_cfb', 'the file does not start with the OLE2 compound-document signature')
  }
  if (bytes.length < OLE2_HEADER_BYTES) {
    return failure(
      'truncated',
      `the file is ${bytes.length} bytes, shorter than the 512-byte OLE2 header`,
    )
  }

  let container: CFB.CFB$Container
  try {

    container = CFB.read(bytes, { type: 'buffer' })
  } catch (error) {
    return failure('corrupt', `the OLE2 container cannot be read (${errorText(error)})`)
  }

  const streams = new Map<string, Uint8Array>()
  const paths = container.FullPaths ?? []
  for (let index = 0; index < paths.length; index++) {
    const entry = container.FileIndex[index]
    if (!entry || entry.type !== 2) continue
    const name = streamNameOf(paths[index] ?? '', entry.name)
    if (!name || cfbProducerStream(name) || streams.has(name)) continue
    const content = toOwnedBytes(entry.content)
    if (content.length > limits.maxStreamBytes) {
      return failure(
        'limits_exceeded',
        `the ${name} stream is ${content.length} bytes, over the ${limits.maxStreamBytes}-byte limit`,
      )
    }
    streams.set(name, content)
  }

  return {
    ok: true,
    container: {
      stream: (name) => streams.get(name),
      streams: () => [...streams.keys()].sort(),
    },
  }
}
