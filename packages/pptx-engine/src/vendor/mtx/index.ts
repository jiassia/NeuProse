import { unpackMtx } from './lzcomp'
import { ctfToSfnt } from './ctf'

export { MtxError } from './lzcomp'

export function mtxToSfnt(payload: Uint8Array): Uint8Array | null {
  try {
    return ctfToSfnt(unpackMtx(payload))
  } catch {
    return null
  }
}
