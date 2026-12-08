import { readFile } from 'node:fs/promises'
import { existsSync } from 'node:fs'
import { createRequire } from 'node:module'
import { join } from 'node:path'
import { convertHwpxToDocx, type HwpxToDocxResult } from './hwpx-docx'
import { HwpConvertError, isHwpBinary } from './package'

type Rhwp = typeof import('@rhwp/core')

let loading: Promise<Rhwp> | null = null

function rhwpWasmPath(): string {
  try {
    return createRequire(import.meta.url).resolve('@rhwp/core/rhwp_bg.wasm')
  } catch {
    const resources = (process as { resourcesPath?: string }).resourcesPath
    if (resources) {
      const shared = join(resources, 'cli', 'node_modules', '@rhwp', 'core', 'rhwp_bg.wasm')
      return existsSync(shared) ? shared : join(resources, 'wasm', 'rhwp_bg.wasm')
    }
    throw new HwpConvertError('unreadable')
  }
}

function loadRhwp(): Promise<Rhwp> {
  loading ??= (async () => {
    const mod = await import('@rhwp/core')
    const wasm = await readFile(rhwpWasmPath())
    mod.initSync({ module: wasm })
    return mod
  })()
  loading.catch(() => {
    loading = null
  })
  return loading
}

function isZip(bytes: Uint8Array): boolean {
  return bytes[0] === 0x50 && bytes[1] === 0x4b
}

function isHwp3(bytes: Uint8Array): boolean {
  return new TextDecoder('latin1').decode(bytes.subarray(0, 17)) === 'HWP Document File'
}

export async function hwpToHwpx(hwp: Uint8Array): Promise<Uint8Array> {
  const rhwp = await loadRhwp()
  let document: InstanceType<Rhwp['HwpDocument']> | null = null
  try {
    document = new rhwp.HwpDocument(hwp)
    return document.exportHwpx()
  } catch {
    throw new HwpConvertError('unreadable')
  } finally {
    document?.free()
  }
}

export async function convertHwpToDocx(bytes: Uint8Array): Promise<HwpxToDocxResult> {
  if (isZip(bytes)) return convertHwpxToDocx(bytes)
  if (!isHwpBinary(bytes) && !isHwp3(bytes)) throw new HwpConvertError('unreadable')
  const result = await convertHwpxToDocx(await hwpToHwpx(bytes))
  return { ...result, via: 'rhwp' }
}
