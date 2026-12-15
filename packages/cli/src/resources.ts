import { existsSync, readFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { homedir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import type { BundledSkillName } from './agent-skills'

function scriptDir(): string {
  if (typeof __dirname === 'string') return __dirname
  return dirname(fileURLToPath(import.meta.url))
}

let cachedResources: string | null | undefined
export function packagedResourcesDir(): string | null {
  if (cachedResources !== undefined) return cachedResources
  const candidate = resolve(scriptDir(), '..')
  cachedResources = existsSync(join(candidate, 'wasm', 'pdfium.wasm')) ? candidate : null
  return cachedResources
}

let cachedRepo: string | null | undefined
export function repoRoot(): string | null {
  if (cachedRepo !== undefined) return cachedRepo
  let dir = scriptDir()
  for (let i = 0; i < 6; i++) {
    const pkg = join(dir, 'package.json')
    if (existsSync(pkg)) {
      try {
        if (JSON.parse(readFileSync(pkg, 'utf-8')).name === 'neuprose') {
          cachedRepo = dir
          return dir
        }
      } catch {}
    }
    const parent = dirname(dir)
    if (parent === dir) break
    dir = parent
  }
  cachedRepo = null
  return null
}

export function pdfiumWasmPath(): string {
  if (process.env.NEUPROSE_PDFIUM_WASM) return process.env.NEUPROSE_PDFIUM_WASM
  const packaged = packagedResourcesDir()
  if (packaged) return join(packaged, 'wasm', 'pdfium.wasm')
  const root = repoRoot()
  if (root) {
    try {
      return createRequire(join(root, 'package.json')).resolve('@embedpdf/pdfium/pdfium.wasm')
    } catch {}
  }
  throw new Error('pdfium.wasm not found (set NEUPROSE_PDFIUM_WASM)')
}

export function xlsxSidecarPath(): string | null {
  if (process.env.XLSX_SIDECAR_PATH) return process.env.XLSX_SIDECAR_PATH
  const executable = process.platform === 'win32' ? 'xlsx-sidecar.exe' : 'xlsx-sidecar'
  const packaged = packagedResourcesDir()
  const candidates = [
    ...(packaged ? [join(packaged, 'native', executable)] : []),
    ...(repoRoot()
      ? [join(repoRoot()!, 'apps/sheets/native/xlsx-engine/target/release', executable)]
      : []),
  ]
  return candidates.find((p) => existsSync(p)) ?? null
}

export function ocrHelperPath(): string | null {
  const helper = process.platform === 'darwin' ? 'vision-ocr' : 'win-ocr.exe'
  const packaged = packagedResourcesDir()
  const candidates = [
    ...(packaged ? [join(packaged, 'ocr', helper)] : []),
    ...(repoRoot() ? [join(repoRoot()!, 'packages/pdf2docx/ocr-helper', helper)] : []),
  ]
  return candidates.find((p) => existsSync(p)) ?? null
}

export function bundledSkillPath(name: BundledSkillName = 'neuprose'): string | null {
  const packaged = packagedResourcesDir()
  const root = repoRoot()
  const candidates = [
    ...(packaged ? [join(packaged, 'cli', 'skills', name, 'SKILL.md')] : []),
    ...(root ? [join(root, name === 'neuprose-ppt' ? 'packages/cli/skills' : 'skills', name, 'SKILL.md')] : []),
  ]
  return candidates.find((p) => existsSync(p)) ?? null
}

export interface AppLaunch {
  command: string
  args: string[]
}

export function appLaunch(env: NodeJS.ProcessEnv = process.env): AppLaunch | null {
  if (env.NEUPROSE_APP_BIN) return { command: env.NEUPROSE_APP_BIN, args: [] }
  if (packagedResourcesDir() && process.versions.electron) {
    return { command: process.execPath, args: [] }
  }

  const root = repoRoot()
  if (root) {
    const electron = devElectronBinary(root)
    if (electron) return { command: electron, args: [join(root, 'apps', 'shell')] }
  }
  const installed = installedAppBinaries(env).find((p) => existsSync(p))
  if (installed) return { command: installed, args: [] }
  return null
}

function installedAppBinaries(
  env: NodeJS.ProcessEnv,
  platform: NodeJS.Platform = process.platform,
  resources: string | null = packagedResourcesDir(),
): string[] {
  const shipped = resources ? appBinaryForResources(resources, platform) : null
  switch (platform) {
    case 'darwin':
      return [
        ...(shipped ? [shipped] : []),
        '/Applications/Neuprose.app/Contents/MacOS/Neuprose',
        join(homedir(), 'Applications/Neuprose.app/Contents/MacOS/Neuprose'),
      ]
    case 'win32':
      return [
        ...(shipped ? [shipped] : []),
        env.LOCALAPPDATA ? join(env.LOCALAPPDATA, 'Programs', 'Neuprose', 'Neuprose.exe') : '',
        env.ProgramFiles ? join(env.ProgramFiles, 'Neuprose', 'Neuprose.exe') : '',
      ].filter(Boolean)
    default:
      return [...(shipped ? [shipped] : []), '/opt/Neuprose/neuprose', '/usr/bin/neuprose']
  }
}

export function appBinaryForResources(resources: string, platform: NodeJS.Platform): string {
  const install = dirname(resources)
  if (platform === 'darwin') return join(install, 'MacOS', 'Neuprose')
  if (platform === 'win32') return join(install, 'Neuprose.exe')
  return join(install, 'neuprose')
}

function devElectronBinary(root: string): string | null {
  try {
    const resolved = createRequire(join(root, 'package.json'))('electron') as unknown
    return typeof resolved === 'string' && existsSync(resolved) ? resolved : null
  } catch {
    return null
  }
}
