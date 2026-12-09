#!/usr/bin/env node
import { randomUUID } from 'node:crypto'
import { readFileSync, renameSync, rmSync, writeFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import { compareProductVersions, parseProductVersion } from '../packages/electron-utils/src/product-version.mjs'

const defaultRoot = fileURLToPath(new URL('../', import.meta.url))
const workspacePath = 'apps/shell'
const workspaceName = '@neuprose/shell'

function readWorkspace(root) {
  const manifest = JSON.parse(readFileSync(join(root, workspacePath, 'package.json'), 'utf8'))
  if (manifest.name !== workspaceName) throw new Error('The desktop product manifest is not @neuprose/shell.')
  return parseProductVersion(manifest.version)
}

function readProductLock(root) {
  const location = join(root, 'package-lock.json')
  const original = readFileSync(location, 'utf8')
  const lock = JSON.parse(original)
  const product = lock.packages?.[workspacePath]
  if (product?.name !== workspaceName || typeof product.version !== 'string') {
    throw new Error('Cannot identify the desktop product entry in package-lock.json.')
  }
  return { location, original, lock, product }
}

export function readProductVersion(root = defaultRoot) {
  const product = readWorkspace(root)
  if (readProductLock(root).product.version !== product.version) {
    throw new Error('Desktop version and package-lock.json differ. Run node tools/product-version.mjs --sync-lock.')
  }
  return product
}

/** Synchronize only the generated desktop entry. Independent packages keep their own versions. */
export function syncProductVersionLock(root = defaultRoot) {
  const product = readWorkspace(root)
  const lockData = readProductLock(root)
  if (lockData.product.version === product.version) return product
  lockData.product.version = product.version
  const eol = lockData.original.includes('\r\n') ? '\r\n' : '\n'
  const next = JSON.stringify(lockData.lock, null, 2).replace(/\n/g, eol) + eol
  const temp = join(dirname(lockData.location), '.neuprose-version-lock-' + randomUUID() + '.tmp')
  try {
    writeFileSync(temp, next, { flag: 'wx' })
    if (readFileSync(lockData.location, 'utf8') !== lockData.original || readWorkspace(root).version !== product.version) {
      throw new Error('Version metadata changed while synchronizing; recheck and retry.')
    }
    renameSync(temp, lockData.location)
  } finally {
    rmSync(temp, { force: true })
  }
  return readProductVersion(root)
}

function assertProductTag(product, tag) {
  if (tag !== product.releaseTag) throw new Error('Product release tag must be ' + product.releaseTag + '.')
}

export function productVersionOutput(args, root = defaultRoot, env = process.env) {
  if (args[0] === '--sync-lock' && args.length === 1) return JSON.stringify(syncProductVersionLock(root))
  const product = readProductVersion(root)
  if (args.length === 0) return JSON.stringify(product)
  if (args.length === 1) {
    if (args[0] === '--check-build') {
      if (env.GITHUB_REF_TYPE === 'tag') assertProductTag(product, env.GITHUB_REF_NAME)
      return JSON.stringify(product)
    }
    if (args[0] === '--version') return product.version
    if (args[0] === '--public-version') return product.publicVersion
    if (args[0] === '--release-tag') return product.releaseTag
    if (args[0] === '--release-title') return 'NeuProse v' + product.publicVersion
  }
  if (args.length === 2 && args[0] === '--check-tag') {
    assertProductTag(product, args[1])
    return JSON.stringify(product)
  }
  if (args.length === 2 && args[0] === '--assert-after') {
    if (compareProductVersions(product.version, args[1]) <= 0) throw new Error('Product version must advance the supplied full version.')
    return JSON.stringify(product)
  }
  throw new Error('Usage: node tools/product-version.mjs [--check-build | --version | --public-version | --release-tag | --release-title | --check-tag TAG | --assert-after VERSION | --sync-lock]')
}

if (process.argv[1] && pathToFileURL(process.argv[1]).href === import.meta.url) {
  try {
    console.log(productVersionOutput(process.argv.slice(2)))
  } catch (error) {
    console.error(error instanceof Error ? error.message : String(error))
    process.exitCode = 1
  }
}
