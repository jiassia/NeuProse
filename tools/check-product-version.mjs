import assert from 'node:assert/strict'
import { mkdtempSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { basename, dirname, join, resolve } from 'node:path'
import test from 'node:test'
import { compareProductVersions, formatPublicProductVersion, parseProductVersion } from '../packages/electron-utils/src/product-version.mjs'
import { productVersionOutput, readProductVersion, syncProductVersionLock } from './product-version.mjs'

test('display numbers keep whole minor component; machine versions remain full SemVer', () => {
  for (const minor of [2, 3, 10, 20]) {
    assert.deepEqual(parseProductVersion('1.' + minor + '.0'), {
      version: '1.' + minor + '.0', publicVersion: '1.' + minor, releaseTag: 'v1.' + minor + '.0',
    })
  }
  assert.equal(formatPublicProductVersion('1.20.1'), '1.20.1')
  assert.equal(formatPublicProductVersion('1.20.0-beta.1'), '1.20.0-beta.1')
  assert.equal(formatPublicProductVersion('1.20.0+local'), '1.20.0+local')
})

test('machine version parser rejects short, prefixed, invalid and imprecise versions', () => {
  for (const value of ['1.2', 'v1.2.0', '1.02.0', '1.2.0\n', '9007199254740992.2.0', '1.2.0-beta.1', '1.2.0+local', null]) {
    assert.throws(() => parseProductVersion(value))
  }
})

test('order uses whole version fields and distinguishes same version from upgrade', () => {
  assert.equal(compareProductVersions('1.2.0', '1.10.0'), -1)
  assert.equal(compareProductVersions('1.20.0', '1.10.0'), 1)
  assert.equal(compareProductVersions('1.2.0', '1.2.0'), 0)
  assert.equal(compareProductVersions('1.2.1', '1.2.0'), 1)
})

function versionFixture(t) {
  const root = mkdtempSync(join(tmpdir(), 'neuprose-version-'))
  t.after(() => {
    if (dirname(resolve(root)) === resolve(tmpdir()) && /^neuprose-version-[a-z0-9]+$/i.test(basename(root))) {
      rmSync(root, { force: true, recursive: true })
    }
  })
  mkdirSync(join(root, 'apps/shell'), { recursive: true })
  writeFileSync(join(root, 'apps/shell/package.json'), JSON.stringify({ name: '@neuprose/shell', version: '1.20.0' }))
  const lockPath = join(root, 'package-lock.json')
  const lock = {
    name: 'neuprose', version: '0.1.0', lockfileVersion: 3,
    packages: {
      '': { name: 'neuprose', version: '0.1.0' },
      'apps/shell': { name: '@neuprose/shell', version: '1.10.0', optionalDependencies: { zod: '^4.1.0' } },
      'packages/cli': { name: '@neuprose/cli', version: '0.10.0' },
      'node_modules/@neuprose/shell': { resolved: 'apps/shell', link: true },
      'node_modules/x': { version: '1.10.0' },
    },
  }
  writeFileSync(lockPath, JSON.stringify(lock, null, 2).replace(/\n/g, '\r\n') + '\r\n')
  return { root, lock, lockPath }
}

test('synchronizes only the desktop package lock entry and rejects stale input', (t) => {
  const { root, lock, lockPath } = versionFixture(t)
  assert.throws(() => readProductVersion(root), /differ/)
  const product = syncProductVersionLock(root)
  assert.deepEqual(product, { version: '1.20.0', publicVersion: '1.20', releaseTag: 'v1.20.0' })
  lock.packages['apps/shell'].version = '1.20.0'
  const next = readFileSync(lockPath, 'utf8')
  assert.deepEqual(JSON.parse(next), lock)
  assert.match(next, /\r\n/)
  assert.deepEqual(readProductVersion(root), product)
  assert.deepEqual(syncProductVersionLock(root), product)
  assert.equal(readFileSync(lockPath, 'utf8'), next)
})

test('refuses wrong package-lock ownership instead of updating a different entry', (t) => {
  const { root, lock, lockPath } = versionFixture(t)
  lock.packages['apps/shell'].name = '@unrelated/package'
  const original = JSON.stringify(lock)
  writeFileSync(lockPath, original)
  assert.throws(() => syncProductVersionLock(root), /Cannot identify/)
  assert.equal(readFileSync(lockPath, 'utf8'), original)
})

test('release tooling accepts only its full machine tag and needs a strictly newer internal version', (t) => {
  const { root } = versionFixture(t)
  syncProductVersionLock(root)
  assert.deepEqual(JSON.parse(productVersionOutput(['--check-tag', 'v1.20.0'], root)), readProductVersion(root))
  assert.throws(() => productVersionOutput(['--check-tag', 'v1.20'], root), /v1\.20\.0/)
  assert.equal(productVersionOutput(['--public-version'], root), '1.20')
  assert.equal(productVersionOutput(['--release-title'], root), 'NeuProse v1.20')
  assert.doesNotThrow(() => productVersionOutput(['--assert-after', '1.10.0'], root))
  assert.throws(() => productVersionOutput(['--assert-after', '1.20.0'], root), /advance/)
  assert.throws(() => productVersionOutput(['--assert-after', '1.20.1'], root), /advance/)
})

test('build preflight checks the lock and declared tag before packaging', (t) => {
  const { root } = versionFixture(t)
  assert.throws(() => productVersionOutput(['--check-build'], root, {}), /differ/)
  syncProductVersionLock(root)
  assert.doesNotThrow(() => productVersionOutput(['--check-build'], root, {}))
  assert.doesNotThrow(() => productVersionOutput(['--check-build'], root, { GITHUB_REF_TYPE: 'branch', GITHUB_REF_NAME: 'main' }))
  assert.doesNotThrow(() => productVersionOutput(['--check-build'], root, { GITHUB_REF_TYPE: 'tag', GITHUB_REF_NAME: 'v1.20.0' }))
  assert.throws(() => productVersionOutput(['--check-build'], root, { GITHUB_REF_TYPE: 'tag', GITHUB_REF_NAME: 'v1.20' }), /v1\.20\.0/)
  assert.throws(() => productVersionOutput(['--check-build'], root, { GITHUB_REF_TYPE: 'tag' }), /v1\.20\.0/)
})
