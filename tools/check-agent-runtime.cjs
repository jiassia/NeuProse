const { createHash } = require('node:crypto')
const { execFileSync } = require('node:child_process')
const { existsSync, readFileSync, readdirSync, realpathSync, statSync } = require('node:fs')
const { isAbsolute, join, relative, resolve, sep } = require('node:path')
const { verifyReleaseLock } = require('./agent-release-lock.cjs')

function inside(root, path) {
  const rel = relative(root, path)
  return rel === '' || (!isAbsolute(rel) && rel !== '..' && !rel.startsWith(`..${sep}`))
}

function verifyAgentRuntimeResources({ root, platform, arch, executeNode = true, sourceRoot }) {
  root = realpathSync(resolve(root))
  const fail = (message) => {
    throw new Error(`Agent runtime package: ${message}`)
  }
  const manifestBytes = readFileSync(join(root, 'manifest.json'))
  const manifest = JSON.parse(manifestBytes.toString('utf8'))
  if (manifest.node?.platform !== platform || manifest.node?.arch !== arch) {
    fail(
      `fixed Node is ${manifest.node?.platform}/${manifest.node?.arch}, package requires ${platform}/${arch}`,
    )
  }
  const version = String(manifest.node?.version ?? '').replace(/^v/, '')
  const parts = version.split('.').map(Number)
  if (
    !/^\d+\.\d+\.\d+$/.test(version) ||
    parts.length !== 3 ||
    !parts.every((part) => Number.isSafeInteger(part) && part >= 0) ||
    parts[0] < 24 ||
    (parts[0] === 24 && parts[1] < 9)
  ) {
    fail('Node must be a fixed version >=24.9.0')
  }
  const binary = platform === 'win32' ? 'node.exe' : 'node'
  const required = [
    binary,
    'host.mjs',
    'carrier.mjs',
    'provider-compat.mjs',
    'deepseek-account.mjs',
    'product-profile.json',
    'owned-process-driver.ps1',
    'package.json',
    'package-lock.json',
    'NOTICE',
  ]
  if (!manifest.files || typeof manifest.files !== 'object') fail('manifest files are missing')
  for (const name of required) {
    if (!existsSync(join(root, name))) fail(`missing ${name}`)
    const expected = manifest.files[name]
    if (typeof expected !== 'string' || !/^[a-f0-9]{64}$/.test(expected))
      fail(`missing sha256 for ${name}`)
  }
  for (const [name, expected] of Object.entries(manifest.files)) {
    const path = resolve(root, name)
    if (!inside(root, path) || !inside(root, realpathSync(path)))
      fail(`resource escapes package: ${name}`)
    const actual = createHash('sha256').update(readFileSync(path)).digest('hex')
    if (actual !== expected) fail(`sha256 mismatch: ${name}`)
  }
  const verifiedFiles = { ...manifest.files }
  const releaseLock = verifyReleaseLock({ root, manifest, sourceRoot, verifiedFiles })
  const pkg = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8'))
  const lock = JSON.parse(readFileSync(join(root, 'package-lock.json'), 'utf8'))
  const pins = (dependencies) =>
    JSON.stringify(
      Object.entries(dependencies ?? {}).sort(([left], [right]) => left.localeCompare(right)),
    )
  if (pins(lock.packages?.['']?.dependencies) !== pins(pkg.dependencies))
    fail('package dependency pins differ from the lock')
  for (const [name, dependency] of Object.entries(pkg.dependencies ?? {})) {
    if (!/^\d+\.\d+\.\d+(?:-[a-zA-Z0-9.-]+)?$/.test(dependency))
      fail(`dependency is not version-pinned: ${name}`)
  }
  for (const [name, entry] of Object.entries(lock.packages ?? {})) {
    if (
      entry.link ||
      /^(?:file:|link:|workspace:)/.test(entry.resolved ?? '') ||
      /^(?:file:|link:|workspace:)/.test(entry.version ?? '')
    ) {
      fail(`local dependency link in lock: ${name}`)
    }
  }
  for (const name of ['dsh', 'dsh-sdk-client', 'dsh-sdk-jsonrpc-server', 'dsh-sdk-protocol']) {
    const installed = JSON.parse(
      readFileSync(join(root, 'node_modules', '@deepseek-ai', name, 'package.json'), 'utf8'),
    )
    const expected = name === 'dsh' ? manifest.runtime?.version : manifest.sdk?.version
    if (!expected || installed.version !== expected)
      fail(`version mismatch for @deepseek-ai/${name}`)
  }

  const scan = (directory) => {
    for (const entry of readdirSync(directory, { withFileTypes: true })) {
      const path = join(directory, entry.name)
      if (entry.isSymbolicLink()) {
        if (!inside(root, realpathSync(path)))
          fail(`dependency link escapes package: ${relative(root, path)}`)
      } else if (entry.isDirectory()) scan(path)
    }
  }
  scan(join(root, 'node_modules'))
  let observed
  if (executeNode) {
    const env = {}
    for (const key of ['SystemRoot', 'WINDIR', 'TEMP', 'TMP'])
      if (process.env[key]) env[key] = process.env[key]
    const output = execFileSync(
      join(root, binary),
      [
        '-p',
        'JSON.stringify({version:process.versions.node,arch:process.arch,platform:process.platform})',
      ],
      {
        encoding: 'utf8',
        shell: false,
        timeout: 10_000,
        windowsHide: true,
        env,
      },
    )
    observed = JSON.parse(output)
    if (observed.version !== version || observed.platform !== platform || observed.arch !== arch)
      fail('bundled Node probe differs from the fixed manifest')
  }
  return {
    status: 'verified',
    root,
    node: manifest.node,
    runtime: manifest.runtime,
    sdk: manifest.sdk,
    releaseLock,
    observed,
    manifestSha256: createHash('sha256').update(manifestBytes).digest('hex'),
    resourceHashes: verifiedFiles,
    resourceStats: Object.fromEntries(
      Object.keys(verifiedFiles).map((name) => {
        const stat = statSync(join(root, name))
        return [name, { size: stat.size, mtimeMs: stat.mtimeMs }]
      }),
    ),
    checkedFiles: Object.keys(verifiedFiles).length,
  }
}

module.exports = { verifyAgentRuntimeResources }

if (require.main === module) {
  const [root = resolve(__dirname, 'runtime'), platform = process.platform, arch = process.arch] =
    process.argv.slice(2)
  try {
    process.stdout.write(
      JSON.stringify(verifyAgentRuntimeResources({ root, platform, arch }), null, 2) + '\n',
    )
  } catch (error) {
    process.stderr.write(String(error.message ?? error) + '\n')
    process.exitCode = 1
  }
}
