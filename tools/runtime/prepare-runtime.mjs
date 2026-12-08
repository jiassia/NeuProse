import { createHash } from 'node:crypto'
import { spawnSync } from 'node:child_process'
import {
  chmodSync,
  createReadStream,
  createWriteStream,
  existsSync,
  mkdtempSync,
  readFileSync,
  renameSync,
  rmSync,
} from 'node:fs'
import { basename, dirname, join } from 'node:path'
import { Readable, Transform } from 'node:stream'
import { pipeline } from 'node:stream/promises'
import { fileURLToPath } from 'node:url'

const directory = dirname(fileURLToPath(import.meta.url))
const repository = join(directory, '../..')
const manifest = JSON.parse(readFileSync(join(directory, 'manifest.json'), 'utf8'))
const { platform, arch } = process
const version = '24.11.1'
const windows = platform === 'win32'
// Pinned from the signed checksum list for the official Node.js release.
const releases = {
  'win32-x64': [
    'win-x64/node.exe',
    'f13ac3ca23248dc389507e8fe38c34489ab7edb3e6d6700eb6da6a0b7e128eaf',
  ],
  'darwin-arm64': [
    `node-v${version}-darwin-arm64.tar.gz`,
    'b05aa3a66efe680023f930bd5af3fdbbd542794da5644ca2ad711d68cbd4dc35',
  ],
  'darwin-x64': [
    `node-v${version}-darwin-x64.tar.gz`,
    '096081b6d6fcdd3f5ba0f5f1d44a47e83037ad2e78eada26671c252fe64dd111',
  ],
  'linux-x64': [
    `node-v${version}-linux-x64.tar.xz`,
    '60e3b0a8500819514aca603487c254298cd776de0698d3cd08f11dba5b8289a8',
  ],
}
const release = releases[`${platform}-${arch}`]
if (!release) throw new Error(`The agent runtime is unavailable for ${platform}/${arch}.`)
const [artifact, checksum] = release

async function digestFile(path) {
  const hash = createHash('sha256')
  for await (const chunk of createReadStream(path)) hash.update(chunk)
  return hash.digest('hex')
}

async function downloadNode(path) {
  console.log(`Downloading Node.js ${version} for ${platform}/${arch}`)
  const response = await fetch(`https://nodejs.org/dist/v${version}/${artifact}`, {
    signal: AbortSignal.timeout(5 * 60 * 1000),
  })
  if (!response.ok || !response.body)
    throw new Error(`Node download failed: HTTP ${response.status}`)
  const hash = createHash('sha256')
  let received = 0
  const progress = new Transform({
    transform(chunk, _encoding, callback) {
      received += chunk.length
      if (received > 128 * 1024 * 1024) return callback(new Error('Node download is too large'))
      hash.update(chunk)
      callback(null, chunk)
    },
  })
  await pipeline(
    Readable.fromWeb(response.body),
    progress,
    createWriteStream(path, { flags: 'wx' }),
  )
  if (hash.digest('hex') !== checksum) throw new Error('Node distribution checksum mismatch.')
}

function run(command, args, cwd, shell = false) {
  const result = spawnSync(command, args, { cwd, stdio: 'inherit', shell })
  if (result.error) throw result.error
  if (result.status !== 0) throw new Error(`${command} exited with status ${result.status}`)
}

const nodePath = join(directory, windows ? 'node.exe' : 'node')
const existingHash = windows
  ? checksum
  : manifest.node?.version === version &&
      manifest.node.platform === platform &&
      manifest.node.arch === arch &&
      manifest.origin?.nodeArchiveSha256 === checksum
    ? manifest.node.sha256
    : undefined
if (existsSync(nodePath)) {
  if (!existingHash || (await digestFile(nodePath)) !== existingHash)
    throw new Error('Existing agent runtime Node checksum does not match the manifest.')
} else {
  const staging = mkdtempSync(join(directory, '.node-release-'))
  const download = join(staging, basename(artifact))
  try {
    await downloadNode(download)
    if (windows) {
      renameSync(download, nodePath)
    } else {
      const stem = artifact.replace(/\.tar\.(?:gz|xz)$/, '')
      run('tar', ['-xf', download, '--strip-components=2', `${stem}/bin/node`], staging)
      const executable = join(staging, 'node')
      chmodSync(executable, 0o755)
      renameSync(executable, nodePath)
    }
  } finally {
    rmSync(staging, { recursive: true, force: true })
  }
}

run(
  process.execPath,
  [
    join(directory, 'build-release-manifest.mjs'),
    `--verified-node=${version}`,
    ...(!windows ? [`--node-archive=${checksum}`] : []),
  ],
  repository,
)
console.log('Installing agent runtime dependencies')
run(
  windows ? 'npm.cmd' : 'npm',
  ['ci', '--omit=dev', '--no-audit', '--no-fund'],
  directory,
  windows,
)
run(process.execPath, [join(repository, 'tools/check-agent-runtime.cjs')], repository)
