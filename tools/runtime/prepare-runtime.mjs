import { createHash } from 'node:crypto'
import { spawnSync } from 'node:child_process'
import {
  createReadStream,
  createWriteStream,
  existsSync,
  readFileSync,
  renameSync,
  unlinkSync,
} from 'node:fs'
import { dirname, join } from 'node:path'
import { Readable, Transform } from 'node:stream'
import { pipeline } from 'node:stream/promises'
import { fileURLToPath } from 'node:url'

const directory = dirname(fileURLToPath(import.meta.url))
const repository = join(directory, '../..')
const manifest = JSON.parse(readFileSync(join(directory, 'manifest.json'), 'utf8'))
const { version, platform, arch, sha256 } = manifest.node ?? {}

if (
  process.platform !== 'win32' ||
  process.arch !== 'x64' ||
  platform !== 'win32' ||
  arch !== 'x64'
) {
  throw new Error('The bundled agent runtime is currently prepared for Windows x64 only.')
}
if (!/^\d+\.\d+\.\d+$/.test(version ?? '') || !/^[a-f0-9]{64}$/.test(sha256 ?? '')) {
  throw new Error('The agent runtime manifest has an invalid Node version or checksum.')
}

async function digestFile(path) {
  const hash = createHash('sha256')
  for await (const chunk of createReadStream(path)) hash.update(chunk)
  return hash.digest('hex')
}

const nodePath = join(directory, 'node.exe')
if (existsSync(nodePath)) {
  if ((await digestFile(nodePath)) !== sha256)
    throw new Error('Existing agent runtime Node checksum does not match the manifest.')
} else {
  const base = `https://nodejs.org/dist/v${version}`
  const checksums = await fetch(`${base}/SHASUMS256.txt`)
  if (!checksums.ok) throw new Error(`Node checksum download failed: HTTP ${checksums.status}`)
  const entry = (await checksums.text())
    .split(/\r?\n/)
    .find((line) => line.trim().endsWith(' win-x64/node.exe'))
  if (!entry || entry.trim().split(/\s+/)[0] !== sha256)
    throw new Error('The pinned Node checksum differs from the official release.')
  console.log(`Downloading Node.js ${version} for the agent runtime`)
  const response = await fetch(`${base}/win-x64/node.exe`, {
    signal: AbortSignal.timeout(30 * 60 * 1000),
  })
  if (!response.ok) throw new Error(`Node download failed: HTTP ${response.status}`)
  if (!response.body) throw new Error('Node download returned an empty response.')
  const temporary = `${nodePath}.${process.pid}.tmp`
  try {
    const hash = createHash('sha256')
    let received = 0
    let nextReport = 10 * 1024 * 1024
    const progress = new Transform({
      transform(chunk, _encoding, callback) {
        hash.update(chunk)
        received += chunk.length
        if (received >= nextReport) {
          console.log(`Downloaded ${Math.floor(received / 1024 / 1024)} MiB`)
          nextReport += 10 * 1024 * 1024
        }
        callback(null, chunk)
      },
    })
    await pipeline(
      Readable.fromWeb(response.body),
      progress,
      createWriteStream(temporary, { flags: 'wx' }),
    )
    if (hash.digest('hex') !== sha256)
      throw new Error('Downloaded Node checksum does not match the manifest.')
    renameSync(temporary, nodePath)
  } finally {
    if (existsSync(temporary)) unlinkSync(temporary)
  }
}

function run(command, args, cwd, shell = false) {
  const result = spawnSync(command, args, { cwd, stdio: 'inherit', shell })
  if (result.error) throw result.error
  if (result.status !== 0) throw new Error(`${command} exited with status ${result.status}`)
}

console.log('Installing agent runtime dependencies')
run('npm.cmd', ['ci', '--omit=dev', '--no-audit', '--no-fund'], directory, true)
run(process.execPath, [join(directory, 'build-release-manifest.mjs')], repository)
run(process.execPath, [join(repository, 'tools/check-agent-runtime.cjs')], repository)
