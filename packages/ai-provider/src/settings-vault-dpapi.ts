import { spawnSync } from 'node:child_process'
import { Worker } from 'node:worker_threads'
import { win32 } from 'node:path'

import { MAX_AI_SETTINGS_BYTES, MAX_AI_SETTINGS_CIPHERTEXT_BYTES, type SettingsVaultCipher, type SettingsVaultSyncCipher } from './settings-vault'

const MAX_FRAME = Math.ceil(MAX_AI_SETTINGS_CIPHERTEXT_BYTES / 3) * 4
const script = (operation: 'Protect' | 'Unprotect') => Buffer.from(`
$ErrorActionPreference = 'Stop'
try {
  Add-Type -AssemblyName System.Security
  $inputBytes = [Convert]::FromBase64String([Console]::In.ReadToEnd())
  $scope = [System.Security.Cryptography.DataProtectionScope]::CurrentUser
  $purpose = [Text.Encoding]::UTF8.GetBytes('NeuProse AI Settings Vault, version 1')
  $outputBytes = [System.Security.Cryptography.ProtectedData]::${operation}($inputBytes, $purpose, $scope)
  [Console]::Write([Convert]::ToBase64String($outputBytes))
} catch {
  exit 1
}
`, 'utf16le').toString('base64')

const commands = { Protect: script('Protect'), Unprotect: script('Unprotect') }
type Operation = keyof typeof commands
function dpapiInvocation(operation: Operation, value: Uint8Array) {
  const root = process.env.SystemRoot
  if (process.platform !== 'win32' || !root || !/^[a-z]:[\\/]/i.test(root)) {
    throw new Error('Windows current-user credential storage is unavailable')
  }
  const systemDirectory = win32.join(root, 'System32')
  const powershellDirectory = win32.join(systemDirectory, 'WindowsPowerShell', 'v1.0')
  const executable = win32.join(powershellDirectory, 'powershell.exe')
  if (!value.length || value.length > (operation === 'Protect'
    ? MAX_AI_SETTINGS_BYTES : MAX_AI_SETTINGS_CIPHERTEXT_BYTES)) {
    throw new Error('AI settings exceed the vault limit')
  }
  const input = Buffer.from(Buffer.from(value.buffer, value.byteOffset, value.byteLength).toString('base64'), 'ascii')
  // Only the static command is sent as an argument. Input/output never pass through a
  // shell, command line, environment variable, temporary file or application log.
  return { executable, input,
    args: ['-NoLogo', '-NoProfile', '-NonInteractive', '-EncodedCommand', commands[operation]],
    options: { windowsHide: true, encoding: 'ascii' as const, cwd: systemDirectory,
      env: { SystemRoot: root, windir: root, PSModulePath: win32.join(powershellDirectory, 'Modules') },
      timeout: 8000, maxBuffer: MAX_FRAME },
  }
}

function decodeOutput(operation: Operation, output: string): Uint8Array {
  if (!output || !/^[A-Za-z0-9+/]+={0,2}$/.test(output) || output.length % 4 !== 0) {
    throw new Error('Windows current-user credential operation failed')
  }
  const decoded = Buffer.from(output, 'base64')
  if (decoded.toString('base64') !== output) throw new Error('Invalid Windows credential response')
  if (decoded.length > (operation === 'Protect'
    ? MAX_AI_SETTINGS_CIPHERTEXT_BYTES : MAX_AI_SETTINGS_BYTES)) {
    decoded.fill(0)
    throw new Error('Invalid Windows credential response')
  }
  return decoded
}

function windowsDpapi(operation: Operation, value: Uint8Array): Uint8Array {
  const { executable, args, input, options } = dpapiInvocation(operation, value)
  try {
    const result = spawnSync(executable, args, { ...options, input, stdio: ['pipe', 'pipe', 'ignore'] })
    if (result.error || result.status !== 0) throw new Error('Windows current-user credential operation failed')
    return decodeOutput(operation, result.stdout)
  } finally {
    input.fill(0)
  }
}

// Even an asynchronous child API launches the first process synchronously on
// Windows. Keep that launch, as well as the bounded I/O, off the UI thread.
// Static code: the only variable inputs are data sent over the worker channel.
const dpapiWorker = `/* NeuProse DPAPI worker v1 */
const { parentPort, workerData } = require('node:worker_threads')
const { execFile } = require('node:child_process')
const { executable, args, options, input } = workerData
const child = execFile(executable, args, { ...options, encoding: 'buffer' }, (error, output) => {
  const bytes = error || !output ? null : Uint8Array.from(output)
  output?.fill(0)
  input.fill(0)
  parentPort.postMessage(bytes, bytes ? [bytes.buffer] : [])
  parentPort.close()
})
parentPort.once('message', () => child.kill())
child.stdin?.on('error', () => child.kill())
child.stdin?.end(input, () => input.fill(0))
`

const activeDpapiWorkers = new Set<Worker>()
function requestWorkerStop(worker: Worker): void {
  try { worker.postMessage('stop') } catch { /* already closed */ }
}
function terminateWorker(worker: Worker): void {
  if (activeDpapiWorkers.delete(worker)) void worker.terminate().catch(() => {})
}

/** Called after the app gives accepted settings writes their chance to finish. */
export async function stopWindowsDpapiWorkers(): Promise<void> {
  const workers = [...activeDpapiWorkers]
  if (!workers.length) return
  let timer: ReturnType<typeof setTimeout> | undefined
  try {
    await Promise.race([
      Promise.all(workers.map(worker => new Promise<void>(done => {
        worker.once('exit', () => done())
        requestWorkerStop(worker)
      }))),
      new Promise<void>(done => { timer = setTimeout(done, 750) }),
    ])
  } finally {
    if (timer) clearTimeout(timer)
    for (const worker of workers) terminateWorker(worker)
  }
}

async function windowsDpapiAsync(operation: Operation, value: Uint8Array): Promise<Uint8Array> {
  const { executable, args, input, options } = dpapiInvocation(operation, value)
  const request = Uint8Array.from(input)
  input.fill(0)
  try {
    const bytes = await new Promise<Uint8Array>((done, reject) => {
      const worker = new Worker(dpapiWorker, {
        eval: true, env: {}, execArgv: [],
        workerData: { executable, args, options, input: request }, transferList: [request.buffer],
      })
      activeDpapiWorkers.add(worker)
      const fail = () => {
        clearTimeout(timer)
        reject(new Error('Windows current-user credential operation failed'))
      }
      const timer = setTimeout(() => {
        requestWorkerStop(worker)
        const cleanup = setTimeout(() => terminateWorker(worker), 750)
        worker.once('exit', () => clearTimeout(cleanup))
        fail()
      }, options.timeout + 1000)
      worker.once('error', fail).once('exit', () => {
        activeDpapiWorkers.delete(worker)
        fail()
      }).once('message', (reply: unknown) => {
        if (!(reply instanceof Uint8Array)) return fail()
        clearTimeout(timer)
        done(reply)
      })
    })
    try { return decodeOutput(operation, Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).toString('ascii')) }
    finally { bytes.fill(0) }
  } finally {
    if (request.byteLength) request.fill(0)
  }
}

export const windowsDpapiCipher: SettingsVaultSyncCipher = {
  id: 'windows-dpapi-current-user-v1',
  seal: value => windowsDpapi('Protect', value),
  open: value => windowsDpapi('Unprotect', value),
}
export const windowsDpapiAsyncCipher: SettingsVaultCipher = {
  id: windowsDpapiCipher.id,
  seal: value => windowsDpapiAsync('Protect', value),
  open: value => windowsDpapiAsync('Unprotect', value),
}
