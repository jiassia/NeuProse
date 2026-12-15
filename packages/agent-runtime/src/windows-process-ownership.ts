import { execFile, spawn, type ChildProcessWithoutNullStreams } from 'node:child_process'
import { createHash } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { basename, join, resolve } from 'node:path'
import { promisify } from 'node:util'
import { RuntimeError } from './types'

export interface RuntimeProcessIdentity {
  pid: number
  parentPid: number
  executable: string
  arguments: string[]
  creationFileTime: string
  running: boolean
}
export interface RuntimeWorkerProcessSpec {
  runtimeDirectory: string
  dataDirectory: string
  rootPid: number
  parentPid: number
  nonce: string
  launchedAfterFileTime: string
}
interface ProcessInspection { processes: RuntimeProcessIdentity[]; failures: Array<{ pid: number; reason: string }> }
interface DriverResult extends ProcessInspection { terminated?: number[]; confirmed?: boolean }
type Driver = (request: { mode: 'inspect' | 'terminate'; spec: RuntimeWorkerProcessSpec; candidates: RuntimeProcessIdentity[] }) => Promise<DriverResult>
const pathKey = (value: string) => value.replaceAll('/', '\\').replace(/\\+$/, '').toLowerCase()
const validPid = (value: number) => Number.isSafeInteger(value) && value > 0
const ticks = (value: string) => /^\d{17,20}$/.test(value) ? BigInt(value) : undefined
const authenticated = new WeakSet<RuntimeProcessIdentity>()
export const windowsFileTime = (milliseconds: number) => (BigInt(Math.trunc(milliseconds)) * 10000n + 116444736000000000n).toString()
function consoleCompanion(row: RuntimeProcessIdentity): boolean {
  return pathKey(row.executable) === pathKey(resolve(process.env.SystemRoot ?? 'C:\\Windows', 'System32/conhost.exe')) &&
    row.arguments.length === 2 && pathKey(row.arguments[0]!.replace(/^\\\?\?\\/, '')) === pathKey(row.executable) && /^0x[0-9a-f]+$/i.test(row.arguments[1]!)
}

function expectedArguments(spec: RuntimeWorkerProcessSpec, role: 'host' | 'sdk'): string[] {
  const executable = join(spec.runtimeDirectory, 'node.exe')
  return role === 'host'
    ? [executable, join(spec.runtimeDirectory, 'host.mjs'), '--neuprose-worker', spec.nonce]
    : [executable, join(spec.runtimeDirectory, 'node_modules', '@deepseek-ai', 'dsh', 'lib', 'bin.js'), '--profile', 'sdk', '--patch', join(spec.dataDirectory, 'product.patch.json')]
}
function argumentsMatch(actual: string[], expected: string[]): boolean {
  return actual.length === expected.length && actual.every((value, index) =>
    [0, 1, 5].includes(index) && /[\\/]/.test(expected[index]!) ? pathKey(value) === pathKey(expected[index]!) : value === expected[index])
}
export function sameRuntimeProcess(left: RuntimeProcessIdentity, right: RuntimeProcessIdentity): boolean {
  return validPid(left.pid) && left.pid === right.pid && left.parentPid === right.parentPid &&
    ticks(left.creationFileTime) !== undefined && left.creationFileTime === right.creationFileTime &&
    pathKey(left.executable) === pathKey(right.executable) && argumentsMatch(left.arguments, right.arguments)
}

export function auditRuntimeWorkerProcesses(
  spec: RuntimeWorkerProcessSpec,
  inspection: ProcessInspection,
  captured: readonly RuntimeProcessIdentity[] = [],
): { owned: RuntimeProcessIdentity[]; rejected: Array<{ pid: number; reason: string }> } {
  const rejected = [...inspection.failures], owned: RuntimeProcessIdentity[] = []
  const rows = new Map(inspection.processes.map(row => [row.pid, row]))
  const baseline = captured.find(row => row.pid === spec.rootPid && authenticated.has(row))
  const root = rows.get(spec.rootPid)
  const minimum = ticks(spec.launchedAfterFileTime)
  const basic = (row: RuntimeProcessIdentity, role: 'host' | 'sdk') =>
    validPid(row.pid) && ticks(row.creationFileTime) !== undefined && minimum !== undefined &&
    ticks(row.creationFileTime)! >= minimum && pathKey(row.executable) === pathKey(join(spec.runtimeDirectory, 'node.exe')) &&
    argumentsMatch(row.arguments, expectedArguments(spec, role))
  const add = (row: RuntimeProcessIdentity) => {
    const proof = Object.freeze({ ...row, arguments: [...row.arguments] })
    Object.freeze(proof.arguments); authenticated.add(proof); owned.push(proof)
  }
  if (!spec.nonce || !validPid(spec.rootPid) || !validPid(spec.parentPid) || minimum === undefined)
    return { owned: [], rejected: [{ pid: spec.rootPid, reason: 'invalid-launch-evidence' }] }
  if (root) {
    if (!basic(root, 'host') || root.parentPid !== spec.parentPid || (baseline && !sameRuntimeProcess(baseline, root)))
      return { owned: [], rejected: [...rejected, { pid: root.pid, reason: 'root-identity-changed-or-unproven' }] }
    add(root)
  } else if (!baseline) return { owned: [], rejected: [...rejected, { pid: spec.rootPid, reason: 'root-never-authenticated' }] }

  for (const row of inspection.processes) {
    if (row.pid === spec.rootPid) continue
    if (consoleCompanion(row)) continue
    const former = captured.find(candidate => candidate.pid === row.pid && authenticated.has(candidate))
    if (former && !sameRuntimeProcess(former, row)) {
      rejected.push({ pid: row.pid, reason: 'captured-process-identity-changed' }); continue
    }

    if ((!root?.running && !former) || row.parentPid !== spec.rootPid || !basic(row, 'sdk') ||
      ticks(row.creationFileTime)! < ticks((root ?? baseline)!.creationFileTime)!) {
      rejected.push({ pid: row.pid, reason: 'not-the-authenticated-direct-sdk-child' }); continue
    }
    add(row)
  }
  for (const row of inspection.processes.filter(consoleCompanion)) {
    const parent = [...owned, ...captured.filter(candidate => authenticated.has(candidate))].find(candidate => candidate.pid === row.parentPid)
    if (!parent || ticks(row.creationFileTime) === undefined || ticks(row.creationFileTime)! < ticks(parent.creationFileTime)!)
      rejected.push({ pid: row.pid, reason: 'system-console-parent-is-not-authenticated' })
  }
  if (owned.filter(row => row.pid !== spec.rootPid).length > 1) rejected.push({ pid: spec.rootPid, reason: 'multiple-sdk-children-are-not-authenticated' })
  return { owned, rejected }
}

const executeFile = promisify(execFile)
const powershell = () => resolve(process.env.SystemRoot ?? 'C:\\Windows', 'System32/WindowsPowerShell/v1.0/powershell.exe')

interface ServedHelper {
  readonly digest: string
  readonly child: ChildProcessWithoutNullStreams
  queue: Promise<unknown>
  broken: boolean
}
const servedHelpers = new Map<string, ServedHelper>()

class HelperReplyError extends Error {}

function verifiedHelper(runtimeDirectory: string): { driverPath: string; digest: string } {
  const driverPath = join(runtimeDirectory, 'owned-process-driver.ps1')
  const manifest = JSON.parse(readFileSync(join(runtimeDirectory, 'manifest.json'), 'utf8'))
  const digest = createHash('sha256').update(readFileSync(driverPath)).digest('hex')
  if (manifest.files?.['owned-process-driver.ps1'] !== digest)
    throw new RuntimeError('PROTOCOL_MISMATCH', 'The fixed runtime ownership helper failed its manifest integrity check', 'none')
  return { driverPath, digest }
}

function servedHelper(driverPath: string, digest: string): ServedHelper {
  const key = pathKey(driverPath)
  const existing = servedHelpers.get(key)
  if (existing && existing.digest === digest && !existing.broken && existing.child.exitCode === null) return existing
  if (existing) existing.child.kill()

  const child = spawn(powershell(), ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', driverPath, '-Serve'], { windowsHide: true, stdio: ['pipe', 'pipe', 'pipe'] })
  const helper: ServedHelper = { digest, child, queue: Promise.resolve(), broken: false }
  child.on('error', () => { helper.broken = true })
  child.on('exit', () => { helper.broken = true; if (servedHelpers.get(key) === helper) servedHelpers.delete(key) })
  child.stdin.on('error', () => { helper.broken = true })
  child.stdout.setEncoding('utf8')
  child.stderr.resume()

  child.unref()
  for (const stream of [child.stdin, child.stdout, child.stderr] as unknown as { unref?: () => void }[]) stream.unref?.()
  servedHelpers.set(key, helper)
  return helper
}

function serveRequest(helper: ServedHelper, encoded: string, timeoutMs: number): Promise<DriverResult> {
  const run = helper.queue.then(() => new Promise<DriverResult>((resolveReply, reject) => {
    // An earlier queued request may have lost the pipe or timed out. Its
    // exit event can precede this listener, so don't wait another 20 seconds.
    if (helper.broken || helper.child.exitCode !== null || helper.child.signalCode !== null || !helper.child.stdin.writable) {
      reject(new Error('Ownership helper unavailable'))
      return
    }
    let buffer = ''
    const cleanup = () => {
      clearTimeout(timer)
      helper.child.stdout.off('data', onData)
      helper.child.off('exit', onExit)
      helper.child.off('error', onExit)
      helper.child.stdin.off('error', onExit)
      helper.child.stdout.off('end', onExit)
    }
    const onData = (chunk: string) => {
      buffer += chunk
      const end = buffer.indexOf('\n')
      if (end < 0) return
      cleanup()
      try {
        const reply = JSON.parse(buffer.slice(0, end).trim().replace(/^\uFEFF/, '')) as DriverResult & { error?: string }
        if (reply.error !== undefined) reject(new HelperReplyError(reply.error))
        else resolveReply(reply)
      } catch (error) {
        helper.broken = true
        reject(error instanceof Error ? error : new Error('Invalid helper reply'))
      }
    }
    const onExit = () => { cleanup(); helper.broken = true; reject(new Error('Ownership helper exited')) }

    const timer = setTimeout(() => { cleanup(); helper.broken = true; helper.child.kill(); reject(new Error('Ownership helper timed out')) }, timeoutMs)
    helper.child.stdout.on('data', onData)
    helper.child.once('exit', onExit)
    helper.child.once('error', onExit)
    helper.child.stdin.once('error', onExit)
    helper.child.stdout.once('end', onExit)
    try { helper.child.stdin.write(encoded + '\n') } catch { onExit() }
  }))
  helper.queue = run.catch(() => undefined)
  return run
}

export function prewarmWindowsRuntimeProcessDriver(runtimeDirectory: string): void {
  if (process.platform !== 'win32') return
  try {
    const { driverPath, digest } = verifiedHelper(runtimeDirectory)
    servedHelper(driverPath, digest)
  } catch {

  }
}

export async function runWindowsRuntimeProcessDriver(runtimeDirectory: string, request: Parameters<Driver>[0]): Promise<DriverResult> {
  if (process.platform !== 'win32') throw new Error('Windows runtime process ownership is unavailable')
  const { driverPath, digest } = verifiedHelper(runtimeDirectory)
  const encoded = Buffer.from(JSON.stringify(request)).toString('base64')
  try {
    return await serveRequest(servedHelper(driverPath, digest), encoded, 20000)
  } catch (error) {
    if (error instanceof HelperReplyError)
      throw new RuntimeError('HOST_UNAVAILABLE', 'The fixed runtime ownership helper could not run under the current Windows policy and access context', 'none')

  }
  try {
    const { stdout } = await executeFile(powershell(), ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', driverPath,
      '-EncodedRequest', encoded], { windowsHide: true, timeout: 20000, maxBuffer: 256 * 1024 })
    return JSON.parse(stdout.trim().replace(/^\uFEFF/, '')) as DriverResult
  } catch {
    throw new RuntimeError('HOST_UNAVAILABLE', 'The fixed runtime ownership helper could not run under the current Windows policy and access context', 'none')
  }
}

export class WindowsRuntimeWorkerOwnership {
  private captured: RuntimeProcessIdentity[] = []
  constructor(private readonly spec: RuntimeWorkerProcessSpec, private readonly driver: Driver = request => runWindowsRuntimeProcessDriver(spec.runtimeDirectory, request)) {}
  async capture(): Promise<void> {
    const inspection = await this.driver({ mode: 'inspect', spec: this.spec, candidates: this.captured })
    const audit = auditRuntimeWorkerProcesses(this.spec, inspection, this.captured)
    if (audit.rejected.length) {
      const reasons = audit.rejected.map(({ pid, reason }) => {
        const row = inspection.processes.find(process => process.pid === pid)
        if (!row) return `${pid}:${reason}`
        return `${pid}:${reason} (${basename(row.executable)}, parent ${row.parentPid})`
      })
      throw new Error(`Runtime process ownership could not be authenticated: ${reasons.join(',')}`)
    }
    this.captured = audit.owned
  }
  async terminateRemaining(): Promise<void> {
    const inspection = await this.driver({ mode: 'inspect', spec: this.spec, candidates: this.captured })
    const audit = auditRuntimeWorkerProcesses(this.spec, inspection, this.captured)
    if (audit.rejected.length) throw new Error('Runtime process identity changed or an unowned branch prevents confirmed shutdown')
    if (!audit.owned.some(row => row.running)) return
    const candidates = [...audit.owned, ...this.captured.filter(row => !audit.owned.some(current => current.pid === row.pid))]
    if (candidates.some(row => !authenticated.has(row))) throw new Error('Runtime process was not authenticated')
    const result = await this.driver({ mode: 'terminate', spec: this.spec, candidates })
    if (!result.confirmed || result.failures.length) throw new Error('Termination of every authenticated runtime handle could not be confirmed')
  }
  async confirmExited(): Promise<boolean> {
    const inspection = await this.driver({ mode: 'inspect', spec: this.spec, candidates: this.captured })
    const audit = auditRuntimeWorkerProcesses(this.spec, inspection, this.captured)
    if (audit.rejected.length) throw new Error('Runtime process identity changed during shutdown confirmation')
    return audit.owned.every(row => !row.running)
  }
}
