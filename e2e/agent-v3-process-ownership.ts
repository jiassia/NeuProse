import { execFile } from 'node:child_process'
import { promisify } from 'node:util'
import { resolve } from 'node:path'

export interface ProcessIdentity {
  pid: number
  parentPid: number
  name: string
  createdAt: string
  role: string
}
export interface AppProcessEvidence {
  launchId: string
  launchStartedAt: number
  capturedAt: number
  mainPid: number
  launcherPid?: number
  launcherRunning: boolean
  metrics: { pid: number; creationTime: number; type: string }[]
}
export interface AuthenticatedProcess extends ProcessIdentity {
  launchId: string
  launchStartedAt: number
  proof: 'app-metric' | 'live-launcher' | 'authenticated-worker'
}
export interface ProcessAudit {
  owned: AuthenticatedProcess[]
  rejected: { pid: number; reason: string }[]
}
const authenticated = new WeakSet<object>()
const workerNames = new Set(['node.exe', 'node', 'xlsx-sidecar.exe', 'xlsx-sidecar', 'win-ocr.exe'])
const workerRoles = new Set(['dsh-host', 'dsh-sdk-carrier', 'native-sidecar', 'native-ocr'])
const protectedExternalImages = new Set(['onedrive.sync.service.exe', 'onedrive.exe'])
const validPid = (pid: number) => Number.isSafeInteger(pid) && pid > 0
const timestamp = (row: ProcessIdentity) => Date.parse(row.createdAt)

export function auditAppProcessOwnership(
  inventory: readonly ProcessIdentity[],
  evidence: AppProcessEvidence,
): ProcessAudit {
  const owned = new Map<number, AuthenticatedProcess>()
  const rejected: ProcessAudit['rejected'] = []
  const rows = new Map(inventory.map((row) => [row.pid, row]))
  const withinLaunch = (row: ProcessIdentity) =>
    validPid(row.pid) &&
    !protectedExternalImages.has(row.name.toLowerCase()) &&
    Number.isFinite(timestamp(row)) &&
    timestamp(row) >= evidence.launchStartedAt &&
    timestamp(row) <= evidence.capturedAt
  const add = (row: ProcessIdentity, proof: AuthenticatedProcess['proof'], role = row.role) => {
    const identity: AuthenticatedProcess = Object.freeze({
      ...row,
      role,
      launchId: evidence.launchId,
      launchStartedAt: evidence.launchStartedAt,
      proof,
    })
    authenticated.add(identity)
    owned.set(row.pid, identity)
  }
  if (
    !evidence.launchId ||
    !Number.isFinite(evidence.launchStartedAt) ||
    !Number.isFinite(evidence.capturedAt) ||
    evidence.capturedAt < evidence.launchStartedAt
  )
    return { owned: [], rejected: [{ pid: evidence.mainPid, reason: 'invalid-launch-evidence' }] }
  const mainMetric = evidence.metrics.find(
    (metric) => metric.type === 'Browser' && metric.pid === evidence.mainPid,
  )
  const matchesMetric = (row: ProcessIdentity, metric: { creationTime: number }) =>
    withinLaunch(row) &&
    Number.isFinite(metric.creationTime) &&
    Math.floor(metric.creationTime) === timestamp(row)
  const main = rows.get(evidence.mainPid)
  if (!mainMetric || !main || !matchesMetric(main, mainMetric))
    return { owned: [], rejected: [{ pid: evidence.mainPid, reason: 'main-not-authenticated' }] }
  for (const metric of evidence.metrics) {
    const row = rows.get(metric.pid)
    if (row && matchesMetric(row, metric))
      add(row, 'app-metric', metric.pid === evidence.mainPid ? 'electron-main' : 'electron-child')
    else rejected.push({ pid: metric.pid, reason: 'metric-identity-mismatch-or-outside-launch' })
  }
  const launcher = evidence.launcherPid ? rows.get(evidence.launcherPid) : undefined
  if (
    launcher &&
    evidence.launcherRunning &&
    main.parentPid === launcher.pid &&
    withinLaunch(launcher) &&
    timestamp(launcher) <= timestamp(main)
  )
    add(launcher, 'live-launcher', 'electron-launcher')

  for (let changed = true; changed;) {
    changed = false
    for (const row of inventory) {
      if (owned.has(row.pid)) continue
      const parent = owned.get(row.parentPid)
      if (!parent || parent.proof === 'live-launcher') continue
      if (
        withinLaunch(row) &&
        timestamp(row) >= timestamp(parent) &&
        workerNames.has(row.name.toLowerCase()) &&
        workerRoles.has(row.role)
      ) {
        add(row, 'authenticated-worker')
        changed = true
      }
    }
  }
  for (const row of inventory)
    if (!owned.has(row.pid) && (owned.has(row.parentPid) || row.parentPid === evidence.launcherPid))
      rejected.push({
        pid: row.pid,
        reason:
          timestamp(row) < evidence.launchStartedAt
            ? 'predates-launch'
            : 'no-authenticated-app-metric-or-worker-lineage',
      })
  return { owned: [...owned.values()], rejected }
}

export function sameProcessIdentity(left: ProcessIdentity, right: ProcessIdentity): boolean {
  return (
    validPid(left.pid) &&
    left.pid === right.pid &&
    Number.isFinite(timestamp(left)) &&
    left.createdAt === right.createdAt &&
    left.name.toLowerCase() === right.name.toLowerCase()
  )
}

export function planAuthenticatedProcessCleanup(
  captured: readonly AuthenticatedProcess[],
  current: readonly ProcessIdentity[],
): AuthenticatedProcess[] {
  return captured.filter(
    (candidate, index) =>
      authenticated.has(candidate) &&
      candidate.launchId.length > 0 &&
      timestamp(candidate) >= candidate.launchStartedAt &&
      !protectedExternalImages.has(candidate.name.toLowerCase()) &&
      captured.findIndex((row) => sameProcessIdentity(row, candidate)) === index &&
      current.some((row) => sameProcessIdentity(candidate, row)),
  )
}

export interface TerminationResult {
  pid: number
  status:
    | 'dry-run'
    | 'not-authenticated'
    | 'identity-changed'
    | 'already-exited'
    | 'terminated-confirmed'
    | 'termination-not-confirmed'
  attempted: boolean
}
const executeFile = promisify(execFile)
function creationMicros(iso: string): string {
  const match = /^(\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2})(?:\.(\d{1,7}))?(?:Z|\+00:00)$/.exec(iso)
  if (!match) throw new Error('A UTC creation-time identity is required')
  const milliseconds = Date.parse(`${match[1]}.000Z`)
  if (!Number.isFinite(milliseconds)) throw new Error('Invalid process creation time')
  return (
    (BigInt(milliseconds) * 10000n +
      BigInt((match[2] ?? '').padEnd(7, '0')) +
      116444736000000000n) /
    10n
  ).toString()
}

export async function terminateAuthenticatedProcess(
  candidate: AuthenticatedProcess,
  options: {
    mode: 'dry-run' | 'terminate'
    execute?: (pid: number, creationMicros: string, dryRun: boolean) => Promise<TerminationResult>
  },
): Promise<TerminationResult> {
  if (
    !authenticated.has(candidate) ||
    timestamp(candidate) < candidate.launchStartedAt ||
    protectedExternalImages.has(candidate.name.toLowerCase())
  )
    return { pid: candidate.pid, status: 'not-authenticated', attempted: false }
  if (options.mode === 'dry-run' && !options.execute)
    return { pid: candidate.pid, status: 'dry-run', attempted: false }
  const execute =
    options.execute ??
    (async (pid, created, dryRun) => {
      if (process.platform !== 'win32')
        throw new Error('Identity-bound automatic test termination is only implemented on Windows')
      const executable = resolve(
        process.env.SystemRoot ?? 'C:\\Windows',
        'System32/WindowsPowerShell/v1.0/powershell.exe',
      )
      const args = [
        '-NoProfile',
        '-NonInteractive',
        '-File',
        resolve(__dirname, '../tools/terminate-owned-test-process.ps1'),
        '-OwnedProcessId',
        String(pid),
        '-ExpectedCreationMicros',
        created,
        ...(dryRun ? ['-DryRun'] : []),
      ]
      const { stdout } = await executeFile(executable, args, {
        windowsHide: true,
        timeout: 45_000,
        maxBuffer: 64 * 1024,
      })
      return JSON.parse(stdout) as TerminationResult
    })
  return execute(candidate.pid, creationMicros(candidate.createdAt), options.mode === 'dry-run')
}
