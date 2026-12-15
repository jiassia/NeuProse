import { spawn } from 'node:child_process'
import { createHash, randomUUID } from 'node:crypto'
import { constants } from 'node:fs'
import * as fs from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { StringDecoder } from 'node:string_decoder'
import type {
  LatexCompileRequest, LatexCompileResult, LatexDiagnostic, LatexSynctexForwardResult, LatexSynctexInverseResult,
} from '../../shared/ipc'
import { ProjectAuthority, type ProjectSnapshot } from '../project-authority'
import { BuildBroker, type BuildIdentity, type BuildTicket } from './build-broker'
import { addCjkFallback, cjkFallbackOffset } from './cjk-fallback'
import { stripLogControls } from './diagnostics'
import { FontCache } from './font-cache'
import { ToolchainManager, type PreparedToolchain } from './toolchain'
import {
  forwardSynctex, indexSynctex, inverseSynctex, MAX_SYNCTEX_BYTES, parseSynctexEnvironment,
  type SynctexIndex, validSynctexForward, validSynctexInverse,
} from './synctex'

const MAX_PDF_BYTES = 64 * 1024 * 1024
const MAX_LOG_BYTES = 128 * 1024
const LATEX_RERUN_NOTICE = 'NEUPROSE_LATEX_RERUN'
// ACL propagation on a prepared TeX Live tree may take longer than compilation itself.
const BROKER_TIMEOUT_MS = 600_000
const HELPER_TIMEOUT_MS = 240_000
const CANCEL_GRACE_MS = 600_000
const FONT_CACHE_WARMUP_THRESHOLD_MS = 15_000
const FONT_CACHE_REPEAT_THRESHOLD_MS = 2_000

interface ActiveCompile {
  projectId: string
  controller: AbortController
  buffers: LatexCompileRequest['buffers']
  saved: Map<string, string>
  snapshot?: ProjectSnapshot
  ticket?: BuildTicket
  sourceSetId?: string
}

interface SnapshotJob {
  snapshot: ProjectSnapshot
  toolchain: PreparedToolchain
  logOverflow: boolean
  helperDurationMs?: number
  hasFontCache?: boolean
  usedFontCache?: boolean
}

interface CompiledOutput {
  pdf: Buffer
  synctex: SynctexIndex | null
}

interface PublishedBuild extends CompiledOutput {
  projectId: string
  buildId: string
}

function redactLogPaths(text: string): string {
  return text
    .replace(/(?:file:\/\/|[a-z]:[\\/]|\\\\)[^\n]*/gi, '[path]')
    // 未加引号的路径允许包含空格和标点；无法确定边界时宁可隐藏行尾。
    .replace(/(^|[^\w./\\-])\/{1,2}(?![\s/])[^\n]+/gm, '$1[path]')
}

function cleanMessage(message: string): string {
  return redactLogPaths(stripLogControls(message)).replace(/[\r\n\t]/g, ' ').slice(0, 1024)
}

function cleanLog(text: string): { rawLog: string; logTruncated: boolean } {
  const clean = redactLogPaths(stripLogControls(text))
  const bytes = Buffer.from(clean, 'utf8')
  if (bytes.length <= MAX_LOG_BYTES) return { rawLog: clean, logTruncated: false }
  let end = MAX_LOG_BYTES
  while ((bytes[end] & 0xc0) === 0x80) end--
  return { rawLog: bytes.subarray(0, end).toString('utf8'), logTruncated: true }
}

function validPdf(bytes: Uint8Array): boolean {
  if (bytes.length < 64 || bytes.length > MAX_PDF_BYTES) return false
  const buffer = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  return buffer.subarray(0, 5).toString('ascii') === '%PDF-' &&
    buffer.subarray(Math.max(0, buffer.length - 2048)).includes(Buffer.from('%%EOF'))
}

function snapshotContentKey(snapshot: ProjectSnapshot, buffers: LatexCompileRequest['buffers']): string {
  const supplied = new Set(buffers.map((buffer) => buffer.fileId))
  const hash = createHash('sha256').update(snapshot.rootId).update('\0')
  for (const file of [...snapshot.files].sort((a, b) => a.relativePath.localeCompare(b.relativePath))) {
    const revision = supplied.has(file.fileId) ? createHash('sha256').update(file.bytes).digest('hex') : file.revision
    hash.update(file.relativePath).update('\0').update(revision).update('\0')
  }
  return hash.digest('hex')
}

function validRequest(request: unknown): request is LatexCompileRequest {
  if (!request || typeof request !== 'object') return false
  const value = request as Partial<LatexCompileRequest>
  let total = 0
  return typeof value.rootFileId === 'string' && value.rootFileId.length > 0 &&
    value.rootFileId.length <= 128 &&
    (value.retainBuildId === undefined || (typeof value.retainBuildId === 'string' && value.retainBuildId.length <= 128)) &&
    Array.isArray(value.buffers) && value.buffers.length <= 4096 &&
    value.buffers.every((buffer) => !!buffer && typeof buffer.fileId === 'string' &&
      buffer.fileId.length <= 128 && typeof buffer.revision === 'string' && buffer.revision.length <= 128 &&
      typeof buffer.text === 'string' && buffer.text.length <= 10 * 1024 * 1024 &&
      (total += buffer.text.length) <= 64 * 1024 * 1024)
}

async function readOutput(path: string, minimum: number, maximum: number): Promise<Buffer | null> {
  let handle: fs.FileHandle | undefined
  try {
    const expected = await fs.lstat(path)
    if (!expected.isFile() || expected.isSymbolicLink() || expected.nlink !== 1 ||
      expected.size < minimum || expected.size > maximum) return null
    handle = await fs.open(path, constants.O_RDONLY | (constants.O_NOFOLLOW ?? 0))
    const opened = await handle.stat()
    if (!opened.isFile() || opened.nlink !== 1 || opened.dev !== expected.dev ||
      opened.ino !== expected.ino || opened.size !== expected.size) return null
    const result = Buffer.alloc(opened.size)
    let offset = 0
    while (offset < result.length) {
      const read = await handle.read(result, offset, result.length - offset, offset)
      if (!read.bytesRead) return null
      offset += read.bytesRead
    }
    const after = await handle.stat()
    if (after.size !== opened.size || after.mtimeMs !== opened.mtimeMs || after.ctimeMs !== opened.ctimeMs)
      return null
    return result
  } catch {
    return null
  } finally {
    await handle?.close()
  }
}

/** Runs only the native isolation helper; an unavailable helper never falls back to the engine. */
export class CompileService {
  private readonly active = new Map<number, ActiveCompile>()
  private readonly owners = new Map<number, string>()
  private readonly jobs = new Map<string, SnapshotJob>()
  private readonly current = new Map<string, string>()
  private readonly candidates = new Map<string, CompiledOutput>()
  private readonly helperTimeouts = new Set<string>()
  private readonly published = new Map<number, PublishedBuild[]>()
  private readonly fontCompileObservations = new Map<string, { toolchain: string; content: string }>()
  private readonly broker: BuildBroker
  private readonly fontCache: FontCache

  constructor(private readonly manager: ToolchainManager) {
    this.fontCache = new FontCache(manager)
    this.broker = new BuildBroker({
      maxConcurrent: 2,
      maxQueued: 16,
      timeoutMs: BROKER_TIMEOUT_MS,
      logLimits: { maxCharacters: MAX_LOG_BYTES },
      isCurrent: (identity) => this.current.get(identity.projectId) === identity.sourceSetId,
      adapter: { run: (identity, signal, log) => this.run(identity, signal, log) },
      verifyOutput: async (output, identity, signal) => {
        const result = output as CompiledOutput
        if (signal.aborted || !result || !Buffer.isBuffer(result.pdf) || !validPdf(result.pdf)) return null
        if (!this.jobs.has(identity.sourceSetId) || this.current.get(identity.projectId) !== identity.sourceSetId) return null
        this.candidates.set(identity.buildId, result)
        return { pdfHandle: identity.buildId }
      },
    })
  }

  cancel(ownerId: number): void {
    const active = this.active.get(ownerId)
    if (!active) return
    this.fontCompileObservations.delete(active.projectId)
    this.active.delete(ownerId)
    active.controller.abort()
    if (active.ticket) {
      this.candidates.delete(active.ticket.buildId)
      this.helperTimeouts.delete(active.ticket.buildId)
      active.ticket.cancel()
    }
    if (this.current.get(active.projectId) === active.sourceSetId) this.current.delete(active.projectId)
  }

  fileSaved(ownerId: number, projectId: string, fileId: string, previous: string, revision: string, text: string): void {
    const active = this.active.get(ownerId)
    if (!active || active.projectId !== projectId) return
    if (active.snapshot) {
      const file = active.snapshot.files.find((item) => item.fileId === fileId)
      if (!file || createHash('sha256').update(file.bytes).digest('hex') !== revision) this.cancel(ownerId)
      return
    }
    // 如果保存先于快照，仅采用主进程刚验证的磁盘版本，并再次核对实际编译字节。
    const buffer = active.buffers.find((item) => item.fileId === fileId)
    if (buffer && (buffer.text !== text || buffer.revision !== previous)) { this.cancel(ownerId); return }
    if (buffer) buffer.revision = revision
    active.saved.set(fileId, revision)
  }

  cancelForToolchainChange(): void {
    for (const ownerId of [...this.active.keys()]) this.cancel(ownerId)
    this.fontCompileObservations.clear()
    this.fontCache.clear()
  }

  invalidate(ownerId: number): void {
    const active = this.active.get(ownerId)
    const projectId = active?.projectId ?? this.owners.get(ownerId)
    if (projectId) {
      this.broker.invalidateProject(projectId)
      this.current.delete(projectId)
      this.fontCompileObservations.delete(projectId)
    }
    this.cancel(ownerId)
    this.owners.delete(ownerId)
    this.published.delete(ownerId)
  }

  pdf(ownerId: number, projectId: string, buildId: string): Uint8Array | null {
    return this.publishedBuild(ownerId, projectId, buildId)?.pdf ?? null
  }

  private publishedBuild(ownerId: number, projectId: string, buildId: string): PublishedBuild | undefined {
    return this.published.get(ownerId)?.find((item) => item.projectId === projectId && item.buildId === buildId)
  }

  async synctexForward(ownerId: number, project: ProjectAuthority, request: unknown): Promise<LatexSynctexForwardResult> {
    if (!validSynctexForward(request)) return { status: 'not-found' }
    const projectId = project.workspace().projectId
    const build = this.published.get(ownerId)?.[0]
    if (!build || build.projectId !== projectId || build.buildId !== request.buildId) return { status: 'stale' }
    if (!build.synctex) return { status: 'not-found' }
    const source = build.synctex.byFileId.get(request.fileId)
    if (!source) return { status: 'not-found' }
    if (source.revision !== request.revision ||
      !project.workspace().files.some((file) => file.id === source.fileId && file.relativePath === source.relativePath))
      return { status: 'stale' }
    const target = forwardSynctex(build.synctex, source, request.line, request.column)
    return target ? { status: 'ok', ...target } : { status: 'not-found' }
  }

  async synctexInverse(ownerId: number, project: ProjectAuthority, request: unknown): Promise<LatexSynctexInverseResult> {
    if (!validSynctexInverse(request)) return { status: 'not-found' }
    const projectId = project.workspace().projectId
    const build = this.published.get(ownerId)?.[0]
    if (!build || build.projectId !== projectId || build.buildId !== request.buildId) return { status: 'stale' }
    if (!build.synctex) return { status: 'not-found' }
    const target = inverseSynctex(build.synctex, request.page, request.x, request.y)
    if (!target ||
      !project.workspace().files.some((file) => file.id === target.fileId && file.relativePath === target.relativePath))
      return { status: 'not-found' }
    const { fileId, line, column, endColumn, revision } = target
    return { status: 'ok', fileId, line, column, revision, ...(endColumn === undefined ? {} : { endColumn }) }
  }

  async compile(ownerId: number, project: ProjectAuthority, request: unknown): Promise<LatexCompileResult> {
    const startedAt = performance.now()
    const duration = () => Math.round(performance.now() - startedAt)
    const fallbackId = randomUUID()
    if (!validRequest(request)) return { buildId: fallbackId, status: 'failed', diagnostics: [], durationMs: duration(), hasSynctex: false, message: 'Invalid compile request' }
    this.cancel(ownerId)
    const projectId = project.workspace().projectId
    this.owners.set(ownerId, projectId)
    const active: ActiveCompile = {
      projectId, controller: new AbortController(), buffers: request.buffers.map((buffer) => ({ ...buffer })), saved: new Map(),
    }
    this.active.set(ownerId, active)
    let sourceSetId: string | undefined
    try {
      const toolchain = await this.manager.status()
      if (active.controller.signal.aborted) return { buildId: fallbackId, status: 'cancelled', diagnostics: [], durationMs: duration(), hasSynctex: false }
      if (!toolchain) return { buildId: fallbackId, status: 'unavailable', diagnostics: [], durationMs: duration(), hasSynctex: false, message: 'Prepare a local TeX Live installation before compiling.' }
      const snapshot = await project.snapshot(request.rootFileId, active.buffers, active.controller.signal)
      active.snapshot = snapshot
      for (const [id, revision] of active.saved) {
        const file = snapshot.files.find((item) => item.fileId === id)
        if (!file || createHash('sha256').update(file.bytes).digest('hex') !== revision) { active.controller.abort(); break }
      }
      active.saved.clear()
      if (active.controller.signal.aborted || this.active.get(ownerId) !== active)
        return { buildId: fallbackId, status: 'cancelled', diagnostics: [], durationMs: duration(), hasSynctex: false }
      sourceSetId = randomUUID()
      active.sourceSetId = sourceSetId
      this.current.set(projectId, sourceSetId)
      const job: SnapshotJob = { snapshot, toolchain, logOverflow: false }
      this.jobs.set(sourceSetId, job)
      const ticket = this.broker.submit({
        projectId,
        authorityEpoch: 0,
        rootId: snapshot.rootId,
        sourceSetId,
        profileFingerprint: `xelatex:${toolchain.engineSha256}`,
        manifest: snapshot.files.map(({ fileId, relativePath, revision }) => ({ fileId, relativePath, revision })),
      })
      active.ticket = ticket
      const result = await ticket.result
      const status = result.status === 'failed' && this.helperTimeouts.delete(ticket.buildId)
        ? 'timed_out' : result.status
      const output = this.candidates.get(ticket.buildId)
      this.candidates.delete(ticket.buildId)
      this.helperTimeouts.delete(ticket.buildId)
      if (this.active.get(ownerId) !== active) {
        return { buildId: ticket.buildId, status: 'cancelled', diagnostics: [], durationMs: duration(), hasSynctex: false }
      }
      if (result.status === 'success' && output && this.active.get(ownerId) === active) {
        const previous = this.published.get(ownerId) ?? []
        const retained = previous.find((item) => item.projectId === projectId && item.buildId === request.retainBuildId)
        const exportable = retained ?? previous[0]
        this.published.set(ownerId, [
          { projectId, buildId: ticket.buildId, ...output },
          ...(exportable ? [{ ...exportable, synctex: null }] : []),
        ])
        const toolchainKey = `${toolchain.directory}\0${toolchain.engineSha256}\0${toolchain.converterSha256}`
        const content = snapshotContentKey(snapshot, active.buffers)
        const lastObserved = this.fontCompileObservations.get(projectId)
        if (!lastObserved && this.fontCompileObservations.size >= 64)
          this.fontCompileObservations.delete(this.fontCompileObservations.keys().next().value!)
        this.fontCompileObservations.set(projectId, { toolchain: toolchainKey, content })
        const elapsed = job.helperDurationMs ?? 0
        if (!job.usedFontCache && job.hasFontCache && (elapsed >= FONT_CACHE_WARMUP_THRESHOLD_MS ||
          (elapsed >= FONT_CACHE_REPEAT_THRESHOLD_MS && lastObserved?.toolchain === toolchainKey && lastObserved.content !== content)))
          this.fontCache.schedule(toolchain)
      }
      const diagnostics: LatexDiagnostic[] = result.log.diagnostics.map((item) => ({
        severity: status === 'failed' && item.severity === 'info' ? 'error' : item.severity,
        message: cleanMessage(item.message),
        ...(item.source ? { fileId: item.source.fileId, line: item.source.line, column: item.source.column } : {}),
      }))
      if (!diagnostics.length && result.status === 'failed') {
        const failure = result.log.text.split('\n').find((line) => /^!\s/.test(line))
        if (failure) diagnostics.push({ severity: 'error', message: cleanMessage(failure.replace(/^!\s*/, '')) })
      }
      const log = cleanLog(result.log.text)
      return {
        buildId: ticket.buildId,
        status,
        diagnostics,
        rawLog: log.rawLog,
        logTruncated: job.logOverflow || result.log.truncated || log.logTruncated,
        durationMs: duration(),
        hasSynctex: Boolean(result.status === 'success' && output?.synctex),
        ...(result.status === 'success' && output && this.active.get(ownerId) === active ? { pdf: output.pdf } : {}),
      }
    } catch (error) {
      return {
        buildId: fallbackId,
        status: active.controller.signal.aborted ? 'cancelled' : 'failed',
        diagnostics: [],
        durationMs: duration(),
        hasSynctex: false,
        ...(!active.controller.signal.aborted && error instanceof Error ? { message: cleanMessage(error.message) } : {}),
      }
    } finally {
      if (active.ticket) {
        this.candidates.delete(active.ticket.buildId)
        this.helperTimeouts.delete(active.ticket.buildId)
      }
      if (sourceSetId) this.jobs.delete(sourceSetId)
      if (this.active.get(ownerId) === active) this.active.delete(ownerId)
    }
  }

  private async run(
    identity: BuildIdentity,
    signal: AbortSignal,
    appendLog: (chunk: string) => void,
  ): Promise<{ status: 'success'; output: unknown } | { status: 'failed' }> {
    const job = this.jobs.get(identity.sourceSetId)
    if (!job || signal.aborted) return { status: 'failed' }
    const work = join(this.manager.sandboxRoot, 'builds', identity.buildId)
    let created = false
    try {
      await fs.mkdir(work, { recursive: false })
      created = true
      const root = job.snapshot.files.find((file) => file.fileId === identity.rootId)
      if (!root || signal.aborted) return { status: 'failed' }
      const fallbackOffset = cjkFallbackOffset(job.snapshot)
      let rootBytes = root.bytes
      if (fallbackOffset !== null) {
        const fontDirectory = join(job.toolchain.directory, 'texmf-dist', 'fonts', 'opentype', 'public', 'fandol')
        const available = (name: string) => fs.access(join(fontDirectory, name)).then(() => true, () => false)
        const [regular, bold, italic] = await Promise.all([
          available('FandolSong-Regular.otf'), available('FandolSong-Bold.otf'), available('FandolKai-Regular.otf'),
        ])
        if (signal.aborted) return { status: 'failed' }
        rootBytes = addCjkFallback(root.bytes, fallbackOffset, { regular, bold, italic })
      }
      for (const file of job.snapshot.files) {
        if (signal.aborted) return { status: 'failed' }
        if (file.relativePath.toLowerCase() === '.neuprose-cancel' ||
          file.relativePath.toLowerCase() === '.neuprose-tmp' ||
          file.relativePath.toLowerCase().startsWith('.neuprose-tmp/'))
          throw new Error('The project contains a reserved build control name')
        if (/^neuprose-output\.(?:pdf|xdv|aux|log|synctex(?:\.gz)?)$/i.test(file.relativePath))
          throw new Error('The project contains a reserved build output name')
        const target = join(work, ...file.relativePath.split('/'))
        await fs.mkdir(dirname(target), { recursive: true })
        await fs.writeFile(target, file === root ? rootBytes : file.bytes, { flag: 'wx' })
      }
      job.usedFontCache = await this.fontCache.apply(job.toolchain, work, signal)
      if (signal.aborted) return { status: 'failed' }
      const args = [
        '--sandbox-root', this.manager.sandboxRoot,
        '--work-dir', work,
        '--toolchain-dir', job.toolchain.directory,
        '--engine', job.toolchain.engine,
        '--engine-sha256', job.toolchain.engineSha256,
        '--converter-sha256', job.toolchain.converterSha256,
        '--entry', root.relativePath,
        '--timeout-ms', String(HELPER_TIMEOUT_MS),
        '--memory-mb', '1024',
      ]
      const systemRoot = process.env.SystemRoot || process.env.WINDIR || 'C:\\Windows'
      let synctexHeader = ''
      const helperStarted = performance.now()
      const execution = await new Promise<{ exitCode: number; output: string; overflow: boolean; reran: boolean }>((resolve) => {
        const stdoutDecoder = new StringDecoder('utf8')
        const stderrDecoder = new StringDecoder('utf8')
        let output = ''
        let overflow = false
        let reran = false
        let stderrTail = ''
        const child = spawn(this.manager.helper, args, {
          cwd: work,
          windowsHide: true,
          shell: false,
          env: {
            SystemRoot: systemRoot, WINDIR: systemRoot, PATH: join(systemRoot, 'System32'), TEMP: work, TMP: work,
            ...(process.env.NEUPROSE_LATEX_TIMINGS === '1' ? { NEUPROSE_LATEX_TIMINGS: '1' } : {}),
          },
          stdio: ['ignore', 'pipe', 'pipe'],
        })
        let settled = false
        const collect = (decoder: StringDecoder) => (chunk: Buffer) => {
          const decoded = decoder.write(chunk)
          const remaining = MAX_LOG_BYTES - output.length
          if (decoded.length > remaining) overflow = true
          if (remaining > 0) output += decoded.slice(0, remaining)
        }
        let forceTimer: ReturnType<typeof setTimeout> | undefined
        const abort = () => {
          if (forceTimer) return
          // Let the helper terminate its job and remove its ACL, drive and profile first.
          forceTimer = setTimeout(() => child.kill(), CANCEL_GRACE_MS)
          forceTimer.unref()
          void fs.writeFile(join(work, '.neuprose-cancel'), '', { flag: 'wx' }).catch((error: NodeJS.ErrnoException) => {
            if (error.code !== 'EEXIST') child.kill()
          })
        }
        child.stdout?.on('data', collect(stdoutDecoder))
        child.stderr?.on('data', (chunk: Buffer) => {
          if (synctexHeader.length < 128 && !synctexHeader.includes('\n'))
            synctexHeader = (synctexHeader + chunk.toString('utf8')).slice(0, 128)
          if (!reran) {
            const partial = stderrTail + chunk.toString('ascii')
            reran = partial.includes(LATEX_RERUN_NOTICE)
            stderrTail = partial.slice(-LATEX_RERUN_NOTICE.length)
          }
          collect(stderrDecoder)(chunk)
        })
        signal.addEventListener('abort', abort, { once: true })
        if (signal.aborted) abort()
        const finish = (code: number) => {
          if (settled) return
          settled = true
          if (forceTimer) clearTimeout(forceTimer)
          signal.removeEventListener('abort', abort)
          output += stdoutDecoder.end() + stderrDecoder.end()
          resolve({ exitCode: code, output, overflow, reran })
        }
        child.once('error', () => finish(121))
        child.once('close', (code) => finish(code ?? 121))
      })
      const { exitCode } = execution
      const finalLog = exitCode === 0 && execution.reran
        ? await readOutput(join(work, 'neuprose-output.log'), 1, MAX_LOG_BYTES)
        : null
      const output = finalLog?.toString('utf8') ?? execution.output
      const normalized = output.replace(/\r\n?/g, '\n').split('\n').filter((line) =>
        !line.startsWith('NEUPROSE_SYNCTEX ') && line !== LATEX_RERUN_NOTICE,
      ).map((line) => {
        const normalizedLine = line.replaceAll('\\', '/')
        const prefix = work.replaceAll('\\', '/') + '/'
        const comparable = (s: string) => process.platform === 'win32' ? s.toLowerCase() : s
        let value = comparable(normalizedLine).startsWith(comparable(prefix)) ? normalizedLine.slice(prefix.length) : line
        value = value.replace(new RegExp(`^[A-Za-z]:[\\\\/]builds[\\\\/]${identity.buildId}[\\\\/]`, 'i'), '')
        value = value.replace(/^\.\//, '').replace(/^\.\\/, '')
        return value.replace(/^([^:]+):(\d+:)/, (_all, path: string, position: string) => `${path.replace(/\\/g, '/')}:${position}`)
      }).join('\n')
      job.logOverflow = !finalLog && (execution.overflow || output.length > MAX_LOG_BYTES)
      appendLog(normalized)
      if (signal.aborted || exitCode !== 0) {
        if (exitCode === 122 && !signal.aborted) this.helperTimeouts.add(identity.buildId)
        if (exitCode >= 120) appendLog('\n! The isolated compiler could not start or complete.\n')
        return { status: 'failed' }
      }
      const pdf = await readOutput(join(work, 'neuprose-output.pdf'), 64, MAX_PDF_BYTES)
      if (!pdf || signal.aborted) return { status: 'failed' }
      const environment = parseSynctexEnvironment(synctexHeader.split('\n', 1)[0] ?? '')
      const syncPath = join(work, 'neuprose-output.synctex.gz')
      const syncBytes = environment ? await readOutput(syncPath, 20, MAX_SYNCTEX_BYTES) : null
      const synctex = environment && syncBytes ? await indexSynctex(syncBytes, environment, job.snapshot.files, identity.buildId) : null
      job.helperDurationMs = performance.now() - helperStarted
      if (!signal.aborted && job.helperDurationMs >= FONT_CACHE_REPEAT_THRESHOLD_MS) {
        const fontFiles = await fs.readdir(join(work, '.neuprose-tmp', 'font-cache')).catch(() => [])
        job.hasFontCache = !signal.aborted && fontFiles.some((name) => /^[0-9a-f]{32}-[a-z0-9_]+\.cache-\d+$/i.test(name))
      }
      return !signal.aborted ? { status: 'success', output: { pdf, synctex } } : { status: 'failed' }
    } catch (error) {
      if (error instanceof Error) appendLog(`\n! ${cleanMessage(error.message)}\n`)
      return { status: 'failed' }
    } finally {
      if (created) await fs.rm(work, { recursive: true, force: true }).catch(() => undefined)
    }
  }
}
