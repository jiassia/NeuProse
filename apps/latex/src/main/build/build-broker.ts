import { randomUUID } from 'node:crypto'
import { LogCollector, type BuildLog, type LogLimits, type ManifestFile } from './diagnostics'

export interface BuildRequest {
  readonly projectId: string
  readonly authorityEpoch: number
  readonly rootId: string
  readonly sourceSetId: string
  readonly profileFingerprint: string
  readonly manifest: readonly ManifestFile[]
}

export interface BuildIdentity extends BuildRequest {
  readonly buildId: string
}

export interface VerifiedOutput {
  readonly pdfHandle: string
  readonly syncHandle?: string
  readonly pageCount?: number
}

export interface PublishedBuild extends VerifiedOutput {
  readonly manifest: readonly ManifestFile[]
  readonly buildId: string
  readonly projectId: string
  readonly authorityEpoch: number
  readonly rootId: string
  readonly sourceSetId: string
  readonly profileFingerprint: string
  readonly syncState: 'ready' | 'unavailable'
}

export type BuildStatus =
  | 'success'
  | 'failed'
  | 'cancelled'
  | 'superseded'
  | 'timed_out'
  | 'stale'
  | 'unavailable'
  | 'capacity'

export interface BuildResult {
  readonly buildId: string
  readonly sourceSetId: string
  readonly status: BuildStatus
  readonly log: BuildLog
  readonly artifact?: PublishedBuild
}

export interface BuildTicket {
  readonly buildId: string
  readonly result: Promise<BuildResult>
  cancel(): void
}

export interface BuildAdapter {
  /**
   * Abort must stop and reap execution before this promise settles. The provider owns
   * cleanup of staging and unpublished outputs, including cancelled or late results.
   */
  run(
    identity: BuildIdentity,
    signal: AbortSignal,
    appendLog: (chunk: string) => void,
  ): Promise<
    { readonly status: 'success'; readonly output: unknown } | { readonly status: 'failed' }
  >
}

export interface BuildBrokerOptions {
  readonly adapter?: BuildAdapter
  /**
   * Validate this generation's nonempty, readable PDF and return immutable handles for
   * its bundle. The provider must dispose of any output that is not published.
   */
  readonly verifyOutput?: (
    output: unknown,
    identity: BuildIdentity,
    signal: AbortSignal,
  ) => Promise<VerifiedOutput | null>
  /**
   * Synchronously check authority and source identity before execution and publication.
   * Call invalidateProject on authority revocation or project close.
   */
  readonly isCurrent: (identity: BuildIdentity) => boolean
  readonly maxConcurrent?: number
  readonly maxQueued?: number
  readonly timeoutMs?: number
  readonly logLimits?: Partial<LogLimits>
}

interface Entry {
  readonly identity: BuildIdentity
  readonly controller: AbortController
  readonly log: LogCollector
  readonly resolve: (result: BuildResult) => void
  done: boolean
  timer?: ReturnType<typeof setTimeout>
}

const DEFAULT_LOG_LIMITS: LogLimits = {
  maxCharacters: 64 * 1024,
  maxLines: 500,
  maxLineCharacters: 2048,
  maxDiagnostics: 100,
}

function boundedInteger(value: number, minimum: number, maximum: number, name: string): number {
  if (!Number.isSafeInteger(value) || value < minimum || value > maximum)
    throw new Error('Invalid ' + name)
  return value
}

function nonempty(value: string, name: string): string {
  if (
    typeof value !== 'string' ||
    !value.trim() ||
    value.length > 1024 ||
    // eslint-disable-next-line no-control-regex -- Reject control characters in identifiers.
    /[\x00-\x1f\x7f]/.test(value)
  ) {
    throw new Error('Invalid ' + name)
  }
  return value
}

function copyIdentity(request: BuildRequest): BuildIdentity {
  const projectId = nonempty(request.projectId, 'projectId')
  const rootId = nonempty(request.rootId, 'rootId')
  const sourceSetId = nonempty(request.sourceSetId, 'sourceSetId')
  const profileFingerprint = nonempty(request.profileFingerprint, 'profileFingerprint')
  const authorityEpoch = boundedInteger(
    request.authorityEpoch,
    0,
    Number.MAX_SAFE_INTEGER,
    'authorityEpoch',
  )
  if (
    !Array.isArray(request.manifest) ||
    request.manifest.length < 1 ||
    request.manifest.length > 4096
  ) {
    throw new Error('Invalid manifest')
  }
  const ids = new Set<string>()
  const paths = new Set<string>()
  let characters = 0
  const manifest = request.manifest.map((file) => {
    const fileId = nonempty(file.fileId, 'fileId')
    const revision = nonempty(file.revision, 'revision')
    const relativePath = nonempty(file.relativePath, 'relativePath')
    const parts = relativePath.split('/')
    if (
      relativePath.includes('\\') ||
      relativePath.includes(':') ||
      parts.some((part) => !part || part === '.' || part === '..')
    ) {
      throw new Error('Invalid manifest path')
    }
    if (ids.has(fileId) || paths.has(relativePath)) throw new Error('Duplicate manifest entry')
    ids.add(fileId)
    paths.add(relativePath)
    characters += fileId.length + revision.length + relativePath.length
    if (characters > 1_000_000) throw new Error('Manifest too large')
    return Object.freeze({ fileId, revision, relativePath })
  })
  if (!ids.has(rootId)) throw new Error('Root is not in manifest')
  return Object.freeze({
    buildId: randomUUID(),
    projectId,
    authorityEpoch,
    rootId,
    sourceSetId,
    profileFingerprint,
    manifest: Object.freeze(manifest),
  })
}

function copyOutput(output: VerifiedOutput): VerifiedOutput | null {
  if (
    !output ||
    typeof output.pdfHandle !== 'string' ||
    !output.pdfHandle.trim() ||
    output.pdfHandle.length > 1024
  ) {
    return null
  }
  if (
    output.syncHandle !== undefined &&
    (typeof output.syncHandle !== 'string' ||
      !output.syncHandle.trim() ||
      output.syncHandle.length > 1024)
  ) {
    return null
  }
  if (
    output.pageCount !== undefined &&
    (!Number.isSafeInteger(output.pageCount) || output.pageCount < 1)
  )
    return null
  return Object.freeze({
    pdfHandle: output.pdfHandle,
    ...(output.syncHandle === undefined ? {} : { syncHandle: output.syncHandle }),
    ...(output.pageCount === undefined ? {} : { pageCount: output.pageCount }),
  })
}

/** In-memory coordination only. A missing isolated adapter or verifier never launches a build. */
export class BuildBroker {
  private readonly active = new Map<string, Entry>()
  private readonly pending: Entry[] = []
  private readonly lastGood = new Map<string, PublishedBuild>()
  private readonly maxConcurrent: number
  private readonly maxQueued: number
  private readonly timeoutMs: number
  private readonly logLimits: LogLimits

  constructor(private readonly options: BuildBrokerOptions) {
    this.maxConcurrent = boundedInteger(options.maxConcurrent ?? 2, 1, 32, 'maxConcurrent')
    this.maxQueued = boundedInteger(options.maxQueued ?? 32, 0, 256, 'maxQueued')
    this.timeoutMs = boundedInteger(options.timeoutMs ?? 90_000, 1, 600_000, 'timeoutMs')
    const limits = { ...DEFAULT_LOG_LIMITS, ...options.logLimits }
    this.logLimits = {
      maxCharacters: boundedInteger(limits.maxCharacters, 1, 1_000_000, 'maxCharacters'),
      maxLines: boundedInteger(limits.maxLines, 1, 10_000, 'maxLines'),
      maxLineCharacters: boundedInteger(limits.maxLineCharacters, 1, 16_384, 'maxLineCharacters'),
      maxDiagnostics: boundedInteger(limits.maxDiagnostics, 0, 1000, 'maxDiagnostics'),
    }
  }

  submit(request: BuildRequest): BuildTicket {
    const identity = copyIdentity(request)
    let resolve!: (result: BuildResult) => void
    const result = new Promise<BuildResult>((complete) => {
      resolve = complete
    })
    const entry: Entry = {
      identity,
      controller: new AbortController(),
      log: new LogCollector(this.logLimits),
      resolve,
      done: false,
    }
    const ticket: BuildTicket = {
      buildId: identity.buildId,
      result,
      cancel: () => this.cancelEntry(entry),
    }
    if (!this.options.adapter || !this.options.verifyOutput) {
      this.finish(entry, 'unavailable')
      return ticket
    }
    if (!this.current(identity)) {
      this.finish(entry, 'stale')
      return ticket
    }

    const previous = this.pending.find((item) => item.identity.projectId === identity.projectId)
    const mustWait = this.active.has(identity.projectId) || this.active.size >= this.maxConcurrent
    if (mustWait && !previous && this.pending.length >= this.maxQueued) {
      this.finish(entry, 'capacity')
      return ticket
    }
    if (previous) {
      this.pending.splice(this.pending.indexOf(previous), 1)
      this.stop(previous, 'superseded')
    }
    const running = this.active.get(identity.projectId)
    if (running) this.stop(running, 'superseded')
    this.pending.push(entry)
    this.pump()
    return ticket
  }

  /** The caller must authorize the project and epoch before exposing a retained build. */
  getLastGood(projectId: string, authorityEpoch: number): PublishedBuild | undefined {
    const build = this.lastGood.get(projectId)
    return build?.authorityEpoch === authorityEpoch ? build : undefined
  }

  cancelProject(projectId: string): void {
    const queued = this.pending.find((entry) => entry.identity.projectId === projectId)
    if (queued) this.cancelEntry(queued)
    const running = this.active.get(projectId)
    if (running) this.stop(running, 'cancelled')
  }

  /** Call when authority is revoked or a project is closed. */
  invalidateProject(projectId: string): void {
    this.lastGood.delete(projectId)
    this.cancelProject(projectId)
  }

  private cancelEntry(entry: Entry): void {
    const index = this.pending.indexOf(entry)
    if (index >= 0) this.pending.splice(index, 1)
    this.stop(entry, 'cancelled')
    this.pump()
  }

  private current(identity: BuildIdentity): boolean {
    try {
      return this.options.isCurrent(identity) === true
    } catch {
      return false
    }
  }

  private finish(entry: Entry, status: BuildStatus, artifact?: PublishedBuild): void {
    if (entry.done) return
    entry.done = true
    entry.resolve({
      buildId: entry.identity.buildId,
      sourceSetId: entry.identity.sourceSetId,
      status,
      log: entry.log.finish(
        entry.identity.buildId,
        entry.identity.sourceSetId,
        entry.identity.manifest,
      ),
      ...(artifact ? { artifact } : {}),
    })
  }

  private stop(entry: Entry, status: 'cancelled' | 'superseded' | 'timed_out'): void {
    if (entry.done) return
    this.finish(entry, status)
    entry.controller.abort()
  }

  private pump(): void {
    while (this.active.size < this.maxConcurrent) {
      const index = this.pending.findIndex((entry) => !this.active.has(entry.identity.projectId))
      if (index < 0) return
      const [entry] = this.pending.splice(index, 1)
      if (!this.current(entry.identity)) {
        this.finish(entry, 'stale')
        continue
      }
      this.active.set(entry.identity.projectId, entry)
      entry.timer = setTimeout(() => this.stop(entry, 'timed_out'), this.timeoutMs)
      void this.execute(entry)
    }
  }

  private async execute(entry: Entry): Promise<void> {
    try {
      const result = await this.options.adapter!.run(
        entry.identity,
        entry.controller.signal,
        (chunk) => {
          if (!entry.done) entry.log.append(chunk)
        },
      )
      if (entry.done) return
      if (result?.status !== 'success') {
        this.finish(entry, 'failed')
        return
      }
      const verified = await this.options.verifyOutput!(
        result.output,
        entry.identity,
        entry.controller.signal,
      )
      if (entry.done) return
      const output = verified && copyOutput(verified)
      if (!output) {
        this.finish(entry, 'failed')
        return
      }
      if (!this.current(entry.identity)) {
        this.finish(entry, 'stale')
        return
      }
      const artifact: PublishedBuild = Object.freeze({
        ...output,
        manifest: entry.identity.manifest,
        buildId: entry.identity.buildId,
        projectId: entry.identity.projectId,
        authorityEpoch: entry.identity.authorityEpoch,
        rootId: entry.identity.rootId,
        sourceSetId: entry.identity.sourceSetId,
        profileFingerprint: entry.identity.profileFingerprint,
        syncState: output.syncHandle ? 'ready' : 'unavailable',
      })
      this.lastGood.set(entry.identity.projectId, artifact)
      this.finish(entry, 'success', artifact)
    } catch {
      if (!entry.done) this.finish(entry, 'failed')
    } finally {
      if (entry.timer) clearTimeout(entry.timer)
      this.active.delete(entry.identity.projectId)
      this.pump()
    }
  }
}
