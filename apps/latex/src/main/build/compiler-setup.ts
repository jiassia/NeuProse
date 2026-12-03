import { basename } from 'node:path'
import type { LatexCompilerStatus } from '../../shared/ipc'
import { ToolchainManager, type PreparedToolchain, type ToolchainCandidate } from './toolchain'

function readyStatus(toolchain: PreparedToolchain): LatexCompilerStatus {
  return {
    state: 'ready',
    available: true,
    generation: basename(toolchain.directory),
    candidate: toolchain.distribution,
    message: toolchain.distribution,
  }
}

function safeFailure(error: unknown): string {
  const code = (error as NodeJS.ErrnoException | undefined)?.code
  if (code === 'ENOSPC') return 'There is not enough disk space to prepare TeX Live.'
  if (error instanceof Error && /^(?:TeX Live|The selected TeX Live|Choose a TeX Live|Local compilation|The isolated compiler)/.test(error.message))
    return error.message.replace(/[A-Za-z]:[\\/][^\s'"<>]*/g, '[path]').slice(0, 500)
  return 'Unable to prepare the selected TeX Live installation.'
}

/** Shared across all LaTeX views in this app process. */
export class CompilerSetup {
  private candidate: ToolchainCandidate | null = null
  private preparing = false
  private choosing = false
  private failure: string | null = null
  private search: Promise<void> | null = null
  private version = 0

  constructor(
    private readonly manager: ToolchainManager,
    private readonly onStatus: (status: LatexCompilerStatus) => void = () => {},
    private readonly onPrepared: () => void = () => {},
  ) {}

  private notify(): void {
    const version = ++this.version
    void this.status().then((status) => {
      if (version === this.version) this.onStatus(status)
    }).catch(() => undefined)
  }

  async status(): Promise<LatexCompilerStatus> {
    const version = this.version
    if (process.platform !== 'win32' || process.arch !== 'x64')
      return { state: 'unsupported', available: false, message: 'Local compilation is available only on Windows x64.' }
    if (this.preparing || this.choosing)
      return { state: 'preparing', available: false, ...(this.candidate ? { candidate: this.candidate.distribution } : {}) }
    const helperAvailable = await this.manager.helperAvailable()
    if (version !== this.version) return this.status()
    if (!helperAvailable)
      return { state: 'failed', available: false, message: 'The isolated compiler helper is unavailable.' }
    const ready = await this.manager.status()
    if (version !== this.version) return this.status()
    if (this.failure) {
      const previous = ready ? readyStatus(ready) : undefined
      return { ...previous, state: 'failed', available: !!ready, message: this.failure }
    }
    if (ready) return readyStatus(ready)
    if (this.candidate)
      return { state: 'ready-to-prepare', available: false, candidate: this.candidate.distribution }
    return { state: 'not-found', available: false }
  }

  async discover(): Promise<LatexCompilerStatus> {
    const initial = await this.status()
    if (initial.state !== 'not-found') return initial
    if (!this.search) {
      const search = this.manager.discover().then((candidate) => {
        if (!this.preparing && !this.choosing && !this.failure) this.candidate = candidate
      }).finally(() => { if (this.search === search) this.search = null })
      this.search = search
    }
    await this.search
    return this.status()
  }

  async prepareDiscovered(): Promise<LatexCompilerStatus> {
    if (this.preparing || this.choosing) return this.status()
    const initial = await this.status()
    if (this.preparing || this.choosing) return this.status()
    if (initial.state === 'ready' || initial.state === 'unsupported' ||
      (initial.state === 'failed' && !this.candidate)) return initial
    if (!this.candidate) {
      await this.discover()
      if (this.preparing || this.choosing || !this.candidate) return this.status()
    }
    this.start(this.candidate)
    return this.status()
  }

  /** Reserve the setup slot before opening a native selection dialog. */
  beginChoice(): boolean {
    if (this.preparing || this.choosing) return false
    this.choosing = true
    this.notify()
    return true
  }

  cancelChoice(): void {
    if (!this.choosing) return
    this.choosing = false
    this.notify()
  }

  select(source: string): void {
    if (!this.choosing) return
    this.choosing = false
    this.start({ source, distribution: 'TeX Live' })
  }

  private readonly shutdownSignal = new AbortController()

  shutdown(): void {
    this.choosing = false
    this.shutdownSignal.abort()
  }

  private start(candidate: ToolchainCandidate): void {
    if (this.shutdownSignal.signal.aborted) return
    this.preparing = true
    this.candidate = candidate
    this.failure = null
    this.notify()
    void (async () => {
      try {
        await this.manager.prepare(candidate.source, this.shutdownSignal.signal)
        if (this.shutdownSignal.signal.aborted) return
        this.candidate = null
        this.failure = null
        this.onPrepared()
      } catch (error) {
        this.failure = safeFailure(error)
      } finally {
        this.preparing = false
        this.notify()
      }
    })()
  }
}
