import { spawn } from 'node:child_process'
import { createHash, randomUUID } from 'node:crypto'
import { constants } from 'node:fs'
import * as fs from 'node:fs/promises'
import { join } from 'node:path'
import type { PreparedToolchain, ToolchainManager } from './toolchain'

// The seed is compiled in its own sandbox with no project files.  Cache files
// from a user's build are never reused by another build.
const SEED_SOURCE = String.raw`\documentclass{article}
\usepackage{fontspec}
\setmainfont{Latin Modern Roman}
\begin{document}Font cache.\end{document}
`
const CACHE_FILE = /^[0-9a-f]{32}-[a-z0-9_]+\.cache-\d+$/i
const MAX_CACHE_FILES = 4096
const MAX_CACHE_BYTES = 64 * 1024 * 1024
const MAX_FONT_ENTRIES = 20_000
const CANCEL_GRACE_MS = 600_000

interface CacheFile { name: string; bytes: Buffer }
interface Cache { key: string; fingerprint: string; files: CacheFile[] }
interface Preparation { key: string; controller: AbortController; promise: Promise<void> }
interface FontCacheAdapter {
  fingerprint(): Promise<string | null>
  seed(toolchain: PreparedToolchain, signal: AbortSignal): Promise<CacheFile[] | null>
}

function toolchainKey(toolchain: PreparedToolchain): string {
  return `${toolchain.directory}\0${toolchain.engineSha256}\0${toolchain.converterSha256}`
}

// Fontconfig checks directory timestamps, but replacing a font in place need
// not update its parent directory.  Include file metadata before every reuse.
async function systemFontFingerprint(): Promise<string | null> {
  const root = join(process.env.SystemRoot || process.env.WINDIR || 'C:\\Windows', 'Fonts')
  const entries: string[] = []
  const pending = ['']
  try {
    while (pending.length) {
      const directory = pending.pop()!
      const items = await fs.readdir(join(root, directory), { withFileTypes: true })
      if (entries.length + items.length > MAX_FONT_ENTRIES) return null
      // Bound concurrent stat calls so a large font directory cannot exhaust
      // the file system worker pool.
      for (let i = 0; i < items.length; i += 24) {
        const batch = items.slice(i, i + 24)
        const values = await Promise.all(batch.map(async (item) => {
          const relative = join(directory, item.name)
          const stat = await fs.lstat(join(root, relative))
          if (stat.isSymbolicLink() || (!stat.isFile() && !stat.isDirectory())) throw new Error('Unsupported system font entry')
          return { relative, stat }
        }))
        for (const { relative, stat } of values) {
          entries.push(`${relative}\0${stat.dev}\0${stat.ino}\0${stat.size}\0${stat.mtimeMs}\0${stat.ctimeMs}`)
          if (stat.isDirectory()) pending.push(relative)
        }
      }
    }
    return createHash('sha256').update(entries.sort().join('\n')).digest('hex')
  } catch {
    return null
  }
}

async function readSeedCache(work: string): Promise<CacheFile[] | null> {
  const directory = join(work, '.neuprose-tmp', 'font-cache')
  try {
    const names = (await fs.readdir(directory)).filter((name) => CACHE_FILE.test(name)).sort()
    if (!names.length || names.length > MAX_CACHE_FILES) return null
    const files: CacheFile[] = []
    let total = 0
    for (const name of names) {
      const path = join(directory, name)
      const expected = await fs.lstat(path)
      if (!expected.isFile() || expected.isSymbolicLink() || expected.nlink !== 1 || expected.size <= 0 ||
        expected.size > MAX_CACHE_BYTES || (total += expected.size) > MAX_CACHE_BYTES) return null
      const handle = await fs.open(path, constants.O_RDONLY | (constants.O_NOFOLLOW ?? 0))
      try {
        const opened = await handle.stat()
        if (!opened.isFile() || opened.nlink !== 1 || opened.dev !== expected.dev || opened.ino !== expected.ino ||
          opened.size !== expected.size) return null
        const bytes = await handle.readFile()
        const after = await handle.stat()
        if (bytes.length !== opened.size || after.size !== opened.size || after.mtimeMs !== opened.mtimeMs ||
          after.ctimeMs !== opened.ctimeMs) return null
        files.push({ name, bytes })
      } finally {
        await handle.close()
      }
    }
    return files
  } catch {
    return null
  }
}

async function seedInSandbox(manager: ToolchainManager, toolchain: PreparedToolchain, signal: AbortSignal): Promise<CacheFile[] | null> {
  const work = join(manager.sandboxRoot, 'builds', `font-cache-${randomUUID()}`)
  let created = false
  try {
    if (signal.aborted) return null
    await fs.mkdir(work)
    created = true
    await fs.writeFile(join(work, 'main.tex'), SEED_SOURCE, { flag: 'wx' })
    if (signal.aborted) return null
    const args = [
      '--sandbox-root', manager.sandboxRoot, '--work-dir', work, '--toolchain-dir', toolchain.directory,
      '--engine', toolchain.engine, '--engine-sha256', toolchain.engineSha256,
      '--converter-sha256', toolchain.converterSha256, '--entry', 'main.tex', '--timeout-ms', '240000', '--memory-mb', '1024',
    ]
    const systemRoot = process.env.SystemRoot || process.env.WINDIR || 'C:\\Windows'
    const code = await new Promise<number>((resolve) => {
      const child = spawn(manager.helper, args, {
        cwd: work, windowsHide: true, shell: false,
        env: { SystemRoot: systemRoot, WINDIR: systemRoot, PATH: join(systemRoot, 'System32'), TEMP: work, TMP: work },
        stdio: ['ignore', 'ignore', 'ignore'],
      })
      let timer: ReturnType<typeof setTimeout> | undefined
      let settled = false
      const abort = () => {
        if (timer) return
        timer = setTimeout(() => child.kill(), CANCEL_GRACE_MS)
        timer.unref()
        void fs.writeFile(join(work, '.neuprose-cancel'), '', { flag: 'wx' }).catch((error: NodeJS.ErrnoException) => {
          if (error.code !== 'EEXIST') child.kill()
        })
      }
      const finish = (exit: number) => {
        if (settled) return
        settled = true
        if (timer) clearTimeout(timer)
        signal.removeEventListener('abort', abort)
        resolve(exit)
      }
      signal.addEventListener('abort', abort, { once: true })
      if (signal.aborted) abort()
      child.once('error', () => finish(121))
      child.once('close', (exit) => finish(exit ?? 121))
    })
    return code === 0 && !signal.aborted ? await readSeedCache(work) : null
  } catch {
    return null
  } finally {
    if (created) await fs.rm(work, { recursive: true, force: true }).catch(() => undefined)
  }
}

function waitForPreparation(promise: Promise<void>, signal: AbortSignal): Promise<void> {
  if (signal.aborted) return Promise.resolve()
  return new Promise((resolve) => {
    const done = () => { signal.removeEventListener('abort', done); resolve() }
    signal.addEventListener('abort', done, { once: true })
    void promise.then(done, done)
    if (signal.aborted) done()
  })
}

/** Reuses only an in-memory seed produced by an independent trusted document. */
export class FontCache {
  private cache?: Cache
  private preparation?: Preparation
  private failedKey?: string
  private readonly adapter: FontCacheAdapter

  constructor(manager: ToolchainManager, adapter?: Partial<FontCacheAdapter>) {
    this.adapter = {
      fingerprint: adapter?.fingerprint ?? systemFontFingerprint,
      seed: adapter?.seed ?? ((toolchain, signal) => seedInSandbox(manager, toolchain, signal)),
    }
  }

  clear(): void {
    this.cache = undefined
    this.failedKey = undefined
    const preparation = this.preparation
    this.preparation = undefined
    preparation?.controller.abort()
  }

  schedule(toolchain: PreparedToolchain): void {
    const key = toolchainKey(toolchain)
    if (this.cache?.key === key || this.preparation?.key === key || this.failedKey === key) return
    this.clear()
    const controller = new AbortController()
    const preparation: Preparation = { key, controller, promise: Promise.resolve() }
    this.preparation = preparation
    const markFailure = () => {
      if (!controller.signal.aborted && this.preparation === preparation) this.failedKey = key
    }
    preparation.promise = (async () => {
      const before = await this.adapter.fingerprint()
      if (!before) { markFailure(); return }
      if (controller.signal.aborted) return
      const files = await this.adapter.seed(toolchain, controller.signal)
      if (!files) { markFailure(); return }
      if (controller.signal.aborted) return
      const after = await this.adapter.fingerprint()
      if (!after) { markFailure(); return }
      if (before === after && !controller.signal.aborted && this.preparation === preparation)
        this.cache = { key, fingerprint: before, files }
    })().catch(markFailure).finally(() => {
      if (this.preparation === preparation) this.preparation = undefined
    })
  }

  async apply(toolchain: PreparedToolchain, work: string, signal: AbortSignal): Promise<boolean> {
    const key = toolchainKey(toolchain)
    const preparation = this.preparation
    if (preparation?.key === key) await waitForPreparation(preparation.promise, signal)
    const cache = this.cache
    if (signal.aborted || !cache || cache.key !== key) return false
    if (await this.adapter.fingerprint() !== cache.fingerprint) {
      if (this.cache === cache) this.cache = undefined
      return false
    }
    if (signal.aborted || this.cache !== cache) return false
    const temporary = join(work, '.neuprose-tmp')
    let created = false
    try {
      await fs.mkdir(temporary)
      created = true
      const directory = join(temporary, 'font-cache')
      await fs.mkdir(directory)
      for (let i = 0; i < cache.files.length; i += 16) {
        if (signal.aborted) throw new Error('Build cancelled')
        const written = await Promise.allSettled(cache.files.slice(i, i + 16).map(({ name, bytes }) =>
          fs.writeFile(join(directory, name), bytes, { flag: 'wx' }),
        ))
        const failure = written.find((result) => result.status === 'rejected')
        if (failure?.status === 'rejected') throw failure.reason
      }
      return !signal.aborted
    } catch (error) {
      if (created) {
        // A partial cache must not be used by the isolated engine.
        try { await fs.rm(temporary, { recursive: true, force: true }) }
        catch { throw new Error('Could not clear the temporary font cache') }
      } else if ((error as NodeJS.ErrnoException).code === 'EEXIST') {
        throw new Error('The temporary font cache directory already exists', { cause: error })
      }
      return false
    }
  }
}
