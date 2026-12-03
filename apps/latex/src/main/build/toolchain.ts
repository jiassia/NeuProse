import { createHash, randomUUID } from 'node:crypto'
import { constants } from 'node:fs'
import * as fs from 'node:fs/promises'
import { basename, dirname, isAbsolute, join, relative, resolve, sep } from 'node:path'

const MARKER = 'NeuProse LaTeX sandbox root v1'
const REQUIRED = [
  'bin/windows/xelatex.exe',
  'bin/windows/xetex.dll',
  'bin/windows/xdvipdfmx.exe',
  'bin/windows/dvipdfmx.dll',
  'texmf-dist/web2c/texmf.cnf',
  'texmf-var/web2c/xetex/xelatex.fmt',
]
const DIST_DIRS = ['web2c', 'tex', 'fonts', 'dvipdfmx', 'bibtex']
const MAX_FILES = 250_000
const MAX_BYTES = 12 * 1024 * 1024 * 1024
const MAX_FILE_BYTES = 512 * 1024 * 1024
const SYNCTEX_EXE = 'synctex.exe'
const MAX_SYNCTEX_EXE_BYTES = 8 * 1024 * 1024

export interface PreparedToolchain {
  directory: string
  engine: string
  engineSha256: string
  converterSha256: string
  distribution: string
  synctexSha256?: string
}

export interface ToolchainCandidate {
  /** Kept in the main process; renderers receive only the distribution label. */
  source: string
  distribution: string
}

export interface ToolchainDiscoveryOptions {
  path?: string
  roots?: readonly string[]
  disabled?: boolean
}

interface ToolchainManifest {
  version: 1
  directory: string
  engineSha256: string
  converterSha256: string
  distribution: string
  synctexSha256?: string
}

function within(parent: string, child: string): boolean {
  const rel = relative(parent, child)
  return !!rel && rel !== '..' && !rel.startsWith(`..${sep}`) && !isAbsolute(rel)
}

async function regular(path: string): Promise<boolean> {
  try {
    const stat = await fs.lstat(path)
    return stat.isFile() && !stat.isSymbolicLink() && stat.nlink === 1
  } catch {
    return false
  }
}

async function sha256(path: string): Promise<string> {
  const handle = await fs.open(path, constants.O_RDONLY | (constants.O_NOFOLLOW ?? 0))
  try {
    const hash = createHash('sha256')
    for await (const chunk of handle.createReadStream({ autoClose: false })) hash.update(chunk)
    return hash.digest('hex')
  } finally {
    await handle.close()
  }
}

/** The only compiler source is a user-selected TeX Live installation, copied into app storage. */
export class ToolchainManager {
  constructor(
    readonly sandboxRoot: string,
    readonly helper: string,
    private readonly discovery: ToolchainDiscoveryOptions = {},
  ) {}

  async helperAvailable(): Promise<boolean> {
    return process.platform === 'win32' && process.arch === 'x64' && await regular(this.helper)
  }

  private async inspectSource(sourcePath: string): Promise<ToolchainCandidate | null> {
    try {
      if (!isAbsolute(sourcePath) || sourcePath.startsWith('\\\\')) return null
      const stat = await fs.lstat(sourcePath)
      if (!stat.isDirectory() || stat.isSymbolicLink()) return null
      const source = await fs.realpath(sourcePath)
      const sandbox = resolve(this.sandboxRoot)
      if (source === sandbox || within(source, sandbox) || within(sandbox, source)) return null
      const releasePath = join(source, 'release-texlive.txt')
      if (!(await regular(releasePath))) return null
      const releaseStat = await fs.stat(releasePath)
      if (releaseStat.size > 64 * 1024 || !within(source, await fs.realpath(releasePath))) return null
      const release = await fs.readFile(releasePath, 'utf8')
      const match = /^TeX Live \(https:\/\/tug\.org\/texlive\) version (\d{4})/m.exec(release)
      if (!match) return null
      for (const part of REQUIRED) {
        const path = join(source, ...part.split('/'))
        if (!(await regular(path)) || !within(source, await fs.realpath(path))) return null
      }
      return { source, distribution: `TeX Live ${match[1]}` }
    } catch {
      return null
    }
  }

  /** Locate installations without executing them or exposing filesystem paths to renderers. */
  async discover(): Promise<ToolchainCandidate | null> {
    if (process.platform !== 'win32' || process.arch !== 'x64' ||
      (this.discovery.disabled ?? process.env.NEUPROSE_LATEX_DISABLE_AUTO_DISCOVERY === '1')) return null
    const seen = new Set<string>()
    const inspect = async (path: string): Promise<ToolchainCandidate | null> => {
      const normalized = resolve(path).toLowerCase()
      if (seen.has(normalized)) return null
      seen.add(normalized)
      return this.inspectSource(path)
    }
    const pathValue = this.discovery.path ?? process.env.PATH ?? process.env.Path ?? ''
    for (const raw of pathValue.split(';').slice(0, 256)) {
      const entry = raw.trim().replace(/^"|"$/g, '')
      if (!entry || entry.length > 4096 || !isAbsolute(entry) || entry.startsWith('\\\\') ||
        basename(entry).toLowerCase() !== 'windows' || basename(dirname(entry)).toLowerCase() !== 'bin') continue
      const found = await inspect(dirname(dirname(entry)))
      if (found) return found
    }
    const systemDrive = /^[A-Za-z]:$/.test(process.env.SystemDrive ?? '') ? process.env.SystemDrive! : 'C:'
    const roots = this.discovery.roots ?? [
      join(`${systemDrive}\\`, 'texlive'),
      ...(process.env.LOCALAPPDATA ? [join(process.env.LOCALAPPDATA, 'Programs', 'texlive'), join(process.env.LOCALAPPDATA, 'TinyTeX')] : []),
      ...(process.env.APPDATA ? [join(process.env.APPDATA, 'TinyTeX')] : []),
    ]
    for (const root of roots.slice(0, 32)) {
      if (!isAbsolute(root) || root.startsWith('\\\\')) continue
      const direct = await inspect(root)
      if (direct) return direct
      try {
        const children: string[] = []
        for await (const entry of await fs.opendir(root)) {
          if (entry.isDirectory() && /^\d{4}$/.test(entry.name)) children.push(entry.name)
          if (children.length >= 128) break
        }
        children.sort((a, b) => b.localeCompare(a))
        for (const child of children) {
          const found = await inspect(join(root, child))
          if (found) return found
        }
      } catch {
        // Missing or inaccessible common directories are not installation candidates.
      }
    }
    return null
  }

  async status(): Promise<PreparedToolchain | null> {
    try {
      if (!(await this.helperAvailable())) return null
      if ((await fs.readFile(join(this.sandboxRoot, '.neuprose-latex-sandbox'), 'utf8')) !== MARKER)
        return null
      const manifest = JSON.parse(await fs.readFile(join(this.sandboxRoot, 'toolchain.json'), 'utf8')) as ToolchainManifest
      if (manifest.version !== 1 || !/^[0-9a-f-]{36}$/i.test(manifest.directory) ||
        !/^[0-9a-f]{64}$/.test(manifest.engineSha256) || !/^[0-9a-f]{64}$/.test(manifest.converterSha256) ||
        !/^TeX Live \d{4}$/.test(manifest.distribution)) return null
      const directory = join(this.sandboxRoot, 'toolchains', manifest.directory)
      const stat = await fs.lstat(directory)
      if (!stat.isDirectory() || stat.isSymbolicLink() || (await fs.realpath(directory)) !== resolve(directory))
        return null
      for (const path of REQUIRED) if (!(await regular(join(directory, ...path.split('/'))))) return null
      const engine = join(directory, 'bin', 'windows', 'xelatex.exe')
      if (await sha256(engine) !== manifest.engineSha256) return null
      if (await sha256(join(directory, 'bin', 'windows', 'xdvipdfmx.exe')) !== manifest.converterSha256) return null
      const synctexSha256 = typeof manifest.synctexSha256 === 'string' &&
        /^[0-9a-f]{64}$/.test(manifest.synctexSha256) ? manifest.synctexSha256 : undefined
      return { directory, engine, engineSha256: manifest.engineSha256, converterSha256: manifest.converterSha256, distribution: manifest.distribution,
        ...(synctexSha256 ? { synctexSha256 } : {}) }
    } catch {
      return null
    }
  }

  /** Older private toolchains lack SyncTeX. Reuse the matching local TeX Live without changing the sealed copy. */
  async synctexExecutable(toolchain: PreparedToolchain): Promise<{ bytes: Buffer; sha256: string } | null> {
    try {
      let directory = toolchain.directory
      if (!toolchain.synctexSha256) {
        const source = await this.discover()
        if (!source || source.distribution !== toolchain.distribution) return null
        directory = source.source
        const bin = join(directory, 'bin', 'windows')
        if (await sha256(join(bin, 'xelatex.exe')) !== toolchain.engineSha256 ||
            await sha256(join(bin, 'xdvipdfmx.exe')) !== toolchain.converterSha256) return null
      }
      const path = join(directory, 'bin', 'windows', SYNCTEX_EXE)
      if (!(await regular(path)) || !within(directory, await fs.realpath(path))) return null
      const handle = await fs.open(path, constants.O_RDONLY | (constants.O_NOFOLLOW ?? 0))
      try {
        const before = await handle.stat()
        if (!before.isFile() || before.nlink !== 1 || before.size < 64 || before.size > MAX_SYNCTEX_EXE_BYTES) return null
        const bytes = Buffer.alloc(before.size)
        let offset = 0
        while (offset < bytes.length) {
          const { bytesRead } = await handle.read(bytes, offset, bytes.length - offset, offset)
          if (!bytesRead) return null
          offset += bytesRead
        }
        const after = await handle.stat()
        if (before.size !== after.size || before.mtimeMs !== after.mtimeMs || before.ctimeMs !== after.ctimeMs ||
          bytes[0] !== 0x4d || bytes[1] !== 0x5a) return null
        const digest = createHash('sha256').update(bytes).digest('hex')
        return toolchain.synctexSha256 && toolchain.synctexSha256 !== digest ? null : { bytes, sha256: digest }
      } finally {
        await handle.close()
      }
    } catch {
      return null
    }
  }

  async prepare(sourcePath: string, signal?: AbortSignal): Promise<PreparedToolchain> {
    if (signal?.aborted) throw new Error('Compiler setup cancelled')
    if (process.platform !== 'win32' || process.arch !== 'x64') throw new Error('Local compilation is available only on Windows x64')
    if (!(await this.helperAvailable())) throw new Error('The isolated compiler helper is unavailable')
    const source = await fs.realpath(sourcePath)
    const rootStat = await fs.lstat(sourcePath)
    if (!rootStat.isDirectory() || rootStat.isSymbolicLink()) throw new Error('Choose a TeX Live installation directory')
    const sandbox = resolve(this.sandboxRoot)
    if (source === sandbox || within(source, sandbox) || within(sandbox, source))
      throw new Error('Choose the original TeX Live installation')
    const release = await fs.readFile(join(source, 'release-texlive.txt'), 'utf8')
    const match = /^TeX Live \(https:\/\/tug\.org\/texlive\) version (\d{4})/m.exec(release)
    if (!match) throw new Error('The selected directory is not a recognized TeX Live installation')
    for (const path of REQUIRED) {
      if (!(await regular(join(source, ...path.split('/')))))
        throw new Error('The selected TeX Live installation lacks XeLaTeX or its format')
    }
    await fs.mkdir(join(sandbox, 'toolchains'), { recursive: true })
    await fs.mkdir(join(sandbox, 'builds'), { recursive: true })
    const marker = join(sandbox, '.neuprose-latex-sandbox')
    try {
      await fs.writeFile(marker, MARKER, { flag: 'wx' })
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== 'EEXIST' || await fs.readFile(marker, 'utf8') !== MARKER) throw error
    }
    const name = randomUUID()
    const destination = join(sandbox, 'toolchains', name)
    await fs.mkdir(destination)
    let manifestTemp: string | undefined
    let count = 0
    let bytes = 0
    const pending = new Set<Promise<void>>()
    let failure: unknown
    const copy = async (from: string, to: string): Promise<void> => {
      if (signal?.aborted) throw new Error('Compiler setup cancelled')
      const before = await fs.lstat(from)
      if (!before.isFile() || before.isSymbolicLink() || before.nlink !== 1 || before.size > MAX_FILE_BYTES)
        throw new Error('TeX Live contains an unsupported file')
      if (!within(source, await fs.realpath(from))) throw new Error('TeX Live contains an external file')
      count++
      bytes += before.size
      if (count > MAX_FILES || bytes > MAX_BYTES) throw new Error('TeX Live is too large to prepare')
      await fs.copyFile(from, to, constants.COPYFILE_EXCL)
      const after = await fs.lstat(from)
      if (!after.isFile() || after.isSymbolicLink() || after.nlink !== 1 ||
        before.dev !== after.dev || before.ino !== after.ino || before.size !== after.size ||
        before.mtimeMs !== after.mtimeMs || before.ctimeMs !== after.ctimeMs)
        throw new Error('TeX Live changed during setup')
    }
    const enqueue = async (from: string, to: string): Promise<void> => {
      if (failure) throw failure
      const task = copy(from, to).catch((error) => { failure = error }).finally(() => pending.delete(task))
      pending.add(task)
      if (pending.size >= 12) await Promise.race(pending)
      if (failure) throw failure
    }
    const copyTree = async (from: string, to: string): Promise<void> => {
      if (signal?.aborted) throw new Error('Compiler setup cancelled')
      const stat = await fs.lstat(from)
      if (!stat.isDirectory() || stat.isSymbolicLink()) throw new Error('TeX Live contains a linked directory')
      const actual = await fs.realpath(from)
      if (!within(source, actual)) throw new Error('TeX Live contains an external directory')
      await fs.mkdir(to, { recursive: true })
      for await (const entry of await fs.opendir(from)) {
        const fromPath = join(from, entry.name)
        const toPath = join(to, entry.name)
        if (entry.isSymbolicLink()) throw new Error('TeX Live contains a symbolic link')
        if (entry.isDirectory()) {
          if (entry.name.toLowerCase() !== 'source') await copyTree(fromPath, toPath)
        } else if (entry.isFile()) await enqueue(fromPath, toPath)
        else throw new Error('TeX Live contains an unsupported entry')
      }
    }
    try {
      const bin = join(source, 'bin', 'windows')
      const outBin = join(destination, 'bin', 'windows')
      await fs.mkdir(outBin, { recursive: true })
      for await (const entry of await fs.opendir(bin)) {
        const name = entry.name.toLowerCase()
        if (name.endsWith('.dll') || name === 'xelatex.exe' || name === 'xdvipdfmx.exe' ||
          (name === SYNCTEX_EXE && entry.isFile()))
          await enqueue(join(bin, entry.name), join(outBin, entry.name))
      }
      for (const part of DIST_DIRS) {
        const from = join(source, 'texmf-dist', part)
        try { await fs.lstat(from) } catch (error) {
          if ((error as NodeJS.ErrnoException).code === 'ENOENT') continue
          throw error
        }
        await copyTree(from, join(destination, 'texmf-dist', part))
      }
      for (const path of ['texmf-dist/ls-R', 'texmf-var/ls-R']) {
        const from = join(source, ...path.split('/'))
        try {
          await fs.lstat(from)
          const to = join(destination, ...path.split('/'))
          await fs.mkdir(dirname(to), { recursive: true })
          await enqueue(from, to)
        } catch (error) {
          if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error
        }
      }
      await copyTree(join(source, 'texmf-var', 'web2c', 'xetex'), join(destination, 'texmf-var', 'web2c', 'xetex'))
      const maps = join(source, 'texmf-var', 'fonts', 'map')
      try {
        await fs.lstat(maps)
        await copyTree(maps, join(destination, 'texmf-var', 'fonts', 'map'))
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error
      }
      await Promise.all(pending)
      if (failure) throw failure
      if (signal?.aborted) throw new Error('Compiler setup cancelled')
      await fs.writeFile(join(destination, 'texmf.cnf'), [
        'shell_escape = f',
        'openin_any = p',
        'openout_any = p',
        '',
      ].join('\n'), { flag: 'wx' })
      for (const path of REQUIRED) if (!(await regular(join(destination, ...path.split('/')))))
        throw new Error('The prepared toolchain is incomplete')
      const engine = join(destination, 'bin', 'windows', 'xelatex.exe')
      const engineSha256 = await sha256(engine)
      const converterSha256 = await sha256(join(destination, 'bin', 'windows', 'xdvipdfmx.exe'))
      const distribution = `TeX Live ${match[1]}`
      const synctex = join(outBin, SYNCTEX_EXE)
      const synctexSha256 = await regular(synctex) && (await fs.stat(synctex)).size <= MAX_SYNCTEX_EXE_BYTES
        ? await sha256(synctex) : undefined
      const optionalSynctex = synctexSha256 ? { synctexSha256 } : {}
      const manifest: ToolchainManifest = { version: 1, directory: name, engineSha256, converterSha256, distribution, ...optionalSynctex }
      if (signal?.aborted) throw new Error('Compiler setup cancelled')
      manifestTemp = join(sandbox, `.toolchain-${randomUUID()}.tmp`)
      await fs.writeFile(manifestTemp, JSON.stringify(manifest), { flag: 'wx' })
      if (signal?.aborted) throw new Error('Compiler setup cancelled')
      await fs.rename(manifestTemp, join(sandbox, 'toolchain.json'))
      manifestTemp = undefined
      return { directory: destination, engine, engineSha256, converterSha256, distribution, ...optionalSynctex }
    } catch (error) {
      await Promise.allSettled(pending)
      if (manifestTemp) await fs.unlink(manifestTemp).catch(() => undefined)
      await fs.rm(destination, { recursive: true, force: true })
      throw error
    }
  }
}
