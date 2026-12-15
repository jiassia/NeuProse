import { createHash, randomUUID } from 'node:crypto'
import { constants } from 'node:fs'
import * as fs from 'node:fs/promises'
import { basename, dirname, extname, isAbsolute, join, relative, resolve, sep } from 'node:path'
import type {
  LatexCreateFileResult,
  LatexImportAssetResult,
  LatexMutationResult,
  LatexFileContent,
  LatexFileEntry,
  LatexLineEnding,
  LatexSaveResult,
  LatexWorkspace,
} from '../shared/ipc'

const TEXT_EXTENSIONS = new Set([
  '.tex',
  '.ltx',
  '.bib',
  '.sty',
  '.cls',
  '.cfg',
  '.def',
  '.bst',
  '.bbx',
  '.cbx',
  '.txt',
  '.md',
])
const MAX_TEXT_BYTES = 10 * 1024 * 1024
const MAX_FILES = 10000
const MAX_ENTRIES = 20000
const MAX_DEPTH = 64
const MAX_SNAPSHOT_FILES = 4096
const MAX_SNAPSHOT_FILE_BYTES = 64 * 1024 * 1024
const MAX_SNAPSHOT_BYTES = 256 * 1024 * 1024
const MAX_ASSET_BYTES = 32 * 1024 * 1024
const WINDOWS_RENAME_RETRY_DELAYS_MS = [50, 100, 200, 400, 800, 1000, 1000]
const WINDOWS_RENAME_RETRY_CODES = new Set(['EPERM', 'EACCES', 'EBUSY'])

export interface SnapshotBuffer {
  fileId: string
  revision: string
  text: string
}

export interface SnapshotFile {
  readonly fileId: string
  readonly relativePath: string
  readonly revision: string
  readonly kind: 'text' | 'resource'
  readonly bytes: Buffer
}

export interface ProjectSnapshot {
  readonly projectId: string
  readonly rootId: string
  readonly files: readonly SnapshotFile[]
}

function safeSnapshotPath(path: string): boolean {
  if (!path || path.length > 1024 || path.includes('\\') || path.includes(':')) return false
  const parts = path.split('/')
  return parts.length <= MAX_DEPTH && parts.every((part) =>
    !!part && part !== '.' && part !== '..' &&
    Buffer.byteLength(part, 'utf8') <= 255 &&
    // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
    !/[<>"|?*\x00-\x1f\x7f]/.test(part) && !/[. ]$/.test(part) &&
    !/^(con|conin\$|conout\$|prn|aux|nul|com[1-9¹²³]|lpt[1-9¹²³])(?:\.|$)/iu.test(part),
  )
}

interface FileRecord {
  id: string
  relativePath: string
  absolutePath: string | null
  kind: 'text' | 'resource'
  sizeBytes: number
}

function hash(bytes: Uint8Array): string {
  return createHash('sha256').update(bytes).digest('hex')
}

function typeOf(path: string): 'text' | 'resource' {
  return TEXT_EXTENSIONS.has(extname(path).toLowerCase()) ? 'text' : 'resource'
}

function within(root: string, path: string): boolean {
  const rel = relative(root, path)
  return rel !== '' && rel !== '..' && !rel.startsWith(`..${sep}`) && !isAbsolute(rel)
}

function lineEnding(text: string): LatexLineEnding {
  const crlf = /\r\n/.test(text)
  const rest = text.replace(/\r\n/g, '')
  const cr = /\r/.test(rest)
  const lf = /\n/.test(rest)
  const count = Number(crlf) + Number(cr) + Number(lf)
  if (count > 1) return 'mixed'
  return crlf ? 'crlf' : cr ? 'cr' : lf ? 'lf' : 'none'
}

function decode(fileId: string, bytes: Uint8Array): LatexFileContent {
  const revision = hash(bytes)
  const hasBom = bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf
  try {
    const decoded = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(
      hasBom ? bytes.subarray(3) : bytes,
    )
    if (decoded.includes('\0')) throw new Error('Unsupported text encoding')
    const ending = lineEnding(decoded)
    return {
      fileId,
      text: decoded.replace(/\r\n|\r/g, '\n'),
      revision,
      readOnlyReason: ending === 'mixed' ? 'mixed-line-endings' : null,
      lineEnding: ending,
      hasBom,
    }
  } catch {
    return {
      fileId,
      text: null,
      revision,
      readOnlyReason: 'unsupported-encoding',
      lineEnding: 'none',
      hasBom,
    }
  }
}

function encode(text: string, format: LatexFileContent): Buffer {
  if (
    text.includes('\0') ||
    /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/u.test(text)
  ) {
    throw new Error('Text contains unsupported characters')
  }
  const normalized = text.replace(/\r\n|\r/g, '\n')
  const newline = format.lineEnding === 'crlf' ? '\r\n' : format.lineEnding === 'cr' ? '\r' : '\n'
  const body = Buffer.from(normalized.replace(/\n/g, newline), 'utf8')
  return format.hasBom ? Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), body]) : body
}

async function ensureRegularFile(
  root: string | null,
  path: string,
): Promise<import('node:fs').Stats> {
  const absolute = resolve(path)
  if (root && !within(root, absolute)) throw new Error('File is outside the authorized project')
  if (root) {
    const parts = relative(root, absolute).split(sep)
    let current = root
    for (const part of parts) {
      current = join(current, part)
      const entry = await fs.lstat(current)
      if (entry.isSymbolicLink()) throw new Error('Symbolic links are not permitted in the project')
    }
    const actual = await fs.realpath(absolute)
    if (!within(root, actual)) throw new Error('File resolves outside the authorized project')
  } else {
    const entry = await fs.lstat(absolute)
    if (entry.isSymbolicLink())
      throw new Error('The authorized file was replaced by a symbolic link')
  }
  const stat = await fs.lstat(absolute)
  if (!stat.isFile() || (root && stat.nlink !== 1))
    throw new Error('Not an authorized regular file')
  return stat
}

async function createTemp(path: string, bytes: Uint8Array, mode = 0o666): Promise<string> {
  const temp = join(dirname(path), `.${basename(path)}.${randomUUID()}.tmp`)
  const handle = await fs.open(temp, 'wx', mode)
  try {
    await handle.writeFile(bytes)
    await handle.sync()
  } catch (error) {
    await handle.close().catch(() => undefined)
    await fs.unlink(temp).catch(() => undefined)
    throw error
  }
  await handle.close()
  return temp
}

async function createNewFile(path: string, bytes: Uint8Array): Promise<boolean> {
  const parent = await fs.realpath(dirname(resolve(path)))
  const target = join(parent, basename(path))
  const temp = await createTemp(target, bytes)
  try {
    try {
      // link creates the destination only if it does not already exist.
      await fs.link(temp, target)
      return true
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === 'EEXIST') return false
      throw error
    }
  } finally {
    await fs.unlink(temp).catch(() => undefined)
  }
}

export class ProjectAuthority {
  private readonly projectId = randomUUID()
  private readonly byId = new Map<string, FileRecord>()
  private readonly byPath = new Map<string, FileRecord>()
  private directories: string[] = []
  private mode: LatexWorkspace['mode']
  private name: string
  private root: string | null
  private rootIdentity: { dev: number; ino: number } | null = null
  // 不保留已删除文件的路径权限，仅支持从已读修订另存缓冲。
  private readonly rescueFormats = new Map<string, { name: string; revisions: Map<string, LatexFileContent> }>()
  private readonly formats = new Map<string, Map<string, LatexFileContent>>()
  private refreshing: Promise<LatexWorkspace> | null = null
  private activeFileId: string | null = null
  private saving: Promise<void> = Promise.resolve()
  private structureVersion = 0

  private constructor(mode: LatexWorkspace['mode'], name: string, root: string | null) {
    this.mode = mode
    this.name = name
    this.root = root
  }

  static untitled(): ProjectAuthority {
    const project = new ProjectAuthority('untitled', 'Untitled.tex', null)
    const record: FileRecord = {
      id: randomUUID(),
      relativePath: 'Untitled.tex',
      absolutePath: null,
      kind: 'text',
      sizeBytes: 0,
    }
    project.byId.set(record.id, record)
    project.activeFileId = record.id
    return project
  }

  static async openFile(path: string): Promise<ProjectAuthority> {
    const actual = await fs.realpath(path)
    const stat = await ensureRegularFile(null, actual)
    const project = new ProjectAuthority('file', basename(actual), null)
    const record: FileRecord = {
      id: randomUUID(),
      relativePath: basename(actual),
      absolutePath: actual,
      kind: typeOf(actual),
      sizeBytes: stat.size,
    }
    project.byId.set(record.id, record)
    project.byPath.set(record.relativePath, record)
    project.activeFileId = record.id
    return project
  }

  static async openDirectory(path: string): Promise<ProjectAuthority> {
    const actual = await fs.realpath(path)
    if (!(await fs.stat(actual)).isDirectory()) throw new Error('Not a directory')
    const project = new ProjectAuthority('directory', basename(actual), actual)
    const stat = await fs.lstat(actual)
    project.rootIdentity = { dev: stat.dev, ino: stat.ino }
    await project.listFiles()
    return project
  }

  workspace(): LatexWorkspace {
    const records = this.mode === 'directory' ? this.byPath.values() : this.byId.values()
    const files: LatexFileEntry[] = [...records].map(({ id, relativePath, kind, sizeBytes }) => ({
      id,
      relativePath,
      name: basename(relativePath),
      kind,
      sizeBytes,
    }))
    files.sort((a, b) => a.relativePath.localeCompare(b.relativePath))
    return {
      projectId: this.projectId,
      mode: this.mode,
      name: this.name,
      files,
      ...(this.mode === 'directory' ? { directories: this.directories.slice() } : {}),
      activeFileId: this.activeFileId,
    }
  }

  projectStructureVersion(): number {
    return this.structureVersion
  }

  private async checkRoot(): Promise<void> {
    if (!this.root || !this.rootIdentity) return
    const stat = await fs.lstat(this.root)
    if (
      !stat.isDirectory() ||
      stat.isSymbolicLink() ||
      stat.dev !== this.rootIdentity.dev ||
      stat.ino !== this.rootIdentity.ino ||
      (await fs.realpath(this.root)) !== this.root
    ) {
      throw new Error('The authorized project directory has changed')
    }
  }

  async listFiles(): Promise<LatexWorkspace> {
    if (this.refreshing) return this.refreshing
    this.refreshing = this.exclusive(() => this.refreshFiles())
    try {
      return await this.refreshing
    } finally {
      this.refreshing = null
    }
  }

  private async refreshFiles(): Promise<LatexWorkspace> {
    if (this.mode !== 'directory' || !this.root) return this.workspace()
    await this.checkRoot()
    const root = this.root
    const found = new Map<string, FileRecord>()
    const directories: string[] = []
    const visited = new Set<string>()
    let count = 0
    const walk = async (directory: string, depth: number): Promise<void> => {
      if (depth > MAX_DEPTH) throw new Error('Project directory is too deep')
      const directoryStat = await fs.lstat(directory)
      const identity = `${directoryStat.dev}:${directoryStat.ino}`
      if (visited.has(identity)) throw new Error('Project contains a directory cycle')
      visited.add(identity)
      const entries = []
      for await (const entry of await fs.opendir(directory)) {
        if (++count > MAX_ENTRIES) throw new Error('Project contains too many entries')
        entries.push(entry)
      }
      entries.sort((a, b) => a.name.localeCompare(b.name))
      for (const entry of entries) {
        if (entry.isSymbolicLink()) continue
        const path = join(directory, entry.name)
        const stat = await fs.lstat(path)
        if (stat.isSymbolicLink()) continue
        const actual = await fs.realpath(path)
        if (!within(root, actual)) continue
        if (stat.isDirectory()) {
          directories.push(relative(root, path).split(sep).join('/'))
          await walk(path, depth + 1)
        } else if (stat.isFile() && stat.nlink === 1) {
          if (found.size >= MAX_FILES) throw new Error('Project contains too many files')
          const rel = relative(root, path).split(sep).join('/')
          const record = this.byPath.get(rel) ?? {
            id: randomUUID(),
            relativePath: rel,
            absolutePath: path,
            kind: typeOf(path),
            sizeBytes: stat.size,
          }
          record.sizeBytes = stat.size
          found.set(rel, record)
        }
      }
    }
    await walk(root, 0)
    await this.checkRoot()
    const retained = new Set([...found.values()].map(record => record.id))
    for (const id of this.byId.keys()) if (!retained.has(id)) {
      const revisions = this.formats.get(id)
      if (revisions) {
        this.rescueFormats.set(id, { name: basename(this.byId.get(id)!.relativePath), revisions })
        while (this.rescueFormats.size > 128) this.rescueFormats.delete(this.rescueFormats.keys().next().value!)
      }
      this.byId.delete(id)
      this.formats.delete(id)
    }
    this.byPath.clear()
    this.directories = directories.sort((a, b) => a.localeCompare(b))
    for (const [path, record] of found) {
      this.byPath.set(path, record)
      this.byId.set(record.id, record)
    }
    if (
      !this.activeFileId ||
      ![...this.byPath.values()].some((record) => record.id === this.activeFileId)
    ) {
      const records = [...this.byPath.values()]
      this.activeFileId =
        (
          records.find((record) => /\.tex$/i.test(record.relativePath)) ??
          records.find((record) => record.kind === 'text') ??
          records[0]
        )?.id ?? null
    }
    return this.workspace()
  }

  private record(fileId: string): FileRecord {
    const record = this.byId.get(fileId)
    if (!record) throw new Error('Unknown file identifier')
    return record
  }

  async readFile(fileId: string): Promise<LatexFileContent> {
    const record = this.record(fileId)
    if (!record.absolutePath) return this.rememberFormat(fileId, decode(fileId, Buffer.alloc(0)))
    await this.checkRoot()
    const expected = await ensureRegularFile(this.root, record.absolutePath)
    if (record.kind === 'resource')
      return {
        fileId,
        text: null,
        revision: 'resource',
        readOnlyReason: 'resource',
        lineEnding: 'none',
        hasBom: false,
      }
    if (expected.size > MAX_TEXT_BYTES)
      return {
        fileId,
        text: null,
        revision: 'too-large',
        readOnlyReason: 'too-large',
        lineEnding: 'none',
        hasBom: false,
      }
    const handle = await fs.open(
      record.absolutePath,
      constants.O_RDONLY | (constants.O_NOFOLLOW ?? 0),
    )
    try {
      const opened = await handle.stat()
      if (
        !opened.isFile() ||
        opened.dev !== expected.dev ||
        opened.ino !== expected.ino ||
        (this.root && opened.nlink !== 1)
      )
        throw new Error('File changed while opening')
      const chunks: Buffer[] = []
      let length = 0
      while (length <= MAX_TEXT_BYTES) {
        const chunk = Buffer.alloc(Math.min(64 * 1024, MAX_TEXT_BYTES + 1 - length))
        const result = await handle.read(chunk, 0, chunk.length, null)
        if (!result.bytesRead) break
        chunks.push(chunk.subarray(0, result.bytesRead))
        length += result.bytesRead
      }
      if (length > MAX_TEXT_BYTES)
        return {
          fileId,
          text: null,
          revision: 'too-large',
          readOnlyReason: 'too-large',
          lineEnding: 'none',
          hasBom: false,
        }
      await this.checkRoot()
      const latest = await ensureRegularFile(this.root, record.absolutePath)
      if (latest.dev !== opened.dev || latest.ino !== opened.ino)
        throw new Error('File changed while reading')
      return this.rememberFormat(fileId, decode(fileId, Buffer.concat(chunks, length)))
    } finally {
      await handle.close()
    }
  }

  /** 编译只读取捕获的授权文件，不接触项目原件。 */
  async snapshot(rootId: string, buffers: readonly SnapshotBuffer[], signal?: AbortSignal): Promise<ProjectSnapshot> {
    if (typeof rootId !== 'string') throw new Error('Invalid compile request')
    return this.exclusive(() => this.captureSnapshot(rootId, buffers, signal))
  }

  async materializeSnapshot(targetDir: string): Promise<void> {
    return this.exclusive(async () => {
      const root = this.root
      if (this.mode !== 'directory' || !root) throw new Error('Open a project directory before exporting')
      const target = await fs.realpath(targetDir)
      const stat = await fs.lstat(targetDir)
      if (!stat.isDirectory() || stat.isSymbolicLink() || root === target || within(root, target) ||
          (await fs.readdir(target)).length)
        throw new Error('Invalid archive staging directory')
      const snapshot = await this.captureSnapshot(null, [])
      for (const entry of snapshot.files) {
        const path = join(target, ...entry.relativePath.split('/'))
        await fs.mkdir(dirname(path), { recursive: true, mode: 0o700 })
        await fs.writeFile(path, entry.bytes, { flag: 'wx', mode: 0o600 })
      }
    })
  }

  private async captureSnapshot(
    rootId: string | null,
    buffers: readonly SnapshotBuffer[],
    signal?: AbortSignal,
  ): Promise<ProjectSnapshot> {
    if (!Array.isArray(buffers) || buffers.length > MAX_SNAPSHOT_FILES)
      throw new Error('Invalid compile request')
    const supplied = new Map<string, SnapshotBuffer>()
    for (const buffer of buffers) {
      if (!buffer || typeof buffer.fileId !== 'string' || typeof buffer.revision !== 'string' ||
        typeof buffer.text !== 'string' || buffer.text.length > MAX_TEXT_BYTES || supplied.has(buffer.fileId))
        throw new Error('Invalid compile buffer')
      supplied.set(buffer.fileId, buffer)
    }
    if (rootId !== null) await this.refreshFiles()
    const records = this.mode === 'directory' ? [...this.byPath.values()] : [...this.byId.values()]
    if (records.length > MAX_SNAPSHOT_FILES) throw new Error('Project contains too many files to compile')
    const root = records.find((record) => record.id === rootId)
    if (rootId !== null && (!root || root.kind !== 'text' || !/\.(?:tex|ltx)$/i.test(root.relativePath)))
      throw new Error('The compile root is not an authorized TeX file')
    const paths = new Set<string>()
    const files: SnapshotFile[] = []
    let size = 0
    for (const record of records) {
      if (signal?.aborted) throw new Error('Compile cancelled')
      if (!safeSnapshotPath(record.relativePath)) throw new Error('Project contains an unsupported file name')
      const key = record.relativePath.normalize('NFC').toLowerCase()
      if (paths.has(key)) throw new Error('Project contains conflicting file names')
      paths.add(key)
      let bytes: Buffer = Buffer.alloc(0)
      if (record.absolutePath) {
        await this.checkRoot()
        const expected = await ensureRegularFile(this.root, record.absolutePath)
        if (expected.nlink !== 1 || expected.size > MAX_SNAPSHOT_FILE_BYTES)
          throw new Error('Project file cannot be included in the compile snapshot')
        const handle = await fs.open(record.absolutePath, constants.O_RDONLY | (constants.O_NOFOLLOW ?? 0))
        try {
          const opened = await handle.stat()
          if (!opened.isFile() || opened.nlink !== 1 || opened.dev !== expected.dev ||
            opened.ino !== expected.ino || opened.size !== expected.size)
            throw new Error('Project file changed while preparing compilation')
          const chunks: Buffer[] = []
          let length = 0
          while (length <= MAX_SNAPSHOT_FILE_BYTES) {
            if (signal?.aborted) throw new Error('Compile cancelled')
            const chunk = Buffer.alloc(Math.min(64 * 1024, MAX_SNAPSHOT_FILE_BYTES + 1 - length))
            const result = await handle.read(chunk, 0, chunk.length, null)
            if (!result.bytesRead) break
            chunks.push(chunk.subarray(0, result.bytesRead))
            length += result.bytesRead
          }
          if (length > MAX_SNAPSHOT_FILE_BYTES) throw new Error('Project file is too large to compile')
          bytes = Buffer.concat(chunks, length)
          const after = await handle.stat()
          const latest = await ensureRegularFile(this.root, record.absolutePath)
          if (bytes.length !== opened.size || after.size !== opened.size ||
            after.mtimeMs !== opened.mtimeMs || after.ctimeMs !== opened.ctimeMs ||
            latest.dev !== opened.dev || latest.ino !== opened.ino ||
            latest.size !== opened.size || latest.mtimeMs !== opened.mtimeMs ||
            latest.ctimeMs !== opened.ctimeMs)
            throw new Error('Project file changed while preparing compilation')
        } finally {
          await handle.close()
        }
      }
      let revision = hash(bytes)
      const buffer = supplied.get(record.id)
      if (buffer) {
        if (record.kind !== 'text' || buffer.revision !== revision)
          throw new Error('A compile buffer no longer matches the project file')
        const format = decode(record.id, bytes)
        if (format.readOnlyReason) throw new Error('A compile buffer is read-only')
        bytes = encode(buffer.text, format)
        if (bytes.length > MAX_TEXT_BYTES) throw new Error('Compile buffer is too large')
        revision = buffer.revision
        supplied.delete(record.id)
      }
      size += bytes.length
      if (size > MAX_SNAPSHOT_BYTES) throw new Error('Project is too large to compile')
      files.push({ fileId: record.id, relativePath: record.relativePath, revision, kind: record.kind, bytes })
    }
    if (supplied.size) throw new Error('A compile buffer is outside the authorized project')
    await this.checkRoot()
    if (signal?.aborted) throw new Error('Compile cancelled')
    return { projectId: this.projectId, rootId: rootId ?? '', files }
  }

  private async checkedDirectory(
    root: string, parts: string[], create: boolean, isCurrent: () => boolean,
  ): Promise<string> {
    let current = root
    await this.checkRoot()
    for (const part of parts) {
      current = join(current, part)
      if (!within(root, current)) throw new Error('Invalid project directory')
      if (create) {
        if (!isCurrent()) throw new Error('Project authorization changed')
        try {
          await fs.mkdir(current)
          this.structureVersion += 1
        } catch (error) {
          if ((error as NodeJS.ErrnoException).code !== 'EEXIST') throw error
        }
      }
      const stat = await fs.lstat(current)
      if (!stat.isDirectory() || stat.isSymbolicLink() || await fs.realpath(current) !== current)
        throw new Error('Invalid project directory')
    }
    return current
  }

  private async mutationTarget(root: string, relativePath: string, current: () => boolean): Promise<string> {
    const parts = relativePath.split('/')
    const name = parts.pop()!
    const parent = await this.checkedDirectory(root, parts, true, current)
    await this.checkedDirectory(root, parts, false, current)
    return join(parent, name)
  }

  private async writeProjectFile(
    root: string, path: string, bytes: Buffer, current: () => boolean,
  ): Promise<LatexCreateFileResult> {
    try {
      const target = await this.mutationTarget(root, path, current)
      if (!current()) return { ok: false, reason: 'failed' }
      const file = await fs.open(target, 'wx')
      this.structureVersion += 1
      try {
        const opened = await file.stat()
        await this.checkRoot()
        const entry = await ensureRegularFile(root, target)
        if (!current() || opened.dev !== entry.dev || opened.ino !== entry.ino)
          return { ok: false, reason: 'failed' }
        await file.writeFile(bytes)
        await file.sync()
        const latest = await ensureRegularFile(root, target)
        if (opened.dev !== latest.dev || opened.ino !== latest.ino)
          return { ok: false, reason: 'failed' }
      } finally {
        // 写入失败时不能按路径删除：外部进程可能已经换入自己的文件。
        await file.close()
      }
      const workspace = await this.refreshFiles()
      const entry = workspace.files.find((item) => item.relativePath === path)
      return entry ? { ok: true, workspace, fileId: entry.id } : { ok: false, reason: 'failed' }
    } catch (error) {
      return { ok: false, reason: (error as NodeJS.ErrnoException).code === 'EEXIST' ? 'exists' : 'failed' }
    }
  }

  async createFile(relativePath: string, initialText = '', current = () => true): Promise<LatexCreateFileResult> {
    const path = relativePath.replace(/\\/g, '/')
    return this.exclusive(async () => {
      if (this.mode !== 'directory' || !this.root) return { ok: false, reason: 'unsupported-mode' }
      if (!safeSnapshotPath(path) || typeOf(path) !== 'text') return { ok: false, reason: 'invalid-path' }
      try {
        const bytes = encode(initialText, decode('', Buffer.alloc(0)))
        return bytes.length <= MAX_TEXT_BYTES
          ? await this.writeProjectFile(this.root, path, bytes, current)
          : { ok: false, reason: 'failed' }
      } catch {
        return { ok: false, reason: 'failed' }
      }
    })
  }

  async createDirectory(relativePath: string, current = () => true): Promise<LatexMutationResult> {
    const path = relativePath.replace(/\\/g, '/')
    return this.exclusive(async () => {
      if (this.mode !== 'directory' || !this.root) return { ok: false, reason: 'unsupported-mode' }
      if (!safeSnapshotPath(path)) return { ok: false, reason: 'invalid-path' }
      try {
        const target = await this.mutationTarget(this.root, path, current)
        if (!current()) return { ok: false, reason: 'failed' }
        await fs.mkdir(target)
        this.structureVersion += 1
        return { ok: true, workspace: await this.refreshFiles() }
      } catch (error) {
        return { ok: false, reason: (error as NodeJS.ErrnoException).code === 'EEXIST' ? 'exists' : 'failed' }
      }
    })
  }

  async renameFile(fileId: string, newRelativePath: string, current = () => true): Promise<LatexMutationResult> {
    const path = newRelativePath.replace(/\\/g, '/')
    return this.exclusive(async () => {
      const root = this.root
      if (this.mode !== 'directory' || !root) return { ok: false, reason: 'unsupported-mode' }
      if (!safeSnapshotPath(path)) return { ok: false, reason: 'invalid-path' }
      const record = this.byId.get(fileId)
      if (!record?.absolutePath || this.byPath.get(record.relativePath) !== record)
        return { ok: false, reason: 'not-found' }
      if (record.kind !== typeOf(path)) return { ok: false, reason: 'invalid-path' }
      const source = record.absolutePath
      try {
        await this.checkRoot()
        const expected = await ensureRegularFile(root, source)
        if (!current()) return { ok: false, reason: 'failed' }
        if (record.relativePath === path) return { ok: true, workspace: this.workspace() }
        const target = await this.mutationTarget(root, path, current)
        const latest = await ensureRegularFile(root, source)
        if (latest.dev !== expected.dev || latest.ino !== expected.ino)
          return { ok: false, reason: 'failed' }
        const existing = await fs.lstat(target).catch((error: NodeJS.ErrnoException) => {
          if (error.code === 'ENOENT') return null
          throw error
        })
        if (existing) {
          if (process.platform !== 'win32' || source.toLowerCase() !== target.toLowerCase())
            return { ok: false, reason: 'exists' }
          const same = await ensureRegularFile(root, target)
          if (!same.ino || same.dev !== expected.dev || same.ino !== expected.ino ||
            await fs.realpath(source) !== await fs.realpath(target)) return { ok: false, reason: 'exists' }
        }
        if (!current()) return { ok: false, reason: 'failed' }
        // Node 的重命名接口无法对并发外部写入提供原子不覆盖保证。
        await fs.rename(source, target)
        this.structureVersion += 1
        this.byPath.delete(record.relativePath)
        record.relativePath = path
        record.absolutePath = target
        this.byPath.set(path, record)
        return { ok: true, workspace: await this.refreshFiles() }
      } catch (error) {
        return { ok: false, reason: (error as NodeJS.ErrnoException).code === 'ENOENT' ? 'not-found' : 'failed' }
      }
    })
  }

  async deleteFile(fileId: string, current = () => true): Promise<LatexMutationResult> {
    return this.exclusive(async () => {
      const root = this.root
      if (this.mode !== 'directory' || !root) return { ok: false, reason: 'unsupported-mode' }
      const record = this.byId.get(fileId)
      if (!record?.absolutePath || this.byPath.get(record.relativePath) !== record)
        return { ok: false, reason: 'not-found' }
      try {
        await this.checkRoot()
        await ensureRegularFile(root, record.absolutePath)
        if (!current()) return { ok: false, reason: 'failed' }
        await fs.unlink(record.absolutePath)
        this.structureVersion += 1
        this.byPath.delete(record.relativePath)
        this.byId.delete(fileId)
        this.formats.delete(fileId)
        return { ok: true, workspace: await this.refreshFiles() }
      } catch (error) {
        return { ok: false, reason: (error as NodeJS.ErrnoException).code === 'ENOENT' ? 'not-found' : 'failed' }
      }
    })
  }

  async importAsset(sourcePath: string, targetSubdir = '', current = () => true): Promise<LatexImportAssetResult> {
    const subdir = targetSubdir.replace(/\\/g, '/')
    const path = subdir ? `${subdir}/${basename(sourcePath)}` : basename(sourcePath)
    return this.exclusive(async () => {
      if (this.mode !== 'directory' || !this.root) return { ok: false, reason: 'unsupported-mode' }
      if (!safeSnapshotPath(path)) return { ok: false, reason: 'invalid-path' }
      try {
        const expected = await ensureRegularFile(null, sourcePath)
        if (expected.size > MAX_ASSET_BYTES) return { ok: false, reason: 'too-large' }
        const file = await fs.open(sourcePath, constants.O_RDONLY | (constants.O_NOFOLLOW ?? 0))
        let bytes: Buffer
        try {
          const opened = await file.stat()
          if (!opened.isFile() || opened.nlink !== 1 || opened.dev !== expected.dev ||
              opened.ino !== expected.ino || opened.size !== expected.size)
            return { ok: false, reason: 'failed' }
          bytes = Buffer.alloc(opened.size)
          let offset = 0
          while (offset < bytes.length) {
            const { bytesRead } = await file.read(bytes, offset, bytes.length - offset, offset)
            if (!bytesRead) return { ok: false, reason: 'failed' }
            offset += bytesRead
          }
          const after = await file.stat()
          if (after.size !== opened.size || after.mtimeMs !== opened.mtimeMs || after.ctimeMs !== opened.ctimeMs)
            return { ok: false, reason: 'failed' }
        } finally {
          await file.close()
        }
        const result = await this.writeProjectFile(this.root, path, bytes, current)
        return result.ok ? { ...result, relativePath: path } : result
      } catch {
        return { ok: false, reason: 'failed' }
      }
    })
  }

  private rememberFormat(fileId: string, content: LatexFileContent): LatexFileContent {
    if (!content.readOnlyReason) {
      const revisions = this.formats.get(fileId) ?? new Map<string, LatexFileContent>()
      revisions.set(content.revision, { ...content, text: null })
      while (revisions.size > 32) revisions.delete(revisions.keys().next().value!)
      this.formats.set(fileId, revisions)
    }
    return content
  }

  private exclusive<T>(action: () => Promise<T>): Promise<T> {
    const result = this.saving.then(action, action)
    this.saving = result.then(
      () => undefined,
      () => undefined,
    )
    return result
  }

  async saveFile(
    fileId: string,
    expectedRevision: string,
    text: string,
    choosePath: () => Promise<string | null>,
  ): Promise<LatexSaveResult> {
    return this.exclusive(async () => {
      if (this.rescueFormats.has(fileId)) return { ok: false, reason: 'conflict' }
      const record = this.record(fileId)
      let current: LatexFileContent
      try {
        current = await this.readFile(fileId)
      } catch {
        return { ok: false, reason: 'conflict' }
      }
      if (current.revision !== expectedRevision) return { ok: false, reason: 'conflict' }
      if (current.readOnlyReason) return { ok: false, reason: 'read-only' }
      const bytes = encode(text, current)
      if (bytes.length > MAX_TEXT_BYTES) throw new Error('Document is too large to save')
      if (!record.absolutePath) {
        const path = await choosePath()
        if (!path) return { ok: false, reason: 'cancelled' }
        if (extname(path).toLowerCase() !== '.tex')
          throw new Error('Choose a .tex file for a new document')
        if (!(await createNewFile(path, bytes))) return { ok: false, reason: 'conflict' }
        const actual = await fs.realpath(path)
        record.absolutePath = actual
        record.relativePath = basename(actual)
        record.kind = typeOf(actual)
        this.mode = 'file'
        this.name = basename(actual)
        this.byPath.set(record.relativePath, record)
      } else {
        const path = record.absolutePath
        const mode = (await fs.stat(path)).mode & 0o777
        const temp = await createTemp(path, bytes, mode)
        try {
          for (let attempt = 0; ; attempt += 1) {
            try {
              const latest = await this.readFile(fileId)
              if (latest.readOnlyReason || latest.revision !== expectedRevision || record.absolutePath !== path)
                return { ok: false, reason: 'conflict' }
              await ensureRegularFile(this.root, path)
            } catch {
              return { ok: false, reason: 'conflict' }
            }
            try {
              await fs.rename(temp, path)
              break
            } catch (error) {
              const code = (error as NodeJS.ErrnoException).code
              if (process.platform !== 'win32' || !code || !WINDOWS_RENAME_RETRY_CODES.has(code) ||
                attempt >= WINDOWS_RENAME_RETRY_DELAYS_MS.length) throw error
              await new Promise<void>((resolve) => setTimeout(resolve, WINDOWS_RENAME_RETRY_DELAYS_MS[attempt]))
            }
          }
        } finally {
          await fs.unlink(temp).catch(() => undefined)
        }
      }
      record.sizeBytes = bytes.length
      const revision = hash(bytes)
      this.rememberFormat(fileId, { ...current, revision, text: null })
      return { ok: true, revision, workspace: this.workspace() }
    })
  }

  async saveCopy(
    fileId: string,
    expectedRevision: string,
    text: string,
    path: string,
  ): Promise<boolean> {
    const format = (this.formats.get(fileId) ?? this.rescueFormats.get(fileId)?.revisions)?.get(expectedRevision)
    if (!format) throw new Error('Unknown source revision')
    const bytes = encode(text, format)
    if (bytes.length > MAX_TEXT_BYTES) throw new Error('Document is too large to save')
    return createNewFile(path, bytes)
  }

  fileName(fileId: string): string {
    return this.rescueFormats.get(fileId)?.name ?? basename(this.record(fileId).relativePath)
  }

  directoryPath(): string | null {
    return this.root
  }

  filePath(fileId: string): string | null {
    return this.record(fileId).absolutePath
  }
}
