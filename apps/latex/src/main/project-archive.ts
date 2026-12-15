import { constants } from 'node:fs'
import {
  lstat,
  mkdir,
  mkdtemp,
  open,
  opendir,
  realpath,
  rename,
  rm,
  rmdir,
  unlink,
} from 'node:fs/promises'
import type { FileHandle } from 'node:fs/promises'
import path from 'node:path'
import { crc32, inflateRawSync } from 'node:zlib'
import { assertDeclaredSizesWithinLimits, assertZipInflatesWithinLimits } from '@neuprose/zip-gate'

// Application-owned, non-concurrently-mutated storage is required. An arbitrary
// tree needs handle-relative traversal before these operations can be exposed.
const LIMITS = {
  maxParts: 1024,
  maxPartBytes: 32 * 1024 * 1024,
  maxTotalBytes: 128 * 1024 * 1024,
  maxArchiveBytes: 128 * 1024 * 1024,
  maxDepth: 16,
  maxRatio: 200,
} as const

interface Entry {
  name: string
  directory: boolean
  method: number
  size: number
  compressedSize: number
  crc: number
  dataStart: number
  localStart: number
  localEnd: number
}

function rejected(message: string): never {
  throw new Error('project archive rejected: ' + message)
}

function validName(name: string): void {
  if (Buffer.byteLength(name, 'utf8') > 1024 || name.includes('\\') || name.startsWith('/')) {
    rejected('invalid path')
  }
  const parts = name.split('/')
  if (parts.length > LIMITS.maxDepth) rejected('path depth exceeds limit')
  for (const part of parts) {
    if (
      !part ||
      part === '.' ||
      part === '..' ||
      Buffer.byteLength(part, 'utf8') > 255 ||
      // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
      /[\u0000-\u001f\u007f<>:"|?*]/u.test(part) ||
      /[ .]$/u.test(part) ||
      /^(?:con|conin\$|conout\$|prn|aux|nul|com[1-9¹²³]|lpt[1-9¹²³])(?:\.|$)/iu.test(part)
    )
      rejected('invalid path component')
  }
}

function keyFor(name: string): string {
  return name.normalize('NFC').toUpperCase().toLowerCase().normalize('NFC')
}

// Tracks implicit directories as well as explicitly declared entries.
function checkNames(entries: readonly { name: string; directory: boolean }[]): void {
  const nodes = new Map<string, { name: string; directory: boolean; explicit: boolean }>()
  for (const entry of entries) {
    validName(entry.name)
    const parts = entry.name.split('/')
    for (let i = 1; i <= parts.length; i++) {
      const name = parts.slice(0, i).join('/')
      const directory = i < parts.length || entry.directory
      const explicit = i === parts.length
      const key = keyFor(name)
      const prior = nodes.get(key)
      if (
        prior &&
        (prior.name !== name || prior.directory !== directory || (explicit && prior.explicit))
      ) {
        rejected('duplicate or conflicting path')
      }
      if (prior) prior.explicit ||= explicit
      else nodes.set(key, { name, directory, explicit })
    }
  }
}

function parseExtra(bytes: Buffer, start: number, length: number): void {
  const end = start + length
  for (let p = start; p < end;) {
    if (p + 4 > end) rejected('invalid extra field')
    const id = bytes.readUInt16LE(p)
    const size = bytes.readUInt16LE(p + 2)
    p += 4
    if (p + size > end) rejected('invalid extra field')
    // ZIP64, alternate path names and Unix link metadata are not interpreted.
    if (id === 0x0001 || id === 0x7075 || id === 0x000d || id === 0x756e) {
      rejected('unsupported entry metadata')
    }
    p += size
  }
}

function scanZip(bytes: Buffer): Entry[] {
  if (bytes.length < 22 || bytes.length > LIMITS.maxArchiveBytes)
    rejected('archive size exceeds limit')
  let eocd = -1
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 22 - 0xffff); i--) {
    if (
      bytes.readUInt32LE(i) === 0x06054b50 &&
      i + 22 + bytes.readUInt16LE(i + 20) === bytes.length
    ) {
      eocd = i
      break
    }
  }
  if (eocd < 0) rejected('end of central directory not found')
  const count = bytes.readUInt16LE(eocd + 10)
  const cdSize = bytes.readUInt32LE(eocd + 12)
  const cdStart = bytes.readUInt32LE(eocd + 16)
  if (
    bytes.readUInt16LE(eocd + 4) !== 0 ||
    bytes.readUInt16LE(eocd + 6) !== 0 ||
    bytes.readUInt16LE(eocd + 8) !== count ||
    count === 0xffff ||
    cdSize === 0xffffffff ||
    cdStart === 0xffffffff ||
    cdStart + cdSize !== eocd
  )
    rejected('multi-disk, ZIP64 or invalid central directory')
  if (count > LIMITS.maxParts) rejected('entry count exceeds limit')
  const entries: Entry[] = []
  let pos = cdStart
  for (let i = 0; i < count; i++) {
    if (pos + 46 > eocd || bytes.readUInt32LE(pos) !== 0x02014b50)
      rejected('invalid central directory')
    const host = bytes.readUInt16LE(pos + 4) >>> 8
    const version = bytes.readUInt16LE(pos + 6)
    const flags = bytes.readUInt16LE(pos + 8)
    const method = bytes.readUInt16LE(pos + 10)
    const crc = bytes.readUInt32LE(pos + 16)
    const compressedSize = bytes.readUInt32LE(pos + 20)
    const size = bytes.readUInt32LE(pos + 24)
    const nameLength = bytes.readUInt16LE(pos + 28)
    const extraLength = bytes.readUInt16LE(pos + 30)
    const commentLength = bytes.readUInt16LE(pos + 32)
    const external = bytes.readUInt32LE(pos + 38)
    const local = bytes.readUInt32LE(pos + 42)
    const end = pos + 46 + nameLength + extraLength + commentLength
    if (end > eocd || !nameLength || ![0, 3, 10, 19].includes(host))
      rejected('unsupported entry metadata')
    if (
      version > 20 ||
      (flags & ~0x080e) !== 0 ||
      ![0, 8].includes(method) ||
      (method === 0 && flags & 6)
    ) {
      rejected('unsupported entry flags or compression')
    }
    if (
      bytes.readUInt16LE(pos + 34) !== 0 ||
      compressedSize === 0xffffffff ||
      size === 0xffffffff ||
      local === 0xffffffff
    ) {
      rejected('multi-disk or ZIP64 entry')
    }
    const rawName = bytes.subarray(pos + 46, pos + 46 + nameLength)
    if (!(flags & 0x800) && rawName.some((byte) => byte >= 0x80))
      rejected('ambiguous file name encoding')
    let fullName: string
    try {
      fullName = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(rawName)
    } catch {
      rejected('invalid UTF-8 file name')
    }
    const directory = fullName.endsWith('/')
    const name = directory ? fullName.slice(0, -1) : fullName
    const dosAttributes = external & 0xffff
    const type = (external >>> 16) & 0o170000
    if (
      (dosAttributes & (0x08 | 0x400)) !== 0 ||
      (type !== 0 && type !== (directory ? 0o040000 : 0o100000)) ||
      ((dosAttributes & 0x10) !== 0 && !directory)
    )
      rejected('link or special entry')
    if (directory && (size !== 0 || crc !== 0 || (method === 0 && compressedSize !== 0)))
      rejected('invalid directory entry')
    if (size > Math.max(1024 * 1024, compressedSize * LIMITS.maxRatio))
      rejected('compression ratio exceeds limit')
    parseExtra(bytes, pos + 46 + nameLength, extraLength)
    if (local + 30 > cdStart || bytes.readUInt32LE(local) !== 0x04034b50)
      rejected('invalid local header')
    const localNameLength = bytes.readUInt16LE(local + 26)
    const localExtraLength = bytes.readUInt16LE(local + 28)
    const dataStart = local + 30 + localNameLength + localExtraLength
    if (
      dataStart > cdStart ||
      dataStart + compressedSize > cdStart ||
      localNameLength !== nameLength ||
      !bytes.subarray(local + 30, local + 30 + localNameLength).equals(rawName) ||
      bytes.readUInt16LE(local + 4) !== version ||
      bytes.readUInt16LE(local + 6) !== flags ||
      bytes.readUInt16LE(local + 8) !== method ||
      bytes.readUInt16LE(local + 10) !== bytes.readUInt16LE(pos + 12) ||
      bytes.readUInt16LE(local + 12) !== bytes.readUInt16LE(pos + 14)
    )
      rejected('central and local headers differ')
    parseExtra(bytes, local + 30 + localNameLength, localExtraLength)
    const localCrc = bytes.readUInt32LE(local + 14)
    const localCompressed = bytes.readUInt32LE(local + 18)
    const localSize = bytes.readUInt32LE(local + 22)
    let localEnd = dataStart + compressedSize
    if (flags & 8) {
      if (
        (localCrc && localCrc !== crc) ||
        (localCompressed && localCompressed !== compressedSize) ||
        (localSize && localSize !== size)
      ) {
        rejected('central and local headers differ')
      }
      if (localEnd + 12 > cdStart) rejected('invalid data descriptor')
      if (bytes.readUInt32LE(localEnd) === 0x08074b50) localEnd += 4
      if (
        localEnd + 12 > cdStart ||
        bytes.readUInt32LE(localEnd) !== crc ||
        bytes.readUInt32LE(localEnd + 4) !== compressedSize ||
        bytes.readUInt32LE(localEnd + 8) !== size
      )
        rejected('invalid data descriptor')
      localEnd += 12
    } else if (localCrc !== crc || localCompressed !== compressedSize || localSize !== size) {
      rejected('central and local headers differ')
    }
    entries.push({
      name,
      directory,
      method,
      size,
      compressedSize,
      crc,
      dataStart,
      localStart: local,
      localEnd,
    })
    pos = end
  }
  if (pos !== eocd) rejected('invalid central directory length')
  checkNames(entries)
  assertDeclaredSizesWithinLimits(
    entries.map((entry) => ({ name: entry.name, usize: entry.size })),
    LIMITS,
  )
  let end = 0
  for (const entry of [...entries].sort((a, b) => a.localStart - b.localStart)) {
    if (entry.localStart !== end) rejected('overlapping or unreferenced local entries')
    end = entry.localEnd
  }
  if (end !== cdStart) rejected('unreferenced archive data')
  return entries
}

async function readBoundedFile(filePath: string, limit: number): Promise<Buffer> {
  const before = await lstat(filePath)
  if (!before.isFile() || before.isSymbolicLink() || before.nlink !== 1)
    rejected('source is not a regular file')
  const handle = await open(filePath, constants.O_RDONLY | (constants.O_NOFOLLOW ?? 0))
  try {
    const stat = await handle.stat()
    if (!stat.isFile() || stat.nlink !== 1 || stat.dev !== before.dev || stat.ino !== before.ino)
      rejected('source changed')
    if (stat.size > limit) rejected('source size exceeds limit')
    const bytes = Buffer.alloc(stat.size)
    let offset = 0
    while (offset < bytes.length) {
      const { bytesRead } = await handle.read(bytes, offset, bytes.length - offset, offset)
      if (!bytesRead) rejected('source changed while reading')
      offset += bytesRead
    }
    const after = await handle.stat()
    if (
      after.size !== stat.size ||
      after.mtimeMs !== stat.mtimeMs ||
      after.ctimeMs !== stat.ctimeMs
    ) {
      rejected('source changed while reading')
    }
    return bytes
  } finally {
    await handle.close()
  }
}

/**
 * Creates a unique project below an application-owned private persistent store.
 * The caller may register the returned path as an ordinary project only after
 * success. The store must not be user-controlled or concurrently modified.
 */
export async function importProjectZip(
  zipPath: string,
  projectsDirectory: string,
): Promise<string> {
  const bytes = await readBoundedFile(zipPath, LIMITS.maxArchiveBytes)
  const entries = scanZip(bytes)
  await assertZipInflatesWithinLimits(bytes, LIMITS)
  const suppliedStoreStat = await lstat(projectsDirectory)
  if (!suppliedStoreStat.isDirectory() || suppliedStoreStat.isSymbolicLink())
    rejected('invalid project store')
  const store = await realpath(projectsDirectory)
  const destination = await mkdtemp(path.join(store, 'project-'))
  try {
    for (const entry of entries) {
      const target = path.join(destination, ...entry.name.split('/'))
      const raw = bytes.subarray(entry.dataStart, entry.dataStart + entry.compressedSize)
      let data: Buffer
      try {
        data =
          entry.method === 0
            ? raw
            : inflateRawSync(raw, { maxOutputLength: Math.max(1, entry.size) })
      } catch {
        rejected('entry cannot be inflated')
      }
      if (data.length !== entry.size || crc32(data) !== entry.crc)
        rejected('entry length or CRC mismatch')
      if (entry.directory) {
        await mkdir(target, { recursive: true, mode: 0o700 })
        continue
      }
      await mkdir(path.dirname(target), { recursive: true, mode: 0o700 })
      const file = await open(target, 'wx', 0o600)
      try {
        await file.writeFile(data)
      } finally {
        await file.close()
      }
    }
    return destination
  } catch (error) {
    await rm(destination, { recursive: true, force: true })
    throw error
  }
}

const OMIT_DIRS = new Set(['node_modules', 'build', 'dist', 'out', '__pycache__', 'cache', 'tmp'])
const OMIT_EXTENSIONS =
  /\.(?:aux|bbl|bcf|blg|fdb_latexmk|fls|log|synctex(?:\.gz)?|toc|nav|snm|vrb|lof|lot|xdv|dvi|pem|key|p12|pfx|jks)$/iu
const SECRET_NAMES =
  /(?:^|[._-])(?:secret|secrets|password|passwords|credential|credentials|token|tokens|api[_-]?key|private[_-]?key)(?:[._-]|$)|^id_(?:rsa|dsa|ecdsa|ed25519)(?:\.|$)/iu

function omitted(name: string, directory: boolean): boolean {
  const lower = name.toLowerCase()
  return (
    name.startsWith('.') ||
    SECRET_NAMES.test(name) ||
    (directory ? OMIT_DIRS.has(lower) : OMIT_EXTENSIONS.test(name))
  )
}

interface ExportFile {
  name: string
  filePath: string
  size: number
}

async function collectFiles(root: string): Promise<ExportFile[]> {
  const files: ExportFile[] = []
  const names: { name: string; directory: boolean }[] = []
  let total = 0
  let scanned = 0
  async function visit(directory: string, prefix: string): Promise<void> {
    const children = await opendir(directory)
    for await (const child of children) {
      if (++scanned > LIMITS.maxParts * 4) rejected('directory scan exceeds limit')
      const name = prefix ? prefix + '/' + child.name : child.name
      const filePath = path.join(directory, child.name)
      const stat = await lstat(filePath)
      if (
        stat.isSymbolicLink() ||
        (!stat.isDirectory() && !stat.isFile()) ||
        (stat.isFile() && stat.nlink !== 1)
      )
        continue
      if (omitted(child.name, stat.isDirectory())) continue
      names.push({ name, directory: stat.isDirectory() })
      if (names.length > LIMITS.maxParts) rejected('entry count exceeds limit')
      validName(name)
      if (stat.isDirectory()) await visit(filePath, name)
      else {
        total += stat.size
        if (stat.size > LIMITS.maxPartBytes || total > LIMITS.maxTotalBytes)
          rejected('project size exceeds limit')
        files.push({ name, filePath, size: stat.size })
      }
    }
  }
  await visit(root, '')
  checkNames(names)
  files.sort((a, b) => a.name.localeCompare(b.name, 'en'))
  return files
}

function zipHeader(
  name: Buffer,
  data: Buffer,
  localOffset: number,
): { local: Buffer; central: Buffer } {
  const crc = crc32(data)
  const local = Buffer.alloc(30 + name.length)
  local.writeUInt32LE(0x04034b50, 0)
  local.writeUInt16LE(20, 4)
  local.writeUInt16LE(0x800, 6)
  local.writeUInt16LE(33, 12)
  local.writeUInt32LE(crc, 14)
  local.writeUInt32LE(data.length, 18)
  local.writeUInt32LE(data.length, 22)
  local.writeUInt16LE(name.length, 26)
  name.copy(local, 30)
  const central = Buffer.alloc(46 + name.length)
  central.writeUInt32LE(0x02014b50, 0)
  central.writeUInt16LE((3 << 8) | 20, 4)
  central.writeUInt16LE(20, 6)
  central.writeUInt16LE(0x800, 8)
  central.writeUInt16LE(33, 14)
  central.writeUInt32LE(crc, 16)
  central.writeUInt32LE(data.length, 20)
  central.writeUInt32LE(data.length, 24)
  central.writeUInt16LE(name.length, 28)
  central.writeUInt32LE((0o100600 << 16) >>> 0, 38)
  central.writeUInt32LE(localOffset, 42)
  name.copy(central, 46)
  return { local, central }
}

async function writeAll(file: FileHandle, data: Buffer): Promise<void> {
  let offset = 0
  while (offset < data.length) {
    const { bytesWritten } = await file.write(data, offset, data.length - offset, null)
    if (!bytesWritten) throw new Error('project archive: unable to write export')
    offset += bytesWritten
  }
}

/**
 * The project root must be an immutable, application-owned snapshot. Traversal
 * of a concurrently mutable user tree requires handle-relative platform APIs.
 * The destination is selected by a trusted caller and must be outside the root.
 */
export async function exportProjectZip(
  projectRoot: string,
  destinationPath: string,
): Promise<void> {
  const rootStat = await lstat(projectRoot)
  if (!rootStat.isDirectory() || rootStat.isSymbolicLink()) rejected('invalid project root')
  const root = await realpath(projectRoot)
  const parent = await realpath(path.dirname(destinationPath))
  const destination = path.join(parent, path.basename(destinationPath))
  const relative = path.relative(root, destination)
  if (
    !relative ||
    (!relative.startsWith('..' + path.sep) && relative !== '..' && !path.isAbsolute(relative))
  ) {
    rejected('export destination is inside the project')
  }
  const files = await collectFiles(root)
  const tempDir = await mkdtemp(path.join(parent, '.neuprose-export-'))
  const temp = path.join(tempDir, 'archive.zip')
  try {
    const handle = await open(temp, 'wx', 0o600)
    try {
      const central: Buffer[] = []
      let offset = 0
      for (const entry of files) {
        const data = await readBoundedFile(entry.filePath, LIMITS.maxPartBytes)
        if (data.length !== entry.size) rejected('project changed during export')
        const headers = zipHeader(Buffer.from(entry.name, 'utf8'), data, offset)
        offset += headers.local.length + data.length
        if (offset > LIMITS.maxArchiveBytes) rejected('archive size exceeds limit')
        await writeAll(handle, headers.local)
        await writeAll(handle, data)
        central.push(headers.central)
      }
      const directory = Buffer.concat(central)
      if (offset + directory.length + 22 > LIMITS.maxArchiveBytes)
        rejected('archive size exceeds limit')
      await writeAll(handle, directory)
      const eocd = Buffer.alloc(22)
      eocd.writeUInt32LE(0x06054b50, 0)
      eocd.writeUInt16LE(files.length, 8)
      eocd.writeUInt16LE(files.length, 10)
      eocd.writeUInt32LE(directory.length, 12)
      eocd.writeUInt32LE(offset, 16)
      await writeAll(handle, eocd)
      await handle.sync()
    } finally {
      await handle.close()
    }
    await rename(temp, destination)
  } finally {
    await unlink(temp).catch(() => {})
    await rmdir(tempDir).catch(() => {})
  }
}
