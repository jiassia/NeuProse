import {
  fsyncSync,
  mkdtempSync,
  readFileSync,
  readdirSync,
  renameSync,
  rmSync,
  writeFileSync,
} from 'node:fs'
import { open, rename } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { basename, dirname, join } from 'node:path'
import { afterEach, describe, expect, it, vi } from 'vitest'
import {
  atomicCopyFile,
  atomicWriteFile,
  atomicWriteVia,
  writeJsonAtomic,
} from '../src/atomic-write'

vi.mock('node:fs/promises', async (importOriginal) => {
  const actual = await importOriginal<typeof import('node:fs/promises')>()
  return {
    ...actual,
    rename: vi.fn(actual.rename),
    open: vi.fn(actual.open),
    writeFile: vi.fn(actual.writeFile),
    copyFile: vi.fn(actual.copyFile),
  }
})

vi.mock('node:fs', async (importOriginal) => {
  const actual = await importOriginal<typeof import('node:fs')>()
  return {
    ...actual,
    writeFileSync: vi.fn(actual.writeFileSync),
    renameSync: vi.fn(actual.renameSync),
    fsyncSync: vi.fn(actual.fsyncSync),
  }
})

let dir = ''
const rescuedBytes = () => readdirSync(dir).filter(name => name.endsWith('.unsaved.tmp'))
  .map(name => readFileSync(join(dir, name), 'utf8'))

afterEach(() => {
  if (dir) rmSync(dir, { recursive: true, force: true })
  dir = ''
  vi.clearAllMocks()
})

const errnoError = (code: string) => Object.assign(new Error(`${code}: injected`), { code })

describe('atomicWriteFile', () => {
  it('fsyncs the temp file before the rename publishes it', async () => {
    dir = mkdtempSync(join(tmpdir(), 'eu-aw-'))
    const target = join(dir, 'a.docx')
    writeFileSync(target, 'old')
    const order: string[] = []
    const actual = await vi.importActual<typeof import('node:fs/promises')>('node:fs/promises')
    vi.mocked(open).mockImplementationOnce(async (...args) => {
      const handle = await actual.open(...(args as Parameters<typeof actual.open>))
      const sync = handle.sync.bind(handle)
      handle.sync = async () => {
        order.push('sync')
        await sync()
      }
      return handle
    })
    vi.mocked(rename).mockImplementationOnce(async (from, to) => {
      order.push('rename')
      await actual.rename(from, to)
    })
    await atomicWriteFile(target, Buffer.from('new'))
    expect(order).toEqual(['sync', 'rename'])
    expect(readFileSync(target, 'utf8')).toBe('new')
    expect(readdirSync(dir)).toEqual(['a.docx'])
  })

  it('tolerates a refused flush and still renames atomically', async () => {
    dir = mkdtempSync(join(tmpdir(), 'eu-aw-'))
    const target = join(dir, 'a.docx')
    writeFileSync(target, 'old')
    vi.mocked(open).mockRejectedValueOnce(errnoError('EPERM'))
    await atomicWriteFile(target, Buffer.from('new'))
    expect(readFileSync(target, 'utf8')).toBe('new')
    expect(readdirSync(dir)).toEqual(['a.docx'])
  })

  it('surfaces a non-tolerated flush failure and leaves the target intact', async () => {
    dir = mkdtempSync(join(tmpdir(), 'eu-aw-'))
    const target = join(dir, 'a.docx')
    writeFileSync(target, 'old')
    vi.mocked(open).mockRejectedValueOnce(errnoError('EIO'))
    await expect(atomicWriteFile(target, Buffer.from('new'))).rejects.toThrow('EIO')
    expect(readFileSync(target, 'utf8')).toBe('old')
    expect(readdirSync(dir)).toEqual(['a.docx'])
  })

  it.each(['EPERM', 'EEXIST'])('preserves the target and complete staged bytes after %s', async code => {
    dir = mkdtempSync(join(tmpdir(), 'eu-aw-'))
    const target = join(dir, 'a.docx')
    writeFileSync(target, 'old')
    const attempts = code === 'EPERM' ? 5 : 1
    for (let i = 0; i < attempts; i++) vi.mocked(rename).mockRejectedValueOnce(errnoError(code))
    await expect(atomicWriteFile(target, Buffer.from('new'))).rejects.toMatchObject({ code, committed: false })
    expect(rename).toHaveBeenCalledTimes(attempts)
    expect(readFileSync(target, 'utf8')).toBe('old')
    expect(rescuedBytes()).toEqual(['new'])
  })

  it('keeps independent recoverable revisions even after a subsequent successful save', async () => {
    dir = mkdtempSync(join(tmpdir(), 'eu-aw-'))
    const target = join(dir, 'a.docx')
    writeFileSync(target, 'old')
    for (const data of ['one', 'two']) {
      vi.mocked(rename).mockRejectedValueOnce(errnoError('EEXIST'))
      await expect(atomicWriteFile(target, Buffer.from(data))).rejects.toMatchObject({ committed: false })
    }
    expect(readFileSync(target, 'utf8')).toBe('old')
    await atomicWriteFile(target, Buffer.from('three'))
    expect(readFileSync(target, 'utf8')).toBe('three')
    expect(rescuedBytes().sort()).toEqual(['one', 'two'])
  })
})

describe('atomicCopyFile', () => {
  it('fsyncs the copied temp file before the rename publishes it', async () => {
    dir = mkdtempSync(join(tmpdir(), 'eu-ac-'))
    const source = join(dir, 'a.pdf')
    const target = join(dir, 'b.pdf')
    writeFileSync(source, 'pdf-bytes')
    writeFileSync(target, 'old')
    const order: string[] = []
    const actual = await vi.importActual<typeof import('node:fs/promises')>('node:fs/promises')
    vi.mocked(open).mockImplementationOnce(async (...args) => {
      const handle = await actual.open(...(args as Parameters<typeof actual.open>))
      const sync = handle.sync.bind(handle)
      handle.sync = async () => {
        order.push('sync')
        await sync()
      }
      return handle
    })
    vi.mocked(rename).mockImplementationOnce(async (from, to) => {
      order.push('rename')
      await actual.rename(from, to)
    })
    await atomicCopyFile(source, target)
    expect(order).toEqual(['sync', 'rename'])
    expect(readFileSync(target, 'utf8')).toBe('pdf-bytes')
    expect(readdirSync(dir).sort()).toEqual(['a.pdf', 'b.pdf'])
  })

  it('tolerates a refused flush and still publishes the copy', async () => {
    dir = mkdtempSync(join(tmpdir(), 'eu-ac-'))
    const source = join(dir, 'a.pdf')
    const target = join(dir, 'b.pdf')
    writeFileSync(source, 'pdf-bytes')
    writeFileSync(target, 'old')
    vi.mocked(open).mockRejectedValueOnce(errnoError('EPERM'))
    await atomicCopyFile(source, target)
    expect(readFileSync(target, 'utf8')).toBe('pdf-bytes')
    expect(readdirSync(dir).sort()).toEqual(['a.pdf', 'b.pdf'])
  })

  it('leaves the target intact and drops no temp when the source is missing', async () => {
    dir = mkdtempSync(join(tmpdir(), 'eu-ac-'))
    const target = join(dir, 'b.pdf')
    writeFileSync(target, 'old')
    await expect(atomicCopyFile(join(dir, 'nope.pdf'), target)).rejects.toThrow()
    expect(readFileSync(target, 'utf8')).toBe('old')
    expect(readdirSync(dir)).toEqual(['b.pdf'])
  })

  it('preserves the original and complete staged copy on a refused rename', async () => {
    dir = mkdtempSync(join(tmpdir(), 'eu-ac-'))
    const source = join(dir, 'a.pdf')
    const target = join(dir, 'b.pdf')
    writeFileSync(source, 'pdf-bytes')
    writeFileSync(target, 'old')
    vi.mocked(rename).mockRejectedValueOnce(errnoError('EEXIST'))
    await expect(atomicCopyFile(source, target)).rejects.toMatchObject({ code: 'EEXIST', committed: false })
    expect(readFileSync(target, 'utf8')).toBe('old')
    expect(rescuedBytes()).toEqual(['pdf-bytes'])
  })
})

describe('atomicWriteVia', () => {
  it('hands the writer a sibling temp, then fsyncs it before the rename publishes it', async () => {
    dir = mkdtempSync(join(tmpdir(), 'eu-av-'))
    const target = join(dir, 'a.pptx')
    writeFileSync(target, 'old')
    const order: string[] = []
    const actual = await vi.importActual<typeof import('node:fs/promises')>('node:fs/promises')
    vi.mocked(open).mockImplementationOnce(async (...args) => {
      const handle = await actual.open(...(args as Parameters<typeof actual.open>))
      const sync = handle.sync.bind(handle)
      handle.sync = async () => {
        order.push('sync')
        await sync()
      }
      return handle
    })
    vi.mocked(rename).mockImplementationOnce(async (from, to) => {
      order.push('rename')
      await actual.rename(from, to)
    })
    await atomicWriteVia(target, async (tempPath) => {
      order.push('write')

      expect(dirname(tempPath)).toBe(dir)
      expect(tempPath).not.toBe(target)
      expect(basename(tempPath)).toMatch(/^a\.pptx\.[a-f0-9]+\.unsaved\.tmp$/)
      expect(readFileSync(target, 'utf8')).toBe('old')
      await actual.writeFile(tempPath, 'new')
    })
    expect(order).toEqual(['write', 'sync', 'rename'])
    expect(readFileSync(target, 'utf8')).toBe('new')
    expect(readdirSync(dir)).toEqual(['a.pptx'])
  })

  it('a writer that dies part-way leaves the previous file intact and no temp behind', async () => {
    dir = mkdtempSync(join(tmpdir(), 'eu-av-'))
    const target = join(dir, 'a.pptx')
    writeFileSync(target, 'the whole old deck')
    const actual = await vi.importActual<typeof import('node:fs/promises')>('node:fs/promises')
    await expect(
      atomicWriteVia(target, async (tempPath) => {
        await actual.writeFile(tempPath, 'half a new d')
        throw errnoError('EIO')
      }),
    ).rejects.toThrow('EIO')
    expect(readFileSync(target, 'utf8')).toBe('the whole old deck')
    expect(readdirSync(dir)).toEqual(['a.pptx'])
  })

  it('tolerates a refused flush and still renames atomically', async () => {
    dir = mkdtempSync(join(tmpdir(), 'eu-av-'))
    const target = join(dir, 'a.pptx')
    writeFileSync(target, 'old')
    const actual = await vi.importActual<typeof import('node:fs/promises')>('node:fs/promises')
    vi.mocked(open).mockRejectedValueOnce(errnoError('EPERM'))
    await atomicWriteVia(target, (tempPath) => actual.writeFile(tempPath, 'new'))
    expect(readFileSync(target, 'utf8')).toBe('new')
    expect(readdirSync(dir)).toEqual(['a.pptx'])
  })

  it('preserves the original and complete staged copy on a refused rename', async () => {
    dir = mkdtempSync(join(tmpdir(), 'eu-av-'))
    const target = join(dir, 'a.pptx')
    writeFileSync(target, 'old')
    const actual = await vi.importActual<typeof import('node:fs/promises')>('node:fs/promises')
    vi.mocked(rename).mockRejectedValueOnce(errnoError('EEXIST'))
    await expect(atomicWriteVia(target, path => actual.writeFile(path, 'new')))
      .rejects.toMatchObject({ code: 'EEXIST', committed: false })
    expect(readFileSync(target, 'utf8')).toBe('old')
    expect(rescuedBytes()).toEqual(['new'])
  })
})

describe('writeJsonAtomic', () => {
  it('replaces the file and leaves no temp behind', () => {
    dir = mkdtempSync(join(tmpdir(), 'eu-json-'))
    const target = join(dir, 'state', 'recent.json')
    writeJsonAtomic(target, ['a'])
    writeJsonAtomic(target, ['b', 'a'])
    expect(JSON.parse(readFileSync(target, 'utf8'))).toEqual(['b', 'a'])
    expect(readdirSync(join(dir, 'state'))).toEqual(['recent.json'])
  })

  it('keeps the previous state when the write dies half-way', () => {
    dir = mkdtempSync(join(tmpdir(), 'eu-json-'))
    const target = join(dir, 'starred.json')
    writeJsonAtomic(target, ['keep'])
    const actual = vi.mocked(writeFileSync).getMockImplementation()!
    vi.mocked(writeFileSync).mockImplementationOnce((path, _data, options) => {
      actual(path, '', options)
      throw errnoError('EIO')
    })
    expect(() => writeJsonAtomic(target, ['lost'])).toThrow('EIO')
    expect(JSON.parse(readFileSync(target, 'utf8'))).toEqual(['keep'])
    expect(readdirSync(dir)).toEqual(['starred.json'])
  })

  it('keeps the previous state when the rename fails', () => {
    dir = mkdtempSync(join(tmpdir(), 'eu-json-'))
    const target = join(dir, 'ai-settings.json')
    writeJsonAtomic(target, { provider: 'a' })
    vi.mocked(renameSync).mockImplementationOnce(() => {
      throw errnoError('EXDEV')
    })
    expect(() => writeJsonAtomic(target, { provider: 'b' })).toThrow('EXDEV')
    expect(JSON.parse(readFileSync(target, 'utf8'))).toEqual({ provider: 'a' })
    expect(rescuedBytes().map(value => JSON.parse(value))).toEqual([{ provider: 'b' }])
  })

  it('retries a locked rename, then reports an uncommitted recovery copy', () => {
    dir = mkdtempSync(join(tmpdir(), 'eu-json-'))
    const target = join(dir, 'recent.json')
    writeJsonAtomic(target, ['old'])
    const locked = () => {
      throw errnoError('EPERM')
    }
    vi.mocked(renameSync).mockImplementationOnce(locked).mockImplementationOnce(locked)
    writeJsonAtomic(target, ['retried'])
    expect(vi.mocked(renameSync)).toHaveBeenCalledTimes(4)
    for (let i = 0; i < 5; i += 1) vi.mocked(renameSync).mockImplementationOnce(locked)
    expect(() => writeJsonAtomic(target, ['pending'])).toThrow('EPERM')
    expect(JSON.parse(readFileSync(target, 'utf8'))).toEqual(['retried'])
    expect(rescuedBytes().map(value => JSON.parse(value))).toEqual([['pending']])
  })

  it('tolerates a refused fsync on the temp file', () => {
    dir = mkdtempSync(join(tmpdir(), 'eu-json-'))
    const target = join(dir, 'ai-settings.json')
    vi.mocked(fsyncSync).mockImplementationOnce(() => {
      throw errnoError('EINVAL')
    })
    writeJsonAtomic(target, { ok: true })
    expect(JSON.parse(readFileSync(target, 'utf8'))).toEqual({ ok: true })
  })
})
