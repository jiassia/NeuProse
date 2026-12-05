import { createHash, randomUUID } from 'node:crypto'
import {
  closeSync,
  constants,
  fstatSync,
  lstatSync,
  mkdirSync,
  openSync,
  realpathSync,
  unlinkSync,
  writeFileSync,
} from 'node:fs'
import { dirname, join, resolve } from 'node:path'
import type {
  RuntimeToolContext,
  RuntimeToolDefinition,
} from '../../../../packages/agent-runtime/src/types'
import type {
  AgentVisualCaptureRequest,
  AgentVisualCaptureResult,
  AgentVisualRenderStatus,
  AgentWorkspaceGuard,
  AgentWorkspaceRequest,
  AgentWorkspaceResult,
} from '../../../../packages/electron-utils/src/agent-workspace-wire'

type Method = 'visual-status' | 'visual-capture' | 'compile'
type Options = {
  workspace(ctx: RuntimeToolContext): string
  authorize(ctx: RuntimeToolContext): AgentWorkspaceGuard
  call(
    ctx: RuntimeToolContext,
    method: Method,
    params: AgentWorkspaceRequest['params'],
    guard: AgentWorkspaceGuard,
    options: { timeoutMs: number },
  ): Promise<AgentWorkspaceResult>
  vision(ctx: RuntimeToolContext): boolean
}
const MAX_BYTES = 12 * 1024 * 1024
const MAX_RUN_BYTES = 48 * 1024 * 1024
const fail = (code: string, detail: string): never => {
  throw Object.assign(new Error(`${code}: ${detail}`), { code })
}
function regularDirectory(path: string) {
  const st = lstatSync(path, { bigint: true })
  if (!st.isDirectory() || st.isSymbolicLink() || realpathSync(path) !== resolve(path))
    fail('CAPABILITY_DENIED', '页面图目录不是原始目录。')
  return `${st.dev}:${st.ino}`
}
function ensureDirectory(path: string): string {
  const parent = dirname(path)
  if (parent === path) return regularDirectory(path)
  ensureDirectory(parent)
  try {
    return regularDirectory(path)
  } catch (e) {
    if ((e as NodeJS.ErrnoException).code !== 'ENOENT') throw e
  }
  try {
    mkdirSync(path, { mode: 0o700 })
  } catch (e) {
    if ((e as NodeJS.ErrnoException).code !== 'EEXIST') throw e
  }
  return regularDirectory(path)
}
function fileIdentity(path: string) {
  const st = lstatSync(path, { bigint: true })
  if (st.isSymbolicLink() || !st.isFile() || st.nlink !== 1n)
    fail('CAPABILITY_DENIED', '页面图路径已被替换。')
  return `${st.dev}:${st.ino}`
}
export function createPageVisualService(opts: Options) {
  const owned = new Map<string, { path: string; id: string; dirId: string; bytes: number }[]>()
  const directBudget = new Map<string, { revision: string; count: number; bytes: number; totalBytes: number }>()
  const cleanup = (runId: string) => {
    for (const item of owned.get(runId) ?? []) {
      try {
        if (
          regularDirectory(dirname(item.path)) === item.dirId &&
          fileIdentity(item.path) === item.id
        )
          unlinkSync(item.path)
      } catch {
        /* 路径已删除或替换，不触碰替换项。 */
      }
    }
    owned.delete(runId)
    directBudget.delete(runId)
  }
  function persist(ctx: RuntimeToolContext, bytes: Buffer) {
    const folder = join(opts.workspace(ctx), '_page_captures'),
      dirId = ensureDirectory(folder)
    const items = owned.get(ctx.runId) ?? []
    if (items.length >= 24 || bytes.length + items.reduce((n, i) => n + i.bytes, 0) > MAX_RUN_BYTES)
      fail('RESOURCE_LIMIT', '本轮页面图已达上限。')
    const path = join(folder, `${randomUUID()}.png`)
    const fd = openSync(
      path,
      constants.O_CREAT | constants.O_EXCL | constants.O_WRONLY | (constants.O_NOFOLLOW ?? 0),
      0o600,
    )
    try {
      const st = fstatSync(fd, { bigint: true }),
        id = `${st.dev}:${st.ino}`
      const check = () => {
        if (
          regularDirectory(folder) !== dirId ||
          fileIdentity(path) !== id ||
          realpathSync(path) !== resolve(path)
        )
          fail('CAPABILITY_DENIED', '页面图路径已被替换。')
      }
      check()
      opts.authorize(ctx)
      items.push({ path, id, bytes: bytes.length, dirId })
      owned.set(ctx.runId, items)
      writeFileSync(fd, bytes)
      check()
      return path
    } finally {
      closeSync(fd)
    }
  }
  function tools(kind: string, direct: false | 'image' | 'fingerprints' = false): RuntimeToolDefinition[] {
    if (!['docs', 'sheets', 'slides', 'markdown', 'pdf', 'latex'].includes(kind)) return []
    const properties = {
      pages: {
        type: 'array',
        items: { type: 'integer', minimum: 1 },
        minItems: 1,
        maxItems: 4,
        uniqueItems: true,
      },
      dpi: { type: 'integer', minimum: 36, maximum: 300 },
      annotated: { type: 'boolean' },
    }
    const definitions: [string, Method, string][] = [
      ['office_get_render_status', 'visual-status', '读取当前文档的预览版本、状态和页数。'],
      [
        'office_capture_page_images',
        'visual-capture',
        '获取已授权的当前文档页 PNG；不代表模型已经看图。',
      ],
    ]
    if (kind === 'latex')
      definitions.push(['latex_compile', 'compile', '编译当前 LaTeX 项目，或仅等待当前编译完成。'])
    return definitions.map(([name, method, description]) => ({
      name,
      description,
      effect: method === 'compile' ? 'write' : 'read',
      inputSchema: {
        type: 'object',
        additionalProperties: false,
        properties:
          method === 'visual-capture'
            ? properties
            : method === 'compile'
              ? { waitOnly: { type: 'boolean' } }
              : {},
      },
      async execute(input, ctx) {
        const guard = opts.authorize(ctx)
        const pages = (input.pages ?? [1]) as number[]
        if (
          Object.keys(input).some(
            (k) =>
              !(method === 'visual-capture'
                ? Object.hasOwn(properties, k)
                : method === 'compile' && k === 'waitOnly'),
          ) ||
          (input.waitOnly !== undefined && typeof input.waitOnly !== 'boolean') ||
          (input.annotated !== undefined && typeof input.annotated !== 'boolean') ||
          (input.dpi !== undefined &&
            (!Number.isInteger(input.dpi) || Number(input.dpi) < 36 || Number(input.dpi) > 300)) ||
          !Array.isArray(pages) ||
          !pages.length ||
          pages.length > 4 ||
          new Set(pages).size !== pages.length ||
          pages.some((n) => !Number.isSafeInteger(n) || n < 1)
        )
          fail('INVALID_ARGUMENT', '页码、DPI 或操作参数无效。')
        const response = await opts.call(
          ctx,
          method,
          method === 'compile'
            ? { compile: { waitOnly: input.waitOnly === true } }
            : method === 'visual-capture'
              ? { visual: { ...input, pages } as AgentVisualCaptureRequest }
              : {},
          guard,
          { timeoutMs: method === 'compile' ? 150_000 : 60_000 },
        )
        opts.authorize(ctx)
        if (method === 'compile') return response.value
        const value = response.value as AgentVisualCaptureResult
        if (
          !value ||
          value.documentKind !== kind ||
          value.revision !== response.revision ||
          !value.revision ||
          !Number.isSafeInteger(value.pageCount) ||
          value.pageCount < 0
        )
          fail('DATA_INVALID', '预览身份、页数或版本回执无效。')
        const status = {
          documentKind: kind,
          revision: value.revision,
          pageCount: value.pageCount,
          stalePreview: value.stalePreview === true,
          compileState: value.compileState,
          note: value.note,
          ...(kind === 'docs' && value.renderer === 'microsoft-word' ? { renderer: value.renderer } : {}),
        }
        if (method === 'visual-status') {
          const info = (value as AgentVisualRenderStatus).pages
          if (status.renderer !== 'microsoft-word' || !Array.isArray(info)) return status
          const separatedHeadings = info.flatMap(p => Number.isSafeInteger(p.pageNumber) &&
            p.pageNumber > 0 && p.pageNumber < value.pageCount && typeof p.separatedHeading === 'string' &&
            p.separatedHeading.length > 0 && p.separatedHeading.length <= 500
              ? [{ page: p.pageNumber, anchor: p.separatedHeading }] : [])
          return separatedHeadings.length ? { ...status, separatedHeadings } : status
        }
        if (
          !Array.isArray(value.pages) ||
          value.pages.length !== pages.length ||
          value.pages.some((p, i) => p.pageNumber !== pages[i] || p.pageNumber > value.pageCount)
        )
          fail('DATA_INVALID', '返回页码与请求不符。')
        const decoded = value.pages.map((p) => {
          if (
            !Number.isInteger(p.widthPx) ||
            !Number.isInteger(p.heightPx) ||
            p.widthPx < 1 ||
            p.heightPx < 1 ||
            p.widthPx > 8192 ||
            p.heightPx > 8192 ||
            p.widthPx * p.heightPx > 16_000_000 ||
            typeof p.pngBase64 !== 'string' ||
            p.pngBase64.length > Math.ceil(MAX_BYTES / 3) * 4
          )
            fail('RESOURCE_LIMIT', '页面图像过大或尺寸无效。')
          const bytes = Buffer.from(p.pngBase64, 'base64')
          if (bytes.toString('base64') !== p.pngBase64) fail('DATA_INVALID', 'PNG 编码无效。')
          if (
            bytes.length > MAX_BYTES ||
            bytes.length < 33 ||
            !bytes.subarray(0, 8).equals(Buffer.from('89504e470d0a1a0a', 'hex')) ||
            bytes.toString('ascii', 12, 16) !== 'IHDR' ||
            bytes.readUInt32BE(16) !== p.widthPx ||
            bytes.readUInt32BE(20) !== p.heightPx
          )
            fail('DATA_INVALID', '页面内容不是所声明尺寸的 PNG。')
          return bytes
        })
        const visionSupported = opts.vision(ctx)
        if (direct) {
          if (!visionSupported || kind !== 'docs')
            fail('CAPABILITY_DENIED', '当前模型无法读取排版页图。')
          if (direct === 'fingerprints') {
            if (status.renderer !== 'microsoft-word' || status.stalePreview)
              fail('DATA_INVALID', '比较页面需要当前版本的 Word 原生页图。')
            return { ...status, hashes: decoded.map(bytes => createHash('sha256').update(bytes).digest('hex')) }
          }
          if (decoded.length !== 1) fail('INVALID_ARGUMENT', '每份交付回执对应一张页图。')
          const previous = directBudget.get(ctx.runId)
          const budget = previous?.revision === status.revision ? previous : {
            revision: status.revision, count: 0, bytes: 0, totalBytes: previous?.totalBytes ?? 0,
          }
          const bytes = decoded[0]!
          if (++budget.count > 24 || (budget.bytes += bytes.length) > MAX_RUN_BYTES ||
              (budget.totalBytes += bytes.length) > 4 * MAX_RUN_BYTES)
            fail('RESOURCE_LIMIT', '排版任务的页图预算已用尽。')
          directBudget.set(ctx.runId, budget)
          return { ...status, bytes }
        }
        const result = value.pages.map((p, i) => {
          const imagePath = persist(ctx, decoded[i]!)
          return {
            pageNumber: p.pageNumber,
            widthPx: p.widthPx,
            heightPx: p.heightPx,
            imagePath,
            readImageInput: { file_path: imagePath },
          }
        })
        return {
          ...status,
          visionSupported,
          ...(visionSupported
            ? {}
            : { visionNote: '当前模型不支持看图，不能据此声称已检查页面外观。' }),
          pages: result,
        }
      },
    }))
  }
  return {
    tools,
    async captureForModel(ctx: RuntimeToolContext, page: number) {
      const capture = tools('docs', 'image').find(tool => tool.name === 'office_capture_page_images')!
      return await capture.execute({ pages: [page], dpi: 144 }, ctx) as {
        revision: string; pageCount: number; stalePreview: boolean; bytes: Buffer
      }
    },
    async pageFingerprints(ctx: RuntimeToolContext, pages: number[]) {
      const capture = tools('docs', 'fingerprints').find(tool => tool.name === 'office_capture_page_images')!
      return await capture.execute({ pages, dpi: 144 }, ctx) as {
        revision: string; pageCount: number; hashes: string[]
      }
    },
    cleanup,
    close() {
      for (const id of owned.keys()) cleanup(id)
      directBudget.clear()
    },
  }
}
